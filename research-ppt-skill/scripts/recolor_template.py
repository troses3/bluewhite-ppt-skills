#!/usr/bin/env python3
"""Recolor the 73-page BlueWhite master template into a custom palette (default: BFU Green)
without altering slide order, geometry, or shape IDs, and register its SHA-256 in assets/themes.json."""

from __future__ import annotations

import argparse
import colorsys
import hashlib
import io
import json
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from lxml import etree as LET
import numpy as np
from PIL import Image


ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / "assets"
DEFAULT_SOURCE = ASSETS / "学术风ppt模板-蓝色.pptx"
DEFAULT_OUT = ASSETS / "学术风ppt模板-北林绿.pptx"
DEFAULT_LOGO = ASSETS / "bfu_la_emblem.png"

# Decorative raster assets referenced by blueprint-pages.json (content photos are NOT touched)
DECOR_MEDIA = {
    "ppt/media/image2.png",
    "ppt/media/image3.jpeg",
    "ppt/media/image4.png",
    "ppt/media/image5.png",
    "ppt/media/image6.png",
    "ppt/media/image7.jpeg",
    "ppt/media/image8.png",
    "ppt/media/image9.png",
    "ppt/media/image10.jpg",
    "ppt/media/image150.png",
    "ppt/media/image151.png",
    "ppt/media/image180.png",
    "ppt/media/image181.png",
}

SRGB_RE = re.compile(r'(srgbClr val=")([0-9A-Fa-f]{6})(")')
SLIDE_NUM_RE = re.compile(r"^ppt/slides/slide(\d+)\.xml$")


def _norm_hex(val: str) -> str:
    clean = val.strip().lstrip("#").upper()
    if len(clean) != 6 or any(c not in "0123456789ABCDEF" for c in clean):
        raise ValueError(f"无效颜色值：{val}")
    return clean


def _hex_to_hsv(hx: str) -> tuple[float, float, float]:
    r, g, b = int(hx[0:2], 16) / 255.0, int(hx[2:4], 16) / 255.0, int(hx[4:6], 16) / 255.0
    return colorsys.rgb_to_hsv(r, g, b)


def _hsv_to_hex(h: float, s: float, v: float) -> str:
    r, g, b = colorsys.hsv_to_rgb(h % 1.0, max(0.0, min(1.0, s)), max(0.0, min(1.0, v)))
    return f"{round(r * 255):02X}{round(g * 255):02X}{round(b * 255):02X}"


def _scale_hex(hx: str, v_factor: float) -> str:
    h, s, v = _hex_to_hsv(hx)
    return _hsv_to_hex(h, s, min(1.0, v * v_factor))


def _blend_with_white(hx: str, white_ratio: float = 0.78) -> str:
    r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
    ro = round(r * (1.0 - white_ratio) + 255.0 * white_ratio)
    go = round(g * (1.0 - white_ratio) + 255.0 * white_ratio)
    bo = round(b * (1.0 - white_ratio) + 255.0 * white_ratio)
    return f"{ro:02X}{go:02X}{bo:02X}"


def build_color_mapper(
    primary: str,
    accent: str,
    secondary: str,
    tint: str,
    dark: str,
):
    hp, sp, vp = _hex_to_hsv(primary)
    # Reference blue #164690 -> H ~ 0.60, S ~ 0.847, V ~ 0.565
    explicit = {
        "164690": primary,
        "0B4FA1": primary,
        "0249A1": primary,
        "002FA8": primary,
        "0C56AE": primary,
        "063078": _scale_hex(primary, 0.72),
        "093581": _scale_hex(primary, 0.80),
        "1E2B4D": dark,
        "2D3847": dark,
        "46647B": dark,
        "45ABF9": accent,
        "0070C0": accent,
        "0F6FC6": accent,
        "0E6ABE": accent,
        "158BDB": accent,
        "E5EDF4": tint,
        "E1EFFA": tint,
        "F4FAFF": tint,
    }

    def map_hex(hx: str) -> str:
        key = hx.upper()
        if key in explicit:
            return explicit[key]
        h, s, v = _hex_to_hsv(key)
        deg = h * 360.0
        if 185.0 <= deg <= 250.0 and s >= 0.05:
            new_s = min(1.0, s * (sp / 0.85))
            new_v = min(1.0, v * (vp / 0.57) if v < 0.75 else v)
            return _hsv_to_hex(hp, new_s, new_v)
        return key

    return map_hex


def recolor_theme_xml(
    data: bytes,
    primary: str,
    accent: str,
    secondary: str,
    tint: str,
    dark: str,
    theme_label: str,
) -> bytes:
    ns_a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ET.register_namespace("a", ns_a)
    root = ET.fromstring(data)
    root.set("name", theme_label)
    clr = root.find(f".//{{{ns_a}}}clrScheme")
    if clr is not None:
        clr.set("name", theme_label)
        updates = {
            "dk2": dark,
            "accent1": primary,
            "accent2": accent,
            "accent3": tint,
            "accent4": secondary,
            "accent5": _blend_with_white(accent, 0.84),
            "accent6": tint,
            "hlink": primary,
        }
        for tag, hex_val in updates.items():
            node = clr.find(f"{{{ns_a}}}{tag}")
            if node is not None:
                for ch in list(node):
                    node.remove(ch)
                ET.SubElement(node, f"{{{ns_a}}}srgbClr", val=hex_val)
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WHITE_SHADOW_VALS = {"FFFFFF", "white", "bg1", "lt1", "window"}
LIGHT_CARD_FILL_VALS = {"bg1", "lt1", "window", "FFFFFF", "white", "accent3", "accent5", "accent6"}
ELEVATED_CARD_GEOMS = {"roundRect", "round2SameRect"}
ALL_BOX_GEOMS = {"roundRect", "round2SameRect", "rect"}


def _set_nofill_line(ln: LET._Element) -> None:
    for ch in list(ln):
        ln.remove(ch)
    for attr in list(ln.attrib):
        del ln.attrib[attr]
    LET.SubElement(ln, f"{{{A_NS}}}noFill")


def _set_soft_line(ln: LET._Element, soft_hex: str) -> None:
    w_raw = ln.attrib.get("w", "0")
    if not w_raw.isdigit() or int(w_raw) < 6350:
        ln.attrib["w"] = "6350"
    sf = ln.find(f"{{{A_NS}}}solidFill")
    if sf is None:
        return
    for ch in list(sf):
        sf.remove(ch)
    LET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=soft_hex)


def _strip_shadows(spPr: LET._Element) -> None:
    effect_lst = spPr.find(f"{{{A_NS}}}effectLst")
    if effect_lst is None:
        return
    for ch in list(effect_lst):
        if isinstance(ch.tag, str) and LET.QName(ch).localname in ("outerShdw", "innerShdw"):
            effect_lst.remove(ch)
    if len(effect_lst) == 0:
        spPr.remove(effect_lst)


def _set_elevated_shadow(spPr: LET._Element) -> None:
    effect_lst = spPr.find(f"{{{A_NS}}}effectLst")
    if effect_lst is None:
        effect_lst = LET.SubElement(spPr, f"{{{A_NS}}}effectLst")
    else:
        for ch in list(effect_lst):
            if isinstance(ch.tag, str) and LET.QName(ch).localname in ("outerShdw", "innerShdw"):
                effect_lst.remove(ch)
    new_shdw = LET.SubElement(
        effect_lst,
        f"{{{A_NS}}}outerShdw",
        blurRad="152400",
        dist="25400",
        dir="5400000",
        algn="ctr",
        rotWithShape="0",
    )
    srgb = LET.SubElement(new_shdw, f"{{{A_NS}}}srgbClr", val="000000")
    LET.SubElement(srgb, f"{{{A_NS}}}alpha", val="10000")


def elevate_outer_cards_xml(data: bytes, slide_num: int | None, soft_border_hex: str) -> bytes:
    """Unified elevated-card style: remove harsh hairline borders, round sharp corners, keep subtle elevation."""
    if slide_num is None or slide_num <= 5 or slide_num >= 71:
        return data
    root = LET.fromstring(data)
    changed = False
    for sp in root.iter(f"{{{P_NS}}}sp"):
        spPr = sp.find(f"{{{P_NS}}}spPr")
        if spPr is None:
            continue
        ln = spPr.find(f"{{{A_NS}}}ln")
        if ln is None or ln.find(f"{{{A_NS}}}solidFill") is None:
            continue
        dash = ln.find(f"{{{A_NS}}}prstDash")
        if dash is not None and dash.attrib.get("val", "solid") != "solid":
            continue
        prst = spPr.find(f"{{{A_NS}}}prstGeom")
        geom = prst.attrib.get("prst", "") if prst is not None else ""
        if geom not in ALL_BOX_GEOMS:
            continue

        xfrm = spPr.find(f"{{{A_NS}}}xfrm")
        ext = xfrm.find(f"{{{A_NS}}}ext") if xfrm is not None else None
        off = xfrm.find(f"{{{A_NS}}}off") if xfrm is not None else None
        if ext is None or "cx" not in ext.attrib or "cy" not in ext.attrib:
            continue
        w = int(ext.attrib["cx"]) / 914400.0
        h = int(ext.attrib["cy"]) / 914400.0
        y = int(off.attrib["y"]) / 914400.0 if (off is not None and "y" in off.attrib) else 0.0

        sf = spPr.find(f"{{{A_NS}}}solidFill")
        gf = spPr.find(f"{{{A_NS}}}gradFill")
        sf_val = ""
        if sf is not None:
            children = [ch for ch in sf if isinstance(ch.tag, str)]
            if not children or children[0].attrib.get("val", "") not in LIGHT_CARD_FILL_VALS:
                continue
            sf_val = children[0].attrib.get("val", "")
        elif gf is None:
            continue

        is_tinted = (gf is not None) or (sf_val in {"accent3", "accent5", "accent6"})

        if w >= 10.0 and y <= 1.8:
            _set_nofill_line(ln)
            _set_elevated_shadow(spPr)
        elif (geom in ELEVATED_CARD_GEOMS and h >= 1.0 and w >= 3.0 and (w * h) >= 5.0) or (
            geom == "rect" and h >= 1.5 and w >= 3.5
        ):
            _set_nofill_line(ln)
            _set_elevated_shadow(spPr)
        elif is_tinted:
            _set_nofill_line(ln)
            _strip_shadows(spPr)
        else:
            _set_soft_line(ln, soft_border_hex)
            _strip_shadows(spPr)
        changed = True
    if not changed:
        return data
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def _keep_selective_shadow(shdw: LET._Element, slide_num: int | None) -> bool:
    """Keep structural, cover/TOC/ending, text, and borderless elevated card shadows; drop bordered content box & tiny badge shadows."""
    if slide_num is None or slide_num <= 5 or slide_num >= 71:
        return True
    effect_lst = shdw.getparent()
    gp = effect_lst.getparent() if effect_lst is not None else None
    if gp is None or LET.QName(gp).localname != "spPr":
        return True
    children = [ch for ch in shdw if isinstance(ch.tag, str)]
    if children and children[0].attrib.get("val", "") in WHITE_SHADOW_VALS:
        return True

    xfrm = gp.find(f"{{{A_NS}}}xfrm")
    ext = xfrm.find(f"{{{A_NS}}}ext") if xfrm is not None else None
    off = xfrm.find(f"{{{A_NS}}}off") if xfrm is not None else None
    w = int(ext.attrib["cx"]) / 914400.0 if (ext is not None and "cx" in ext.attrib) else 0.0
    h = int(ext.attrib["cy"]) / 914400.0 if (ext is not None and "cy" in ext.attrib) else 0.0
    y = int(off.attrib["y"]) / 914400.0 if (off is not None and "y" in off.attrib) else 0.0
    ln = gp.find(f"{{{A_NS}}}ln")
    has_solid_ln = ln is not None and ln.find(f"{{{A_NS}}}solidFill") is not None
    blur_raw = shdw.attrib.get("blurRad", "0")
    blur = int(blur_raw) if blur_raw.isdigit() else 0

    if blur >= 700000 and w >= 10.0 and y <= 1.8:
        return True
    if not has_solid_ln and min(w, h) >= 0.28 and max(w, h) >= 1.0:
        return True
    return False


def neutralize_shadows_xml(data: bytes, mode: str, slide_num: int | None = None) -> bytes:
    """Neutralize colored outerShdw/innerShdw into subtle neutral gray-black, or remove selectively/flat."""
    if mode == "keep":
        return data
    root = LET.fromstring(data)
    changed = False
    for tag in ("outerShdw", "innerShdw"):
        for shdw in list(root.iter(f"{{{A_NS}}}{tag}")):
            if mode == "flat" or (mode == "selective" and not _keep_selective_shadow(shdw, slide_num)):
                parent = shdw.getparent()
                if parent is not None:
                    parent.remove(shdw)
                    if len(parent) == 0 and LET.QName(parent).localname == "effectLst":
                        gp = parent.getparent()
                        if gp is not None and LET.QName(gp).localname == "spPr":
                            gp.remove(parent)
                    changed = True
                continue
            children = [ch for ch in shdw if isinstance(ch.tag, str)]
            if not children:
                continue
            clr_node = children[0]
            val = clr_node.attrib.get("val", "")
            if val in WHITE_SHADOW_VALS:
                continue
            alpha_node = clr_node.find(f"{{{A_NS}}}alpha")
            old_alpha = 12000
            if alpha_node is not None and alpha_node.attrib.get("val", "").isdigit():
                old_alpha = int(alpha_node.attrib["val"])
            capped_alpha = str(min(old_alpha, 12000))
            for ch in list(shdw):
                shdw.remove(ch)
            srgb = LET.SubElement(shdw, f"{{{A_NS}}}srgbClr", val="000000")
            LET.SubElement(srgb, f"{{{A_NS}}}alpha", val=capped_alpha)
            changed = True
    if not changed:
        return data
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def recolor_image_bytes(data: bytes, ext: str, primary: str) -> bytes:
    hp, sp, vp = _hex_to_hsv(primary)
    im = Image.open(io.BytesIO(data))
    has_alpha = im.mode in ("RGBA", "LA") or ("transparency" in im.info)
    rgba = im.convert("RGBA") if has_alpha else im.convert("RGB")
    arr = np.asarray(rgba, dtype=np.float32) / 255.0

    rgb = arr[..., :3]
    r, g, b = rgb[..., 0], rgb[..., 1], rgb[..., 2]
    cmax = np.max(rgb, axis=-1)
    cmin = np.min(rgb, axis=-1)
    delta = cmax - cmin

    h = np.zeros_like(cmax)
    mask_nz = delta > 1e-6
    m_r = mask_nz & (cmax == r)
    m_g = mask_nz & (cmax == g)
    m_b = mask_nz & (cmax == b)
    h[m_r] = ((g[m_r] - b[m_r]) / delta[m_r]) % 6.0
    h[m_g] = (b[m_g] - r[m_g]) / delta[m_g] + 2.0
    h[m_b] = (r[m_b] - g[m_b]) / delta[m_b] + 4.0
    h /= 6.0

    s = np.where(cmax > 1e-6, delta / np.maximum(cmax, 1e-6), 0.0)
    v = cmax

    blue_mask = (h >= 185.0 / 360.0) & (h <= 255.0 / 360.0) & (s > 0.05)
    if np.any(blue_mask):
        h_new = np.where(blue_mask, hp, h)
        s_new = np.where(blue_mask, np.clip(s * (sp / 0.85), 0.0, 1.0), s)
        v_scaled = np.where(v < 0.78, np.clip(v * (vp / 0.58), 0.0, 1.0), v)
        v_new = np.where(blue_mask, v_scaled, v)

        i = np.floor(h_new * 6.0).astype(np.int32) % 6
        f = h_new * 6.0 - np.floor(h_new * 6.0)
        p = v_new * (1.0 - s_new)
        q = v_new * (1.0 - f * s_new)
        t = v_new * (1.0 - (1.0 - f) * s_new)

        r_o = np.choose(i, [v_new, q, p, p, t, v_new])
        g_o = np.choose(i, [t, v_new, v_new, q, p, p])
        b_o = np.choose(i, [p, p, t, v_new, v_new, q])

        arr[..., 0] = r_o
        arr[..., 1] = g_o
        arr[..., 2] = b_o

    out_u8 = np.clip(np.round(arr * 255.0), 0, 255).astype(np.uint8)
    out_im = Image.fromarray(out_u8, mode="RGBA" if has_alpha else "RGB")
    buf = io.BytesIO()
    if ext.lower() in (".jpg", ".jpeg"):
        out_im.convert("RGB").save(buf, format="JPEG", quality=92)
    else:
        out_im.save(buf, format="PNG")
    return buf.getvalue()


def replace_master_logo_xml(data: bytes, logo_w: int, logo_h: int) -> bytes:
    """Replace top-right CSU logo in slideMaster1 with full-color transparent emblem."""
    root = LET.fromstring(data)
    changed = False
    for pic in root.iter(f"{{{P_NS}}}pic"):
        nv = pic.find(f"{{{P_NS}}}nvPicPr")
        c_nv = nv.find(f"{{{P_NS}}}cNvPr") if nv is not None else None
        if c_nv is None or c_nv.attrib.get("id") != "9":
            continue
        blip_fill = pic.find(f"{{{P_NS}}}blipFill")
        if blip_fill is not None:
            for crop in list(blip_fill.findall(f"{{{A_NS}}}srcRect")):
                blip_fill.remove(crop)
            blip = blip_fill.find(f"{{{A_NS}}}blip")
            if blip is not None:
                embed_id = blip.attrib.get(f"{{{R_NS}}}embed")
                blip.clear()
                if embed_id:
                    blip.attrib[f"{{{R_NS}}}embed"] = embed_id
        spPr = pic.find(f"{{{P_NS}}}spPr")
        xfrm = spPr.find(f"{{{A_NS}}}xfrm") if spPr is not None else None
        off = xfrm.find(f"{{{A_NS}}}off") if xfrm is not None else None
        ext = xfrm.find(f"{{{A_NS}}}ext") if xfrm is not None else None
        if off is not None and ext is not None and logo_w > 0 and logo_h > 0:
            x = int(off.attrib["x"])
            y = int(off.attrib["y"])
            cx = int(ext.attrib["cx"])
            cy = int(ext.attrib["cy"])
            right_x = x + cx
            ctr_y = y + cy // 2
            if (logo_w / logo_h) >= 2.0:
                max_w = 2600000
                max_h = 420624
                scale = min(max_w / logo_w, max_h / logo_h)
            else:
                scale = min(cx / logo_w, min(cy, 540000) / logo_h)
            new_w = round(logo_w * scale)
            new_h = round(logo_h * scale)
            off.attrib["x"] = str(right_x - new_w)
            off.attrib["y"] = str(ctr_y - new_h // 2)
            ext.attrib["cx"] = str(new_w)
            ext.attrib["cy"] = str(new_h)
        changed = True
    if not changed:
        return data
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def recolor_template(
    source: Path,
    out: Path,
    name: str,
    primary: str,
    accent: str,
    secondary: str,
    tint: str,
    dark: str,
    chart_accent: str,
    shadow_mode: str = "selective",
    card_style: str = "classic",
    logo_path: Path | None = None,
) -> str:
    mapper = build_color_mapper(primary, accent, secondary, tint, dark)
    soft_border_hex = _blend_with_white(primary, 0.78)
    logo_bytes: bytes | None = None
    logo_w = logo_h = 0
    if logo_path is not None:
        with Image.open(logo_path) as im:
            logo_w, logo_h = im.size
            if im.format == "PNG":
                logo_bytes = logo_path.read_bytes()
            else:
                img_buf = io.BytesIO()
                im.convert("RGBA").save(img_buf, format="PNG")
                logo_bytes = img_buf.getvalue()
    out.parent.mkdir(parents=True, exist_ok=True)
    buf = io.BytesIO()
    with zipfile.ZipFile(source, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/theme/theme1.xml":
                data = recolor_theme_xml(data, primary, accent, secondary, tint, dark, name)
                data = neutralize_shadows_xml(data, shadow_mode)
            elif logo_bytes is not None and item.filename == "ppt/media/image1.png":
                data = logo_bytes
            elif item.filename.endswith(".xml") and (
                item.filename.startswith("ppt/slides/")
                or item.filename.startswith("ppt/slideLayouts/")
                or item.filename.startswith("ppt/slideMasters/")
                or item.filename.startswith("ppt/charts/")
            ):
                txt = data.decode("utf-8")
                txt = SRGB_RE.sub(lambda m: f'{m.group(1)}{mapper(m.group(2))}{m.group(3)}', txt)
                data = txt.encode("utf-8")
                if not item.filename.startswith("ppt/charts/"):
                    m = SLIDE_NUM_RE.match(item.filename)
                    slide_num = int(m.group(1)) if m else None
                    if card_style == "elevated":
                        data = elevate_outer_cards_xml(data, slide_num, soft_border_hex)
                    data = neutralize_shadows_xml(data, shadow_mode, slide_num=slide_num)
                if logo_bytes is not None and item.filename == "ppt/slideMasters/slideMaster1.xml":
                    data = replace_master_logo_xml(data, logo_w, logo_h)
            elif item.filename in DECOR_MEDIA:
                ext = Path(item.filename).suffix
                data = recolor_image_bytes(data, ext, primary)
            zout.writestr(item, data)

    payload = buf.getvalue()
    out.write_bytes(payload)
    digest = hashlib.sha256(payload).hexdigest()

    themes_path = ASSETS / "themes.json"
    if themes_path.is_file():
        themes = json.loads(themes_path.read_text(encoding="utf-8"))
    else:
        themes = {}
    themes[name] = {
        "filename": out.name,
        "sha256": digest,
        "shadow_mode": shadow_mode,
        "card_style": card_style,
        "colors": {
            "primary": primary,
            "accent": accent,
            "secondary": secondary,
            "tint": tint,
            "dark": dark,
        },
        "plot_palette": {
            "ink": dark,
            "colors": [primary, chart_accent, secondary, "7447A5"],
            "grid": _blend_with_white(primary, 0.86),
            "axis": secondary,
        },
    }
    themes_path.write_text(json.dumps(themes, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return digest


def main() -> None:
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("--source", type=Path, default=DEFAULT_SOURCE)
    cli.add_argument("--out", type=Path, default=DEFAULT_OUT)
    cli.add_argument("--name", default="bfu-green")
    cli.add_argument("--primary", default="0B4A30")
    cli.add_argument("--accent", default="3D8B66")
    cli.add_argument("--secondary", default="88B294")
    cli.add_argument("--tint", default="F2F7F4")
    cli.add_argument("--dark", default="1E332A")
    cli.add_argument("--chart-accent", default="C85A28")
    cli.add_argument("--shadow-mode", choices=["selective", "neutral", "flat", "keep"], default="selective")
    cli.add_argument("--card-style", choices=["classic", "elevated"], default="classic")
    cli.add_argument("--logo", type=Path, default=DEFAULT_LOGO if DEFAULT_LOGO.is_file() else None)
    cli.add_argument("--no-logo", action="store_true")
    args = cli.parse_args()

    digest = recolor_template(
        source=args.source,
        out=args.out,
        name=args.name.strip(),
        primary=_norm_hex(args.primary),
        accent=_norm_hex(args.accent),
        secondary=_norm_hex(args.secondary),
        tint=_norm_hex(args.tint),
        dark=_norm_hex(args.dark),
        chart_accent=_norm_hex(args.chart_accent),
        shadow_mode=args.shadow_mode,
        card_style=args.card_style,
        logo_path=None if args.no_logo else args.logo,
    )
    print(f"Generated {args.name}: {args.out} (sha256={digest})")


if __name__ == "__main__":
    main()
