"""为多章科研 PPT 自动生成与章节联动的全宽底线进度导航。"""
from copy import deepcopy
import math
import re

from lxml import etree as ET

from template_package import NS
from template_slots import objects, paragraph_text, paragraphs, weighted

TIMELINE_PREFIX = "RPPT_TIMELINE_"
EMU = 914400
SLIDE_W_EMU = 12192000  # 13.333333 in
TOC_SLOT_IDS = (52, 58, 64, 70, 77)

TRACK_Y_IN = 7.44
TRACK_H_IN = 0.06
CONTENT_LEFT_IN = 0.53
CHAPTERS_RIGHT_IN = 12.08
ACTIVE_Y_IN = 7.16
ACTIVE_H_IN = 0.26
ACTIVE_PT = 12.0
INACTIVE_Y_IN = 7.19
INACTIVE_H_IN = 0.23
INACTIVE_PT = 9.0
PAGE_NUM_X_IN = 12.14
PAGE_NUM_W_IN = 0.66
PAGE_NUM_Y_IN = 7.19
PAGE_NUM_H_IN = 0.23
PAGE_NUM_PT = 9.5
BODY_MIN_Y_IN = 1.05
BODY_SAFE_TOP_IN = 1.12
BODY_MAX_BOTTOM_IN = 7.08

BLUE_TIMELINE_PALETTE = {
    "track_base": "DCE6F2",
    "track_active": "164690",
    "active_text": "164690",
    "done_text": "2F5588",
    "todo_text": "8494AA",
    "page_text": "3D526E",
}

BFU_GREEN_TIMELINE_PALETTE = {
    "track_base": "E3EBE6",
    "track_active": "0B4A30",
    "active_text": "0B4A30",
    "done_text": "2F5D46",
    "todo_text": "84988D",
    "page_text": "3D5549",
}

_P_NS = NS["p"]
_A_NS = NS["a"]
_ALLOWED_CONFIG_KEYS = {"enabled", "chapters", "show_page_number", "skip_pages"}
_ALLOWED_PALETTE_KEYS = set(BLUE_TIMELINE_PALETTE)


def _c_nv_pr(el):
    if len(el) == 0:
        return None
    return el[0].find("p:cNvPr", NS)


def shape_name(el):
    nv = _c_nv_pr(el)
    return nv.get("name") or "" if nv is not None else ""


def is_timeline_shape(el):
    return shape_name(el).startswith(TIMELINE_PREFIX)


def _shape_text(root, sid):
    sh = objects(root)["text"].get(sid)
    if sh is None:
        return ""
    body = sh.find("p:txBody", NS)
    if body is None:
        return ""
    return " ".join(
        paragraph_text(p).strip() for p in paragraphs(body) if paragraph_text(p).strip()
    ).strip()


def _shorten_chapter_title(raw, fallback):
    text = re.sub(r"\s+", " ", (raw or "").strip())
    if not text:
        return fallback
    for sep in ("：", ":", "——", "—", "｜", "|"):
        if sep in text:
            head = text.split(sep, 1)[0].strip()
            if 2 <= weighted(head) <= 8:
                return head
    if weighted(text) <= 8:
        return text
    out = []
    for ch in text:
        out.append(ch)
        if weighted("".join(out)) >= 7.5:
            break
    return "".join(out).rstrip("，,、：: ") or fallback


def parse_config(raw):
    """校验并规范化顶层 timeline 配置。"""
    default = {
        "enabled": True,
        "chapters": None,
        "show_page_number": True,
        "skip_pages": set(),
    }
    if raw is None or raw is True:
        return default
    if raw is False:
        return {**default, "enabled": False}
    if not isinstance(raw, dict):
        raise ValueError("timeline 应为布尔值或配置对象")
    unknown = set(raw) - _ALLOWED_CONFIG_KEYS
    if unknown:
        raise ValueError(f"timeline 包含未知字段：{sorted(unknown)}")

    enabled = raw.get("enabled", True)
    if not isinstance(enabled, bool):
        raise ValueError("timeline.enabled 应为布尔值")

    show_page_number = raw.get("show_page_number", True)
    if not isinstance(show_page_number, bool):
        raise ValueError("timeline.show_page_number 应为布尔值")

    skip_raw = raw.get("skip_pages", [])
    if not isinstance(skip_raw, list) or any(type(p) is not int for p in skip_raw):
        raise ValueError("timeline.skip_pages 应为整数页码数组")

    chapters_raw = raw.get("chapters")
    chapters = None
    if chapters_raw is not None:
        if not isinstance(chapters_raw, list) or not chapters_raw:
            raise ValueError("timeline.chapters 应为非空章节数组")
        chapters = []
        for idx, item in enumerate(chapters_raw, 1):
            if isinstance(item, str):
                title = item.strip()
                if not title:
                    raise ValueError(f"timeline.chapters[{idx - 1}] 不能为空")
                chapters.append((f"{idx:02d}", title))
            elif isinstance(item, dict):
                title = str(item.get("title", "")).strip()
                if not title:
                    raise ValueError(f"timeline.chapters[{idx - 1}] 缺少 title")
                num = str(item.get("num", f"{idx:02d}")).strip() or f"{idx:02d}"
                chapters.append((num, title))
            else:
                raise ValueError(f"timeline.chapters[{idx - 1}] 应为字符串或包含 title 的对象")

    return {
        "enabled": enabled,
        "chapters": chapters,
        "show_page_number": show_page_number,
        "skip_pages": set(skip_raw),
    }


def _leading_chapter_num(text):
    m = re.match(r"^\s*(\d+)", text or "")
    return int(m.group(1)) if m else None


def resolve_chapters(job, slide_entries):
    """解析章节列表及每页激活的 0-based 章节索引。

    slide_entries: [(slide_idx_1based, page_num, root, spec), ...]
    返回: ([(num, title), ...], {slide_idx_1based: active_ch_0based})
    """
    cfg = parse_config(job.get("timeline", True))
    if not cfg["enabled"]:
        return ([], {})

    explicit_chapters = cfg["chapters"]
    chapters = None
    ch_num_to_idx = None

    if explicit_chapters is not None:
        chapters = explicit_chapters
    else:
        toc_entry = next((e for e in slide_entries if e[1] == 5), None)
        if toc_entry is not None:
            _, _, toc_root, _ = toc_entry
            items = []
            for idx, sid in enumerate(TOC_SLOT_IDS, 1):
                title = _shape_text(toc_root, sid)
                if title:
                    items.append((f"{idx:02d}", title))
            if items:
                chapters = items
        if chapters is None:
            seen_nums = {}
            for _, page_num, root, spec in slide_entries:
                if not (6 <= page_num <= 70) or page_num in cfg["skip_pages"]:
                    continue
                ch_num = spec.get("chapter") if "chapter" in spec else _leading_chapter_num(_shape_text(root, 90))
                if ch_num is not None and ch_num >= 1 and ch_num not in seen_nums:
                    seen_nums[ch_num] = _shorten_chapter_title(_shape_text(root, 92), f"第{ch_num}部分")
            if len(seen_nums) >= 2:
                sorted_nums = sorted(seen_nums)
                chapters = [(f"{n:02d}", seen_nums[n]) for n in sorted_nums]
                ch_num_to_idx = {n: idx for idx, n in enumerate(sorted_nums)}

    if not chapters or (explicit_chapters is None and len(chapters) < 2):
        return ([], {})

    active_map = {}
    last_ch = None
    for s_idx, page_num, root, spec in slide_entries:
        if page_num <= 5 or page_num >= 71 or page_num in cfg["skip_pages"]:
            continue
        ch_idx = None
        if "chapter" in spec:
            raw_ch = spec["chapter"]
            if type(raw_ch) is not int or not (1 <= raw_ch <= len(chapters)):
                raise ValueError(f"第 {s_idx} 页 chapter={raw_ch} 超出章节范围 1–{len(chapters)}")
            ch_idx = raw_ch - 1
        else:
            ch_num = _leading_chapter_num(_shape_text(root, 90))
            if ch_num is not None:
                if ch_num_to_idx is not None and ch_num in ch_num_to_idx:
                    ch_idx = ch_num_to_idx[ch_num]
                elif 1 <= ch_num <= len(chapters):
                    ch_idx = ch_num - 1
        if ch_idx is None:
            ch_idx = last_ch
        if ch_idx is None:
            continue
        active_map[s_idx] = ch_idx
        last_ch = ch_idx

    if not active_map:
        return ([], {})
    return (chapters, active_map)


def _get_xfrm(el):
    tag = ET.QName(el.tag).localname
    if tag in ("sp", "pic", "cxnSp"):
        return el.find("p:spPr/a:xfrm", NS)
    if tag == "grpSp":
        return el.find("p:grpSpPr/a:xfrm", NS)
    if tag == "graphicFrame":
        return el.find("p:xfrm", NS)
    return None


def _visual_y_bounds(el):
    xf = _get_xfrm(el)
    if xf is None:
        return None
    off = xf.find("a:off", NS)
    ext = xf.find("a:ext", NS)
    if off is None or ext is None:
        return None
    y = int(off.get("y", "0")) / EMU
    w = int(ext.get("cx", "0")) / EMU
    h = int(ext.get("cy", "0")) / EMU
    rot_raw = xf.get("rot")
    if rot_raw:
        rot_deg = int(rot_raw) / 60000.0
        if rot_deg % 360 != 0:
            rad = math.radians(rot_deg)
            vis_h = abs(w * math.sin(rad)) + abs(h * math.cos(rad))
            mid_y = y + h / 2.0
            return (mid_y - vis_h / 2.0, mid_y + vis_h / 2.0, off)
    return (y, y + h, off)


def _fit_font_pt(label, col_w_in, base_pt, min_pt=8.5):
    usable_w = max(0.4, col_w_in - 0.10)
    est_w = weighted(label) * (base_pt / 72.0) * 1.08
    if est_w <= usable_w or est_w <= 0:
        return base_pt
    scaled = base_pt * (usable_w / est_w)
    return max(min_pt, round(scaled, 1))


def _add_rect_emu(spTree, shape_id, name, x_emu, y_emu, w_emu, h_emu, fill_hex, descr=None):
    sp = ET.SubElement(spTree, f"{{{_P_NS}}}sp")
    nvSpPr = ET.SubElement(sp, f"{{{_P_NS}}}nvSpPr")
    cNvPr = ET.SubElement(nvSpPr, f"{{{_P_NS}}}cNvPr", id=str(shape_id), name=name)
    if descr:
        cNvPr.set("descr", descr)
    ET.SubElement(nvSpPr, f"{{{_P_NS}}}cNvSpPr")
    ET.SubElement(nvSpPr, f"{{{_P_NS}}}nvPr")
    spPr = ET.SubElement(sp, f"{{{_P_NS}}}spPr")
    xfrm = ET.SubElement(spPr, f"{{{_A_NS}}}xfrm")
    ET.SubElement(xfrm, f"{{{_A_NS}}}off", x=str(x_emu), y=str(y_emu))
    ET.SubElement(xfrm, f"{{{_A_NS}}}ext", cx=str(w_emu), cy=str(h_emu))
    prstGeom = ET.SubElement(spPr, f"{{{_A_NS}}}prstGeom", prst="rect")
    ET.SubElement(prstGeom, f"{{{_A_NS}}}avLst")
    solidFill = ET.SubElement(spPr, f"{{{_A_NS}}}solidFill")
    ET.SubElement(solidFill, f"{{{_A_NS}}}srgbClr", val=fill_hex)
    ln = ET.SubElement(spPr, f"{{{_A_NS}}}ln")
    ET.SubElement(ln, f"{{{_A_NS}}}noFill")
    return sp


def _add_text_in(spTree, shape_id, name, x_in, y_in, w_in, h_in, text, font_pt, bold, color_hex, align="ctr", anchor="ctr"):
    x = int(round(x_in * EMU))
    y = int(round(y_in * EMU))
    w = int(round(w_in * EMU))
    h = int(round(h_in * EMU))
    sp = ET.SubElement(spTree, f"{{{_P_NS}}}sp")
    nvSpPr = ET.SubElement(sp, f"{{{_P_NS}}}nvSpPr")
    ET.SubElement(nvSpPr, f"{{{_P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nvSpPr, f"{{{_P_NS}}}cNvSpPr", txBox="1")
    ET.SubElement(nvSpPr, f"{{{_P_NS}}}nvPr")
    spPr = ET.SubElement(sp, f"{{{_P_NS}}}spPr")
    xfrm = ET.SubElement(spPr, f"{{{_A_NS}}}xfrm")
    ET.SubElement(xfrm, f"{{{_A_NS}}}off", x=str(x), y=str(y))
    ET.SubElement(xfrm, f"{{{_A_NS}}}ext", cx=str(w), cy=str(h))
    prstGeom = ET.SubElement(spPr, f"{{{_A_NS}}}prstGeom", prst="rect")
    ET.SubElement(prstGeom, f"{{{_A_NS}}}avLst")
    ET.SubElement(spPr, f"{{{_A_NS}}}noFill")
    ln = ET.SubElement(spPr, f"{{{_A_NS}}}ln")
    ET.SubElement(ln, f"{{{_A_NS}}}noFill")
    txBody = ET.SubElement(sp, f"{{{_P_NS}}}txBody")
    ET.SubElement(txBody, f"{{{_A_NS}}}bodyPr", wrap="none", lIns="0", tIns="0", rIns="0", bIns="0", anchor=anchor)
    ET.SubElement(txBody, f"{{{_A_NS}}}lstStyle")
    p = ET.SubElement(txBody, f"{{{_A_NS}}}p")
    ET.SubElement(p, f"{{{_A_NS}}}pPr", algn=align)
    r = ET.SubElement(p, f"{{{_A_NS}}}r")
    rPr = ET.SubElement(
        r,
        f"{{{_A_NS}}}rPr",
        lang="zh-CN",
        sz=str(int(round(font_pt * 100))),
        b="1" if bold else "0",
        dirty="0",
    )
    sf = ET.SubElement(rPr, f"{{{_A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{_A_NS}}}srgbClr", val=color_hex)
    for face in ("latin", "ea", "cs"):
        ET.SubElement(rPr, f"{{{_A_NS}}}{face}", typeface="Microsoft YaHei")
    t = ET.SubElement(r, f"{{{_A_NS}}}t")
    t.text = text
    return sp


def apply_timeline_to_slide(root, slide_idx, total_slides, chapters, active_ch, palette, show_page_number=True):
    """在单页底边绘制风格 C（全宽底轨 + 12pt 加粗选中章）章节时间线，并在必要时无损上移正文。"""
    pal = {**BLUE_TIMELINE_PALETTE, **(palette or {})}
    spTree = root.find("p:cSld/p:spTree", NS)

    max_id = 1
    for cNvPr in spTree.findall(".//p:cNvPr", NS):
        try:
            max_id = max(max_id, int(cNvPr.get("id", "1")))
        except ValueError:
            pass

    body_elems = []
    min_y = 999.0
    max_y = 0.0
    for child in spTree:
        if is_timeline_shape(child):
            continue
        bounds = _visual_y_bounds(child)
        if bounds is None:
            continue
        y0, y1, off = bounds
        if y0 >= BODY_MIN_Y_IN:
            nv = _c_nv_pr(child)
            sid = nv.get("id") if nv is not None else None
            body_elems.append((sid, off))
            min_y = min(min_y, y0)
            max_y = max(max_y, y1)

    shift_emu = 0
    shifted_ids = []
    if body_elems and max_y > BODY_MAX_BOTTOM_IN:
        needed = max_y - BODY_MAX_BOTTOM_IN
        avail = max(0.0, min_y - BODY_SAFE_TOP_IN)
        shift_up = min(needed, avail)
        if shift_up > 0:
            shift_emu = int(round(shift_up * EMU))
            for sid, off in body_elems:
                off.set("y", str(int(off.get("y")) - shift_emu))
                if sid is not None:
                    shifted_ids.append(sid)

    descr = f"shift_emu={shift_emu};ids={','.join(shifted_ids)}" if shift_emu and shifted_ids else "shift_emu=0;ids="
    nid = max_id + 10
    track_y = int(round(TRACK_Y_IN * EMU))
    track_h = int(round(TRACK_H_IN * EMU))

    _add_rect_emu(
        spTree,
        nid,
        f"{TIMELINE_PREFIX}TRACK_BASE",
        0,
        track_y,
        SLIDE_W_EMU,
        track_h,
        pal["track_base"],
        descr=descr,
    )
    nid += 1

    col_w = (CHAPTERS_RIGHT_IN - CONTENT_LEFT_IN) / len(chapters)
    if active_ch == len(chapters) - 1:
        active_w_emu = SLIDE_W_EMU
    else:
        active_w_emu = int(round((CONTENT_LEFT_IN + col_w * (active_ch + 1)) * EMU))

    _add_rect_emu(
        spTree,
        nid,
        f"{TIMELINE_PREFIX}TRACK_ACTIVE",
        0,
        track_y,
        active_w_emu,
        track_h,
        pal["track_active"],
    )
    nid += 1

    for i, (num, title) in enumerate(chapters):
        cx = CONTENT_LEFT_IN + i * col_w
        if i == active_ch:
            label = f"● {num} {title}"
            pt = _fit_font_pt(label, col_w, ACTIVE_PT)
            _add_text_in(
                spTree,
                nid,
                f"{TIMELINE_PREFIX}CH_{i + 1}",
                cx,
                ACTIVE_Y_IN,
                col_w,
                ACTIVE_H_IN,
                label,
                pt,
                True,
                pal["active_text"],
            )
        else:
            label = f"{num} {title}"
            pt = _fit_font_pt(label, col_w, INACTIVE_PT, min_pt=7.5)
            color = pal["done_text"] if i < active_ch else pal["todo_text"]
            _add_text_in(
                spTree,
                nid,
                f"{TIMELINE_PREFIX}CH_{i + 1}",
                cx,
                INACTIVE_Y_IN,
                col_w,
                INACTIVE_H_IN,
                label,
                pt,
                False,
                color,
            )
        nid += 1

    if show_page_number:
        _add_text_in(
            spTree,
            nid,
            f"{TIMELINE_PREFIX}PAGE_NUM",
            PAGE_NUM_X_IN,
            PAGE_NUM_Y_IN,
            PAGE_NUM_W_IN,
            PAGE_NUM_H_IN,
            f"{slide_idx:02d}/{total_slides:02d}",
            PAGE_NUM_PT,
            True,
            pal["page_text"],
            align="r",
        )


def apply_deck_timeline(job, built_pages, palette=None):
    """按整稿章节结构为正文页统一注入联动底线时间线。"""
    cfg = parse_config(job.get("timeline", True))
    if not cfg["enabled"]:
        return ([], {})
    entries = [(idx, page_num, page.root, spec) for idx, page_num, page, spec in built_pages]
    chapters, active_map = resolve_chapters(job, entries)
    if not chapters or not active_map:
        return ([], {})
    total_slides = len(built_pages)
    for idx, _, page, _ in built_pages:
        active_ch = active_map.get(idx)
        if active_ch is not None:
            apply_timeline_to_slide(
                page.root,
                idx,
                total_slides,
                chapters,
                active_ch,
                palette,
                show_page_number=cfg["show_page_number"],
            )
    return (chapters, active_map)


def strip_timeline(root):
    """返回剥离时间线并还原上移坐标后的根副本，以及是否包含时间线。"""
    cleaned = deepcopy(root)
    spTree = cleaned.find("p:cSld/p:spTree", NS)
    if spTree is None:
        return (cleaned, False)

    timeline_nodes = [child for child in list(spTree) if is_timeline_shape(child)]
    if not timeline_nodes:
        return (cleaned, False)

    shift_emu = 0
    shifted_ids = set()
    for node in timeline_nodes:
        if shape_name(node) == f"{TIMELINE_PREFIX}TRACK_BASE":
            nv = _c_nv_pr(node)
            descr = nv.get("descr", "") if nv is not None else ""
            m_shift = re.search(r"shift_emu=(\d+)", descr)
            m_ids = re.search(r"ids=([0-9,]*)", descr)
            if m_shift:
                shift_emu = int(m_shift.group(1))
            if m_ids and m_ids.group(1):
                shifted_ids = {s for s in m_ids.group(1).split(",") if s}
        spTree.remove(node)

    if shift_emu and shifted_ids:
        for child in spTree:
            nv = _c_nv_pr(child)
            sid = nv.get("id") if nv is not None else None
            if sid in shifted_ids:
                xf = _get_xfrm(child)
                off = xf.find("a:off", NS) if xf is not None else None
                if off is not None and off.get("y") is not None:
                    off.set("y", str(int(off.get("y")) + shift_emu))

    return (cleaned, True)
