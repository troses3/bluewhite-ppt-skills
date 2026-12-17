"""Read a delivered PPTX even without the author's manifest. No slide content is uploaded."""

import argparse
import json
import re
import sys
import unicodedata
from collections import defaultdict
from io import BytesIO
from itertools import groupby
from pathlib import Path
from zipfile import BadZipFile, ZipFile

from blueprint import template_path
from lxml import etree as ET
from native_plots import SLOTS
from template_package import NS, R, TemplatePackage, _rels, _target, _xml
from template_slots import frame
from timeline import is_timeline_shape, strip_timeline


def _shapes(root):
    return root.xpath(".//p:sp|.//p:pic|.//p:graphicFrame|.//p:cxnSp", namespaces=NS)


def _key(shape):
    return int(shape[0][0].get("id"))


def _signature(root):
    clean_root, _ = strip_timeline(root)
    out = set()
    for sh in _shapes(clean_root):
        try:
            box = tuple(round(n, 2) for n in frame(sh))
        except (ValueError, AttributeError, TypeError):
            box = ()
        out.add((_key(sh), ET.QName(sh).localname, box))
    return out


def _catalog(template):
    doc = TemplatePackage(template)
    result = {}
    for n in range(1, len(doc._order) + 1):
        root = doc.add_slide(n).root
        result[n] = _signature(root)
    return result


def _match(sig, catalog):
    # Include converted chart positions, even when no generation manifest exists.
    charts = {sid for sid, kind, box in sig if kind == "graphicFrame"}
    for page, source in catalog.items():
        if source == sig:
            return page
        converted = charts & set(SLOTS.get(page, ()))
        if not converted:
            continue
        expected = set()
        for sid, kind, box in source:
            if page == 19 and sid == 32 and 31 in converted:
                continue
            if sid in converted:
                kind = "graphicFrame"
                if page == 41:
                    box = (*box[:3], round(5.47 - box[1], 2))
            expected.add((sid, kind, box))
        if sig == expected:
            return page
    return None


def _footer(shapes):
    # Count both a filled text box and a band behind separate editable text.
    for s in shapes:
        if is_timeline_shape(s):
            continue
        if not s.xpath("./p:spPr/a:gradFill|./p:spPr/a:solidFill", namespaces=NS):
            continue
        try:
            x, y, w, h = frame(s)
        except (ValueError, AttributeError, TypeError):
            continue
        if y >= 5.6 and w >= 11.25 and h >= 0.35:
            return tuple(round(k, 1) for k in (x, y, w, h))


def _workbook_state(doc, name, chart):
    link = chart.find("c:externalData", NS)
    if link is None:
        return "none"
    ref = next((r for r in _rels(doc._parts, name) if r.get("Id") == link.get(f"{{{R}}}id")), None)
    if ref is None:
        return "broken"
    if ref.get("TargetMode") == "External":
        return "external"
    book = _target(name, ref)
    if book not in doc._parts:
        return "broken"
    if not book.lower().endswith((".xlsx", ".xlsm")):
        return "other"
    try:
        with ZipFile(BytesIO(doc._parts[book])) as z:
            if "xl/workbook.xml" not in z.namelist() or not any(
                p.startswith("xl/worksheets/") and p.endswith(".xml") for p in z.namelist()
            ):
                return "broken"
            if z.testzip():
                return "broken"
    except BadZipFile:
        return "broken"
    return "embedded"


def _chart_info(doc, slide):
    info = []
    links = {
        r.get("Id"): _target(slide._source, r) for r in slide._rels if r.get("TargetMode") != "External"
    }
    for i, ref in enumerate(slide.root.findall(".//c:chart", NS), 1):
        name = links.get(ref.get(f"{{{R}}}id"))
        if not name or name not in doc._parts:
            raise ValueError(f"图 {i} 关系丢失")
        root = _xml(doc._parts[name])
        series = root.findall(".//c:plotArea/*/c:ser", NS)
        count = max(
            [
                int(v)
                for v in root.xpath(
                    ".//c:ser/c:val//c:ptCount/@val|.//c:ser/c:yVal//c:ptCount/@val", namespaces=NS
                )
            ]
            + [0]
        )
        cat = root.find(".//c:catAx", NS)
        step = cat.find("c:tickLblSkip", NS) if cat is not None else None
        skip = int(step.get("val")) if step is not None else None
        names = [
            s.findtext("c:tx/c:v", None, NS) or s.findtext("c:tx//c:pt/c:v", "", NS) for s in series
        ]
        status = _workbook_state(doc, name, root)
        shape = next(ref.iterancestors("{" + NS["p"] + "}graphicFrame"), None)
        box = frame(shape) if shape is not None and shape.find("p:xfrm", NS) is not None else None
        info.append(
            {
                "chart": i,
                "series": len(series),
                "points": count,
                "names": names,
                "category_axis": cat is not None,
                "skip": skip,
                "embedded": status == "embedded",
                "workbook": status,
                "box_in": box,
            }
        )
    return info


def _norm(raw):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", raw)).lower()


def _overflow(page, root, blocks):
    """Find actual wrapped lines by matching PDF glyphs to their source text box.

    The final line may exist in the PDF text stream but be covered by a later
    chart or background. Its centre must still fit the owning template box.
    """
    lines = []
    for block in blocks:
        for line in block.get("lines", []):
            if line.get("dir", (1, 0))[0] < 0.98:
                continue
            text = _norm("".join(s["text"] for s in line["spans"]))
            if text:
                lines.append((text, line["bbox"]))
    if not lines:
        return []
    # Only compare horizontal writing. Vertical labels, rotated shapes and
    # table cells have distinct transforms and need the visual comparison.
    unit_x, unit_y = page.rect.width / (40 / 3), page.rect.height / 7.5
    hits = []
    for sh in root.findall(".//p:sp", NS):
        body = sh.find("p:txBody", NS)
        if body is None or sh.xpath(
            './p:spPr/a:xfrm[@rot] | ./p:txBody/a:bodyPr[@vert and @vert!="horz"]', namespaces=NS
        ):
            continue
        value = _norm("".join(body.xpath(".//a:t/text()", namespaces=NS)))
        if len(value) < 4:
            continue
        try:
            x, y, w, h = frame(sh)
        except (AttributeError, TypeError, ValueError):
            continue
        left, top, bottom, right = x * unit_x, y * unit_y, (y + h) * unit_y, (x + w) * unit_x
        if right - left < 20:
            continue
        for idx, (part, (x0, y0, x1, y1)) in enumerate(lines):
            if not value.startswith(part) or not left - 14 < (x0 + x1) / 2 < right + 14:
                continue
            if not top - 9 < (y0 + y1) / 2 < bottom + 9:
                continue
            joined = part
            last = (x0, y0, x1, y1)
            for suffix, rect in lines[idx + 1 : idx + 16]:
                if joined == value or not value.startswith(joined + suffix):
                    break
                if not left - 14 < (rect[0] + rect[2]) / 2 < right + 14:
                    break
                last = rect
                joined += suffix
            if joined != value:
                continue
            if last[1] > y0 + 3 and (last[1] + last[3]) / 2 > bottom + max(
                2, 0.12 * (last[3] - last[1])
            ):
                hits.append((_key(sh), "末行落在原图文框下方，请精简文字或换原页。"))
            elif x1 > page.rect.width + 1 or x0 < -1:
                hits.append((_key(sh), "文字超出画布，请核对换行。"))
            break
    return hits


def _pdf_issues(page, root):
    """Detect visible failures in *this render*, not in all presentation applications."""
    findings = []

    def add(code, level, message):
        findings.append(dict(code=code, level=level, message=message))

    blocks = page.get_text("dict", flags=0)["blocks"]
    spans = [
        s
        for b in blocks
        if b["type"] == 0
        for line in b["lines"]
        for s in line["spans"]
        if s["text"].strip()
    ]
    for sid, message in _overflow(page, root, blocks):
        add("text_overflow", "error", f"文字框 #{sid} {message}")
    rows = defaultdict(list)
    for s in spans:
        x, y, r, b = s["bbox"]
        if re.fullmatch(r"[\d\s.,+%−–-]+", s["text"]):
            rows[round(y)].append((x, r))
    for segments in rows.values():
        intervals = sorted(segments)
        hits = sum(
            a[1] - b[0] > 0.35 * min(a[1] - a[0], b[1] - b[0]) for a, b in zip(intervals, intervals[1:])
        )
        if hits >= 4:
            add(
                "tick_overlap",
                "error",
                "当前 PDF 的数字刻度重叠。保留原始点，改用数值轴或减少显示的刻度。",
            )
            break
    if any(
        l < -1 or t < -1 or r > page.rect.width + 1 or b > page.rect.height + 1
        for l, t, r, b in (s["bbox"] for s in spans)
    ):
        add("outside", "warning", "预览存在文字越出画布，请查看原页边缘。")
    visible = _norm("".join(s["text"] for s in spans))
    texts = [
        _norm("".join(p.xpath(".//a:t/text()", namespaces=NS)))
        for p in root.findall(".//p:txBody/a:p", NS)
    ]
    texts = [v for v in texts if len(v) >= 6]
    if len(texts) >= 2 and not any(t in visible for t in texts):
        add("pdf_content", "error", "PDF 未检出本页正文，请确认文件、顺序和文字渲染。")
    elif len(texts) >= 4 and sum(t not in visible for t in texts) > len(texts) * 0.4:
        add("missing_text", "warning", "多段文字在当前预览中无法连续读出，请核对断行、字体或遮挡。")
    return findings


def review(path, template, pdf=None):
    doc = TemplatePackage(path)
    catalog = _catalog(template)
    pages, footers = [], defaultdict(list)
    findings = []

    def issue(code, level, numbers, message):
        findings.append(dict(code=code, level=level, pages=numbers, message=message))

    rendered = None
    if pdf is not None:
        import fitz

        rendered = fitz.open(pdf)
    try:
        if rendered is not None and len(rendered) != len(doc._order):
            raise ValueError("PDF 与 PPTX 页数不同")
        for i in range(1, len(doc._order) + 1):
            slide = doc.add_slide(i)
            shapes = _shapes(slide.root)
            original = _match(_signature(slide.root), catalog)
            banner = _footer(shapes)
            if banner:
                footers[banner].append(i)
            charts = _chart_info(doc, slide)
            pages.append(dict(slide=i, template_page=original, charts=charts))
            crowded = [str(k["chart"]) for k in charts if k["category_axis"] and k["points"] > 40]
            if crowded:
                issue(
                    "dense_axis",
                    "warning",
                    [i],
                    f"图 {', '.join(crowded)} 有密集分类轴。即使指定了刻度间隔，也要检查目标软件与 PDF。",
                )
            for j, c in enumerate(charts):
                if c["workbook"] == "broken":
                    issue("missing_workbook", "error", [i], f"图 {j + 1} 的工作簿关系断开或文件损坏。")
                elif not c["embedded"]:
                    issue(
                        "data_link",
                        "warning",
                        [i],
                        f"图 {j + 1} 无法确认内嵌工作簿，请核对数据能否编辑。",
                    )
                if not c["box_in"]:
                    continue
                x, y, w, h = c["box_in"]
                for prev in charts[:j]:
                    if prev["box_in"]:
                        u, v, a, b = prev["box_in"]
                        overlap = max(0, min(x + w, u + a) - max(x, u)) * max(
                            0, min(y + h, v + b) - max(y, v)
                        )
                        if overlap > 0.03 * min(w * h, a * b):
                            issue(
                                "chart_overlap",
                                "warning",
                                [i],
                                f"图 {prev['chart']} 与图 {j + 1} 重叠，请确认是否预期。",
                            )
            if rendered is not None:
                for f in _pdf_issues(rendered[i - 1], slide.root):
                    issue(f["code"], f["level"], [i], f["message"])
    finally:
        if rendered is not None:
            rendered.close()
    unrecognized = [p["slide"] for p in pages if p["template_page"] is None]
    if unrecognized:
        issue(
            "unmatched_layout",
            "warning",
            unrecognized,
            "未匹配完整原页结构。逐页检查正文图位与分组，只有相同的主题和页眉不足以确认沿用模板。",
        )
    for nums in footers.values():
        if len(nums) >= 4 and len(nums) >= len(pages) * 0.65:
            issue(
                "repeated_footer",
                "warning",
                nums,
                "多页使用同位置通栏。核对是否把图注、局部结论和限制条件都挤到了页底。",
            )
    for n, group in groupby(pages, key=lambda x: x["template_page"]):
        rows = list(group)
        if n and len(rows) >= 3:
            issue(
                "repeated_layout",
                "warning",
                [r["slide"] for r in rows],
                f"连续使用 P{n}。同口径对比可保留，否则考虑换成主图、局部放大或分步方法页。",
            )
    return dict(pages=pages, findings=findings, pdf_checked=pdf is not None)


def show(report):
    pages = report["pages"]
    print(
        f"{len(pages)} 页，匹配原页几何 {sum(p['template_page'] is not None for p in pages)} 页，"
        f"原生图表 {sum(len(p['charts']) for p in pages)} 张，"
        + ("已检查本次 PDF。" if report["pdf_checked"] else "未检查 PDF，无法确认投影效果。")
    )
    for f in report["findings"]:
        tag = "错误" if f["level"] == "error" else "提示"
        print(f"[{tag}] 第 {','.join(map(str, f['pages']))} 页　{f['message']}")


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument("deck", type=Path)
    cli.add_argument("--pdf", type=Path)
    cli.add_argument("--template", type=Path)
    cli.add_argument("-o", "--out", type=Path)
    args = cli.parse_args()
    try:
        result = review(args.deck, template_path(args.template), args.pdf)
        show(result)
        if args.out:
            args.out.parent.mkdir(parents=True, exist_ok=True)
            with args.out.open("x", encoding="utf-8") as f:
                json.dump(result, f, ensure_ascii=False, indent=2)
        if any(f["level"] == "error" for f in result["findings"]):
            sys.exit(1)
    except (OSError, ValueError, KeyError) as exc:
        sys.exit(f"检查未完成：{exc}")
