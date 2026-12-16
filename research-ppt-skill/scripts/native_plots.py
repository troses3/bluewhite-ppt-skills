"""Editable data figures in verified slots of the academic template."""

from copy import deepcopy
from io import BytesIO
from math import ceil, floor, isfinite, log10

from lxml import etree as ET
from template_package import NS, A, C, P, R, _bytes
from template_slots import frame, weighted

# Only content frames with a verified plot area. P41 captions overlay the image's bottom.
SLOTS = {
    19: (31,),
    21: (9, 10),
    27: (9,),
    28: (18,),
    32: (26, 42),
    41: (27, 30, 33),
    48: (8,),
}
INK = "18395F"
COLORS = ("164690", "CD5525", "008572", "7447A5")
FACE = "微软雅黑"


def _c(node, tag, val=None, **attrs):
    if val is not None:
        attrs["val"] = str(val)
    return ET.SubElement(node, f"{{{C}}}" + tag, **attrs)


def _a(node, tag, **attrs):
    return ET.SubElement(node, f"{{{A}}}" + tag, **attrs)


def _fill(node, color):
    _a(_a(node, "solidFill"), "srgbClr", val=color)


def _stroke(node, color, width):
    _fill(_a(_c(node, "spPr"), "ln", w=str(int(width * 12700))), color)


def _font(node, tag, pt, ink=INK):
    attrs = _a(node, tag, sz=str(round(100 * pt)), lang="zh-CN")
    _fill(attrs, ink)
    for family in ("latin", "ea", "cs"):
        _a(attrs, family, typeface=FACE)


def _type(node, pt, ink=INK):
    body = _c(node, "txPr")
    _a(body, "bodyPr", rot="0")
    _a(body, "lstStyle")
    _font(_a(_a(body, "p"), "pPr"), "defRPr", pt, ink=ink)


def _title(node, text, pt, vertical=False, ink=INK):
    title = _c(node, "title")
    rich = _c(_c(title, "tx"), "rich")
    _a(rich, "bodyPr", rot="-5400000" if vertical else "0", vert="horz")
    _a(rich, "lstStyle")
    run = _a(_a(rich, "p"), "r")
    _font(run, "rPr", pt, ink=ink)
    _a(run, "t").text = text
    _c(title, "overlay", 0)


def _cache(node, name, col, items, text=False, heading=False):
    kind = "str" if text else "num"
    ref = _c(_c(node, name), kind + "Ref")
    cell = f"${col}$1" if heading else f"${col}$2:${col}${len(items) + 1}"
    _c(ref, "f").text = "Data!" + cell
    cache = _c(ref, kind + "Cache")
    if not text:
        _c(cache, "formatCode").text = "General"
    _c(cache, "ptCount", len(items))
    for i, v in enumerate(items):
        if v is not None:
            _c(_c(cache, "pt", idx=str(i)), "v").text = str(v)


def _scale(values, ticks, bar=False, horizontal=False, bounds=None):
    low, high = min(values), max(values)
    if bar:
        low, high = min(low, 0), max(high, 0)
    if bounds:
        low, high = bounds
    if low == high:
        delta = max(1, abs(low) * 0.05)
        low, high = (0, delta) if bar else (low - delta, high + delta)
    raw = (high - low) / max(ticks, 2)
    if not isfinite(raw) or raw <= 0:
        raise ValueError("坐标跨度超出可用精度，请换算单位")
    order = 10.0 ** floor(log10(raw))
    unit = next(n * order for n in (1, 2, 2.5, 5, 10) if raw / order <= n + 1e-12)
    if not bounds:
        if not horizontal:
            pad = 0.10 * (high - low) if bar else 0.04 * (high - low)
            low -= pad if low or not bar else 0
            high += pad if high or not bar else 0
        if not horizontal:
            low = floor(low / unit + 1e-9) * unit
            high = ceil(high / unit - 1e-9) * unit
    else:
        unit = (high - low) / ticks
    decimals = next(
        (d for d in range(7) if all(abs(v - round(v, d)) < unit * 1e-7 for v in (unit, low))),
        None,
    )
    fmt = (
        "0.00E+00"
        if decimals is None or max(abs(low), abs(high)) >= 1e7
        else ("0." + "0" * decimals if decimals else "0")
    )
    return low, high, unit, fmt


def _axis(area, horizontal, data, width, height, size, palette=None):
    ink = (palette or {}).get("ink", INK)
    grid_col = (palette or {}).get("grid", "DCE6F2")
    axis_col = (palette or {}).get("axis", "89A4C4")
    category = horizontal and data.kind == "bar"
    node = _c(area, "catAx" if category else "valAx")
    _c(node, "axId", 10 if horizontal else 20)
    scale = _c(node, "scaling")
    _c(scale, "orientation", "minMax")
    if not category:
        if horizontal:
            n = max(2, min(7, int(width * 1.15)))
            low, high, step, fmt = _scale(data.x, n, horizontal=True)
        else:
            vals = [v for series in data.series for v in series["values"] if v is not None]
            low, high, step, fmt = _scale(
                vals,
                3 if height < 3.1 else 5,
                bar=data.kind == "bar",
                bounds=data.y_bounds,
            )
        _c(scale, "max", format(high, ".15g"))
        _c(scale, "min", format(low, ".15g"))
    _c(node, "delete", 0)
    _c(node, "axPos", "b" if horizontal else "l")
    if not horizontal:
        _stroke(_c(node, "majorGridlines"), grid_col, 0.65)
    _title(node, data.x_title if horizontal else data.y_title, size + 0.5, not horizontal, ink=ink)
    if not category:
        _c(node, "numFmt", formatCode=fmt, sourceLinked="0")
    _c(node, "majorTickMark", "none")
    _c(node, "minorTickMark", "none")
    _c(node, "tickLblPos", "low")
    _stroke(node, axis_col, 0.8)
    _type(node, size, ink=ink)
    _c(node, "crossAx", 20 if horizontal else 10)
    _c(node, "crosses", "autoZero" if horizontal and data.kind == "bar" else "min")
    if category:
        _c(node, "auto", 0)
        _c(node, "lblAlgn", "ctr")
        _c(node, "lblOffset", 75)
        _c(node, "tickLblSkip", 1)
    else:
        if data.kind == "bar":
            _c(node, "crossBetween", "between")
        _c(node, "majorUnit", format(step, ".15g"))


def _marker(parent, index, color):
    dots = _c(parent, "marker")
    _c(dots, "symbol", ("circle", "diamond", "triangle", "square")[index])
    _c(dots, "size", 5)
    sp = _c(dots, "spPr")
    _fill(sp, color)
    _a(_a(sp, "ln"), "noFill")


def chart_xml(data, width, height, palette=None):
    ink = (palette or {}).get("ink", INK)
    series_colors = tuple((palette or {}).get("colors", COLORS))
    bar = data.kind == "bar"
    small = width < 4.7 or height < 2.6
    pt = 10.5 if small else 12
    if bar and (
        len(data.x) * max(weighted(k) + 0.6 for k in data.x) * pt > (width - 0.78) * 72
        or len(data.series) * len(data.x) > (15 if small else 26)
    ):
        raise ValueError("柱图横轴或柱组过密，请缩短类别名、选择更宽图位或拆页")
    if (
        len(data.series) > 1
        and sum(weighted(s["name"]) + 2.2 for s in data.series) * pt > width * 70
    ):
        raise ValueError("图例在当前图位放不下，请缩短系列名或换用更宽图位")
    root = ET.Element(f"{{{C}}}chartSpace", nsmap={"c": C, "a": A, "r": R})
    _c(root, "lang", "zh-CN")
    chart = _c(root, "chart")
    _c(chart, "autoTitleDeleted", 1)
    area = _c(chart, "plotArea")
    _c(area, "layout")
    plot = _c(area, "barChart" if bar else "scatterChart")
    if bar:
        _c(plot, "barDir", "col")
        _c(plot, "grouping", "clustered")
    else:
        _c(plot, "scatterStyle", "marker" if data.kind == "scatter" else "lineMarker")
    _c(plot, "varyColors", 0)
    for i, series in enumerate(data.series):
        col = chr(66 + i)
        s = _c(plot, "ser")
        _c(s, "idx", i)
        _c(s, "order", i)
        _cache(s, "tx", col, [series["name"]], True, True)
        color = series_colors[i % len(series_colors)]
        if bar:
            _fill(_c(s, "spPr"), color)
            _c(s, "invertIfNegative", 0)
            if data.emphasis is not None:
                pt_override = _c(s, "dPt")
                _c(pt_override, "idx", data.x.index(data.emphasis))
                _fill(_c(pt_override, "spPr"), series_colors[1 % len(series_colors)])
            _cache(s, "cat", "A", data.x, True)
            _cache(s, "val", col, series["values"])
        else:
            connect = data.kind == "line"
            if connect:
                _stroke(s, color, 1.7 if small else 2.0)
            else:
                _a(_a(_c(s, "spPr"), "ln"), "noFill")
            values = series["values"]
            if not connect or len(values) <= 16:
                _marker(s, i, color)
            else:
                _c(_c(s, "marker"), "symbol", "none")
                # An isolated observation has no line segment. Mark just that point.
                for j, v in enumerate(values):
                    if (
                        v is not None
                        and (j == 0 or values[j - 1] is None)
                        and (j + 1 == len(values) or values[j + 1] is None)
                    ):
                        point = _c(s, "dPt")
                        _c(point, "idx", j)
                        _marker(point, i, color)
            _cache(s, "xVal", "A", data.x)
            _cache(s, "yVal", col, series["values"])
            _c(s, "smooth", 0)
    if bar:
        if len(data.series) * len(data.x) <= (4 if small else 8):
            labels = _c(plot, "dLbls")
            vals = [v for series in data.series for v in series["values"] if v is not None]
            fmt = "0.##" if any(not v.is_integer() for v in vals) else "0"
            if any(0 < abs(v) < 0.01 or abs(v) >= 1e6 for v in vals):
                fmt = "0.00E+00"
            _c(labels, "numFmt", formatCode=fmt, sourceLinked="0")
            _type(labels, pt, ink=ink)
            _c(labels, "dLblPos", "outEnd")
            _c(labels, "showLegendKey", 0)
            _c(labels, "showVal", 1)
            for option in (
                "showCatName",
                "showSerName",
                "showPercent",
                "showBubbleSize",
            ):
                _c(labels, option, 0)
        _c(plot, "gapWidth", 85)
        _c(plot, "overlap", 0)
    _c(plot, "axId", 10)
    _c(plot, "axId", 20)
    for horizontal in [True, False]:
        _axis(area, horizontal, data, width, height, pt, palette=palette)
    if len(data.series) > 1:
        legend = _c(chart, "legend")
        _c(legend, "legendPos", "t")
        _c(legend, "overlay", 0)
        _type(legend, pt, ink=ink)
    _c(chart, "plotVisOnly", 1)
    _c(chart, "dispBlanksAs", "gap")
    sp = _c(root, "spPr")
    _a(sp, "noFill")
    _a(_a(sp, "ln"), "noFill")
    _type(root, pt, ink=ink)
    book = _c(root, "externalData")
    book.set(f"{{{R}}}id", "rId1")
    _c(book, "autoUpdate", 0)
    return _bytes(root)


def workbook(data, palette=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    hdr_hex = (palette or {}).get("colors", COLORS)[0]

    book = Workbook()
    book.properties.creator = "BlueWhite"
    sheet = book.active
    sheet.title = "Data"
    sheet.freeze_panes = "B2"
    for i, name in enumerate(data.names, 1):
        c = sheet.cell(1, i, name)
        c.data_type = "s"
        c.font = Font(name=FACE, size=11, b=True, color=hdr_hex)
        sheet.column_dimensions[get_column_letter(i)].width = max(16, len(name) * 2 + 4)
    for i, row in enumerate(zip(*data.columns), 2):
        for j, v in enumerate(row, 1):
            if v is None:
                continue
            cell = sheet.cell(i, j, v)
            if isinstance(v, str):
                cell.data_type = "s"
    notes = book.create_sheet("Source")
    notes.column_dimensions["A"].width = 95
    for row, label in enumerate([data.source, data.x_title, data.y_title], 1):
        notes.cell(row, 1, label).data_type = "s"
    b = BytesIO()
    book.save(b)
    return b.getvalue()


def make_frame(sh, page, sid, rid):
    """Retain the source's object ID, position in the shape tree and local transform."""
    if sid not in SLOTS.get(page, ()):
        raise ValueError(f"原页 {page} 的 #{sid} 不适合作图，请用 inspect 查询可用图框")
    xf = sh.find("p:spPr/a:xfrm", NS)
    if xf is None:
        xf = sh.find("p:xfrm", NS)
    f = ET.Element(f"{{{P}}}graphicFrame")
    nv = ET.SubElement(f, f"{{{P}}}nvGraphicFramePr")
    ET.SubElement(nv, f"{{{P}}}cNvPr", id=str(sid), name=f"科研图表 {sid}")
    ET.SubElement(nv, f"{{{P}}}cNvGraphicFramePr")
    ET.SubElement(nv, f"{{{P}}}nvPr")
    trans = deepcopy(xf)
    trans.tag = f"{{{P}}}xfrm"
    if page == 41:
        # Caption bands start at 5.53 inches. Keep the entire x axis visible above them.
        h = trans.find("a:ext", NS)
        h.set("cy", str(round(5.47 * 914400) - int(trans.find("a:off", NS).get("y"))))
    f.append(trans)
    payload = _a(_a(f, "graphic"), "graphicData", uri=C)
    ET.SubElement(payload, f"{{{C}}}chart", nsmap={"c": C, "r": R}).set(f"{{{R}}}id", rid)
    return f


def replace_frame(shape, n, sid, rid):
    chart = make_frame(shape, n, sid, rid)
    parent = shape.getparent()
    parent.replace(shape, chart)
    if n == 19 and sid == 31:
        # The process arrow belongs to the original illustration. Leaving it
        # across real data would look like a threshold or trend.
        arrow = parent.find("p:sp/p:nvSpPr/p:cNvPr[@id='32']", NS)
        if arrow is not None:
            parent.remove(arrow.getparent().getparent())
    return chart


def attach(page, n, sid, shape, data, palette=None):
    rid = page.reserve_plot()
    plot = replace_frame(shape, n, sid, rid)
    _, _, w, h = frame(plot)
    page.plot_parts[rid] = (chart_xml(data, w, h, palette=palette), workbook(data, palette=palette))
