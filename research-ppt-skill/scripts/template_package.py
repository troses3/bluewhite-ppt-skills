"""Select and edit native slides from the 73-page blue academic template.

Slides own their XML, notes, charts and embedded workbooks. Masters, layouts,
themes and unmodified media remain shared. No package is extracted to disk.
"""
import hashlib
import math
import posixpath as posix
import re
from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as ET
from PIL import Image

P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
NS = {'p': P, 'a': A, 'r': R, 'c': C}
PRES = 'ppt/presentation.xml'
MIME = 'application/vnd.openxmlformats-officedocument.presentationml.'
KEEP = object()
# The single logo picture in slideMaster1.xml. Do not remove arbitrary user artwork.
CSU_LOGO = 'f573e5909aa5e5e4f8837747bddba8e164935891c20223aa70618b8ac4213c4e'


def _xml(blob):
    return ET.fromstring(blob, ET.XMLParser(resolve_entities=False, no_network=True))


def _bytes(node):
    return ET.tostring(node, encoding='UTF-8', xml_declaration=True, standalone=True)


def _rels_path(part):
    return posix.join(posix.dirname(part), '_rels', posix.basename(part) + '.rels')


def _target(part, rel):
    return posix.normpath(posix.join(posix.dirname(part), rel.get('Target'))).lstrip('/')


def _rels(parts, part):
    raw = parts.get(_rels_path(part))
    return _xml(raw) if raw else ET.Element(f'{{{REL}}}Relationships', nsmap={None: REL})


def _link(rels, kind, target):
    used = {r.get('Id') for r in rels}
    rid = next(f'rId{i}' for i in range(1, len(used) + 2) if f'rId{i}' not in used)
    ET.SubElement(rels, f'{{{REL}}}Relationship', Id=rid, Type=f'{R}/{kind}', Target=target)
    return rid


def _references(root):
    return {value for el in root.iter() for attr, value in el.items() if attr.startswith(f'{{{R}}}')}


def _file_image(blob, extension):
    if extension not in ('png', 'jpg'):
        raise ValueError('图片格式仅支持 png、jpg')
    with Image.open(BytesIO(blob)) as picture:
        if picture.format != {'png': 'PNG', 'jpg': 'JPEG'}[extension]:
            raise ValueError('图片扩展名与文件内容不一致')
        size = picture.size
    return f'ppt/media/user-{hashlib.sha256(blob).hexdigest()}.{extension}', size


def _drop(element):
    element.getparent().remove(element)


class _Slide:
    def __init__(self, package, source):
        self._package = package
        self._source = source
        self.root = _xml(package._parts[source])
        self._rels = _rels(package._parts, source)
        self._charts = {}
        self.plot_parts = {}
        self._notes = ''

    def reserve_plot(self):
        # The writer assigns an unused part name after resolving the original masters.
        return _link(self._rels, 'chart', '../charts/pending.xml')

    def replace_image(self, rid, image_bytes, extension):
        """Return a private rId. The caller assigns it to the intended a:blip.

        Replacing an existing relationship in place would also change siblings
        in the same slide that happen to reference that image.
        """
        if rid is not None and not any(r.get('Id') == rid and r.get('Type').endswith('/image')
                                       for r in self._rels):
            raise ValueError(f'当前页面不存在图片关系 {rid}')
        part, _ = _file_image(image_bytes, extension)
        self._package._images[part] = image_bytes
        return _link(self._rels, 'image', posix.relpath(part, posix.dirname(self._source)))

    def set_notes(self, text):
        if not isinstance(text, str):
            raise TypeError('演讲备注应为字符串')
        self._notes = text

    def set_chart(self, shape_id, data):
        for frame in self.root.iter(f'{{{P}}}graphicFrame'):
            nv = frame.find('p:nvGraphicFramePr/p:cNvPr', NS)
            ref = frame.find('.//c:chart', NS)
            if nv is not None and nv.get('id') == str(shape_id) and ref is not None:
                rid = ref.get(f'{{{R}}}id')
                rel = next(r for r in self._rels if r.get('Id') == rid)
                chart = _target(self._source, rel)
                self._charts[rid] = _update_chart(self._package._parts, chart, data)
                return
        raise ValueError(f'当前页面没有形状 ID 为 {shape_id} 的原生图表')


class TemplatePackage:
    def __init__(self, path):
        self._source = Path(path).resolve()
        with ZipFile(self._source) as archive:
            self._parts = {p: archive.read(p) for p in archive.namelist() if not p.endswith('/')}
        rels = {r.get('Id'): _target(PRES, r) for r in _rels(self._parts, PRES)}
        self._order = [rels[n.get(f'{{{R}}}id')] for n in _xml(self._parts[PRES]).find('p:sldIdLst', NS)]
        self._images = {}
        self._slides = []
        self._logo = KEEP
        self.title = None

    def add_slide(self, source_page_number):
        if type(source_page_number) is not int or not 1 <= source_page_number <= len(self._order):
            raise ValueError(f'模板页码应在 1–{len(self._order)} 之间')
        slide = _Slide(self, self._order[source_page_number - 1])
        self._slides.append(slide)
        return slide

    def set_logo(self, bytes_or_None, extension='png'):
        """Opt in to removing (None) or replacing the template institution mark."""
        if bytes_or_None is None:
            self._logo = None
        else:
            self._logo = _file_image(bytes_or_None, extension)
            self._images[self._logo[0]] = bytes_or_None

    def save(self, path):
        out = Path(path)
        if out.resolve() == self._source or (out.exists() and out.samefile(self._source)):
            raise ValueError('输出路径不得覆盖原模板')
        if not self._slides:
            raise ValueError('至少需要选一页')
        _Writer(self).write(out)


class _Writer:
    """Build the dependency graph anew so removed shapes never leak old media."""
    def __init__(self, deck):
        self.deck = deck
        self.source = deck._parts
        self.output = {}
        self.types = _xml(self.source['[Content_Types].xml'])
        self.overrides = {n.get('PartName').lstrip('/'): n.get('ContentType')
                          for n in self.types if n.get('PartName')}
        self.chart_index = max((int(m[1]) for p in self.source
                                if (m := re.fullmatch(r'ppt/charts/chart(\d+)\.xml', p))), default=0)
        self._creation_ids = set()

    def _store_rels(self, name, rels):
        if len(rels):
            self.output[_rels_path(name)] = _bytes(rels)

    def _logo(self, name, root, rels):
        by_id = {r.get('Id'): r for r in rels}
        for pic in root.findall('.//p:pic', NS):
            fill = pic.find('p:blipFill', NS)
            blip = fill.find('a:blip', NS)
            rid = blip.get(f'{{{R}}}embed') if blip is not None else None
            if rid not in by_id:
                continue
            old = self.source.get(_target(name, by_id[rid]), b'')
            if hashlib.sha256(old).hexdigest() != CSU_LOGO:
                continue
            if self.deck._logo is None:
                _drop(pic)
                continue
            part, (w, h) = self.deck._logo
            # Preserve the original mark's bounding rectangle and center.
            off = pic.find('p:spPr/a:xfrm/a:off', NS)
            ext = pic.find('p:spPr/a:xfrm/a:ext', NS)
            width, height = int(ext.get('cx')), int(ext.get('cy'))
            scale = min(width / w, height / h)
            for axis, old_size, new_size in [('x', width, round(w * scale)), ('y', height, round(h * scale))]:
                off.set(axis, str(int(off.get(axis)) + (old_size - new_size) // 2))
                ext.set('c' + axis, str(new_size))
            for crop in fill.findall('a:srcRect', NS):
                _drop(crop)
            blip.clear()  # old duotone and crop apply to the original logo only
            blip.set(f'{{{R}}}embed', _link(rels, 'image', posix.relpath(part, posix.dirname(name))))

    def _common(self, name):
        if name in self.output:
            return
        if name in self.deck._images:
            self.output[name] = self.deck._images[name]
            return
        self.output[name] = self.source[name]  # register first to break master/layout cycles
        rels = _rels(self.source, name)
        if not len(rels):
            return
        if name.startswith(('ppt/slideMasters/', 'ppt/slideLayouts/')):
            root = _xml(self.source[name])
            if name.startswith('ppt/slideMasters/') and self.deck._logo is not KEEP:
                self._logo(name, root, rels)
                self.output[name] = _bytes(root)
            refs = _references(root)
            for rel in list(rels):
                if rel.get('Type').endswith(('/image', '/hdphoto')) and rel.get('Id') not in refs:
                    rels.remove(rel)
        for rel in rels:
            if rel.get('TargetMode') != 'External':
                self._common(_target(name, rel))
        self._store_rels(name, rels)

    def _chart(self, source, changes):
        # Retain the source's relationship targets on first use. Only duplicates
        # get new names, so editing their data cannot affect a sibling slide.
        name = source
        if name in self.output:
            self.chart_index += 1
            name = f'ppt/charts/chart{self.chart_index}.xml'
        rels = _rels(self.source, source)
        self.output[name] = changes[0] if changes else self.source[source]
        self.overrides[name] = self.overrides[source]
        for rel in rels:
            target = _target(source, rel)
            if rel.get('Type').endswith('/package'):
                workbook = target if target not in self.output else f'ppt/embeddings/data{self.chart_index}.xlsx'
                self.output[workbook] = changes[1] if changes else self.source[target]
                rel.set('Target', posix.relpath(workbook, posix.dirname(name)))
            else:
                self._common(target)
        self._store_rels(name, rels)
        return name

    def _new_plot(self, parts):
        self.chart_index += 1
        chart = f'ppt/charts/chart{self.chart_index}.xml'
        book = f'ppt/embeddings/plot{self.chart_index}.xlsx'
        self.output[chart], self.output[book] = parts
        self.overrides[chart] = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
        self.overrides[book] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        rels = _rels({}, chart)
        _link(rels, 'package', posix.relpath(book, posix.dirname(chart)))
        self._store_rels(chart, rels)
        return chart

    def _slide(self, page, number):
        name = f'ppt/slides/slide{number}.xml'
        root = deepcopy(page.root)
        rels = deepcopy(page._rels)
        creation = root.find('.//{http://schemas.microsoft.com/office/powerpoint/2010/main}creationId')
        if creation is not None:
            value = int(creation.get('val'))
            while value in self._creation_ids:
                value = (value + 1) % (2 ** 32)
            self._creation_ids.add(value)
            creation.set('val', str(value))
        for tags in root.findall('.//p:custDataLst/p:tags', NS):
            parent = tags.getparent()
            _drop(tags)
            if not len(parent):
                _drop(parent)
        refs = _references(root)
        for rel in list(rels):
            rid = rel.get('Id')
            kind = rel.get('Type').rsplit('/', 1)[-1]
            if kind != 'slideLayout' and rid not in refs:
                rels.remove(rel)
                continue
            if rel.get('TargetMode') == 'External':
                continue
            target = _target(page._source, rel)
            if kind == 'chart':
                if rid in page.plot_parts:
                    target = self._new_plot(page.plot_parts[rid])
                else:
                    target = self._chart(target, page._charts.get(rid))
                rel.set('Target', posix.relpath(target, posix.dirname(name)))
            else:
                self._common(target)
        if refs.difference(r.get('Id') for r in rels):
            raise ValueError(f'第 {number} 页存在无效关系引用')
        if page._notes:
            notes_part = f'ppt/notesSlides/notesSlide{number}.xml'
            self.output[notes_part] = _notes(page._notes)
            self.overrides[notes_part] = MIME + 'notesSlide+xml'
            nr = _rels({}, notes_part)
            _link(nr, 'notesMaster', '../notesMasters/notesMaster1.xml')
            _link(nr, 'slide', '../slides/' + posix.basename(name))
            self._store_rels(notes_part, nr)
            _link(rels, 'notesSlide', '../notesSlides/' + posix.basename(notes_part))
        self._store_rels(name, rels)
        self.output[name] = _bytes(root)
        self.overrides[name] = MIME + 'slide+xml'
        return name

    def write(self, out):
        root = _xml(self.source[PRES])
        rels = _rels(self.source, PRES)
        for rel in list(rels):
            if rel.get('Type').endswith(('/slideMaster', '/theme', '/tableStyles', '/presProps', '/viewProps')):
                self._common(_target(PRES, rel))
            else:
                rels.remove(rel)
        for tag in ('notesMasterIdLst', 'custShowLst'):
            for el in root.findall('p:' + tag, NS):
                _drop(el)
        # Sections refer to old slide IDs, whereas alignment guides still apply.
        for ext in root.findall('p:extLst/p:ext', NS):
            if ext.find('{*}sectionLst') is not None:
                _drop(ext)
        ids = root.find('p:sldIdLst', NS)
        ids.clear()
        if any(page._notes for page in self.deck._slides):
            name = 'ppt/notesMasters/notesMaster1.xml'
            self.output[name] = _notes(None)
            self.overrides[name] = MIME + 'notesMaster+xml'
            nr = _rels({}, name)
            # PowerPoint requires every master to own its theme part.
            theme2 = 'ppt/theme/theme2.xml'
            self.output[theme2] = self.source['ppt/theme/theme1.xml']
            self.overrides[theme2] = 'application/vnd.openxmlformats-officedocument.theme+xml'
            _link(nr, 'theme', '../theme/theme2.xml')
            self._store_rels(name, nr)
            ref = _link(rels, 'notesMaster', 'notesMasters/notesMaster1.xml')
            masters = ET.Element(f'{{{P}}}notesMasterIdLst')
            ET.SubElement(masters, f'{{{P}}}notesMasterId').set(f'{{{R}}}id', ref)
            ids.addprevious(masters)
        for i, page in enumerate(self.deck._slides, 1):
            name = self._slide(page, i)
            rid = _link(rels, 'slide', posix.relpath(name, 'ppt'))
            ET.SubElement(ids, f'{{{P}}}sldId', id=str(255 + i)).set(f'{{{R}}}id', rid)
        self.output[PRES] = _bytes(root)
        self._store_rels(PRES, rels)
        package_rels = _rels({}, '')
        _link(package_rels, 'officeDocument', PRES)
        if self.deck.title:
            # 仅写新稿题名，不继承源文件的作者、机构或编辑历史。
            cp = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
            dc = 'http://purl.org/dc/elements/1.1/'
            props = ET.Element(f'{{{cp}}}coreProperties', nsmap={'cp':cp, 'dc':dc})
            ET.SubElement(props, f'{{{dc}}}title').text = self.deck.title
            name = 'docProps/core.xml'
            self.output[name] = _bytes(props)
            self.overrides[name] = 'application/vnd.openxmlformats-package.core-properties+xml'
            ET.SubElement(package_rels, f'{{{REL}}}Relationship', Id='rId2',
                          Type=REL+'/metadata/core-properties', Target=name)
        self._store_rels('', package_rels)
        for entry in list(self.types):
            if entry.get('PartName'):
                self.types.remove(entry)
        for name in sorted(self.output):
            if name in self.overrides:
                ET.SubElement(self.types, f'{{{CT}}}Override', PartName='/' + name, ContentType=self.overrides[name])
        out.parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(out, 'w', compression=ZIP_DEFLATED) as zip_out:
            zip_out.writestr('[Content_Types].xml', _bytes(self.types))
            for name, raw in self.output.items():
                zip_out.writestr(name, raw)


def _notes(text):
    """The supplied template has no notes master. Create it only when requested."""
    master = text is None
    name = 'notesMaster' if master else 'notes'
    root = ET.Element(f'{{{P}}}{name}', nsmap={'p': P, 'a': A, 'r': R})
    tree = ET.SubElement(ET.SubElement(root, f'{{{P}}}cSld'), f'{{{P}}}spTree')
    nv = ET.SubElement(tree, f'{{{P}}}nvGrpSpPr')
    ET.SubElement(nv, f'{{{P}}}cNvPr', id='1', name='')
    ET.SubElement(nv, f'{{{P}}}cNvGrpSpPr')
    ET.SubElement(nv, f'{{{P}}}nvPr')
    ET.SubElement(tree, f'{{{P}}}grpSpPr')
    for index, kind in enumerate(('sldImg', 'body')):
        shape = ET.SubElement(tree, f'{{{P}}}sp')
        nv = ET.SubElement(shape, f'{{{P}}}nvSpPr')
        ET.SubElement(nv, f'{{{P}}}cNvPr', id=str(2 + index), name=kind)
        ET.SubElement(nv, f'{{{P}}}cNvSpPr')
        ph = ET.SubElement(ET.SubElement(nv, f'{{{P}}}nvPr'), f'{{{P}}}ph', type=kind, idx=str(2 + index))
        if kind == 'body':
            ph.set('sz', 'quarter')
        props = ET.SubElement(shape, f'{{{P}}}spPr')
        if master:
            xf = ET.SubElement(props, f'{{{A}}}xfrm')
            ET.SubElement(xf, f'{{{A}}}off', x='457200', y='4023360' if index else '457200')
            ET.SubElement(xf, f'{{{A}}}ext', cx='5943600', cy='4650000' if index else '3343275')
        if kind == 'body':
            body = ET.SubElement(shape, f'{{{P}}}txBody')
            ET.SubElement(body, f'{{{A}}}bodyPr')
            ET.SubElement(body, f'{{{A}}}lstStyle')
            for line in (text or '').replace('\r\n', '\n').replace('\r', '\n').split('\n'):
                p = ET.SubElement(body, f'{{{A}}}p')
                if line:
                    ET.SubElement(ET.SubElement(p, f'{{{A}}}r'), f'{{{A}}}t').text = line
    if master:
        ET.SubElement(root, f'{{{P}}}clrMap', bg1='lt1', tx1='dk1', bg2='lt2', tx2='dk2',
                      hlink='hlink', folHlink='folHlink', **{f'accent{i}': f'accent{i}' for i in range(1, 7)})
        style = ET.SubElement(root, f'{{{P}}}notesStyle')
        lvl = ET.SubElement(style, f'{{{A}}}lvl1pPr', marL='0', algn='l', defTabSz='914400',
                            rtl='0', eaLnBrk='1', latinLnBrk='0', hangingPunct='1')
        d = ET.SubElement(lvl, f'{{{A}}}defRPr', sz='1200', kern='1200')
        ET.SubElement(ET.SubElement(d, f'{{{A}}}solidFill'), f'{{{A}}}schemeClr', val='tx1')
        ET.SubElement(d, f'{{{A}}}latin', typeface='+mn-lt')
        ET.SubElement(d, f'{{{A}}}ea', typeface='+mn-ea')
        ET.SubElement(d, f'{{{A}}}cs', typeface='+mn-cs')
    else:
        ET.SubElement(root, f'{{{P}}}clrMapOvr').append(ET.Element(f'{{{A}}}masterClrMapping'))
    return _bytes(root)


def _update_chart(parts, path, data):
    """Validate and update the template's single-sheet vertical chart schema."""
    root = _xml(parts[path])
    original = root.findall('.//c:ser', NS)
    categories = data.get('categories') if isinstance(data, dict) else None
    series = data.get('series') if isinstance(data, dict) else None
    if not isinstance(series, list) or len(series) != len(original):
        raise ValueError(f'图表须提供 {len(original)} 个系列')
    if not isinstance(categories, list) or not all(isinstance(x, str) and x.strip() for x in categories):
        raise ValueError('图表 categories 应为字符串数组')
    count = len(original[0].findall('c:cat/c:strRef/c:strCache/c:pt', NS))
    if len(categories) != count:
        raise ValueError(f'图表须提供 {count} 个类目')
    for i, (node, row) in enumerate(zip(original, series)):
        if not isinstance(row, dict) or not isinstance(row.get('name'), str) or not row['name'].strip():
            raise ValueError(f'图表第 {i + 1} 个系列须提供名称')
        values = row.get('values')
        if not isinstance(values, list) or len(values) != count or not all(
                type(x) in (int, float) and math.isfinite(x) for x in values):
            raise ValueError(f'图表第 {i + 1} 个系列须提供 {count} 个有限数值')
        col = chr(ord('B') + i)
        for key, kind, cells, items in (
            ('tx', 'str', f'{col}1', [row['name']]),
            ('cat', 'str', f'A2:A{count + 1}', categories),
            ('val', 'num', f'{col}2:{col}{count + 1}', values),
        ):
            ref = node.find(f'c:{key}/c:{kind}Ref', NS)
            if ref is None or ref.findtext('c:f', '', NS).replace('$', '') != 'Sheet1!' + cells:
                raise ValueError('图表数据结构与模板中的单表纵向引用不一致')
            pts = ref.findall(f'c:{kind}Cache/c:pt', NS)
            if sorted(int(p.get('idx')) for p in pts) != list(range(len(items))):
                raise ValueError('模板图表数据点数量或序号与引用范围不一致')
            for pt in pts:
                pt.find('c:v', NS).text = str(items[int(pt.get('idx'))])
    packages = [_target(path, r) for r in _rels(parts, path) if r.get('Type').endswith('/package')]
    if len(packages) != 1 or not packages[0].endswith('.xlsx'):
        raise ValueError('图表缺少独立的内嵌 Excel 工作簿')
    rows = [[' ', *[row['name'] for row in series]]]
    rows.extend([category, *[row['values'][i] for row in series]] for i, category in enumerate(categories))
    return _bytes(root), _workbook(parts[packages[0]], rows)


def _workbook(blob, rows):
    """Keep cell styling; remove unused worksheet data and shared strings."""
    with ZipFile(BytesIO(blob)) as source:
        parts = {p: source.read(p) for p in source.namelist()}
    worksheet = _xml(parts['xl/worksheets/sheet1.xml'])
    table = _xml(parts['xl/tables/table1.xml'])
    strings = _xml(parts['xl/sharedStrings.xml'])
    strings.clear()
    string_indices = {}
    string_count = 0
    row_nodes = worksheet.findall('{*}sheetData/{*}row')
    if len(row_nodes) < len(rows):
        raise ValueError('内嵌 Excel 工作表缺少所需数据行')
    # The native pie workbooks contain two sample quarters below the chart range.
    for extra in row_nodes[len(rows):]:
        _drop(extra)
    for i, (row, data) in enumerate(zip(row_nodes, rows), 1):
        cells = {c.get('r'): c for c in row.findall('{*}c')}
        for j, value in enumerate(data):
            address = chr(ord('A') + j) + str(i)
            cell = cells.pop(address, None)
            if cell is None or cell.find('{*}v') is None:
                raise ValueError(f'内嵌 Excel 工作表缺少单元格 {address}')
            if isinstance(value, str):
                # Shared strings keep user labels as text, including labels beginning with "=".
                if value not in string_indices:
                    string_indices[value] = len(string_indices)
                    ns = ET.QName(strings).namespace
                    t = ET.SubElement(ET.SubElement(strings, f'{{{ns}}}si'), f'{{{ns}}}t')
                    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                    t.text = value
                value = string_indices[value]
                string_count += 1
                cell.set('t', 's')
            else:
                cell.set('t', 'n')
            cell.find('{*}v').text = str(value)
        for extra in cells.values():
            _drop(extra)
    strings.set('count', str(string_count))
    strings.set('uniqueCount', str(len(string_indices)))
    area = f'A1:{chr(ord("A") + len(rows[0]) - 1)}{len(rows)}'
    worksheet.find('{*}dimension').set('ref', area)
    table.set('ref', area)
    for filt in table.findall('{*}autoFilter'):
        filt.set('ref', area)
    for column, name in zip(table.findall('{*}tableColumns/{*}tableColumn'), rows[0]):
        column.set('name', name)
    parts['xl/worksheets/sheet1.xml'] = _bytes(worksheet)
    parts['xl/sharedStrings.xml'] = _bytes(strings)
    parts['xl/tables/table1.xml'] = _bytes(table)
    if 'docProps/core.xml' in parts:
        core = _xml(parts['docProps/core.xml'])
        core.clear()
        parts['docProps/core.xml'] = _bytes(core)
    out = BytesIO()
    with ZipFile(out, 'w', compression=ZIP_DEFLATED) as workbook:
        for name, raw in parts.items():
            workbook.writestr(name, raw)
    return out.getvalue()
