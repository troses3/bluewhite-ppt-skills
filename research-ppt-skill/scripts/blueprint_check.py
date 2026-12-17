"""逐页核对原模板与输出文件的形状树、版式、原生文字样式、图片、数据和讲稿。

    python scripts/blueprint_check.py content.json output.pptx [--pdf output.pdf]
"""
import argparse
from io import BytesIO
import json
import math
import posixpath
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as ET
from blueprint import INDEX, template_palette, template_path, density
from native_plots import replace_frame, chart_xml
from plot_data import resolve_plots
from template_slots import frame
from template_package import NS, R, TemplatePackage
from template_slots import activate, file_bytes, objects, picture_fill, paragraph_text, paragraphs, EMBED
from timeline import resolve_chapters, strip_timeline


def links(package, name):
    folder, base = posixpath.split(name)
    rels = ET.fromstring(package.read(posixpath.join(folder, '_rels', base+'.rels')))
    return {rel.get('Id'): posixpath.normpath(posixpath.join(folder, rel.get('Target'))).lstrip('/')
            for rel in rels if rel.get('TargetMode') != 'External'}


def _styles(root, replaced):
    """跳过业务文字和替换的图片内容，保留段落、run 属性、裁切蒙版以外的所有形状属性。"""
    for creation in root.iter('{http://schemas.microsoft.com/office/powerpoint/2010/main}creationId'):
        creation.set('val', '')  # 复制同一页时 PowerPoint 要求新的页面标识
    for tag in root.xpath('.//p:custDataLst/p:tags', namespaces=NS):
        parent = tag.getparent()
        parent.remove(tag)
        if not len(parent):
            parent.getparent().remove(parent)
    for sid, sh in objects(root)['images'].items():
        if str(sid) in replaced:
            fill = picture_fill(sh)
            fill.getparent().remove(fill)
            for key in ('title', 'descr'):
                sh[0][0].attrib.pop(key, None)
    for text in root.iterfind('.//a:t', NS):
        text.text = ''
    return ET.tostring(root, method='c14n')


def _matches(body, data):
    pp = paragraphs(body)
    values = data if isinstance(data, list) else data.split('\n') if isinstance(data, str) else [data]
    return [paragraph_text(p) for p in pp] == [v if isinstance(v, str) else ''.join(v['runs']) for v in values]


def _check_chart(package, chart_path, data):
    import openpyxl
    chart = ET.fromstring(package.read(chart_path))
    book = next(p for p in links(package, chart_path).values() if p.endswith('.xlsx'))
    workbook = openpyxl.load_workbook(BytesIO(package.read(book)), data_only=True)
    sheet = workbook.active
    cols = chart.findall('.//c:ser', NS)
    if len(cols) != len(data['series']):
        return False
    for j, series in enumerate(data['series']):
        title = cols[j].findtext('c:tx/c:strRef/c:strCache/c:pt/c:v', '', NS)
        if title != series['name'] or sheet.cell(1, j+2).value != title:
            return False
        keys = cols[j].findall('c:cat/c:strRef/c:strCache/c:pt', NS)
        values = cols[j].findall('c:val/c:numRef/c:numCache/c:pt', NS)
        for source, nodes, column in ((data['categories'], keys, 1), (series['values'], values, j+2)):
            if len(source) != len(nodes):
                return False
            for pt in nodes:
                idx = int(pt.get('idx'))
                raw = pt.findtext('c:v', '', NS)
                value = raw if column == 1 else float(raw)
                if value != source[idx] or sheet.cell(idx+2, column).value != value:
                    return False
    return True


def _verify_plot(package, name, plot, box, seen, palette=None):
    """Check the expected XML, references, editable data and per-chart workbook ownership."""
    import openpyxl
    if name in seen or package.read(name) != chart_xml(plot, *box[2:], palette=palette):
        return False
    target = links(package, name).get('rId1')
    if not target or target in seen or not target.endswith('.xlsx'):
        return False
    seen.update((name, target))
    wb = openpyxl.load_workbook(BytesIO(package.read(target)), read_only=True, data_only=False)
    try:
        if wb.sheetnames != ['Data', 'Source']:
            return False
        sheet = wb['Data']
        if sheet.max_column != len(plot.names) or sheet.max_row != len(plot.x)+1:
            return False
        rows = iter(sheet.rows)
        if [c.value for c in next(rows)] != plot.names:
            return False
        if [r[0] for r in wb['Source'].values] != [plot.source, plot.x_title, plot.y_title]:
            return False
        for cells, expected in zip(rows, zip(*plot.columns)):
            for cell, value in zip(cells,expected):
                if cell.data_type=='f':
                    return False
                if type(value) in (int, float):
                    if type(cell.value) not in (int,float) or not math.isclose(cell.value,value,rel_tol=1e-13):
                        return False
                elif cell.value != value:
                    return False
        return True
    finally:
        wb.close()


def check(spec_path, out, template, pdf=None):
    spec = json.loads(spec_path.read_text(encoding='utf-8-sig'))
    original = TemplatePackage(template)
    deck = TemplatePackage(out)
    count = len(spec['slides'])
    if count != len(deck._order):
        raise ValueError(f'清单 {count} 页，成稿 {len(deck._order)} 页')
    if pdf is not None:
        import fitz
        with fitz.open(pdf) as doc:
            if len(doc) != count:
                raise ValueError('PDF 页数与成稿不一致')
    problems, total = [], dict(text=0, images=0, tables=0, charts=0)
    palette = template_palette(template)
    seen_parts = set()
    with ZipFile(out) as package, ZipFile(template) as source:
        if source.read('ppt/theme/theme1.xml') != package.read('ppt/theme/theme1.xml'):
            problems.append('主题字体或颜色被改写')
        raw_entries = [(idx, j['page'], *strip_timeline(deck.add_slide(idx).root), j)
                       for idx, j in enumerate(spec['slides'], 1)]
        _, expected_timeline = resolve_chapters(
            spec, [(idx, page_num, clean_root, j) for idx, page_num, clean_root, _, j in raw_entries]
        )
        for index, n, after, has_tl, job in raw_entries:
            label = f"第{index}页（模板 P{n}）"
            if has_tl != (index in expected_timeline):
                problems.append(label + (' 缺少章节时间线' if index in expected_timeline else ' 不应包含章节时间线'))
            before = original.add_slide(n).root
            if 'active' in job:
                activate(before, job['active'])
            path = deck._order[index-1]
            rels = links(package, path)
            src = links(source, original._order[n-1])
            expected = next(k for k in src.values() if k.startswith('ppt/slideLayouts/'))
            if expected not in rels.values() or ET.tostring(ET.fromstring(package.read(expected)), method='c14n') != ET.tostring(ET.fromstring(source.read(expected)), method='c14n'):
                problems.append(label+' 版式变化')
            slots = objects(after)
            source_slots = objects(before)
            for sid, plot in resolve_plots(job.get('plots', {}),spec_path.parent).items():
                key = int(sid)
                figure = slots['charts'].get(key)
                if figure is None:
                    raise ValueError(f'{label} 缺少可编辑科研图 #{sid}')
                rid = figure.find('.//c:chart', NS).get(f'{{{R}}}id')
                sh = source_slots['images'].get(key)
                if sh is None:
                    sh = source_slots['charts'][key]
                expected = replace_frame(sh,n,key,rid)
                if not _verify_plot(package,rels[rid],plot,frame(expected),seen_parts, palette=palette):
                    problems.append(f'{label} 科研图 #{sid} 的坐标轴、显示数据或独立工作簿与来源不符')
            for key in slots:
                total[key] += len(slots[key])
            for sid, data in job.get('text', {}).items():
                sh = slots['text'].get(int(sid))
                if sh is None or not _matches(sh.find('p:txBody', NS), data):
                    problems.append(f'{label} 文字 #{sid} 不符')
            for sid, data in job.get('images', {}).items():
                sh = slots['images'][int(sid)]
                rid = picture_fill(sh).find('a:blip', NS).get(EMBED)
                blob, _, _ = file_bytes(data['file'] if isinstance(data,dict) else data, spec_path.parent)
                if package.read(rels[rid]) != blob:
                    problems.append(f'{label} 图片 #{sid} 不符')
            for sid, data in job.get('charts', {}).items():
                ref = slots['charts'][int(sid)].find('.//c:chart', NS)
                if not _check_chart(package, rels[ref.get(f'{{{R}}}id')], data):
                    problems.append(f'{label} 图表 #{sid} 与工作簿或输入值不一致')
            for sid, rows in job.get('tables', {}).items():
                tr = slots['tables'][int(sid)].findall('.//a:tbl/a:tr', NS)
                for i, row in enumerate(rows):
                    cells = tr[i].findall('a:tc/a:txBody', NS)
                    if len(cells) != len(row) or any(not _matches(cells[j], value) for j,value in enumerate(row)):
                        problems.append(f'{label} 表格 #{sid} 第{i+1}行不符')
            if job.get('notes'):
                part = next((v for v in rels.values() if v.startswith('ppt/notesSlides/')), None)
                note = ET.fromstring(package.read(part)) if part else None
                text = '\n'.join(paragraph_text(p) for p in note.findall('.//p:txBody/a:p', NS)) if part else ''
                if text.strip() != job['notes'].strip():
                    problems.append(label+' 讲稿不一致')
            a, b = [density(x, INDEX[n]['ignore']) for x in (before, after)]
            print(f'{label} 字宽 {b}/{a}，内容图位 {len(INDEX[n]["pictures"])}')
            if _styles(before, job.get('images', {})) != _styles(after, job.get('images', {})):
                problems.append(label+' 形状、位置、分组或文字样式与原稿不一致')
    if problems:
        raise ValueError('\n'.join(problems))
    if pdf is not None:
        from review_deck import review, show
        report = review(out,template,pdf)
        show(report)
        if any(item['level']=='error' for item in report['findings']):
            raise ValueError('该 PDF 存在文字、坐标或内容问题，请对照渲染图检查。')
    print(f"通过 {count} 页，{total['text']} 个文字框，{total['images']} 个图片位，"
          f"{total['charts']} 个图表，{total['tables']} 个表格。请再检查实际渲染与换行。")


if __name__ == '__main__':
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('content', type=Path)
    cli.add_argument('pptx', type=Path)
    cli.add_argument('--template', type=Path)
    cli.add_argument('--pdf', type=Path)
    args = cli.parse_args()
    try:
        check(args.content.resolve(), args.pptx, template_path(args.template), args.pdf)
    except (OSError, ValueError, KeyError, StopIteration) as e:
        sys.exit(f'检查未通过：{e}')
