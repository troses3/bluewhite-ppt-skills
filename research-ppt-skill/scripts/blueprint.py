"""严格复用《学术风ppt模板-蓝色》的 73 页原生对象。"""
import argparse
import hashlib
import json
import os
import re
from pathlib import Path
import sys

from template_package import TemplatePackage, NS
from native_plots import SLOTS, attach
from plot_data import resolve_plots
from template_slots import (ASSETS, activate, file_bytes, frame, objects, paragraphs,
                            paragraph_text, run_details, set_image, set_table, set_text, weighted)
from timeline import BLUE_TIMELINE_PALETTE, apply_deck_timeline, parse_config

FILENAME = '学术风ppt模板-蓝色.pptx'
DIGEST = '4261388ae1e11631e37dbc4d814b20ecfac7cfe39cbadcf58d79ce111c415837'
INDEX = {r['page']: r for r in json.loads((ASSETS/'blueprint-pages.json').read_text(encoding='utf-8'))}
KEEP = {'text':'keep_text', 'images':'keep_images', 'charts':'keep_charts', 'tables':'keep_tables'}
CHART_LAYOUT = {(44, 5):(3, 12), (48, 8):(1, 9), (68, 75):(1, 2), (68, 77):(1, 2), (68, 79):(1, 2)}


def _registered_themes():
    path = ASSETS / 'themes.json'
    if not path.is_file():
        return {}
    data = json.loads(path.read_text(encoding='utf-8'))
    return data if isinstance(data, dict) else {}


def _file_sha256(path):
    digest = hashlib.sha256()
    with Path(path).open('rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            digest.update(chunk)
    return digest.hexdigest()


def template_palette(path):
    sha = _file_sha256(path)
    for entry in _registered_themes().values():
        if isinstance(entry, dict) and entry.get('sha256') == sha:
            return entry.get('plot_palette')
    return None


def template_timeline_palette(path):
    sha = _file_sha256(path)
    for entry in _registered_themes().values():
        if isinstance(entry, dict) and entry.get('sha256') == sha:
            return entry.get('timeline_palette') or BLUE_TIMELINE_PALETTE
    return BLUE_TIMELINE_PALETTE


def template_path(path=None):
    themes = _registered_themes()
    raw = path or os.environ.get('PPT_BLUE_TEMPLATE') or os.environ.get('BLUEWHITE_TEMPLATE')
    if raw:
        key = str(raw).strip()
        if key in themes and isinstance(themes[key], dict) and themes[key].get('filename'):
            tpl = ASSETS / themes[key]['filename']
        else:
            tpl = Path(raw).expanduser()
    else:
        tpl = next((p for p in (ASSETS/FILENAME, Path.cwd()/FILENAME) if p.is_file()), ASSETS/FILENAME)
    if not tpl.is_file():
        raise ValueError(f'未找到 {FILENAME}。请使用 --template 指定原件，或将文件放在技能 assets 中。')
    valid_digests = {DIGEST}
    for entry in themes.values():
        if isinstance(entry, dict) and entry.get('sha256'):
            valid_digests.add(entry['sha256'])
    if _file_sha256(tpl) not in valid_digests:
        raise ValueError('原件指纹不匹配。形状编号和格式按指定的 73 页版本标定，请提供未经另存的模板。')
    return tpl.resolve()


def density(root, ignore=()):
    slots = objects(root)
    chunks = [paragraph_text(p) for sid, sh in slots['text'].items() if sid not in ignore
              for p in paragraphs(sh.find('p:txBody', NS))]
    chunks += [''.join(t.text or '' for t in el.findall('.//a:t', NS)) for el in slots['tables'].values()]
    return round(sum(weighted(c) for c in chunks))


def read_slots(root, n):
    """只读检查文字框和图片净尺寸。空的 run 属性由原稿段落或母版继承。"""
    profile = INDEX[n]
    slots = objects(root)
    result = dict(page=n, name=profile['name'], use=profile['use'], density=density(root, profile['ignore']))
    for key, shapes in slots.items():
        result[key] = {}
        for sid, sh in shapes.items():
            box = frame(sh)
            record = {'box_in': [round(x, 3) for x in box]}
            if sid in SLOTS.get(n, ()):
                record['plot'] = True
            if key == 'text':
                if sid in profile['ignore']:
                    continue
                pp = paragraphs(sh.find('p:txBody', NS))
                record.update(original=[paragraph_text(p) for p in pp],
                              widths=[weighted(paragraph_text(p)) for p in pp],
                              runs=[run_details(p) for p in pp])
            elif key == 'images':
                record.update(role='decor' if sid in profile['decor'] else 'content',
                              aspect=round(box[2]/box[3], 3),
                              mask=sh.find('p:spPr/a:prstGeom', NS).get('prst') if
                              sh.find('p:spPr/a:prstGeom', NS) is not None else 'custom')
            elif key == 'tables':
                record['cells'] = [[''.join(t.text or '' for t in cell.findall('.//a:t', NS))
                                    for cell in row.findall('a:tc', NS)] for row in sh.findall('.//a:tbl/a:tr', NS)]
            else:
                record['series'], record['categories'] = CHART_LAYOUT[(n, sid)]
            result[key][sid] = record
    return result


def scaffold(root, n):
    source = read_slots(root, n)
    job = {'page':n, 'text':{}, 'notes':''}
    if n == 5:
        job.update(active=1, keep_text=[53,59,65,71,78,81,82])
    for sid, rec in source['text'].items():
        if sid in job.get('keep_text', []):
            continue
        parts = []
        for group in rec['runs']:
            styles = {(r['color'], r['bold'], r['pt']) for r in group if r['text'].strip()}
            parts.append({'runs':['' for _ in group]} if len(styles) > 1 else '')
        job['text'][sid] = parts[0] if len(parts) == 1 else parts
    for sid in INDEX[n]['pictures']:
        job.setdefault('images', {})[sid] = {'file':'', 'fit':'cover' if n == 9 else 'contain'}
    for sid, rec in source['tables'].items():
        job.setdefault('tables', {})[sid] = [['' for _ in row] for row in rec['cells']]
    for sid, rec in source['charts'].items():
        job.setdefault('charts', {})[sid] = dict(categories=[''] * rec['categories'],
            series=[{'name':'', 'values':[None]*rec['categories']} for _ in range(rec['series'])])
    return job


def _ids(data, allowed, kind):
    if not isinstance(data, (dict, list)):
        raise ValueError(f'{kind} 的 ID 应为数字')
    result = set()
    for raw in data:
        if str(raw).isdigit() and int(raw) in allowed and int(raw) not in result:
            result.add(int(raw))
        else:
            raise ValueError(f'{kind} 形状 ID {raw} 错误或重复，可用 {sorted(allowed)}')
    return result


def _fill(page, spec, base, messages, palette=None):
    n = spec['page']
    meta = INDEX[n]
    slots = objects(page.root)
    unknown = set(spec) - {'page','notes','active','plots','chapter',*KEEP,*KEEP.values()}
    if unknown:
        raise ValueError(f'未知字段 {sorted(unknown)}')
    plots = spec.get('plots', {})
    if not isinstance(plots, dict):
        raise ValueError('plots 应按原图框 ID 填写')
    plot_ids = _ids(plots, SLOTS.get(n, ()), 'plots')
    if 'active' in spec:
        if n != 5:
            raise ValueError('active 只用于原稿第 5 页')
        activate(page.root, spec['active'])
    # 模板作者的辅助数字有相应形状和填色，只清掉字，保留背景和几何。
    for sid in meta['ignore']:
        for node in slots['text'][sid].findall('p:txBody//a:t', NS):
            node.text = ''
    for kind, lookup in slots.items():
        items = spec.get(kind, {})
        kept = spec.get(KEEP[kind], [])
        if not isinstance(items, dict) or not isinstance(kept, list):
            raise ValueError(f'{kind} 应为对象，{KEEP[kind]} 应为 ID 数组')
        ids = _ids(items, lookup, kind)
        retain = _ids(kept, lookup, KEEP[kind])
        skip = set(meta['ignore'] if kind=='text' else meta['decor'] if kind=='images' else [])
        converted = plot_ids & set(lookup) if kind in ('images', 'charts') else set()
        if converted & (ids | retain):
            raise ValueError(f'图框 {sorted(converted & (ids | retain))} 已在 plots 使用，不能重复填入 {kind} 或保留')
        missing = set(lookup) - ids - retain - skip - converted
        if ids & retain:
            raise ValueError(f'{kind} 同一对象不能既替换又保留：{sorted(ids & retain)}')
        if missing:
            raise ValueError(f'{kind} 缺少 {sorted(missing)}，请提供材料或在 {KEEP[kind]} 逐项确认沿用')
        for raw, value in items.items():
            sid = int(raw)
            sh = lookup[sid]
            label = f'{kind}#{sid}'
            if kind == 'text':
                if sid in skip:
                    raise ValueError(f'{label} 为隐藏辅助文字')
                set_text(sh.find('p:txBody', NS), value, label, messages)
            elif kind == 'images':
                set_image(page, sh, value, base)
            elif kind == 'charts':
                page.set_chart(sid, value)
                if n == 68:
                    field = {75:82, 77:85, 79:88}[sid]
                    a, b = value['series'][0]['values']
                    shown = ''.join(slots['text'][field].find('p:txBody', NS).itertext()).strip()
                    if min(a,b)<0 or a+b == 0 or not shown.endswith('%') or abs(float(shown[:-1])-100*a/(a+b)) > 0.50001:
                        raise ValueError(f'饼图 #{sid} 与百分比文字 #{field} 不一致')
            else:
                set_table(sh, value, label, messages)
    for raw, data in resolve_plots(plots,base).items():
        sid = int(raw)
        sh = slots['images'].get(sid)
        if sh is None:
            sh = slots['charts'][sid]
        attach(page, n, sid, sh, data, palette=palette)
    if spec.get('notes'):
        page.set_notes(spec['notes'])


def build(template, job, base, out):
    if not job.get('slides'):
        raise ValueError('缺少 slides')
    # Older manifests may carry a scene label. Only the page and its objects matter.
    if set(job) - {'scene','slides','logo','title','timeline'}:
        raise ValueError('顶层字段仅支持 title、slides、logo、timeline')
    parse_config(job.get('timeline', True))
    deck = TemplatePackage(template)
    palette = template_palette(template)
    deck.title = job.get('title') or Path(out).stem
    if job.get('logo') == 'template':
        pass  # 仅在明确要保留该机构品牌时使用
    elif job.get('logo'):
        blob, ext, _ = file_bytes(job['logo'], base)
        deck.set_logo(blob, ext)
    else:
        deck.set_logo(None)
    report = []
    built_pages = []
    for index, spec in enumerate(job['slides'], 1):
        n = spec.get('page')
        if type(n) is not int or n not in INDEX:
            raise ValueError(f'第 {index} 页需指定原模板页码 1–73')
        page = deck.add_slide(n)
        orig = density(page.root, INDEX[n]['ignore'])
        messages = []
        try:
            _fill(page, spec, base, messages, palette=palette)
        except (KeyError, TypeError, ValueError, OSError) as exc:
            raise ValueError(f'第 {index} 页（原版 P{n}）：{exc}') from exc
        current = density(page.root, INDEX[n]['ignore'])
        if 6 <= n <= 70 and orig and not 0.75 <= current/orig <= 1.16:
            messages.append(f'总字宽为原稿的 {current/orig:.0%}，请检查信息密度')
        report.append(dict(slide=index, page=n, original=orig, actual=current, messages=messages))
        built_pages.append((index, n, page, spec))
    apply_deck_timeline(job, built_pages, template_timeline_palette(template))
    deck.save(out)
    return report


def candidates(query='', images=None, width=None):
    """Find pages by the evidence on one slide. Never infer a whole deck from its topic."""
    if (images is not None and images < 0) or (width is not None and width < 0):
        raise ValueError('图数和字宽不能为负数')
    terms = query.strip().casefold().split()
    rows = []
    for row in INDEX.values():
        if images is not None and len(row['pictures']) != images:
            continue
        names = [row['name'], *row['keywords']]
        text = ' '.join([*names, row['use'], row.get('native',''), row['group']]).casefold()
        if all(token in text for token in terms):
            exact = query.strip() in names
            difference = 0 if width is None else abs(row['width']-width)
            rows.append((not exact, difference, row['page']))
    return [page for _, _, page in sorted(rows)]


def parse_pages(raw):
    """Combine original page IDs, ranges and unambiguous content labels, preserving order."""
    result = []
    for item in re.split('[,，]', raw):
        part = item.strip()
        if re.fullmatch(r'\d+(?:-\d+)?', part):
            x, sep, y = part.partition('-')
            a, b = int(x), int(y) if sep else int(x)
            if not 1 <= a <= b <= len(INDEX):
                raise ValueError('页码应在 1–73，范围请按升序写')
            result.extend(range(a, b+1))
            continue
        if not part:
            raise ValueError('请提供每页要表达的内容或原页号，例如 3,三图对照,技术路线,72')
        matches = candidates(part)
        exact = [n for n in matches if part in [INDEX[n]['name'], *INDEX[n]['keywords']]]
        matches = exact or matches
        if not matches:
            raise ValueError(f'没有匹配“{part}”的原页，请用 list 查找版式')
        if len(matches) != 1:
            choices = '、'.join(f"{n} {INDEX[n]['name']}" for n in matches)
            raise ValueError(f'“{part}”对应多页，请按图文内容指定页号：{choices}')
        result.append(matches[0])
    return result


def _dump(data, out):
    value = json.dumps(data, ensure_ascii=False, indent=2)
    if out is None:
        print(value)
    else:
        out.parent.mkdir(exist_ok=True, parents=True)
        with out.open('x', encoding='utf-8') as f:
            f.write(value+'\n')


def main():
    cli = argparse.ArgumentParser(description=__doc__)
    commands = cli.add_subparsers(dest='command', required=True)
    listing = commands.add_parser('list', help='按图文内容、图位和字宽查找原页')
    listing.add_argument('query', nargs='?', default='', help='例如 技术路线、柱状图、表格')
    listing.add_argument('--images', type=int, help='只显示内容图位数相符的版式，装饰不计')
    listing.add_argument('--width', type=int, help='按与预估文字宽度的接近程度排序')
    listing.add_argument('--plots', type=int, help='指定要在原页容纳的可编辑科研图表数')
    for name in ('inspect','plan','build','sample'):
        p = commands.add_parser(name, help=dict(inspect='查看图位、文字与字号', plan='生成可填写 JSON',
                build='按 JSON 生成新文件', sample='原样抽页比对，不用于正式汇报')[name])
        p.add_argument('--template', type=Path)
        p.add_argument('-o', '--out', type=Path, required=name in ('build','sample'))
        if name == 'build':
            p.add_argument('content', type=Path)
            p.add_argument('--report', type=Path)
        else:
            p.add_argument('pages', help='按内容或页号选页，例如 3,技术路线,三图对照,72，可重复')
            if name == 'plan':
                # Accept the old flag only as a no-op alongside an explicit page selection.
                p.add_argument('--scene', help=argparse.SUPPRESS)
    args = cli.parse_args()
    if args.command == 'list':
        matched = candidates(args.query, args.images, args.width)
        if args.plots is not None:
            if args.plots < 1:
                raise ValueError('--plots 应为正整数')
            matched = [n for n in matched if len(SLOTS.get(n,())) >= args.plots]
        if not matched:
            raise ValueError('没有符合条件的版式，请调整关键词或拆分页内材料。')
        for n in matched:
            row = INDEX[n]
            slots = ','.join(map(str,SLOTS.get(n,())))
            extra = f'  可绘图 #{slots}' if slots else ''
            print(f"{n:02d}  {row['name']}  {len(row['pictures'])} 图  约 {row['width']} 字宽{extra}  "
                  f"{row.get('native', '')}  {row['use']}")
        return
    template = template_path(args.template)
    if args.command in ('build','sample'):
        if args.out.suffix.lower() != '.pptx':
            raise ValueError('输出文件名应以 .pptx 结尾')
        if args.out.exists() or getattr(args, 'report', None) and args.report.exists():
            raise ValueError('目标文件已存在，请指定新文件名以保留原稿')
        args.out.parent.mkdir(parents=True, exist_ok=True)
    if args.command == 'build':
        data = json.loads(args.content.read_text(encoding='utf-8-sig'))
        report = build(template, data, args.content.resolve().parent, args.out)
        for r in report:
            for msg in r['messages']:
                print(f"  第 {r['slide']} 页（P{r['page']}） {msg}")
        if args.report:
            _dump(report, args.report)
        print(f'{len(report)} 页已生成 → {args.out}')
        return
    seq = parse_pages(args.pages)
    deck = TemplatePackage(template)
    palette = template_palette(template)
    if args.command == 'sample':
        for n in seq:
            deck.add_slide(n)
        deck.save(args.out)
        print(f'{len(seq)} 页原版样张 → {args.out}')
        return
    if args.command == 'inspect':
        _dump([read_slots(deck.add_slide(n).root,n) for n in seq], args.out)
    else:
        _dump(dict(title='', slides=[scaffold(deck.add_slide(n).root,n) for n in seq]), args.out)


if __name__ == '__main__':
    try:
        main()
    except (OSError, ValueError, KeyError, TypeError) as exc:
        sys.exit(f'未完成：{exc}')
