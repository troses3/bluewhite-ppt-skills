"""Offline template integration tests.

Use the bundled assets/学术风ppt模板-蓝色.pptx or set PPT_BLUE_TEMPLATE to
another copy of the original document.
"""
from io import BytesIO
import os
from pathlib import Path
import posixpath
import sys
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree as ET

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE / 'scripts'))
from template_package import TemplatePackage, NS, R

TEMPLATE = Path(os.getenv('PPT_BLUE_TEMPLATE') or os.getenv('BLUEWHITE_TEMPLATE') or BASE / 'assets' / '学术风ppt模板-蓝色.pptx')
MASTER = 'ppt/slideMasters/slideMaster1.xml'


def read(z, part):
    return ET.fromstring(z.read(part))


def links(z, part):
    parent, file = posixpath.split(part)
    rels = read(z, posixpath.join(parent, '_rels', file + '.rels'))
    return {r.get('Id'): posixpath.normpath(posixpath.join(parent, r.get('Target'))) for r in rels}


def chart_data(n, count, offset):
    return {'categories': [f'类别{i}' for i in range(count)],
            'series': [{'name': f'系列{j}', 'values': [offset + j + i / 2 for i in range(count)]}
                       for j in range(n)]}


@unittest.skipUnless(TEMPLATE.is_file(), '需要本地学术蓝参考模板，或设置 BLUEWHITE_TEMPLATE')
class PackageTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / '汇报.pptx'
        self.deck = TemplatePackage(TEMPLATE)

    def save(self):
        self.deck.save(self.path)
        z = ZipFile(self.path)
        self.addCleanup(z.close)
        # Validate the entire OPC graph, including duplicate slides and notes.
        files = set(z.namelist())
        self.assertEqual(len(files), len(z.namelist()))
        self.assertFalse(any(s.startswith(('docProps/', 'ppt/tags/')) for s in files))
        ct = read(z, '[Content_Types].xml')
        overrides = {e.get('PartName')[1:] for e in ct if e.get('PartName')}
        defaults = {e.get('Extension') for e in ct if e.get('Extension')}
        self.assertFalse(overrides - files)
        for name in files.difference(overrides):
            self.assertIn(name.rsplit('.', 1)[-1], defaults)
        reached = {'[Content_Types].xml'}
        todo = ['']
        while todo:
            name = todo.pop()
            parent, file = posixpath.split(name)
            rels = posixpath.join(parent, '_rels', file + '.rels')
            if rels not in files:
                continue
            reached.add(rels)
            for target in links(z, name).values():
                if target not in reached:
                    reached.add(target)
                    todo.append(target)
        self.assertEqual(reached, files)
        return z

    def test_full_deck_preserves_slide_trees_and_shared_artwork(self):
        for n in range(1, 74):
            self.deck.add_slide(n)
        z = self.save()
        with ZipFile(TEMPLATE) as src:
            for n in range(1, 74):
                part = f'ppt/slides/slide{n}.xml'
                expected = read(src, part)
                # The reference contains private third-party editor tags.
                for item in expected.findall('.//p:custDataLst', NS):
                    item.getparent().remove(item)
                self.assertEqual(ET.tostring(read(z, part), method='c14n'),
                                 ET.tostring(expected, method='c14n'), part)
            for name in src.namelist():
                if name.startswith(('ppt/media/', 'ppt/charts/', 'ppt/embeddings/', 'ppt/slideMasters/',
                                    'ppt/slideLayouts/', 'ppt/theme/')) and not name.endswith('.rels'):
                    self.assertEqual(src.read(name), z.read(name), name)

    def test_order_repetition_and_notes(self):
        first = self.deck.add_slide(10)
        self.deck.add_slide(5)
        second = self.deck.add_slide(10)
        first.root.find('.//a:t', NS).text = '只改本页'
        first.set_notes('第一段\n第二段')
        self.assertNotEqual(second.root.findtext('.//a:t', namespaces=NS), '只改本页')
        z = self.save()
        pres = read(z, 'ppt/presentation.xml')
        rels = links(z, 'ppt/presentation.xml')
        self.assertEqual([rels[n.get(f'{{{R}}}id')] for n in pres.find('p:sldIdLst', NS)],
                         [f'ppt/slides/slide{n}.xml' for n in range(1, 4)])
        self.assertEqual(read(z, 'ppt/slides/slide1.xml').findtext('.//a:t', namespaces=NS), '只改本页')
        self.assertNotIn('只改本页', read(z, 'ppt/slides/slide3.xml').xpath('.//a:t/text()', namespaces=NS))
        self.assertEqual(read(z, 'ppt/notesSlides/notesSlide1.xml').xpath('.//a:t/text()', namespaces=NS),
                         ['第一段', '第二段'])
        self.assertNotIn('ppt/notesSlides/notesSlide3.xml', z.namelist())

    def test_private_image_relationship_and_removed_logo(self):
        p = self.deck.add_slide(1)  # two shapes refer to the same original picture
        self.deck.set_logo(None)
        with ZipFile(TEMPLATE) as src:
            blob = src.read('ppt/media/image34.png')
            unused = src.read('ppt/media/image33.jpeg')
        first, sibling, last = p.root.findall('.//a:blip', NS)
        key = f'{{{R}}}embed'
        self.assertEqual(first.get(key), sibling.get(key))
        first.set(key, p.replace_image(first.get(key), blob, 'png'))
        last.set(key, p.replace_image(None, blob, 'png'))
        p.replace_image(None, unused, 'jpg')  # intentionally not attached to XML
        z = self.save()
        rels = links(z, 'ppt/slides/slide1.xml')
        self.assertEqual(rels[first.get(key)], rels[last.get(key)])
        self.assertEqual(z.read(rels[first.get(key)]), blob)
        self.assertEqual(rels[sibling.get(key)], 'ppt/media/image2.png')
        self.assertFalse(read(z, MASTER).findall('.//p:pic', NS))
        self.assertNotIn('ppt/media/image1.png', z.namelist())
        self.assertNotIn('ppt/media/image3.jpeg', z.namelist())
        self.assertFalse(any(z.read(n) == unused for n in z.namelist() if n.startswith('ppt/media/')))

    def test_logo_contains_original_proportions(self):
        self.deck.add_slide(10)
        with ZipFile(TEMPLATE) as src:
            self.deck.set_logo(src.read('ppt/media/image177.jpeg'), 'jpg')
        z = self.save()
        logo = read(z, MASTER).find('.//p:pic', NS)
        extent = logo.find('p:spPr/a:xfrm/a:ext', NS)
        self.assertAlmostEqual(int(extent.get('cx')) / int(extent.get('cy')), 667 / 500, places=4)
        self.assertIsNone(logo.find('.//a:srcRect', NS))
        self.assertIsNone(logo.find('.//a:duotone', NS))
        self.assertNotIn('ppt/media/image1.png', z.namelist())

    def test_original_chart_structure_and_independent_workbooks(self):
        pages = [(44, [5], 3, 12), (48, [8], 1, 9), (68, [75, 77, 79], 1, 2), (68, [75, 77, 79], 1, 2)]
        for index, (number, ids, n, count) in enumerate(pages):
            slide = self.deck.add_slide(number)
            for shape_id in ids:
                slide.set_chart(shape_id, chart_data(n, count, shape_id + index))
        z = self.save()
        seen = set()
        for index, (_, ids, n, count) in enumerate(pages):
            part = f'ppt/slides/slide{index + 1}.xml'
            for shape_id in ids:
                frame, = read(z, part).xpath(f'.//p:graphicFrame[p:nvGraphicFramePr/p:cNvPr/@id="{shape_id}"]',
                                             namespaces=NS)
                chart = links(z, part)[frame.find('.//c:chart', NS).get(f'{{{R}}}id')]
                expected = chart_data(n, count, shape_id + index)
                workbook, = [w for w in links(z, chart).values() if w.endswith('.xlsx')]
                self.assertNotIn(workbook, seen)
                seen.add(workbook)
                with ZipFile(BytesIO(z.read(workbook))) as book:
                    strings = read(book, 'xl/sharedStrings.xml').xpath('//*[local-name()="t"]/text()')
                    sheet = read(book, 'xl/worksheets/sheet1.xml')
                    rows = sheet.findall('{*}sheetData/{*}row')
                    self.assertEqual(len(rows), count + 1)
                    self.assertEqual([strings[int(row[0][0].text)] for row in rows[1:]], expected['categories'])
                    series = read(z, chart).findall('.//c:ser', NS)
                    self.assertEqual(len(series), n)
                    for j, ser in enumerate(series):
                        values = expected['series'][j]['values']
                        self.assertEqual([float(row[j+1][0].text) for row in rows[1:]], values)
                        self.assertEqual([float(pt.text) for pt in ser.findall('c:val//c:v', NS)], values)
                        self.assertEqual(strings[int(rows[0][j+1][0].text)], expected['series'][j]['name'])

    def test_notes_master_owns_separate_theme(self):
        page = self.deck.add_slide(10)
        page.set_notes('备注')
        z = self.save()
        theme = links(z, 'ppt/notesMasters/notesMaster1.xml')
        self.assertEqual(list(theme.values()), ['ppt/theme/theme2.xml'])
        self.assertIn('ppt/theme/theme2.xml', z.namelist())
        self.assertNotEqual(list(theme.values()), list(links(z, MASTER).values())[-2:-1])

    def test_rejects_invalid_index_chart_and_overwrite(self):
        for invalid in (0, -1, True, 74):
            with self.assertRaises(ValueError):
                self.deck.add_slide(invalid)
        page = self.deck.add_slide(44)
        invalid = chart_data(3, 12, 1)
        invalid['series'][0]['values'][4] = float('nan')
        for data in (chart_data(2, 12, 1), chart_data(3, 11, 1), invalid):
            with self.assertRaises(ValueError):
                page.set_chart(5, data)
        with self.assertRaises(ValueError):
            page.set_chart(99, chart_data(3, 12, 1))
        with self.assertRaises(ValueError):
            self.deck.save(TEMPLATE)


if __name__ == '__main__':
    unittest.main()
