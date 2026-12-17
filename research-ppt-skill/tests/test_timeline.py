"""Tests for default full-bleed chapter-linked bottom timeline navigation."""
from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
import shutil
import sys
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree as ET

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE / 'scripts'))

from blueprint import INDEX, build, scaffold, template_path
from blueprint_check import check
from review_deck import review
from template_package import NS, TemplatePackage
from template_slots import ASSETS
from timeline import SLIDE_W_EMU, TIMELINE_PREFIX, is_timeline_shape


def _fill_scaffold(template, page_num, section_prefix, text_overrides=None):
    deck = TemplatePackage(template)
    root = deck.add_slide(page_num).root
    job = scaffold(root, page_num)
    for sid, val in list(job['text'].items()):
        if sid == 90:
            job['text'][sid] = section_prefix
        elif isinstance(val, list):
            job['text'][sid] = [f'示例{i}' if not isinstance(item, dict) else {'runs': ['示例' for _ in item['runs']]}
                                for i, item in enumerate(val, 1)]
        elif isinstance(val, dict):
            job['text'][sid] = {'runs': ['示例' for _ in val['runs']]}
        else:
            job['text'][sid] = '示例标题' if sid == 92 else '示例文本'
    if text_overrides:
        for sid, val in text_overrides.items():
            job['text'][sid] = val
    for sid in list(job.get('images', {})):
        job['images'][sid] = {'file': '@/images/sunlit.jpg', 'fit': 'contain'}
    # Convert JSON keys to str matching written manifests
    job['text'] = {str(k): v for k, v in job['text'].items()}
    if 'images' in job:
        job['images'] = {str(k): v for k, v in job['images'].items()}
    return job


class TimelineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.blue_tpl = template_path()
        cls.green_card_tpl = template_path('bfu-green-card')

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)
        shutil.copy2(ASSETS / 'room-trace.csv', self.dir / 'room-trace.csv')
        self.out = self.dir / 'timeline_test.pptx'

    def _run_build_and_check(self, template, job, _base, out_path):
        spec_path = out_path.with_suffix('.json')
        spec_path.write_text(json.dumps(job, ensure_ascii=False), encoding='utf-8')
        build(template, job, spec_path.parent, out_path)
        with redirect_stdout(StringIO()):
            check(spec_path, out_path, template)
        return out_path

    def test_default_auto_timeline_on_forest_study_blue(self):
        job = json.loads((ASSETS / 'forest-study.json').read_text(encoding='utf-8'))
        self._run_build_and_check(self.blue_tpl, job, ASSETS, self.out)

        deck = TemplatePackage(self.out)
        total = len(job['slides'])
        # Slide 1 (P3 cover), Slide 2 (P5 TOC), Slide 3 (P10 keep_text:[90] -> ch 1), Slide 11 (ending)
        for idx, spec in enumerate(job['slides'], 1):
            root = deck.add_slide(idx).root
            spTree = root.find('p:cSld/p:spTree', NS)
            tl_shapes = [el for el in spTree if is_timeline_shape(el)]
            if spec['page'] <= 5 or spec['page'] >= 71:
                self.assertEqual(tl_shapes, [], f'Slide {idx} (P{spec["page"]}) should skip timeline')
            else:
                self.assertTrue(tl_shapes, f'Slide {idx} (P{spec["page"]}) missing timeline')
                by_name = {el[0].find('p:cNvPr', NS).get('name'): el for el in tl_shapes}
                base_bar = by_name[f'{TIMELINE_PREFIX}TRACK_BASE']
                active_bar = by_name[f'{TIMELINE_PREFIX}TRACK_ACTIVE']
                self.assertEqual(base_bar.find('p:spPr/a:xfrm/a:off', NS).get('x'), '0')
                self.assertEqual(base_bar.find('p:spPr/a:xfrm/a:ext', NS).get('cx'), str(SLIDE_W_EMU))
                self.assertEqual(active_bar.find('p:spPr/a:xfrm/a:off', NS).get('x'), '0')
                self.assertEqual(active_bar.find('p:spPr/a:solidFill/a:srgbClr', NS).get('val'), '164690')

                ch_shapes = [by_name[f'{TIMELINE_PREFIX}CH_{i}'] for i in range(1, 6)]
                bold_flags = [el.find('.//a:rPr', NS).get('b') for el in ch_shapes]
                sizes = [el.find('.//a:rPr', NS).get('sz') for el in ch_shapes]
                self.assertEqual(bold_flags.count('1'), 1)
                self.assertIn('1200', sizes)
                self.assertEqual(sizes.count('900'), 4)
                pg_num = by_name[f'{TIMELINE_PREFIX}PAGE_NUM']
                self.assertEqual(pg_num.findtext('.//a:t', '', NS), f'{idx:02d}/{total:02d}')

        rpt = review(self.out, self.blue_tpl)
        unmatched = [f for f in rpt['findings'] if f['code'] == 'unmatched_layout']
        self.assertEqual(unmatched, [])
        with ZipFile(self.out) as z:
            self.assertIn('ppt/theme/theme2.xml', z.namelist())

    def test_bfu_green_card_palette_and_p19_rotated_arrow(self):
        # P3 cover + P5 TOC + P19 (has 270deg rotated arrow) + P21 (tight footer) + P72 ending
        toc_job = _fill_scaffold(
            self.green_card_tpl,
            5,
            '1.1',
            {52: '研究背景', 58: '研究框架', 64: '数据方法', 70: '实证结果', 77: '结论展望'},
        )
        toc_job['active'] = 1
        p19_job = _fill_scaffold(self.green_card_tpl, 19, '1.1')
        room = json.loads((ASSETS / 'room-curve.json').read_text(encoding='utf-8'))
        p21_job = room['slides'][0]
        p21_job['text']['90'] = '2.1'
        job = {
            'title': '北林绿时间线测试',
            'slides': [
                _fill_scaffold(self.green_card_tpl, 3, ''),
                toc_job,
                p19_job,
                p21_job,
                _fill_scaffold(self.green_card_tpl, 72, ''),
            ],
        }
        self._run_build_and_check(self.green_card_tpl, job, ASSETS, self.out)

        deck = TemplatePackage(self.out)
        # Slide 3 is P19; ensure rotated arrow #32 didn't cause massive upward shift
        s3 = deck.add_slide(3).root
        spTree = s3.find('p:cSld/p:spTree', NS)
        by_name = {el[0].find('p:cNvPr', NS).get('name'): el for el in spTree if is_timeline_shape(el)}
        self.assertEqual(by_name[f'{TIMELINE_PREFIX}TRACK_BASE'].find('p:spPr/a:solidFill/a:srgbClr', NS).get('val'), 'E3EBE6')
        self.assertEqual(by_name[f'{TIMELINE_PREFIX}TRACK_ACTIVE'].find('p:spPr/a:solidFill/a:srgbClr', NS).get('val'), '0B4A30')
        descr = by_name[f'{TIMELINE_PREFIX}TRACK_BASE'][0].find('p:cNvPr', NS).get('descr', '')
        self.assertIn('shift_emu=', descr)
        shift_emu = int(descr.split('shift_emu=')[1].split(';')[0])
        self.assertLessEqual(shift_emu, int(0.10 * 914400))

        # Check P21 (Slide 4) preserves theme2.xml
        with ZipFile(self.out) as z:
            self.assertIn('ppt/theme/theme2.xml', z.namelist())
            ct = z.read('[Content_Types].xml').decode('utf-8')
            self.assertIn('theme2.xml', ct)

    def test_disable_timeline_flag(self):
        job = json.loads((ASSETS / 'forest-study.json').read_text(encoding='utf-8'))
        job['timeline'] = False
        self._run_build_and_check(self.blue_tpl, job, ASSETS, self.out)
        deck = TemplatePackage(self.out)
        for idx in range(1, len(job['slides']) + 1):
            spTree = deck.add_slide(idx).root.find('p:cSld/p:spTree', NS)
            self.assertFalse(any(is_timeline_shape(el) for el in spTree))

    def test_explicit_chapters_and_per_slide_override(self):
        room = json.loads((ASSETS / 'room-curve.json').read_text(encoding='utf-8'))
        s1 = dict(room['slides'][0], chapter=1)
        s2 = dict(room['slides'][1], chapter=2)
        job = {
            'title': '自定义章节',
            'timeline': {'chapters': ['启动观测', '误差分解', '总结建议'], 'show_page_number': False},
            'slides': [s1, s2],
        }
        self._run_build_and_check(self.blue_tpl, job, ASSETS, self.out)
        deck = TemplatePackage(self.out)
        s2_tree = deck.add_slide(2).root.find('p:cSld/p:spTree', NS)
        names = [el[0].find('p:cNvPr', NS).get('name') for el in s2_tree if is_timeline_shape(el)]
        self.assertIn(f'{TIMELINE_PREFIX}CH_3', names)
        self.assertNotIn(f'{TIMELINE_PREFIX}PAGE_NUM', names)
        ch2 = next(el for el in s2_tree if is_timeline_shape(el) and el[0].find('p:cNvPr', NS).get('name') == f'{TIMELINE_PREFIX}CH_2')
        self.assertEqual(ch2.findtext('.//a:t', '', NS), '● 02 误差分解')

    def test_single_chapter_micro_deck_skips_auto_timeline(self):
        job = json.loads((ASSETS / 'room-curve.json').read_text(encoding='utf-8'))
        self._run_build_and_check(self.blue_tpl, job, ASSETS, self.out)
        deck = TemplatePackage(self.out)
        for idx in range(1, len(job['slides']) + 1):
            spTree = deck.add_slide(idx).root.find('p:cSld/p:spTree', NS)
            self.assertFalse(any(is_timeline_shape(el) for el in spTree))


if __name__ == '__main__':
    unittest.main()
