"""打包独立科研技能。公开包只收录清单中的文件和仓库内校验通过的 73 页原模板。"""
import argparse
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

from blueprint import FILENAME, template_path

ROOT = Path(__file__).resolve().parents[1]
PREFIX = 'research-ppt-skill/'
FILES = [
    'SKILL.md', 'README.md', 'INSTALL.md', 'LICENSE', '73页版式选择器.html', 'requirements.txt', 'agents/openai.yaml',
    'assets/blueprint-pages.json', 'assets/blueprint-gallery.html', 'assets/forest-study.json',
    'assets/reading-practice.json', 'assets/shading-defense.json', 'assets/fonts/fonts.conf',
    'references/blueprint-pages.md', 'references/blueprint-input.md', 'references/research-plots.md',
    'assets/room-curve.json', 'assets/room-trace.csv',
    *[f'assets/images/{name}.jpg' for name in ('sunlit', 'shaded', 'louvers')],
    *[f'scripts/{name}.py' for name in ('blueprint', 'blueprint_check', 'blueprint_gallery',
       'template_package', 'template_slots', 'timeline', 'render', 'notes_docx', 'paperfig', 'verify_delivery',
       'plot_data','native_plots', 'review_deck', 'finish')],
    # 提供无需模板即可运行的七页旧版示例和它直接依赖的文件。
    'assets/starter-minimal.json', 'assets/images/forecast.png', 'assets/images/dispatch.png',
    *[f'scripts/{name}.py' for name in ('prep_figs', 'dense_deck', 'info_style', 'styled_deck',
       'layouts', 'theme', 'omml', 'textfit', 'lint', 'insert_image')],
]


def pack(out, template=None, *, public=False):
    if public and template is not None:
        raise ValueError('公开包固定使用仓库内的 73 页原模板。')
    if out.exists():
        raise ValueError('同名文件已存在，请指定新文件名。')
    # 公开包不从外部环境变量或当前工作目录取文件。
    bundled = ROOT / 'assets' / FILENAME
    if public and bundled.resolve() != bundled:
        raise ValueError('公开包的原模板不能是符号链接。')
    source = template_path(bundled if public else template)
    for name in FILES:
        path = ROOT / name
        if not path.is_file() or path.resolve() != path:
            raise ValueError(f'缺少文件或路径指向其他位置：{name}')
    out.parent.mkdir(exist_ok=True, parents=True)
    with ZipFile(out, 'x', compression=ZIP_DEFLATED) as archive:
        for name in FILES:
            if name == 'README.md':
                text = (ROOT / name).read_text(encoding='utf-8').split('## 旧工程')[0]
                archive.writestr(PREFIX + name, text.rstrip() + '\n')
            else:
                archive.write(ROOT / name, PREFIX + name)
        archive.write(source, PREFIX + 'assets/' + FILENAME, compress_type=ZIP_STORED)
    with ZipFile(out) as archive:
        if archive.testzip():
            raise ValueError('压缩包校验失败')
    label = '公开包，含 73 页原模板' if public else '本地包，含 73 页原模板'
    print(f'{label} → {out}')


if __name__ == '__main__':
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument('-o', '--out', type=Path, required=True)
    mode = cli.add_mutually_exclusive_group()
    mode.add_argument('--public', action='store_true', help='随包提供仓库内的 73 页原模板')
    mode.add_argument('--template', type=Path, help='将指定的原件加入本地包')
    args = cli.parse_args()
    pack(args.out, args.template, public=args.public)
