"""在运行导出工具前按用途检查当前解释器；不自动安装或更改系统环境。"""
import argparse
from importlib import import_module
from pathlib import Path
import shutil
import sys


TOOLS = {
    'word': [('docx', 'python-docx>=1.2,<2'), ('lxml.etree', 'lxml')],
    'photos': [('PIL.Image', 'Pillow')],
    'diagram': [('matplotlib.backends.backend_agg', 'matplotlib')],
    'preview': [('pdfplumber', 'pdfplumber'), ('pypdfium2', 'pypdfium2'), ('PIL.Image', 'Pillow')],
}


def missing_packages(features):
    packages = dict(item for name in features for item in TOOLS[name])
    missing = []
    for module, package in packages.items():
        try:
            dependency = import_module(module)
            if module == 'docx':
                release = tuple(int(n) for n in dependency.__version__.split('.')[:2])
                if not (1, 2) <= release < (2, 0):
                    missing.append(package)
        except (ImportError, OSError, ValueError, AttributeError) as exc:
            print(f'{module} 不可用：{exc}', file=sys.stderr)
            missing.append(package)
    return missing


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('tools', nargs='*', help='word（默认）、diagram、photos、preview，可多选')
    args = parser.parse_args()
    tools = args.tools or ['word']
    if set(tools) - TOOLS.keys():
        parser.error('用途应为 word、diagram、photos 或 preview')
    print(f'Python {sys.version.split()[0]}：{sys.executable}')
    if sys.version_info < (3, 10):
        parser.exit(2, '请选择 Python 3.10 或更新版本。\n')
    missing = missing_packages(tools)
    if 'preview' in tools:
        binary = shutil.which('soffice') or shutil.which('libreoffice')
        print('预览 PDF 无需 Office。DOCX 另需可用的 Word（Windows）或 LibreOffice。')
        if binary:
            print(f'可尝试 --engine libreoffice：{Path(binary).name}')
    if missing:
        packages = ' '.join(f'"{name}"' for name in missing)
        parser.exit(2, f'在上面的解释器环境中安装后重试：python -m pip install {packages}\n')
    print('所选 Python 依赖可导入：' + '、'.join(tools))


if __name__ == '__main__':
    main()
