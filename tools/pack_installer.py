"""Refresh or verify install.ps1's self-contained add-on bundle."""
import argparse
import base64
import io
from pathlib import Path
import textwrap
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
FILES = ('ExcelDdl.dms', 'native.py', 'postgres.sql', 'vbaProject.bin', 'workbook.py')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--check', action='store_true')
    args = parser.parse_args()
    script = ROOT / 'install.ps1'
    text = script.read_text(encoding='utf-8-sig')
    head, rest = text.split("$payload = @'\n")
    data, tail = rest.split("\n'@", 1)
    source = {}
    for name in FILES:
        contents = (ROOT / 'addon' / name).read_bytes()
        source[name] = contents if name.endswith('.bin') else contents.replace(b'\r\n', b'\n')
    if args.check:
        with ZipFile(io.BytesIO(base64.b64decode(''.join(data.split()), validate=True))) as archive:
            if archive.namelist() != list(FILES) or any(archive.read(n) != v for n,v in source.items()):
                raise SystemExit('Embedded files differ. Run tools/pack_installer.py.')
        print('Installer payload matches all five add-on files.')
        return
    stream = io.BytesIO()
    with ZipFile(stream, 'w') as archive:
        for name, contents in source.items():
            archive.writestr(ZipInfo(name), contents, compress_type=ZIP_DEFLATED, compresslevel=9)
    payload = '\n'.join(textwrap.wrap(base64.b64encode(stream.getvalue()).decode(), 96))
    script.write_bytes((head + "$payload = @'\n" + payload + "\n'@" + tail).encode('utf-8-sig'))


if __name__ == '__main__':
    main()
