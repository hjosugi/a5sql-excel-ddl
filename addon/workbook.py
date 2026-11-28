"""Add editable PostgreSQL metadata and the generic VBA project to an A5 workbook."""
import argparse
import json
import os
from pathlib import Path
import posixpath
import re
import sys
import tempfile
from dataclasses import dataclass
from urllib.parse import quote, unquote
from xml.dom import minidom
from xml.etree import ElementTree as ET
from zipfile import ZipFile, ZIP_DEFLATED
if __name__ == '__main__' and sys.flags.isolated:
    # Windows embeddable Python omits the script directory from sys.path.
    sys.path.insert(0, str(Path(__file__).resolve().parent))
import native

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
XML = "http://www.w3.org/XML/1998/namespace"
VBA_REL = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
MACRO_TYPE = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
COLUMNS = ("No.", "論理名", "物理名", "データ型", "Not Null", "デフォルト", "備考",
           "照合順序 (SQL)", "生成属性 (SQL)", "DBコメント", "NOT NULL 制約名")
OBJECTS = ("種別", "名前", "定義 (SQL)", "スキーマ名", "所有列", "DBコメント")
NATIVE_COLS = ("No.", "論理名", "物理名", "データ型・列定義 (SQL)", "列属性 (SQL)", "", "備考")
NATIVE_OBJS = ("種別", "名前・命令", "定義・オプション (SQL)", "カタログ・SQLモード", "スキーマ修飾")


def sheet_text(element):
    if element is None:
        return ""
    value = ''.join(t.text or '' for t in element.findall(f'{{{S}}}t') +
                    element.findall(f'{{{S}}}r/{{{S}}}t'))
    return re.sub(r'_x([0-9A-Fa-f]{4})_', lambda m: chr(int(m[1], 16)), value)


@dataclass
class Detail:
    title: str
    part: str
    schema: str
    table: str
    start: int
    labels: dict
    engine: str
    product: str
    object_names: tuple


def details(book):
    wb = ET.fromstring(book.read('xl/workbook.xml'))
    rels = ET.fromstring(book.read('xl/_rels/workbook.xml.rels'))
    paths = {r.get('Id'): r.get('Target') for r in rels if r.get('Type') == R + '/worksheet'}
    strings = []
    if 'xl/sharedStrings.xml' in book.namelist():
        strings = [sheet_text(si) for si in ET.fromstring(book.read('xl/sharedStrings.xml'))]
    found, seen = [], set()
    for sheet in wb.findall(f'.//{{{S}}}sheet'):
        target = paths.get(sheet.get(f'{{{R}}}id'))
        if not target:
            continue
        part = posixpath.normpath(posixpath.join('xl', target)).lstrip('/')
        title = sheet.get('name')
        rows = {}
        for row in ET.fromstring(book.read(part)).iter(f'{{{S}}}row'):
            values = {}
            for c in row.findall(f'{{{S}}}c'):
                v = c.findtext(f'{{{S}}}v', '')
                if c.get('t') == 's':
                    v = strings[int(v)]
                elif c.get('t') == 'inlineStr':
                    v = sheet_text(c.find(f'{{{S}}}is'))
                values[re.sub('[0-9]+$', '', c.get('r'))] = v
            rows[int(row.get('r'))] = values
        if rows.get(1, {}).get('A') != 'テーブル情報':
            if rows.get(1, {}).get('A') == 'エンティティ情報' or any(
                    row.get('A') == 'カラム情報' for row in rows.values()):
                raise ValueError(f'{title}: DB から出力した「テーブル情報」シートが必要です')
            continue
        start = next((n for n, row in rows.items() if row.get('A') == 'カラム情報'), 0)
        header = rows.get(start + 1, {})
        if not start or header.get('C') != '物理名' or header.get('D') != 'データ型':
            raise ValueError(f'{title}: 標準のカラム見出しを確認してください')
        meta = {v['B']: v.get('C', '') for n, v in rows.items() if n < start and v.get('B')}
        schema, table = meta.get('スキーマ名', ''), meta.get('物理テーブル名')
        product = next((v.get('F','') for n,v in rows.items() if n < start and v.get('E') == 'RDBMS'), '')
        engine = native.family(product)
        if not table or (schema, table) in seen or (engine == 'postgres' and not schema):
            raise ValueError(f'{title}: スキーマ名・物理テーブル名を確認してください')
        labels = {}
        for n, v in sorted(rows.items()):
            if n <= start + 1:
                continue
            if v.get('A') and not v['A'].isdigit():
                break
            if v.get('C') or v.get('D'):
                if not v.get('A') or not v.get('C') or v['C'] in labels:
                    raise ValueError(f'{title} 行 {n}: カラムの番号・物理名を確認してください')
                labels[v['C']] = (v.get('B', ''), v.get('G', ''))
        seen.add((schema, table))
        section, object_names = '', []
        for n, v in sorted(rows.items()):
            if n <= start:
                continue
            number = v.get('A','')
            if number and not number.isdigit():
                if number != 'No.':
                    section = number
            elif number and v.get('B'):
                if section == 'インデックス情報' and not v.get('E') and not v['B'].lower().startswith('sqlite_autoindex_'):
                    object_names.append(v['B'])
                elif section == '外部キー情報':
                    object_names.append(v['B'])
        found.append(Detail(title, part, schema, table, start, labels, engine, product, tuple(object_names)))
    if not found:
        raise ValueError('A5 のテーブル情報シートが見つかりません')
    if len({(t.engine, t.product if t.engine == 'other' else '') for t in found}) != 1:
        raise ValueError('製品が異なるテーブルは接続元ごとに別の定義書へ出力してください')
    return found


def elements(parent, local):
    return [c for c in parent.childNodes if c.nodeType == c.ELEMENT_NODE and c.localName == local]


def element(doc, parent, name, attrs=None):
    node = doc.createElementNS(parent.namespaceURI, (parent.prefix + ':' if parent.prefix else '') + name)
    for key, value in (attrs or {}).items():
        node.setAttribute(key, str(value))
    parent.appendChild(node)
    return node


def remove(node):
    node.parentNode.removeChild(node)


def widen_columns(doc, root, sheet_data):
    groups = elements(root, 'cols')
    group = groups[0] if groups else element(doc, root, 'cols')
    if not groups:
        root.insertBefore(group, sheet_data)
    for i, width in enumerate((16, 22, 36, 35, 28, 27, 24, 25, 40, 34, 28), 1):
        spans = elements(group, 'col')
        span = next((s for s in spans if int(s.getAttribute('min')) <= i <= int(s.getAttribute('max'))), None)
        if span is None:
            span = element(doc, group, 'col', {'min': i, 'max': i})
            following = next((s for s in spans if int(s.getAttribute('min')) > i), None)
            if following:
                group.insertBefore(span, following)
        if int(span.getAttribute('max')) > i:
            rest = span.cloneNode(False)
            rest.setAttribute('min', str(i + 1))
            group.insertBefore(rest, span.nextSibling)
            span.setAttribute('max', str(i))
        span.setAttribute('width', str(max(width, float(span.getAttribute('width') or 0))))
        span.setAttribute('customWidth', '1')


def rewrite_sheet(data, spec, snapshot):
    if snapshot.get('problems'):
        raise ValueError(f"{spec.title}: 復元に未対応の定義: {', '.join(snapshot['problems'])}")
    cols = snapshot.get('columns')
    if cols is not None and (not cols or list(spec.labels) != [c['name'] for c in cols]):
        raise ValueError(f'{spec.title}: 元DBと定義書の列名または順序が異なります。定義書を再出力してください')
    doc = minidom.parseString(data)
    root = doc.documentElement
    sheet_data, = elements(root, 'sheetData')
    widen_columns(doc, root, sheet_data)
    styles = {}
    for row in elements(sheet_data, 'row'):
        n = int(row.getAttribute('r'))
        if spec.start <= n <= spec.start + 2:
            styles[n - spec.start] = {c.getAttribute('r').rstrip('0123456789'): c.getAttribute('s')
                                      for c in elements(row, 'c')}
        if n >= spec.start:
            remove(row)
    # Only the technical grid is replaced. A5 merges section titles and index columns.
    for group in elements(root, 'mergeCells'):
        for merge in elements(group, 'mergeCell'):
            if int(re.search(r'(\d+)$', merge.getAttribute('ref')).group(1)) >= spec.start:
                remove(merge)
        count = len(elements(group, 'mergeCell'))
        if count:
            group.setAttribute('count', str(count))
        else:
            remove(group)
    for group in elements(root, 'hyperlinks'):
        for link in elements(group, 'hyperlink'):
            if int(re.search(r'(\d+)$', link.getAttribute('ref')).group(1)) >= spec.start:
                remove(link)
        if not elements(group, 'hyperlink'):
            remove(group)

    row_num = spec.start

    def append(values, style_row=2):
        nonlocal row_num
        if row_num > 1048576:
            raise ValueError(f'{spec.title}: Excel の最大行数を超えました')
        row = element(doc, sheet_data, 'row', {'r': row_num})
        for i, value in enumerate(values):
            col = chr(65 + i)
            style = styles.get(style_row, {}).get(col) or styles.get(style_row, {}).get('G')
            cell = element(doc, row, 'c', {'r': f'{col}{row_num}'})
            if style:
                cell.setAttribute('s', style)
            if value is None or value == '':
                continue
            value = str(value)
            if len(value.encode('utf-16-le')) // 2 > 32767 or re.search(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', value):
                raise ValueError(f'{spec.title}!{col}{row_num}: Excel に格納できない値です')
            cell.setAttribute('t', 'inlineStr')
            txt = element(doc, element(doc, cell, 'is'), 't')
            txt.setAttributeNS(XML, 'xml:space', 'preserve')
            # Excel reserves _xHHHH_ in strings. Escape a literal occurrence.
            encoded = re.sub(r'_(?=x[0-9a-fA-F]{4}_)', '_x005F_', value).replace('\r', '_x000D_')
            txt.appendChild(doc.createTextNode(encoded))
        row_num += 1

    if cols is None:
        append(['カラム情報 / A5DDL Native'], 0)
        append(NATIVE_COLS, 1)
        for n, (name, typ, attrs) in enumerate(snapshot['native_columns'], 1):
            logical, remarks = spec.labels[name]
            append([n, logical, name, typ, attrs, '', remarks])
        append(['オブジェクト情報 / A5DDL'], 0)
        append(NATIVE_OBJS, 1)
        for row in snapshot['native_objects']:
            append(row)
    else:
        append(['カラム情報 / A5DDL'], 0)
        append(COLUMNS, 1)
        for n, c in enumerate(cols, 1):
            logical, remarks = spec.labels[c['name']]
            flag = 'Yes' if c['required'] else ''
            append([n, logical, c['name'], c['type'], flag, c['default_sql'], remarks, c['collation'],
                    c['generated'], c['comment'], c['nn_name']])
        append(['オブジェクト情報 / A5DDL'], 0)
        append(OBJECTS, 1)
        append(['SEARCH PATH', '', snapshot['search_path'] or 'pg_catalog'])
        for obj in snapshot['objects']:
            append([obj[key] for key in ('kind', 'name', 'definition', 'schema_name', 'owner_column', 'comment')])
    for dim in elements(root, 'dimension'):
        dim.setAttribute('ref', f'A1:K{row_num - 1}')
    return doc.toxml(encoding='UTF-8')


def attach(source, output, snapshots, project):
    if output.suffix.lower() != '.xlsm' or source.suffix.lower() != '.xlsx':
        raise ValueError('入力は .xlsx、出力は .xlsm を指定してください')
    if output.exists():
        raise FileExistsError(output)
    with ZipFile(source) as book:
        tables = details(book)
        by_name = {(s['schema'], s['name']): s for s in snapshots}
        if len(by_name) != len(snapshots) or set(by_name) != {(t.schema, t.table) for t in tables}:
            raise ValueError('定義書とデータベースの対象テーブルが一致しません')
        if any('vbaproject' in name.lower() or name.startswith('_xmlsignatures/') for name in book.namelist()):
            raise ValueError('入力にはマクロ・署名のない A5 の .xlsx を指定してください')
        changes = {t.part: rewrite_sheet(book.read(t.part), t, by_name[t.schema, t.table]) for t in tables}
        rel_name = 'xl/_rels/workbook.xml.rels'
        rels = minidom.parseString(book.read(rel_name))
        for item in elements(rels.documentElement, 'Relationship'):
            if item.getAttribute('Type') == R + '/calcChain':
                remove(item)
        ids = {e.getAttribute('Id') for e in elements(rels.documentElement, 'Relationship')}
        rid = 'rIdA5DDL'
        while rid in ids:
            rid += '_'
        element(rels, rels.documentElement, 'Relationship', {'Id': rid, 'Type': VBA_REL, 'Target': 'vbaProject.bin'})
        changes[rel_name] = rels.toxml(encoding='UTF-8')
        types = minidom.parseString(book.read('[Content_Types].xml'))
        for item in elements(types.documentElement, 'Override'):
            if item.getAttribute('PartName') == '/xl/workbook.xml':
                item.setAttribute('ContentType', MACRO_TYPE)
            if item.getAttribute('PartName') == '/xl/calcChain.xml':
                remove(item)
        element(types, types.documentElement, 'Override', {
            'PartName': '/xl/vbaProject.bin', 'ContentType': 'application/vnd.ms-office.vbaProject'})
        changes['[Content_Types].xml'] = types.toxml(encoding='UTF-8')
        # Excel identifies the workbook document module by code name.
        wb = minidom.parseString(book.read('xl/workbook.xml'))
        props = elements(wb.documentElement, 'workbookPr')
        if props:
            props[0].setAttribute('codeName', 'ThisWorkbook')
        else:
            node = element(wb, wb.documentElement, 'workbookPr', {'codeName': 'ThisWorkbook'})
            later = [n for n in wb.documentElement.childNodes if n.nodeType == n.ELEMENT_NODE
                     and n.localName not in ('fileVersion', 'fileSharing', 'workbookPr')]
            if later:
                wb.documentElement.insertBefore(node, later[0])
        changes['xl/workbook.xml'] = wb.toxml(encoding='UTF-8')
        # Bind the packaged Sheet1 document module even when the A5 workbook
        # originally began with a nonsequential code name such as Sheet47.
        sheet_targets = {r.getAttribute('Id'): r.getAttribute('Target')
                         for r in elements(rels.documentElement, 'Relationship')
                         if r.getAttribute('Type') == R + '/worksheet'}
        number = 0
        for sheet in wb.getElementsByTagNameNS(S, 'sheet'):
            target = sheet_targets.get(sheet.getAttributeNS(R, 'id'))
            if target:
                number += 1
                part = posixpath.normpath(posixpath.join('xl', target)).lstrip('/')
                page = minidom.parseString(changes[part] if part in changes else book.read(part))
                root = page.documentElement
                props = elements(root, 'sheetPr')
                node = props[0] if props else element(page, root, 'sheetPr')
                if not props:
                    root.insertBefore(node, root.firstChild)
                node.setAttribute('codeName', f'Sheet{number}')
                changes[part] = page.toxml(encoding='UTF-8')
        binary = project.read_bytes()
        if binary[:8] != bytes.fromhex('d0cf11e0a1b11ae1'):
            raise ValueError('VBA プロジェクトが壊れています')
        fd, temp = tempfile.mkstemp(suffix='.xlsm', dir=output.parent)
        os.close(fd)
        try:
            with ZipFile(temp, 'w', ZIP_DEFLATED) as out:
                for name in book.namelist():
                    if name != 'xl/calcChain.xml':
                        out.writestr(name, changes[name] if name in changes else book.read(name))
                out.writestr('xl/vbaProject.bin', binary)
            if os.name == 'nt':
                os.rename(temp, output)  # Windows fails if another process created the destination.
            else:
                os.link(temp, output)
        finally:
            Path(temp).unlink(missing_ok=True)


def native_snapshot(table, work, index):
    override = work / f'{index}.override.sql'
    mode_file = work / 'sql-mode.txt'
    mode = mode_file.read_text(encoding='utf-8-sig').strip() if mode_file.exists() else ''
    if table.engine == 'mysql' and {'NO_TABLE_OPTIONS','NO_FIELD_OPTIONS','NO_KEY_OPTIONS'} & set(mode.split(',')):
        raise ValueError('現在の sql_mode は SHOW CREATE TABLE の定義を省略します')
    reason = work / f'{index}.reason.txt'
    if reason.exists() and not override.exists():
        raise ValueError(reason.read_text(encoding='utf-8-sig'))
    source = override if override.exists() else work / f'{index}.create.sql'
    extras = [] if override.exists() else [
        (p.name.split('.')[2], p.read_text(encoding='utf-8-sig')) for p in sorted(work.glob(f'{index}.extra.*.sql'))]
    text = source.read_text(encoding='utf-8-sig')
    snapshot = native.decompose(table, text, extras, mode)
    if table.engine != 'sqlite':
        names = {n for st in [text, *(s for _,s in extras)] for n in native.declared_names(st, table.engine, mode)}
        extra_names = work / f'{index}.names.txt'
        expected = list(table.object_names)
        if extra_names.exists():
            expected.extend(unquote(n) for n in extra_names.read_text(encoding='utf-8-sig').splitlines() if n)
        missing = sorted({n for n in expected if n.casefold() not in names})
        if missing:
            raise ValueError('原本 DDL に定義書の索引・外部キーが見つかりません: ' + ', '.join(missing))
    return snapshot


def main(argv=None):
    parser = argparse.ArgumentParser()
    parser.add_argument('mode', choices=('list', 'check', 'attach'))
    parser.add_argument('source', type=Path)
    parser.add_argument('work', type=Path)
    parser.add_argument('output', type=Path, nargs='?')
    args = parser.parse_args(argv)
    try:
        with ZipFile(args.source) as book:
            tables = details(book)
        if args.mode == 'list':
            (args.work / 'tables.json').write_text(json.dumps(
                [{'schema_name': t.schema, 'table_name': t.table} for t in tables]), encoding='ascii')
            manifest = [tables[0].engine] + [f'{i}\t{quote(t.schema, safe="")}\t{quote(t.table, safe="")}'
                                            for i,t in enumerate(tables)]
            (args.work/'manifest.txt').write_text('\n'.join(manifest), encoding='ascii')
        elif args.mode == 'check':
            errors = []
            for i, table in enumerate(tables):
                try:
                    native_snapshot(table, args.work, i)
                except (OSError, ValueError) as exc:
                    errors.append(f'{i}\t{quote(table.title + ": " + str(exc), safe="")}')
            (args.work/'issues.txt').write_text('\n'.join(errors) + '\n', encoding='ascii')
        else:
            if not args.output:
                parser.error('attach requires an output file')
            if tables[0].engine == 'postgres':
                lines = (args.work / 'catalog.jsonl').read_text(encoding='utf-8-sig').split('\n')
                records = [json.loads(line) for line in lines if line.strip()]
            else:
                records = [native_snapshot(t, args.work, i) for i,t in enumerate(tables)]
            attach(args.source, args.output, records, Path(__file__).with_name('vbaProject.bin'))
    except Exception as exc:
        (args.work / 'error.txt').write_text(str(exc), encoding='utf-8-sig')
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
