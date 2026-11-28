"""Turn a provider's CREATE TABLE into editable rows without translating its SQL dialect."""
from dataclasses import dataclass
import re


def family(product):
    name = product.lower()
    for key, words in (
        ('postgres', ('postgres',)), ('mysql', ('mysql', 'mariadb')),
        ('sqlite', ('sqlite',)), ('oracle', ('oracle',)),
        ('sqlserver', ('sql server', 'sqlserver', 'sql azure')),
        ('db2', ('db2', 'db/2')), ('firebird', ('firebird', 'interbase')),
        ('access', ('access', 'jet', 'ace.oledb'))):
        if any(word in name for word in words):
            return key
    return 'other'


@dataclass(frozen=True)
class Token:
    text: str
    start: int
    end: int
    kind: str

    @property
    def word(self):
        return self.text.upper() if self.kind == 'word' else ''

    @property
    def name(self):
        if self.kind == 'word':
            return self.text
        if self.kind == 'ident':
            end = ']' if self.text[0] == '[' else self.text[0]
            return self.text[1:-1].replace(end + end, end)
        return None


def tokens(sql, engine, mode=''):
    i, size = 0, len(sql)
    backslashes = engine == 'mysql' and 'NO_BACKSLASH_ESCAPES' not in mode.upper().split(',')
    while i < size:
        start, char = i, sql[i]
        if char.isspace():
            i += 1
            continue
        if sql.startswith('--', i) or (engine == 'mysql' and char == '#'):
            end = sql.find('\n', i)
            i = size if end == -1 else end + 1
            continue
        if sql.startswith('/*', i):
            level, i = 1, i + 2
            while level and i < size:
                if sql.startswith('*/', i):
                    level, i = level - 1, i + 2
                elif engine in ('postgres', 'sqlserver') and sql.startswith('/*', i):
                    level, i = level + 1, i + 2
                else:
                    i += 1
            if level:
                raise ValueError('閉じていない SQL コメントがあります')
            continue
        if engine == 'oracle' and sql[i:i+2].upper() == "Q'" and i+2 < size:
            opener = sql[i+2]
            closer = {'[': ']', '{': '}', '(': ')', '<': '>'}.get(opener, opener)
            end = sql.find(closer + "'", i+3)
            if end < 0:
                raise ValueError('Oracle の文字列が閉じていません')
            i, kind = end + 2, 'string'
        elif char == '$' and (dollar := re.match(r'\$(?:[A-Za-z_][A-Za-z_0-9]*)?\$', sql[i:])):
            end = sql.find(dollar[0], i + len(dollar[0]))
            if end < 0:
                raise ValueError('ドル引用符が閉じていません')
            i, kind = end + len(dollar[0]), 'string'
        elif char in ('"', "'", '`') or (char == '[' and engine in ('sqlserver','access','sqlite','other')):
            closer = ']' if char == '[' else char
            i += 1
            while i < size:
                if backslashes and char in ("'", '"') and sql[i] == '\\':
                    i += 2
                elif sql[i] == closer:
                    i += 1
                    if i >= size or sql[i] != closer:
                        break
                    i += 1
                else:
                    i += 1
            else:
                raise ValueError('閉じていない SQL 引用符があります')
            kind = 'string' if char == "'" else 'ident'
        elif char.isalnum() or char in '_$@#':
            i += 1
            while i < size and (sql[i].isalnum() or sql[i] in '_$@#'):
                i += 1
            kind = 'word'
        else:
            i, kind = i + 1, 'punct'
        yield Token(sql[start:i], start, i, kind)


def split_script(sql, engine, mode):
    start = 0
    for t in tokens(sql, engine, mode):
        sep = t.text == ';'
        if t.word == 'GO' and engine == 'sqlserver' or t.text == '/' and engine == 'oracle':
            line = sql[sql.rfind('\n', 0, t.start)+1:(sql+'\n').index('\n', t.end)]
            sep = line.strip().upper() == t.text.upper()
        if sep:
            chunk = sql[start:t.start].strip()
            if list(tokens(chunk, engine, mode)):
                yield chunk
            start = t.end
    chunk = sql[start:].strip()
    if list(tokens(chunk, engine, mode)):
        yield chunk


def supplemental(statement, engine, mode):
    ts = list(tokens(statement, engine, mode))
    words = [t.word for t in ts]
    if not words:
        raise ValueError('空の追加 SQL です')
    if words[0] == 'SET' and engine == 'sqlserver' and words[1:2] in (['ANSI_NULLS'], ['QUOTED_IDENTIFIER']):
        return 'PRE SQL'
    if words[0] == 'CREATE' and 'INDEX' in words[:6]:
        return 'INDEX SQL'
    if words[:2] == ['COMMENT', 'ON'] or (words[0] in ('EXEC', 'EXECUTE') and 'SP_ADDEXTENDEDPROPERTY' in words[:6]):
        return 'COMMENT SQL'
    if words[:2] == ['ALTER', 'TABLE'] and 'ADD' in words:
        return 'FK SQL' if any(words[i:i+2] == ['FOREIGN','KEY'] for i in range(len(words))) else 'KEY SQL'
    raise ValueError('追加 SQL の種類を確認してください: ' + statement[:100])


QUOTE = {'mysql':'BACKTICK','access':'BRACKET','sqlserver':'BRACKET','oracle':'DOUBLE',
         'db2':'DOUBLE','firebird':'DOUBLE','sqlite':'DOUBLE'}
CLAUSES = {'CONSTRAINT','PRIMARY','UNIQUE','KEY','INDEX','FOREIGN','CHECK','EXCLUDE','PERIOD',
           'FULLTEXT','SPATIAL','SUPPLEMENTAL','WATERMARK','FAMILY','SHARD','SORT'}
ATTRIBUTES = {'NOT','NULL','DEFAULT','CONSTRAINT','COLLATE','GENERATED','IDENTITY','AUTO_INCREMENT',
              'CHECK','UNIQUE','PRIMARY','REFERENCES','COMMENT','SPARSE','ROWGUIDCOL','ON','MASKED',
              'INVISIBLE','VISIBLE','COLUMN_FORMAT','STORAGE','ENCODE','AUTOINCREMENT','COMPRESS'}


DEFERRED_FK = {'mysql','oracle','sqlserver','db2','firebird','access'}


def column_fields(name_token, definition, engine, mode, objects):
    parts = list(tokens(definition, engine, mode))
    level, top = 0, []
    for i, token in enumerate(parts):
        if level == 0:
            top.append(i)
        level += (token.text == '(') - (token.text == ')')
    ref = next((i for i in top if parts[i].word == 'REFERENCES'), None)
    if ref is not None and engine in DEFERRED_FK:
        start = ref - 2 if ref >= 2 and parts[ref-2].word == 'CONSTRAINT' else ref
        end = len(definition)
        for i in top:
            if i <= ref:
                continue
            word = parts[i].word
            if (word in ('CHECK','UNIQUE','PRIMARY','CONSTRAINT','GENERATED','COLLATE')
                    or word == 'DEFAULT' and parts[i-1].word != 'SET'
                    or word == 'NOT' and i+1 < len(parts) and parts[i+1].word == 'NULL'):
                end = parts[i].start
                break
        label = definition[parts[start].start:parts[ref].start] if start != ref else ''
        objects.append(('DEFER FK', '', label + 'FOREIGN KEY (' + name_token.text + ') ' +
                        definition[parts[ref].start:end].strip()))
        definition = (definition[:parts[start].start].rstrip() + ' ' + definition[end:].lstrip()).strip()
        parts = list(tokens(definition, engine, mode))
    depth = 0
    for i, token in enumerate(parts):
        if depth == 0 and i > 0 and (token.word in ATTRIBUTES or
                (token.word == 'CHARACTER' and i+1 < len(parts) and parts[i+1].word == 'SET')):
            return definition[:token.start].strip(), definition[token.start:].strip()
        depth += (token.text == '(') - (token.text == ')')
    return definition.strip(), ''


def decompose(spec, sql, extras=(), mode=''):
    engine = spec.engine
    statements = list(split_script(sql, engine, mode))
    columns, objects = [], []
    table_seen = False
    quote_style = QUOTE.get(engine, 'BARE')
    for statement in statements:
        ts = list(tokens(statement, engine, mode))
        words = [t.word for t in ts]
        if not (words[0] == 'CREATE' and 'TABLE' in words[:6] and 'INDEX' not in words[:4]):
            objects.append((supplemental(statement, engine, mode), '', statement))
            continue
        if table_seen:
            raise ValueError('1つのテーブルに対して複数の CREATE TABLE があります')
        table_seen = True
        k = words.index('TABLE') + 1
        if words[k:k+3] == ['IF','NOT','EXISTS']:
            k += 3
        head = statement[ts[0].start:ts[k-1].end]
        if k >= len(ts) or ts[k].name is None:
            raise ValueError('CREATE TABLE の物理名を特定できません')
        names = [ts[k]]
        k += 1
        while k+1 < len(ts) and ts[k].text == '.' and ts[k+1].name is not None:
            names.append(ts[k+1])
            k += 2
        if (len(names) > 3 or names[-1].name.casefold() != spec.table.casefold()
                or (len(names) >= 2 and spec.schema and names[-2].name.casefold() != spec.schema.casefold())):
            raise ValueError('CREATE TABLE とシートの物理名またはスキーマ名が一致しません')
        if engine == 'other':
            quote_style = next(({'[':'BRACKET','"':'DOUBLE','`':'BACKTICK'}[t.text[0]]
                                for t in ts if t.kind == 'ident'), 'BARE')
        if k >= len(ts) or ts[k].text != '(':
            raise ValueError('独立した列一覧を持つ CREATE TABLE が必要です')
        first, level = k+1, 1
        for j in range(k+1, len(ts)):
            if ts[j].text == '(':
                level += 1
            elif ts[j].text == ')':
                level -= 1
            if not (level == 0 or (level == 1 and ts[j].text == ',')):
                continue
            part = ts[first:j]
            if not part:
                raise ValueError('CREATE TABLE の列または制約が空です')
            name = part[0].name
            body = statement[ts[first-1].end:ts[j].start].strip()
            if name in spec.labels or (name is not None and part[0].word not in CLAUSES and
                                       any(c.casefold() == name.casefold() for c in spec.labels)):
                # Some providers return unquoted lower-case names for upper-case catalog labels.
                name = name if name in spec.labels else next(c for c in spec.labels if c.casefold() == name.casefold())
                typ, attrs = column_fields(part[0], statement[part[0].end:ts[j].start], engine, mode, objects)
                if not typ and engine != 'sqlite':
                    raise ValueError(f'{name}: 型または列定義が空です')
                columns.append((name, typ, attrs))
            elif part[0].word in CLAUSES:
                part_words = [t.word for t in part]
                foreign = any(part_words[n:n+2] == ['FOREIGN','KEY'] for n in range(len(part)))
                kind = 'DEFER FK' if foreign and engine in DEFERRED_FK else 'INLINE'
                objects.append((kind, '', body))
            else:
                raise ValueError(f'定義書にない列または未対応のテーブル要素です: {body[:100]}')
            if level == 0:
                tail = statement[ts[j].end:].strip()
                catalog = names[0].name if len(names) == 3 else ''
                schema = names[-2].name if len(names) >= 2 else spec.schema
                if schema and not spec.schema:
                    raise ValueError('原本 DDL のスキーマ名を定義書にも指定してください')
                qualify = len(names) >= 2 or bool(spec.schema and engine in ('mysql','oracle','db2','sqlite','sqlserver')
                                                  and 'compact' not in spec.product.lower())
                objects.insert(0, ('TABLE', head, tail, catalog, 'YES' if qualify else 'NO'))
                break
            first = j + 1
        else:
            raise ValueError('CREATE TABLE の列一覧が閉じていません')
    if not table_seen or [c[0] for c in columns] != list(spec.labels):
        raise ValueError('原本 DDL と定義書の列名または順序が一致しません')
    for typ, text in extras:
        if engine == 'sqlite' and spec.schema and spec.schema.lower() != 'main' and typ in ('index','trigger'):
            parts = list(tokens(text, engine))
            k = next(i for i,t in enumerate(parts) if t.word == typ.upper()) + 1
            if [t.word for t in parts[k:k+3]] == ['IF','NOT','EXISTS']:
                k += 3
            if parts[k+1].text != '.':
                text = text[:parts[k].start] + '"' + spec.schema.replace('"','""') + '".' + text[parts[k].start:]
        # sqlite_schema stores a trigger as a single object, including its BEGIN/END body.
        if typ == 'trigger' and engine == 'sqlite' and re.match(r'\s*CREATE\s+TRIGGER\b', text, re.I):
            objects.append(('TRIGGER SQL', '', text.rstrip(';').strip()))
        else:
            for st in split_script(text, engine, mode):
                objects.append((supplemental(st, engine, mode), '', st))
    objects.insert(0, ('DIALECT', engine, quote_style, mode))
    return {'schema': spec.schema, 'name': spec.table, 'native_columns': columns, 'native_objects': objects}


def declared_names(statement, engine, mode):
    parts = list(tokens(statement, engine, mode))
    for i, t in enumerate(parts[:-1]):
        if t.word not in ('INDEX','KEY','CONSTRAINT') or parts[i+1].name is None:
            continue
        j = i + 1
        if [v.word for v in parts[j:j+3]] == ['IF','NOT','EXISTS']:
            j += 3
        while j+2 < len(parts) and parts[j+1].text == '.' and parts[j+2].name is not None:
            j += 2
        if j < len(parts) and parts[j].name is not None:
            yield parts[j].name.casefold()
