"""Exercise the same workbook attachment path for direct and ODBC/OLE DB products."""
import argparse
from pathlib import Path
import sqlite3
import subprocess
import tempfile
from zipfile import ZipFile
from roundtrip import make_book, plugin

# These are dialect fixtures. A successful comparison does not require a server.
CASES = {
    'Microsoft SQL Server': ('dbo', """SET ANSI_NULLS ON
GO
CREATE TABLE [dbo].[T] ([id] int IDENTITY(1,1) NOT NULL, [value] nvarchar(64) DEFAULT N'a,b', CONSTRAINT [PK_T] PRIMARY KEY CLUSTERED ([id])) ON [PRIMARY]
GO
CREATE NONCLUSTERED INDEX [ix] ON [dbo].[T] ([value]) INCLUDE ([id])
GO"""),
    'Microsoft SQL Server Compact Edition': ('', 'CREATE TABLE [T] ([id] int IDENTITY(1,1), [value] nvarchar(24), CONSTRAINT [PK_T] PRIMARY KEY ([id]));'),
    'Oracle Database': ('APP', '''CREATE TABLE "APP"."T" ("id" NUMBER(12,0) NOT NULL, "value" VARCHAR2(40 CHAR) DEFAULT q'[a,b;)]', CONSTRAINT "pk" PRIMARY KEY ("id")) TABLESPACE "USERS";
COMMENT ON TABLE "APP"."T" IS '日本語';'''),
    'IBM DB2': ('APP', '''CREATE TABLE "APP"."T" ("id" INTEGER GENERATED ALWAYS AS IDENTITY (START WITH 3 INCREMENT BY 2), "value" VARCHAR(20) WITH DEFAULT 'x,y', PRIMARY KEY ("id")) ORGANIZE BY ROW;'''),
    'Firebird 5': ('', '''CREATE TABLE "T" ("id" INTEGER NOT NULL, "value" VARCHAR(24) DEFAULT 'x,y', CONSTRAINT "pk_t" PRIMARY KEY ("id")); CREATE INDEX "ix_t" ON "T" ("value");'''),
    'InterBase': ('', '''CREATE TABLE "T" ("id" INTEGER NOT NULL, "value" VARCHAR(24), PRIMARY KEY ("id"));'''),
    'Microsoft Access': ('', '''CREATE TABLE [T] ([id] COUNTER CONSTRAINT [pk] PRIMARY KEY, [value] TEXT(64) DEFAULT 'a,b');'''),
    'Other ODBC driver': ('', '''CREATE TABLE "T" ("id" INTEGER, "value" VARCHAR(40) DEFAULT 'a;''b,c', UNIQUE ("value"));'''),
}


def package(work, product, schema, tables, sources, mode='', extras=None):
    work.mkdir(exist_ok=True)
    source, output = work/'spec.xlsx', work/'spec.xlsm'
    make_book(source, tables, schema, product)
    assert plugin.main(['list', str(source), str(work)]) == 0
    (work/'sql-mode.txt').write_text(mode, encoding='utf-8')
    for i, text in enumerate(sources):
        (work/f'{i}.create.sql').write_text(text, encoding='utf-8')
    for i, kind, n, text in extras or []:
        (work/f'{i}.extra.{kind}.{n}.sql').write_text(text, encoding='utf-8')
    assert plugin.main(['check', str(source), str(work)]) == 0
    assert not (work/'issues.txt').read_text().strip()
    if plugin.main(['attach', str(source), str(work), str(output)]):
        raise AssertionError((work/'error.txt').read_text(encoding='utf-8-sig'))
    return output


def render(command, output):
    sql = output.with_suffix('.sql')
    subprocess.run([*command, str(output), str(sql)], check=True)
    return sql.read_text(encoding='utf-8-sig')


def sqlite_test(work, command):
    source = sqlite3.connect(':memory:')
    source.executescript("""
        CREATE TABLE "child" ("id" INTEGER PRIMARY KEY, "key" TEXT DEFAULT 'a;,(b)',
            "size" INT GENERATED ALWAYS AS (length("key")) STORED,
            FOREIGN KEY ("key") REFERENCES parent(k) ON UPDATE CASCADE);
        CREATE TABLE parent(k TEXT PRIMARY KEY, other INTEGER REFERENCES child(id)) WITHOUT ROWID;
        CREATE INDEX "ix" ON child(substr("key",1,2)) WHERE "key" IS NOT NULL;
        CREATE TRIGGER "cap" AFTER INSERT ON child BEGIN UPDATE child SET "key"=upper(new."key") WHERE id=new.id; END;
    """)
    tables = [('child',['id','key','size']), ('parent',['k','other'])]
    sources, extras = [], []
    for i,(name, _) in enumerate(tables):
        for kind, sql in source.execute('SELECT type,sql FROM sqlite_schema WHERE tbl_name=? AND sql IS NOT NULL ORDER BY type,name',(name,)):
            if kind == 'table':
                sources.append(sql)
            else:
                extras.append((i, kind, len(extras), sql))
    output = package(work/'sqlite', 'SQLite', 'main', tables, sources, extras=extras)
    if command:
        restored = sqlite3.connect(':memory:')
        restored.execute('PRAGMA foreign_keys=ON')
        restored.executescript(render(command, output))
        for pragma in ('table_xinfo','foreign_key_list','index_list'):
            for name, _ in tables:
                stmt = f'PRAGMA {pragma}({name})'
                assert list(source.execute(stmt)) == list(restored.execute(stmt))
        restored.executescript("INSERT INTO parent VALUES ('AB',NULL); INSERT INTO child VALUES(1,'AB');")
        assert restored.execute('SELECT size FROM child').fetchone() == (2,)
        assert restored.execute("SELECT sql FROM sqlite_schema WHERE type='trigger'").fetchone() == source.execute("SELECT sql FROM sqlite_schema WHERE type='trigger'").fetchone()
    print('SQLite: OK')


def run(work, command):
    for i, (product,(schema, ddl)) in enumerate(CASES.items()):
        tables = [('T',['id','value'])]
        output = package(work/str(i), product, schema, tables, [ddl])
        if command:
            rebuilt = render(command, output)
            with ZipFile(work/str(i)/'spec.xlsx') as book:
                detail, = plugin.details(book)
            before = plugin.native.decompose(detail, ddl)
            after = plugin.native.decompose(detail, rebuilt)
            assert before == after, product
        print(product + ': OK')
    sqlite_test(work, command)
    # An ODBC driver can return an incomplete table definition. Exercise the
    # same per-table SQL-file recovery used by the add-on's file picker.
    manual = work/'manual'
    manual.mkdir()
    source = manual/'spec.xlsx'
    make_book(source, [('T',['id','value'])], '', 'ODBC driver')
    (manual/'0.reason.txt').write_text('driver did not return DDL', encoding='utf-8')
    assert plugin.main(['check', str(source), str(manual)]) == 0
    assert (manual/'issues.txt').read_text().startswith('0\t')
    ddl = 'CREATE TABLE "T" ("id" integer, "value" varchar(40));'
    (manual/'0.names.txt').write_text('ix\n', encoding='utf-8')
    (manual/'0.override.sql').write_text(ddl, encoding='utf-8')
    assert plugin.main(['attach', str(source), str(manual), str(manual/'failed.xlsm')]) == 1
    assert not (manual/'failed.xlsm').exists()
    (manual/'0.override.sql').write_text(ddl+' CREATE INDEX "ix" ON "T" ("value");', encoding='utf-8')
    assert plugin.main(['attach', str(source), str(manual), str(manual/'recovered.xlsm')]) == 0
    print('ODBC: complete original SQL file recovery OK')


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--render', nargs=argparse.REMAINDER)
    args = parser.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        run(Path(tmp), args.render)
