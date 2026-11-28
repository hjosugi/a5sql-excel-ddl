# A5:SQL Mk-2 定義書から DDL を一括出力

A5 で作成したテーブル定義書（`.xlsx`）から、DDL 出力マクロ付きの `.xlsm` を作る Windows 用アドオンです。受け取った人は Excel だけで各シートを編集し、全テーブルの DDL を1つの UTF-8 の `.sql` に出力できます。

[MySQL のサンプル定義書](examples/mysql-definition.xlsm) で試せます。`line` シートの `amount` 行で「列属性 (SQL)」の `DEFAULT '3.50'` の値を変え、**Alt + F8 → ExportAllDDL → 実行**を選ぶと、変更後の値が SQL に入ります。元の DB 接続や Python が必要なのはアドオンでブックを作るときだけです。[サンプルの元テーブルを作る SQL](tests/mysql.sql)

## インストール

Windows で使う A5:SQL Mk-2 を起動し、[install.ps1](install.ps1) を「ダウンロード」フォルダーに保存してください。PowerShell で次の1行を実行します。

```powershell
pwsh -File "$HOME\Downloads\install.ps1"
```

スクリプト1本にアドオンと VBA が入っています。起動中の A5 を優先して配置先を検出し、場所を特定できないときは `A5M2.exe` の選択画面を開きます。導入完了と表示されたら A5 を再起動し、接続済みのデータベースを右クリックして **アドオン → テーブル定義書に DDL 出力マクロを追加** を選んでください。[A5 のスクリプト機能](https://a5m2.mmatsubara.com/help/ScriptEditor/)

既存の Python 3.9 以降を優先します。見つからないときは Windows の種類（x64・x86・ARM64）に合わせて専用 Python を取得し、公式の SHA-256 を照合して `%LOCALAPPDATA%\A5ExcelDDL` に配置します。オフラインで導入する場合は Python を先に用意してください。マクロの実行には Windows のデスクトップ版 Excel を使用します。[Python 公式の配布ファイルとチェックサム](https://www.python.org/downloads/release/python-31410/)

特定の A5 を選ぶときは `-A5Directory 'C:\Tools\A5SQL'`、Python を指定するときは `-Python 'C:\Tools\Python\python.exe'` を追加します。A5 は `scripts\TreeDB` に書き込める配置を使用してください。新しい版への更新も同じコマンドです。

## 作成と出力

1. A5 で対象 DB に接続し、**データベース → テーブル定義書作成** から、必要なテーブルを選んで日本語の標準 Excel 形式で出力します。索引・制約・外部キー情報も出力対象にすると、原本 DDL との照合に使えます。
2. Excel で定義書を `.xlsx` に保存します。出力に使った DB を A5 上で右クリックし、上記のアドオンを実行します。元の `.xlsx` と、新しい `.xlsm` の保存先を順に選びます。
3. アドオンは該当シートのスキーマ名・物理テーブル名・列順を確認し、接続先の定義で技術欄を作り直します。元のブックとテーブル一覧、論理列名、備考は手元に残ります。型、制約、索引の編集は生成した `.xlsm` 側で行ってください。
4. `.xlsm` を Windows 版 Excel で開き、**Alt + F8 → ExportAllDDL → 実行** を選びます。保存先を指定すると全対象シートの SQL が出力されます。DB に適用する操作は別途行います。

## シートのどこを編集するか

| 編集したい内容 | セル・行 |
| --- | --- |
| スキーマ名、テーブル名 | テーブル情報の「スキーマ名」「物理テーブル名」の右隣。シートのタブ名は自由です。 |
| 列名・順序 | カラム情報の「物理名」と行の並び。列を追加する場合はオブジェクト情報の見出しより上に、番号付きの行を挿入します。 |
| PostgreSQL の型・既定値など | 「データ型」「Not Null」「デフォルト」「照合順序」「生成属性」「DBコメント」。数式に解釈される値や長い数値を入力するときはセルを書式「文字列」にします。 |
| その他の製品の型・既定値など | 「データ型・列定義 (SQL)」と「列属性 (SQL)」。例えば MySQL の `AUTO_INCREMENT`、SQL Server の `IDENTITY(1,1)`、Oracle の既定値も編集できます。文字列リテラルには SQL の引用符を付けます。 |
| 主キー・外部キー・索引 | オブジェクト情報の該当行。複合キーは列の順序を含めて編集します。MySQL などの `INLINE` は CREATE TABLE 内の制約・キー、`DEFER FK` は全テーブル作成後に追加する外部キーです。 |
| テーブルオプション | オブジェクト情報の `TABLE` 行。MySQL の `ENGINE`、文字セット、照合順序などが入ります。 |

外部キーの参照先、式索引、原本由来の追加 SQL に埋め込まれた識別子もセルの内容です。列や参照先の名前を変えた場合は、それらのセルにも変更を反映してください。マクロを再実行するたびに、その時点のシートから SQL を組み立てます。[VBA ソース](excel/A5Ddl.bas)

## 製品ごとの定義取得

A5 の直接接続と ODBC・OLE DB 接続に共通のメニューを用意しています。任意のドライバーで取得できる DDL の範囲は、そのドライバーと接続ユーザーの権限に依存します。[A5 が案内している接続先](https://a5m2.mmatsubara.com/)

| 接続先 | 作成時に使う情報 |
| --- | --- |
| PostgreSQL | シートにある全表を1回の SELECT でカタログから取得。型、既定値、生成列、照合順序、制約、索引、所有シーケンス、コメントを構造化して記録します。 |
| MySQL / MariaDB | 各表の `SHOW CREATE TABLE` と接続の `sql_mode`。キーの列順、生成列、索引のプレフィックス長、テーブルオプションを保持します。[MySQL の仕様](https://dev.mysql.com/doc/refman/8.4/en/show-create-table.html) |
| Oracle | `DBMS_METADATA.GET_DDL` でテーブルと独立索引を取得し、テーブル・列コメントも取得します。[Oracle の仕様](https://docs.oracle.com/en/database/oracle/oracle-database/19/arpls/DBMS_METADATA.html) |
| SQLite | `sqlite_master` からテーブル、明示的な索引、トリガーを取得します。外部キーは SQLite の CREATE TABLE 内に出力します。[SQLite のスキーマテーブル](https://www.sqlite.org/schematab.html) |
| Microsoft SQL Server / Compact Edition、IBM Db2、InterBase / Firebird、Microsoft Access | A5 の `getSource(..., "TABLE")` を使い、索引・外部キー名を照合します。角括弧や二重引用符、製品固有の型・列属性を扱います。[A5 の接続 API](https://a5m2.mmatsubara.com/help/ScriptEditor/DMonkeyA5M2.html) |
| その他の ODBC / OLE DB 製品 | 同じ A5 API を利用します。原本にある識別子の引用形式を読み取り、その製品の SQL 断片をシートに保持します。 |

ドライバーが原本を返さない場合や、定義書に記載された索引・外部キーが取得結果に見当たらない場合は、該当する表名と理由を表示します。その製品でエクスポートした **1表分の UTF-8 の SQL ファイル**（`CREATE TABLE` と付随する索引・制約）を選ぶと続行できます。列一覧を持つ通常の `CREATE TABLE (...)` が対象です。解釈できない構文や Excel の1セル上限を超える定義があった場合は、対象の表を示してブックの作成を終了します。

出力範囲はブックに含めたテーブルと取得した関連定義です。対象外の表、ユーザー定義型、関数、表領域などを参照する場合は、復元先にも用意してください。PostgreSQL 以外では元のスキーマ・データベースも必要です。データ、権限、採番の現在値はバックアップ対象外です。トリガーは SQLite で取得します。PostgreSQL の専用経路ではパーティション、継承、RLS、ユーザートリガーなどを検出すると停止します。MySQL / MariaDB のトリガーは `SHOW CREATE TABLE` の出力範囲外です。

## 検証

単体インストーラーのテストは一時フォルダーに A5 の配置を模擬し、自動検出、再インストール、破損したファイルの修復、Python のチェックサムが一致しない場合の動作を確認します。Python 3.9 以降がある Windows 環境では次のコマンドで実行できます。

```powershell
pwsh -File tests/install.ps1 -Python (Get-Command python.exe).Source
```

PostgreSQL 18.7 では2表を空の DB に復元し、複合主キー、循環外部キー、部分式索引、自動採番、生成列、コメントを含むカタログを比較しました。シートの既定値を変えた後の再出力も確認しています。MySQL 8.4 と MariaDB 11.4 では2表の再作成前後で `SHOW CREATE TABLE` が一致しました。SQLite と Firebird 5 でも出力 SQL を実行しました。SQL Server、Compact Edition、Oracle、Db2、InterBase、Access、汎用 ODBC は代表構文の往復テストです。

上記のマクロ検証はブックから抽出した VBA を互換ランタイムで実行しています。Windows の A5 とデスクトップ版 Excel を組み合わせた実機試験は未実施です。Windows で Excel 自身による往復テストを行う場合は、PostgreSQL の `initdb` と `postgres` を PATH に置いて実行できます。

```powershell
py -3 tests/roundtrip.py --render powershell -NoProfile -File tests/render.ps1
py -3 tests/products.py --render powershell -NoProfile -File tests/render.ps1
```

配布用 VBA バイナリを更新する場合は、[ビルドスクリプト](excel/build-project.ps1) に EPPlus 4 系の DLL を `-EpplusDll` で指定します。アドオン本体や VBA バイナリを変更したら `python tools/pack_installer.py` で単体インストーラーを更新し、`python tools/pack_installer.py --check` で同梱内容を照合します。アンインストールは、A5 配下の `scripts\TreeDB\ExcelDdl.dms` と `%LOCALAPPDATA%\A5ExcelDDL` を削除します。
