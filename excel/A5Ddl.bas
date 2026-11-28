Attribute VB_Name = "A5Ddl"
Option Explicit

Private Declare PtrSafe Function MoveFileExW Lib "kernel32" (ByVal oldPath As LongPtr, ByVal newPath As LongPtr, ByVal flags As Long) As Long

Private Const SchemaPhase As Long = 0
Private Const SequencePhase As Long = 1
Private Const TablePhase As Long = 2
Private Const KeyPhase As Long = 3
Private Const ForeignKeyPhase As Long = 4
Private Const CommentPhase As Long = 5

Private Function Ident(ByVal value As String) As String
    If Len(value) = 0 Then Err.Raise 5, , "物理名が空欄です。"
    Ident = """" & Replace(value, """", """""") & """"
End Function

Private Function Literal(ByVal value As String) As String
    Literal = "'" & Replace(value, "'", "''") & "'"
End Function

Private Function Joined(ByVal items As Collection, ByVal separator As String) As String
    Dim result() As String, i As Long
    If items.Count = 0 Then Exit Function
    ReDim result(0 To items.Count - 1)
    For i = 1 To items.Count
        result(i - 1) = items(i)
    Next i
    Joined = Join(result, separator)
End Function

Private Function ContainsName(ByVal names As Collection, ByVal name As String) As Boolean
    Dim entry As Variant
    For Each entry In names
        If StrComp(entry, name, vbBinaryCompare) = 0 Then
            ContainsName = True
            Exit Function
        End If
    Next entry
End Function

Private Sub AddSchema(ByVal names As Collection, ByVal output As Collection, ByVal schema As String)
    If ContainsName(names, schema) Then Exit Sub
    names.Add schema
    output.Add "CREATE SCHEMA IF NOT EXISTS " & Ident(schema) & ";"
End Sub

Private Sub AddComment(ByVal output As Collection, ByVal target As String, ByVal value As String)
    If Len(value) > 0 Then output.Add "COMMENT ON " & target & " IS " & Literal(value) & ";"
End Sub

Private Function TextAt(ByRef grid As Variant, ByVal r As Long, ByVal c As Long) As String
    If IsError(grid(r, c)) Then Err.Raise 5, , "セルがエラーになっています。"
    TextAt = CStr(grid(r, c))
End Function

Private Function ColumnSQL(ByRef grid As Variant, ByVal r As Long) As String
    Dim name As String, typ As String, flag As String, def As String
    Dim coll As String, generated As String, nn As String, sql As String
    name = TextAt(grid, r, 3)
    typ = TextAt(grid, r, 4)
    flag = UCase$(Trim$(TextAt(grid, r, 5)))
    def = TextAt(grid, r, 6)
    coll = TextAt(grid, r, 8)
    generated = TextAt(grid, r, 9)
    nn = TextAt(grid, r, 11)
    If Len(Trim$(typ)) = 0 Then Err.Raise 5, , "データ型が空欄です。"
    sql = Ident(name) & " " & typ
    If coll <> "" Then sql = sql & " COLLATE " & coll
    If def <> "" And generated <> "" Then Err.Raise 5, , "デフォルトと生成属性は同時に指定できません。"
    If def <> "" Then sql = sql & " DEFAULT " & def
    If generated <> "" Then sql = sql & " " & generated
    Select Case flag
        Case "YES", "YES (PK)", "(PK)"
            If nn <> "" Then sql = sql & " CONSTRAINT " & Ident(nn)
            sql = sql & " NOT NULL"
        Case "", "NO"
            If nn <> "" Then Err.Raise 5, , "NULL を許可する列は NOT NULL 制約名も空欄にしてください。"
        Case Else
            Err.Raise 5, , "Not Null には Yes または空欄を指定してください。"
    End Select
    ColumnSQL = sql
End Function

Private Sub ReadTable(ByRef grid As Variant, ByVal title As String, ByRef phases() As Collection, _
                      ByVal schemas As Collection, ByVal tables As Collection, ByRef searchPath As String)
    Dim schema As String, tableName As String, target As String, r As Long, c As Long
    Dim colStart As Long, objStart As Long, entry As String, name As String, def As String
    Dim colNames As New Collection, columns As New Collection, objNames As New Collection
    Dim tableSeen As Boolean, pathSeen As Boolean, prefix As String, options As String
    Dim comment As String, objectTarget As String, seqSchema As String, owner As String
    Dim statement As String, location As String, uniqueName As String
    Dim headers As Variant
    On Error GoTo InvalidSheet
    For r = 1 To UBound(grid, 1)
        entry = TextAt(grid, r, 1)
        If entry = "カラム情報 / A5DDL" Then colStart = r
        If entry = "オブジェクト情報 / A5DDL" Then objStart = r
        If colStart = 0 Then
            Select Case TextAt(grid, r, 2)
                Case "スキーマ名": schema = TextAt(grid, r, 3)
                Case "物理テーブル名": tableName = TextAt(grid, r, 3)
            End Select
        End If
    Next r
    r = 1
    target = Ident(schema) & "." & Ident(tableName)
    If ContainsName(tables, target) Then Err.Raise 5, , "同じテーブルが複数のシートにあります。"
    tables.Add target
    AddSchema schemas, phases(SchemaPhase), schema
    If colStart = 0 Or objStart < colStart + 3 Then Err.Raise 5, , "カラム情報またはオブジェクト情報の見出しが見つかりません。"
    headers = Array("No.", "論理名", "物理名", "データ型", "Not Null", "デフォルト", "備考", "照合順序 (SQL)", "生成属性 (SQL)", "DBコメント", "NOT NULL 制約名")
    r = colStart + 1
    For c = 0 To UBound(headers)
        If TextAt(grid, r, c + 1) <> headers(c) Then Err.Raise 5, , "カラム情報の列見出しを確認してください。"
    Next c
    For r = colStart + 2 To objStart - 1
        entry = TextAt(grid, r, 1)
        name = TextAt(grid, r, 3)
        If entry = "" And name = "" Then
            For c = 2 To 11
                If TextAt(grid, r, c) <> "" Then Err.Raise 5, , "カラムの番号または物理名が空欄です。"
            Next c
        Else
            If Not IsNumeric(entry) Then Err.Raise 5, , "カラム番号が必要です。"
            If ContainsName(colNames, name) Then Err.Raise 5, , "物理カラム名が重複しています。"
            colNames.Add name
            columns.Add "    " & ColumnSQL(grid, r)
            AddComment phases(CommentPhase), "COLUMN " & target & "." & Ident(name), TextAt(grid, r, 10)
        End If
    Next r
    If columns.Count = 0 Then Err.Raise 5, , "カラムがありません。"
    r = objStart + 1
    headers = Array("種別", "名前", "定義 (SQL)", "スキーマ名", "所有列", "DBコメント")
    For c = 0 To UBound(headers)
        If TextAt(grid, r, c + 1) <> headers(c) Then Err.Raise 5, , "オブジェクト情報の列見出しを確認してください。"
    Next c
    For r = objStart + 2 To UBound(grid, 1)
        entry = UCase$(Trim$(TextAt(grid, r, 1)))
        name = TextAt(grid, r, 2)
        def = TextAt(grid, r, 3)
        comment = TextAt(grid, r, 6)
        objectTarget = ""
        If entry <> "" And entry <> "SEARCH PATH" And entry <> "TABLE" Then
            If name = "" Or Trim$(def) = "" Then Err.Raise 5, , "オブジェクトの名前または定義が空欄です。"
            uniqueName = entry & "/" & name
            If ContainsName(objNames, uniqueName) Then Err.Raise 5, , "オブジェクトが重複しています。"
            objNames.Add uniqueName
        End If
        Select Case entry
            Case "SEARCH PATH"
                If pathSeen Or Trim$(def) = "" Then Err.Raise 5, , "SEARCH PATH 行を確認してください。"
                If searchPath <> "" And searchPath <> def Then Err.Raise 5, , "シート間で search_path が異なります。"
                searchPath = def
                pathSeen = True
            Case "TABLE"
                If tableSeen Then Err.Raise 5, , "TABLE 行が重複しています。"
                Select Case UCase$(name)
                    Case "PERMANENT": prefix = "CREATE TABLE "
                    Case "UNLOGGED": prefix = "CREATE UNLOGGED TABLE "
                    Case Else: Err.Raise 5, , "TABLE 行には PERMANENT または UNLOGGED を指定してください。"
                End Select
                If def <> "" Then options = " " & def
                tableSeen = True
                objectTarget = "TABLE " & target
            Case "SEQUENCE", "UNLOGGED SEQUENCE"
                seqSchema = TextAt(grid, r, 4)
                owner = TextAt(grid, r, 5)
                If Not ContainsName(colNames, owner) Then Err.Raise 5, , "シーケンスの所有列が見つかりません。"
                AddSchema schemas, phases(SchemaPhase), seqSchema
                objectTarget = "SEQUENCE " & Ident(seqSchema) & "." & Ident(name)
                phases(SequencePhase).Add "CREATE " & entry & " " & Ident(seqSchema) & "." & Ident(name) & " " & def & ";"
                phases(KeyPhase).Add "ALTER " & objectTarget & " OWNED BY " & target & "." & Ident(owner) & ";"
            Case "PRIMARY KEY", "UNIQUE", "CHECK", "EXCLUDE", "FOREIGN KEY"
                statement = "ALTER TABLE " & target & " ADD CONSTRAINT " & Ident(name) & " " & def & ";"
                If entry = "FOREIGN KEY" Then
                    phases(ForeignKeyPhase).Add statement
                Else
                    phases(KeyPhase).Add statement
                End If
                objectTarget = "CONSTRAINT " & Ident(name) & " ON " & target
            Case "INDEX", "UNIQUE INDEX"
                phases(KeyPhase).Add "CREATE " & entry & " " & Ident(name) & " ON " & target & " " & def & ";"
                objectTarget = "INDEX " & Ident(schema) & "." & Ident(name)
            Case ""
                For c = 2 To 6
                    If TextAt(grid, r, c) <> "" Then Err.Raise 5, , "オブジェクト種別が空欄です。"
                Next c
            Case Else
                Err.Raise 5, , "未対応のオブジェクト種別です: " & entry
        End Select
        If objectTarget <> "" Then AddComment phases(CommentPhase), objectTarget, comment
    Next r
    If Not (pathSeen And tableSeen) Then Err.Raise 5, , "SEARCH PATH 行または TABLE 行が見つかりません。"
    phases(TablePhase).Add prefix & target & " (" & vbCrLf & Joined(columns, "," & vbCrLf) & vbCrLf & ")" & options & ";"
    Exit Sub
InvalidSheet:
    location = title & " (行 " & CStr(r) & "): " & Err.Description
    Err.Raise vbObjectError + 1000, "A5Ddl", location
End Sub

Private Function NativeIdent(ByVal name As String, ByVal style As String) As String
    Dim i As Long, ch As String
    If Len(name) = 0 Then Err.Raise 5, , "物理名が空欄です。"
    Select Case style
        Case "DOUBLE": NativeIdent = Ident(name)
        Case "BRACKET": NativeIdent = "[" & Replace(name, "]", "]]") & "]"
        Case "BACKTICK": NativeIdent = Chr$(96) & Replace(name, Chr$(96), String$(2, Chr$(96))) & Chr$(96)
        Case "BARE"
            For i = 1 To Len(name)
                ch = Mid$(name, i, 1)
                If AscW(ch) >= 0 And AscW(ch) < 128 Then
                    If Not (ch Like "[A-Za-z0-9_$#]") Then Err.Raise 5, , "DIALECT 行で製品の識別子の引用形式を指定してください。"
                End If
            Next i
            NativeIdent = name
        Case Else: Err.Raise 5, , "未知の識別子引用形式です: " & style
    End Select
End Function

Private Sub ReadNativeTable(ByRef grid As Variant, ByVal title As String, ByVal colStart As Long, _
        ByRef phases() As Collection, ByVal tables As Collection, ByRef engine As String, ByRef sqlMode As String)
    Dim r As Long, c As Long, objStart As Long, dialectRow As Long, tableRow As Long
    Dim schema As String, physical As String, product As String, style As String, catalog As String
    Dim entry As String, typ As String, attrs As String, name As String, def As String
    Dim target As String, context As String, prefix As String, tail As String, line As String
    Dim definitions As New Collection, names As New Collection, location As String, headers As Variant
    On Error GoTo InvalidNative
    For r = 1 To colStart - 1
        Select Case TextAt(grid, r, 2)
            Case "スキーマ名": schema = TextAt(grid, r, 3)
            Case "物理テーブル名": physical = TextAt(grid, r, 3)
        End Select
    Next r
    For r = colStart + 2 To UBound(grid, 1)
        entry = TextAt(grid, r, 1)
        Select Case entry
            Case "オブジェクト情報 / A5DDL": objStart = r
            Case "DIALECT"
                If dialectRow <> 0 Then Err.Raise 5, , "DIALECT 行が重複しています。"
                dialectRow = r
            Case "TABLE"
                If tableRow <> 0 Then Err.Raise 5, , "TABLE 行が重複しています。"
                tableRow = r
        End Select
    Next r
    If objStart <= colStart + 2 Or dialectRow <= objStart Or tableRow <= objStart Then Err.Raise 5, , "DIALECT、TABLE またはセクション見出しがありません。"
    r = dialectRow
    product = TextAt(grid, r, 2)
    If engine <> "" And engine <> product Then Err.Raise 5, , "同じ製品のシートを1つのブックにまとめてください。"
    If engine <> "" And sqlMode <> TextAt(grid, r, 4) Then Err.Raise 5, , "シート間で SQL モードが異なります。"
    engine = product
    sqlMode = TextAt(grid, r, 4)
    If engine = "" Or sqlMode Like "*[!A-Za-z0-9_,]*" Then Err.Raise 5, , "DIALECT 行を確認してください。"
    style = TextAt(grid, r, 3)
    r = tableRow
    prefix = TextAt(grid, r, 2)
    tail = TextAt(grid, r, 3)
    catalog = TextAt(grid, r, 4)
    target = NativeIdent(physical, style)
    Select Case TextAt(grid, r, 5)
        Case "YES": target = NativeIdent(schema, style) & "." & target
        Case "NO"
            ' The original provider used an unqualified table name.
        Case Else: Err.Raise 5, , "TABLE 行のスキーマ修飾には YES または NO を指定してください。"
    End Select
    If catalog <> "" Then target = NativeIdent(catalog, style) & "." & target
    If ContainsName(tables, target) Then Err.Raise 5, , "同じテーブルが複数のシートにあります。"
    tables.Add target
    If UCase$(Left$(prefix, 7)) <> "CREATE " Then Err.Raise 5, , "TABLE 行の CREATE 命令が必要です。"
    If engine = "mysql" And schema <> "" Then context = "USE " & NativeIdent(schema, style) & ";" & vbCrLf
    headers = Array("No.", "論理名", "物理名", "データ型・列定義 (SQL)", "列属性 (SQL)", "", "備考")
    r = colStart + 1
    For c = 0 To UBound(headers)
        If TextAt(grid, r, c + 1) <> headers(c) Then Err.Raise 5, , "カラム情報の列見出しを確認してください。"
    Next c
    For r = colStart + 2 To objStart - 1
        entry = TextAt(grid, r, 1)
        name = TextAt(grid, r, 3)
        typ = TextAt(grid, r, 4)
        attrs = TextAt(grid, r, 5)
        If entry <> "" Or name <> "" Or typ <> "" Or attrs <> "" Then
            If Not IsNumeric(entry) Or (typ = "" And engine <> "sqlite") Then Err.Raise 5, , "番号とデータ型・列定義を確認してください。"
            If ContainsName(names, name) Then Err.Raise 5, , "カラム名が重複しています。"
            names.Add name
            line = "    " & NativeIdent(name, style)
            If typ <> "" Then line = line & " " & typ
            If attrs <> "" Then line = line & " " & attrs
            definitions.Add line
        End If
    Next r
    If names.Count = 0 Then Err.Raise 5, , "カラムがありません。"
    r = objStart + 1
    headers = Array("種別", "名前・命令", "定義・オプション (SQL)", "カタログ・SQLモード", "スキーマ修飾")
    For c = 0 To UBound(headers)
        If TextAt(grid, r, c + 1) <> headers(c) Then Err.Raise 5, , "オブジェクト情報の列見出しを確認してください。"
    Next c
    For r = objStart + 2 To UBound(grid, 1)
        entry = TextAt(grid, r, 1)
        def = TextAt(grid, r, 3)
        If entry <> "" And entry <> "TABLE" And Trim$(def) = "" Then Err.Raise 5, , "オブジェクトの定義が空欄です。"
        Select Case entry
            Case "DIALECT", "TABLE"
                ' Read above so their position among object rows can change.
            Case "INLINE": definitions.Add "    " & def
            Case "DEFER FK": phases(ForeignKeyPhase).Add context & "ALTER TABLE " & target & " ADD " & def & ";"
            Case "PRE SQL": phases(SchemaPhase).Add def & ";"
            Case "INDEX SQL", "KEY SQL": phases(KeyPhase).Add context & def & ";"
            Case "FK SQL": phases(ForeignKeyPhase).Add context & def & ";"
            Case "COMMENT SQL", "TRIGGER SQL": phases(CommentPhase).Add context & def & ";"
            Case ""
                If def <> "" Or TextAt(grid, r, 2) <> "" Then Err.Raise 5, , "オブジェクト種別が空欄です。"
            Case Else: Err.Raise 5, , "未対応のオブジェクト種別です: " & entry
        End Select
    Next r
    If tail <> "" Then tail = " " & tail
    phases(TablePhase).Add context & prefix & " " & target & " (" & vbCrLf & Joined(definitions, "," & vbCrLf) & vbCrLf & ")" & tail & ";"
    Exit Sub
InvalidNative:
    location = title & " (行 " & CStr(r) & "): " & Err.Description
    Err.Raise vbObjectError + 1001, "A5Ddl", location
End Sub

Public Function BuildWorkbookDDL() As String
    Dim phases(0 To 5) As Collection, schemas As New Collection, tables As New Collection
    Dim output As New Collection, ws As Worksheet, grid As Variant, last As Range
    Dim i As Long, searchPath As String, engine As String, sqlMode As String, nativeStart As Long
    For i = LBound(phases) To UBound(phases)
        Set phases(i) = New Collection
    Next i
    For Each ws In ThisWorkbook.Worksheets
        If CStr(ws.Cells(1, 1).Value2) = "テーブル情報" Then
            Set last = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, _
                LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
            grid = ws.Range(ws.Cells(1, 1), ws.Cells(last.Row, 11)).Value2
            nativeStart = 0
            For i = 1 To UBound(grid, 1)
                If TextAt(grid, i, 1) = "カラム情報 / A5DDL Native" Then nativeStart = i
            Next i
            If nativeStart > 0 Then
                If searchPath <> "" Then Err.Raise 5, , "製品が異なる定義書です。"
                ReadNativeTable grid, ws.Name, nativeStart, phases, tables, engine, sqlMode
            Else
                If engine <> "" Then Err.Raise 5, , "製品が異なる定義書です。"
                ReadTable grid, ws.Name, phases, schemas, tables, searchPath
            End If
        End If
    Next ws
    If tables.Count = 0 Then Err.Raise 5, , "出力対象のテーブル情報シートがありません。"
    If engine = "" Then
        output.Add "BEGIN;"
        output.Add "SET LOCAL standard_conforming_strings = on;"
        output.Add "SET LOCAL search_path TO " & searchPath & ";"
    ElseIf engine = "mysql" Then
        output.Add "SET @a5ddl_saved_sql_mode = @@SESSION.sql_mode;"
        output.Add "SET SESSION sql_mode = " & Literal(sqlMode) & ";"
    End If
    For i = LBound(phases) To UBound(phases)
        If phases(i).Count > 0 Then output.Add Joined(phases(i), vbCrLf & vbCrLf)
    Next i
    If engine = "" Then output.Add "COMMIT;"
    If engine = "mysql" Then output.Add "SET SESSION sql_mode = @a5ddl_saved_sql_mode;"
    BuildWorkbookDDL = Joined(output, vbCrLf & vbCrLf) & vbCrLf
End Function

Public Sub ExportAllDDL()
    Dim ddl As String, path As Variant, temp As String, folder As String, flags As Long
    Dim fso As Object, stream As Object, binary As Object, message As String, ownsTemp As Boolean
    On Error GoTo Failed
    ddl = BuildWorkbookDDL()
    path = Application.GetSaveAsFilename(InitialFileName:=ThisWorkbook.Path & Application.PathSeparator & _
        Left$(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, ".") - 1) & ".sql", _
        FileFilter:="SQL (*.sql),*.sql", Title:="全テーブルの DDL を保存")
    If VarType(path) = vbBoolean Then Exit Sub
    If LCase$(Right$(CStr(path), 4)) <> ".sql" Then Err.Raise 5, , ".sql ファイルを選択してください。"
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(path) Then
        If MsgBox("既存の SQL ファイルを置き換えますか？" & vbCrLf & path, vbYesNo + vbDefaultButton2) <> vbYes Then Exit Sub
        flags = 1
    End If
    folder = fso.GetParentFolderName(path)
    temp = fso.BuildPath(folder, fso.GetTempName())
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText ddl
    stream.Position = 0
    stream.Type = 1
    stream.Position = 3
    Set binary = CreateObject("ADODB.Stream")
    binary.Type = 1
    binary.Open
    stream.CopyTo binary
    binary.SaveToFile temp, 1
    ownsTemp = True
    binary.Close
    stream.Close
    If MoveFileExW(StrPtr(temp), StrPtr(CStr(path)), flags) = 0 Then Err.Raise 5, , "SQL ファイルを配置できません。"
    MsgBox "DDL を保存しました。" & vbCrLf & path, vbInformation
    Exit Sub
Failed:
    message = Err.Description
    On Error Resume Next
    If ownsTemp Then fso.DeleteFile temp
    MsgBox message, vbExclamation, "DDL 出力"
End Sub
