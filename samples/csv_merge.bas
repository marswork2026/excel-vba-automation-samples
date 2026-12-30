Attribute VB_Name = "CsvKetsugo"
'==========================================================
' CSV結合マクロ  mars works
' 選んだフォルダの中のCSVを、1つのシート「結合」にまとめる。
'  ・見出しの名前で列を合わせる（列の順番が違ってもよい）
'  ・文字コードはUTF-8とShift_JISを自動で判定する（文字化けがないか確かめてください）
'  ・001のような先頭の0と、16桁以上の番号は文字のまま残す
'  ・元のCSVは変えない。件数は「結合の記録」シートで確かめる
'==========================================================
Option Explicit
Private Const SHEET_OUT As String = "結合"
Private Const SHEET_LOG As String = "結合の記録"
Private Const FILE_COL As String = "元のファイル"

Public Sub MergeCSVFiles()
    Dim folder As String, f As String, names() As String, n As Long, i As Long, j As Long, t As String, msg As String, bad As Long
    With Application.FileDialog(4)
        .Title = "CSVが入っているフォルダを選んでください"
        If .Show <> -1 Then Exit Sub
        folder = .SelectedItems(1)
    End With
    If LCase$(Left$(folder, 4)) = "http" Then
        MsgBox "OneDriveやSharePointの、ウェブ上の場所は選べません。" & vbCrLf & "パソコンの中のフォルダ（同期したフォルダでもかまいません）を選んでください。", vbExclamation
        Exit Sub
    End If
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    f = Dir(folder & "*.csv")
    Do While f <> ""
        If LCase$(Right$(f, 4)) = ".csv" Then
            If InStr(f, "?") > 0 Then bad = bad + 1   ' 名前に、マクロで扱えない文字があるファイル
            n = n + 1
            ReDim Preserve names(1 To n)
            names(n) = f
        End If
        f = Dir
    Loop
    If n = 0 Then
        MsgBox "このフォルダにCSVがありません。", vbExclamation
        Exit Sub
    End If
    If bad > 0 Then
        MsgBox "ファイルの名前に、このマクロで扱えない文字が入ったCSVが " & bad & " 個あります。" & vbCrLf & "名前を、ふつうの漢字・かな・英数字に変えてから、もう一度実行してください。まだ何も変えていません。", vbExclamation
        Exit Sub
    End If
    For i = 2 To n
        t = names(i): j = i - 1
        Do While j >= 1
            If StrComp(names(j), t, vbTextCompare) <= 0 Then Exit Do
            names(j + 1) = names(j): j = j - 1
        Loop
        names(j + 1) = t
    Next i
    On Error GoTo EH
    Application.ScreenUpdating = False
    msg = MergeCore(folder, names, n, SheetFor(SHEET_OUT), SheetFor(SHEET_LOG))
    Application.ScreenUpdating = True
    MsgBox msg, vbInformation
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "止まりました：" & Err.Description & vbCrLf & "元のCSVは変えていません。", vbCritical
End Sub

Private Function MergeCore(folder As String, names() As String, n As Long, wsO As Worksheet, wsL As Worksheet) As String
    Dim heads As Object, i As Long, r As Long, c As Long, rowsAll() As Variant, cnt As Long, cap As Long
    Dim txt As String, enc As String, tb As Variant, nr As Long, nc As Long, colOf() As Long, h As String
    Dim o() As Variant, note As String, added As Long, k As Variant, nn As Long, used As Object, blankRow As Boolean, total As Long, rw As Variant, allText As Boolean, r0 As Long, f0 As Long, f1 As Long, openQ As Boolean, ngQ As Long, extra As Long, isFirst As Boolean
    If wsO.ProtectContents Or wsL.ProtectContents Then Err.Raise 1001, , "「結合」か「結合の記録」シートが保護されています。「校閲」→「シート保護の解除」を押してから、もう一度実行してください。"
    Set heads = CreateObject("Scripting.Dictionary")
    heads.Add FILE_COL, 1
    cap = 1000: ReDim rowsAll(1 To cap)
    ' 出力先に絞り込みや隠した行が残っていると、結果が見えない行に入るため、先に外す
    If wsL.AutoFilterMode Then wsL.AutoFilterMode = False
    wsL.Rows.Hidden = False
    wsL.Cells.Clear
    wsL.Cells(1, 1).Value = "ファイル": wsL.Cells(1, 2).Value = "データの行数": wsL.Cells(1, 3).Value = "文字コード": wsL.Cells(1, 4).Value = "気づいたこと"
    For i = 1 To n
        txt = ReadCsvText(folder & names(i), enc)
        tb = ParseCsv(txt, nr, nc, openQ)
        added = 0: extra = 0: note = "": isFirst = (heads.Count = 1)
        If openQ Then note = "要確認：二重引用符（""）が閉じていない。行が抜けている可能性あり": ngQ = ngQ + 1
        If nr = 0 Then
            note = "中身が空"
        Else
            ReDim colOf(1 To nc)
            Set used = CreateObject("Scripting.Dictionary")
            For c = 1 To nc
                h = Trim$(tb(1, c))
                If h = "" Then h = "（見出しなし" & c & "列目）"
                If h = FILE_COL Then h = h & "（CSV）"
                If used.Exists(h) Then
                    nn = 2
                    Do While used.Exists(h & "_" & nn): nn = nn + 1: Loop
                    note = AddNote(note, "見出し「" & h & "」が重なっている"): h = h & "_" & nn
                End If
                used.Add h, 1
                If Not heads.Exists(h) Then
                    If Not isFirst Then note = AddNote(note, "ほかのCSVにない見出し「" & h & "」")
                    heads.Add h, heads.Count + 1
                End If
                colOf(c) = heads.Item(h)
            Next c
            If Not isFirst Then
                For Each k In heads.Keys
                    If k <> FILE_COL Then If Not used.Exists(k) Then note = AddNote(note, "見出し「" & k & "」がない")
                Next k
            End If
            For r = 2 To nr
                blankRow = True
                For c = 1 To nc
                    If tb(r, c) <> "" Then
                        blankRow = False
                        Exit For
                    End If
                Next c
                If Not blankRow Then
                    cnt = cnt + 1: added = added + 1
                    For c = 1 To nc
                        If Trim$(tb(1, c)) = "" And tb(r, c) <> "" Then
                            extra = extra + 1
                            Exit For
                        End If
                    Next c
                    If cnt > cap Then
                        cap = cap * 2
                        ReDim Preserve rowsAll(1 To cap)
                    End If
                    rowsAll(cnt) = OneRow(names(i), tb, r, nc, colOf, heads.Count)
                End If
            Next r
        End If
        If nr > 0 And added = 0 Then note = AddNote(note, "見出しだけで、データの行がない")
        If extra > 0 Then note = AddNote(note, "要確認：見出しのない列に値がある行が" & extra & "行（カンマで列がずれた可能性あり）"): ngQ = ngQ + 1
        total = total + added
        wsL.Cells(i + 1, 1).Value = names(i): wsL.Cells(i + 1, 2).Value = added
        wsL.Cells(i + 1, 3).Value = enc: wsL.Cells(i + 1, 4).Value = note
    Next i
    If cnt + 1 > wsO.Rows.Count Then Err.Raise 1001, , "行数がExcelの上限を超えます。フォルダを分けてください。"
    ReDim o(1 To cnt + 1, 1 To heads.Count)
    For Each k In heads.Keys
        o(1, heads.Item(k)) = k
    Next k
    For r = 1 To cnt
        rw = rowsAll(r)
        For c = 1 To UBound(rw)
            o(r + 1, c) = ToCell(CStr(rw(c)))
        Next c
    Next r
    ' 出力先に絞り込みや隠した行が残っていると、結果が見えない行に入るため、先に外す
    If wsO.AutoFilterMode Then wsO.AutoFilterMode = False
    wsO.Rows.Hidden = False
    wsO.Cells.Clear
    ' 文字で残す値は、先に表示形式を文字にする（001が1に、全角の数字が数値に変わるのを防ぐ）
    wsO.Rows(1).NumberFormat = "@"
    For c = 1 To heads.Count
        allText = True
        For r = 2 To cnt + 1
            If VarType(o(r, c)) <> vbString And Not IsEmpty(o(r, c)) Then
                allText = False
                Exit For
            End If
        Next r
        If allText Then
            wsO.Columns(c).NumberFormat = "@"
        Else
            ' 同じ種類の値が続く所は、まとめて表示形式を変える（1行ずつ変えると、行が多いときに時間がかかるため）
            f0 = 0: r0 = 2
            For r = 2 To cnt + 2
                f1 = 0
                If r <= cnt + 1 Then
                    If VarType(o(r, c)) = vbString Then
                        If o(r, c) <> "" Then f1 = 1
                    ElseIf VarType(o(r, c)) = vbDate Then
                        f1 = 2
                    End If
                End If
                If f1 <> f0 Or r = cnt + 2 Then
                    If f0 = 1 Then wsO.Range(wsO.Cells(r0, c), wsO.Cells(r - 1, c)).NumberFormat = "@"
                    If f0 = 2 Then wsO.Range(wsO.Cells(r0, c), wsO.Cells(r - 1, c)).NumberFormat = "yyyy/mm/dd"
                    f0 = f1: r0 = r
                End If
            Next r
        End If
    Next c
    wsO.Range(wsO.Cells(1, 1), wsO.Cells(cnt + 1, heads.Count)).Value = o
    wsL.Cells(n + 3, 1).Value = "合計": wsL.Cells(n + 3, 2).Value = total
    wsL.Cells(n + 4, 1).Value = "結合シートの行数": wsL.Cells(n + 4, 2).Value = wsO.UsedRange.Rows.Count - 1
    wsL.Cells(n + 5, 1).Value = "点検": wsL.Cells(n + 5, 2).Value = IIf(wsL.Cells(n + 4, 2).Value = total And ngQ = 0, "OK", "要確認")
    wsO.Columns.AutoFit: wsL.Columns.AutoFit
    MergeCore = "CSV " & n & "個、データ " & total & "行をまとめました。点検：" & wsL.Cells(n + 5, 2).Value & vbCrLf & "「" & SHEET_LOG & "」シートで行数と気づいたことを確かめてください。"
End Function

Private Function OneRow(fileName As String, tb As Variant, r As Long, nc As Long, colOf() As Long, width As Long) As Variant
    Dim a() As Variant, c As Long
    ReDim a(1 To width)
    a(1) = fileName
    For c = 1 To nc
        a(colOf(c)) = tb(r, c)
    Next c
    OneRow = a
End Function

Private Function AddNote(a As String, b As String) As String
    AddNote = IIf(a = "", b, a & "／" & b)
End Function

' 数字・日付だけを数値と日付に変える。変えると情報が落ちるものは文字のまま
Private Function ToCell(ByVal s As String) As Variant
    Dim t As String, d As String, p As Variant
    ToCell = s
    t = Trim$(s)
    If t = "" Then
        ToCell = ""
        Exit Function
    End If
    d = Replace(t, "/", "-")
    If d Like "####-#*-#*" Then
        p = Split(d, "-")
        If UBound(p) = 2 Then
            If Len(p(1)) <= 2 And Len(p(2)) <= 2 And IsDigits(CStr(p(1))) And IsDigits(CStr(p(2))) Then
                If CLng(p(1)) >= 1 And CLng(p(1)) <= 12 And CLng(p(2)) >= 1 And CLng(p(0)) >= 1900 Then
                    If CLng(p(2)) <= Day(DateSerial(CLng(p(0)), CLng(p(1)) + 1, 0)) Then ToCell = DateSerial(CLng(p(0)), CLng(p(1)), CLng(p(2)))
                End If
            End If
        End If
        Exit Function
    End If
    d = t
    If Left$(d, 1) = "-" Then d = Mid$(d, 2)
    If d = "" Then Exit Function
    If InStr(d, ",") > 0 Then
        If Not CommaOk(d) Then Exit Function
        d = Replace(d, ",", "")
    End If
    p = Split(d, ".")
    If UBound(p) > 1 Then Exit Function
    If Not IsDigits(CStr(p(0))) Then Exit Function
    If UBound(p) = 1 Then If Not IsDigits(CStr(p(1))) Then Exit Function
    If Len(p(0)) > 1 And Left$(p(0), 1) = "0" Then Exit Function
    If Len(Replace(d, ".", "")) > 15 Then Exit Function
    ToCell = Val(d) * IIf(Left$(t, 1) = "-", -1, 1)
End Function

Private Function CommaOk(ByVal s As String) As Boolean
    Dim p As Variant, i As Long, a As String
    a = s
    If InStr(a, ".") > 0 Then a = Left$(a, InStr(a, ".") - 1)
    p = Split(a, ",")
    If Len(p(0)) < 1 Or Len(p(0)) > 3 Then Exit Function
    For i = 1 To UBound(p)
        If Len(p(i)) <> 3 Then Exit Function
    Next i
    CommaOk = True
End Function

Private Function IsDigits(ByVal s As String) As Boolean
    Dim i As Long
    If s = "" Then Exit Function
    For i = 1 To Len(s)
        If InStr("0123456789", Mid$(s, i, 1)) = 0 Then Exit Function
    Next i
    IsDigits = True
End Function

' カンマ・改行・二重引用符を含む項目にも対応してCSVを表にする
Private Function ParseCsv(ByVal s As String, ByRef nr As Long, ByRef nc As Long, ByRef openQ As Boolean) As Variant
    Dim i As Long, L As Long, ch As String, inQ As Boolean, r As Long, c As Long, out() As Variant, pass As Long
    Dim buf As String
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    Do While Right$(s, 1) = vbLf
        s = Left$(s, Len(s) - 1)
    Loop
    nr = 0: nc = 0: openQ = False
    If s = "" Then
        ParseCsv = Empty
        Exit Function
    End If
    L = Len(s)
    For pass = 1 To 2
        r = 1: c = 1: inQ = False: buf = "": i = 1
        Do While i <= L
            ch = Mid$(s, i, 1)
            If inQ Then
                If ch = """" Then
                    If Mid$(s, i + 1, 1) = """" Then
                        buf = buf & """": i = i + 1
                    Else
                        inQ = False
                    End If
                Else
                    buf = buf & ch
                End If
            ElseIf ch = """" And buf = "" Then
                inQ = True
            ElseIf ch = "," Then
                If pass = 2 Then out(r, c) = buf
                buf = "": c = c + 1
                If c > nc Then nc = c
            ElseIf ch = vbLf Then
                If pass = 2 Then out(r, c) = buf
                buf = "": r = r + 1: c = 1
            Else
                buf = buf & ch
            End If
            i = i + 1
        Loop
        If pass = 2 Then out(r, c) = buf
        If nc < 1 Then nc = 1
        nr = r
        If pass = 1 Then
            ReDim out(1 To nr, 1 To nc)
            For r = 1 To nr
                For c = 1 To nc
                    out(r, c) = ""
                Next c
            Next r
        End If
    Next pass
    openQ = inQ
    ParseCsv = out
End Function

Private Function ReadCsvText(path As String, ByRef enc As String) As String
    Dim st As Object, b() As Byte, s As String
    If FileLen(path) = 0 Then
        enc = "（空）"
        Exit Function
    End If
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.LoadFromFile path
    b = st.Read
    enc = IIf(IsUtf8(b), "UTF-8", "Shift_JIS")
    st.Position = 0: st.Type = 2: st.Charset = IIf(enc = "UTF-8", "utf-8", "shift_jis")
    s = st.ReadText: st.Close
    If Len(s) > 0 Then If AscW(Left$(s, 1)) = -257 Then s = Mid$(s, 2)
    ReadCsvText = s
End Function

Private Function IsUtf8(b() As Byte) As Boolean
    Dim i As Long, k As Long, m As Long
    i = LBound(b)
    Do While i <= UBound(b)
        If b(i) < 128 Then
            k = 0
        ElseIf b(i) >= 194 And b(i) <= 223 Then
            k = 1
        ElseIf b(i) >= 224 And b(i) <= 239 Then
            k = 2
        ElseIf b(i) >= 240 And b(i) <= 244 Then
            k = 3
        Else
            Exit Function
        End If
        If i + k > UBound(b) Then Exit Function
        For m = 1 To k
            If b(i + m) < 128 Or b(i + m) > 191 Then Exit Function
        Next m
        i = i + k + 1
    Loop
    IsUtf8 = True
End Function

Private Function SheetFor(nm As String) As Worksheet
    Dim w As Worksheet
    For Each w In ThisWorkbook.Worksheets
        If w.Name = nm Then
            Set SheetFor = w
            Exit Function
        End If
    Next w
    Set SheetFor = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    SheetFor.Name = nm
End Function
