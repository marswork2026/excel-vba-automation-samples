Attribute VB_Name = "ChohyoSakusei"
'==========================================================
' 帳票自動作成マクロ  mars works
' 「データ」シートの1行から、「ひな形」シートを写した帳票を1枚ずつ、新しいブックに作る。
' ひな形のセルに {宛先} のように見出しの名前を書いておくと、その列の値に置き換わる。
' 元のブックは変えない。何度実行してもよい。
'==========================================================
Option Explicit
Private Const SHEET_IN As String = "データ"
Private Const SHEET_TMP As String = "ひな形"

Public Sub GenerateReports()
    Dim w As Worksheet, wsI As Worksheet, wsT As Worksheet, wb As Workbook, msg As String
    For Each w In ThisWorkbook.Worksheets
        If w.Name = SHEET_IN Then Set wsI = w
        If w.Name = SHEET_TMP Then Set wsT = w
    Next w
    If wsI Is Nothing Or wsT Is Nothing Then
        MsgBox "「" & SHEET_IN & "」と「" & SHEET_TMP & "」のシートが必要です。", vbExclamation
        Exit Sub
    End If
    On Error GoTo EH
    Application.ScreenUpdating = False
    msg = ReportCore(wsI, wsT, wb)
    Application.ScreenUpdating = True
    MsgBox msg, vbInformation
    Exit Sub
EH:
    msg = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True
    On Error GoTo 0
    MsgBox "止まりました：" & msg, vbCritical
End Sub

Private Function ReportCore(wsI As Worksheet, wsT As Worksheet, ByRef wb As Workbook) As String
    Dim v As Variant, lr As Long, lc As Long, r As Long, c As Long, n As Long, tg() As String, tr() As Long, tc() As Long, nt As Long
    Dim cel As Range, h As Object, p1 As Long, p2 As Long, key As String, miss As String, ws As Worksheet, i As Long, any1 As Boolean, er As Long, s As String, dup As String
    lr = wsI.UsedRange.Row + wsI.UsedRange.Rows.Count - 1
    lc = wsI.UsedRange.Column + wsI.UsedRange.Columns.Count - 1
    If lr < 2 Then Err.Raise 1001, , "「" & SHEET_IN & "」シートにデータの行がありません。"
    v = wsI.Range(wsI.Cells(1, 1), wsI.Cells(lr, lc + 1)).Value
    Set h = CreateObject("Scripting.Dictionary")
    For c = 1 To lc
        If Not IsError(v(1, c)) Then
            s = Trim$(CStr(v(1, c)))
            If s <> "" Then
                If h.Exists(s) Then
                    dup = dup & "{" & s & "}"
                Else
                    h.Add s, c
                End If
            End If
        End If
    Next c
    For Each cel In wsT.UsedRange.Cells
        If Not cel.HasFormula Then
            If Not IsError(cel.Value) Then
                s = CStr(cel.Value): p1 = InStr(s, "{")
                If p1 > 0 Then
                    nt = nt + 1: ReDim Preserve tg(1 To nt): ReDim Preserve tr(1 To nt): ReDim Preserve tc(1 To nt)
                    tg(nt) = s: tr(nt) = cel.Row: tc(nt) = cel.Column
                    Do While p1 > 0
                        p2 = InStr(p1, s, "}")
                        If p2 = 0 Then
                            miss = miss & Mid$(s, p1) & "（閉じる } がない） "
                            Exit Do
                        End If
                        key = Mid$(s, p1 + 1, p2 - p1 - 1)
                        If Not h.Exists(key) Then miss = miss & "{" & key & "} "
                        If InStr(dup, "{" & key & "}") > 0 Then Err.Raise 1001, , "データの1行目に「" & key & "」の見出しが2つあります。使わない方の見出しの名前を変えてください。"
                        p1 = InStr(p2, s, "{")
                    Loop
                End If
            End If
        End If
    Next cel
    If nt = 0 Then Err.Raise 1001, , "「" & SHEET_TMP & "」に {見出しの名前} の目印がありません。"
    If miss <> "" Then Err.Raise 1001, , "データの見出しにない目印があります：" & miss
    For r = 2 To lr
        any1 = False: er = 0
        For c = 1 To lc
            If IsError(v(r, c)) Then
                er = er + 1
            ElseIf CStr(v(r, c)) <> "" Then
                any1 = True
            End If
        Next c
        If er > 0 Then Err.Raise 1001, , "データの" & r & "行目にエラーの値（#N/Aなど）があります。直してから実行してください。"
        If any1 Then
            If wb Is Nothing Then
                wsT.Copy
                Set wb = ActiveWorkbook
            Else
                wsT.Copy After:=wb.Worksheets(wb.Worksheets.Count)
            End If
            Set ws = wb.Worksheets(wb.Worksheets.Count)
            n = n + 1
            ws.Name = "帳票_" & Format$(n, "000")
            For i = 1 To nt
                FillCell ws.Cells(tr(i), tc(i)), tg(i), v, r, h
            Next i
        End If
    Next r
    If n = 0 Then Err.Raise 1001, , "データの行がありません。"
    ReportCore = "帳票を" & n & "枚、新しいブックに作りました。中身を確かめてから、名前を付けて保存してください。"
End Function

' 目印だけのセルは元の値（数値・日付）のまま、文の中の目印は文字として置き換える
Private Sub FillCell(cel As Range, ByVal s As String, v As Variant, r As Long, h As Object)
    Dim k As Variant, x As Variant
    If Left$(s, 1) = "{" And InStr(s, "}") = Len(s) Then
        x = v(r, h.Item(Mid$(s, 2, Len(s) - 2)))
        If VarType(x) = vbString Then
            If x <> "" Then If InStr("0123456789=+-@", Left$(x, 1)) > 0 Then cel.NumberFormat = "@"
        ElseIf VarType(x) = vbDate And cel.NumberFormat = "General" Then
            cel.NumberFormat = "yyyy/mm/dd"
        End If
        cel.Value = x
    Else
        For Each k In h.Keys
            If InStr(s, "{" & k & "}") > 0 Then
                x = v(r, h.Item(k))
                If VarType(x) = vbDate Then x = Format$(x, "yyyy/m/d")
                s = Replace(s, "{" & k & "}", CStr(x))
            End If
        Next k
        ' 「3-4」「001」「=…」のような文が、日付・数値・数式に変わらないようにする（表示形式を決めてあるセルはそのまま）
        If cel.NumberFormat = "General" Then
            If IsDate(s) Or IsNumeric(s) Or Left$(s, 1) = "=" Then cel.NumberFormat = "@"
        End If
        cel.Value = s
    End If
End Sub
