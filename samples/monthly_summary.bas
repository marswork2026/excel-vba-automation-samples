Attribute VB_Name = "GetsujiShukei"
'==========================================================
' 月次集計マクロ  mars works
' 「データ」シート（日付・区分・金額）から、月×区分の表を「月次集計」シートに作る。
' 列は見出しの名前で探す。集計に入らなかった行は「点検」に件数と行番号を出す。
'==========================================================
Option Explicit
Private Const SHEET_IN As String = "データ"
Private Const SHEET_OUT As String = "月次集計"
Private Const H_DATE As String = "日付"
Private Const H_CAT As String = "区分"
Private Const H_AMT As String = "金額"

Public Sub CreateMonthlySummary()
    Dim w As Worksheet, wsI As Worksheet, wsO As Worksheet, msg As String
    For Each w In ThisWorkbook.Worksheets
        If w.Name = SHEET_IN Then Set wsI = w
        If w.Name = SHEET_OUT Then Set wsO = w
    Next w
    If wsI Is Nothing Then
        MsgBox "「" & SHEET_IN & "」シートがありません。", vbExclamation
        Exit Sub
    End If
    If wsO Is Nothing Then
        Set wsO = ThisWorkbook.Worksheets.Add(After:=wsI)
        wsO.Name = SHEET_OUT
    End If
    On Error GoTo EH
    Application.ScreenUpdating = False
    msg = SummaryCore(wsI, wsO)
    Application.ScreenUpdating = True
    MsgBox msg, vbInformation
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "止まりました：" & Err.Description, vbCritical
End Sub

Private Function SummaryCore(wsI As Worksheet, wsO As Worksheet) As String
    Dim v As Variant, lr As Long, lc As Long, r As Long, c As Long, cd As Long, cc As Long, ca As Long
    Dim cats As Object, mons As Object, sums As Object, k As String, m As Long, m1 As Long, m2 As Long, cat As String
    Dim ng As Long, ngRows As String, inSum As Double, outSum As Double, nOK As Long, nAll As Long, o() As Variant, x As Variant, any1 As Boolean, nm As Long
    If wsO.ProtectContents Then Err.Raise 1001, , "「月次集計」シートが保護されています。「校閲」→「シート保護の解除」を押してから、もう一度実行してください。"
    lr = wsI.UsedRange.Row + wsI.UsedRange.Rows.Count - 1
    lc = wsI.UsedRange.Column + wsI.UsedRange.Columns.Count - 1
    If lr < 2 Then Err.Raise 1001, , "「" & SHEET_IN & "」シートにデータの行がありません。"
    v = wsI.Range(wsI.Cells(1, 1), wsI.Cells(lr, lc + 1)).Value
    For c = 1 To lc
        If Not IsError(v(1, c)) Then
            If Trim$(CStr(v(1, c))) = H_DATE And cd = 0 Then cd = c
            If Trim$(CStr(v(1, c))) = H_CAT And cc = 0 Then cc = c
            If Trim$(CStr(v(1, c))) = H_AMT And ca = 0 Then ca = c
        End If
    Next c
    ' 同じ見出しが2つあると、どちらの列を集計したか分からなくなるので止める
    For c = 1 To lc
        If Not IsError(v(1, c)) Then
            nm = 0
            If cd > 0 And c > cd Then If Trim$(CStr(v(1, c))) = H_DATE Then nm = 1
            If cc > 0 And c > cc Then If Trim$(CStr(v(1, c))) = H_CAT Then nm = 1
            If ca > 0 And c > ca Then If Trim$(CStr(v(1, c))) = H_AMT Then nm = 1
            If nm = 1 Then Err.Raise 1001, , "1行目に「" & Trim$(CStr(v(1, c))) & "」の見出しが2つあります。使わない方の見出しの名前を変えてください。"
        End If
    Next c
    If cd = 0 Or cc = 0 Or ca = 0 Then Err.Raise 1001, , "1行目に「" & H_DATE & "」「" & H_CAT & "」「" & H_AMT & "」の見出しが必要です。"
    Set cats = CreateObject("Scripting.Dictionary"): Set sums = CreateObject("Scripting.Dictionary")
    For r = 2 To lr
        any1 = False
        For c = 1 To lc
            If IsError(v(r, c)) Then
                any1 = True
            ElseIf CStr(v(r, c)) <> "" Then
                any1 = True
            End If
        Next c
        If any1 Then
            nAll = nAll + 1
            If IsNum(v(r, ca)) Then inSum = inSum + v(r, ca)
            If VarType(v(r, cd)) = vbDate And IsNum(v(r, ca)) And Not IsError(v(r, cc)) Then
                cat = Trim$(CStr(v(r, cc))): If cat = "" Then cat = "（区分なし）"
                m = Year(v(r, cd)) * 12 + Month(v(r, cd)) - 1
                If nOK = 0 Or m < m1 Then m1 = m
                If nOK = 0 Or m > m2 Then m2 = m
                If Not cats.Exists(cat) Then cats.Add cat, cats.Count + 2
                k = m & vbTab & cat
                If Not sums.Exists(k) Then sums.Add k, 0#
                sums.Item(k) = sums.Item(k) + v(r, ca)
                nOK = nOK + 1
            Else
                ng = ng + 1
                If ng <= 20 Then ngRows = ngRows & IIf(ngRows = "", "", "、") & r
            End If
        End If
    Next r
    ' 出力先に絞り込みや隠した行が残っていると、結果が見えない行に入るため、先に外す
    If wsO.AutoFilterMode Then wsO.AutoFilterMode = False
    wsO.Rows.Hidden = False
    wsO.Cells.Clear
    If nOK > 0 Then
        nm = m2 - m1 + 1
        If nm > 240 Then Err.Raise 1001, , "日付の幅が20年を超えています。日付の入力を確かめてください。"
        ReDim o(1 To nm + 2, 1 To cats.Count + 2)
        o(1, 1) = "月": o(1, cats.Count + 2) = "合計": o(nm + 2, 1) = "合計"
        For Each x In cats.Keys
            o(1, cats.Item(x)) = x
        Next x
        For c = 2 To cats.Count + 2
            For r = 2 To nm + 2
                o(r, c) = 0
            Next r
        Next c
        For m = m1 To m2
            r = m - m1 + 2
            o(r, 1) = DateSerial(m \ 12, (m Mod 12) + 1, 1)
            For Each x In cats.Keys
                k = m & vbTab & x
                If sums.Exists(k) Then
                    o(r, cats.Item(x)) = sums.Item(k)
                    o(r, cats.Count + 2) = o(r, cats.Count + 2) + sums.Item(k)
                    o(nm + 2, cats.Item(x)) = o(nm + 2, cats.Item(x)) + sums.Item(k)
                    outSum = outSum + sums.Item(k)
                End If
            Next x
        Next m
        o(nm + 2, cats.Count + 2) = outSum
        wsO.Rows(1).NumberFormat = "@"
        wsO.Range(wsO.Cells(2, 1), wsO.Cells(nm + 1, 1)).NumberFormat = "yyyy/mm"
        wsO.Range(wsO.Cells(2, 2), wsO.Cells(nm + 2, cats.Count + 2)).NumberFormat = "#,##0"
        wsO.Range(wsO.Cells(1, 1), wsO.Cells(nm + 2, cats.Count + 2)).Value = o
    End If
    r = nm + 4
    wsO.Cells(r, 1).Value = "点検"
    wsO.Cells(r + 1, 1).Value = "データの行数": wsO.Cells(r + 1, 2).Value = nAll
    wsO.Cells(r + 2, 1).Value = "集計に入った行数": wsO.Cells(r + 2, 2).Value = nOK
    wsO.Cells(r + 3, 1).Value = "入らなかった行数": wsO.Cells(r + 3, 2).Value = ng
    wsO.Cells(r + 4, 1).Value = "入らなかった行（データの行番号・20件まで）": wsO.Cells(r + 4, 2).NumberFormat = "@": wsO.Cells(r + 4, 2).Value = ngRows
    wsO.Cells(r + 5, 1).Value = "データの金額の合計": wsO.Cells(r + 5, 2).Value = inSum
    wsO.Cells(r + 6, 1).Value = "集計表の合計": wsO.Cells(r + 6, 2).Value = outSum
    wsO.Cells(r + 7, 1).Value = "結果": wsO.Cells(r + 7, 2).Value = IIf(nOK > 0 And ng = 0 And Abs(inSum - outSum) < 0.001, "OK", "要確認")
    wsO.Range(wsO.Cells(r + 5, 2), wsO.Cells(r + 6, 2)).NumberFormat = "#,##0"
    wsO.Columns.AutoFit
    SummaryCore = "集計が終わりました。集計に入った行 " & nOK & "／入らなかった行 " & ng & "。点検：" & wsO.Cells(r + 7, 2).Value
End Function

Private Function IsNum(x As Variant) As Boolean
    If IsError(x) Then Exit Function
    Select Case VarType(x)
        Case vbDouble, vbCurrency, vbLong, vbInteger, vbSingle, vbDecimal: IsNum = True
    End Select
End Function
