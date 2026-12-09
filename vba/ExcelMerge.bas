Attribute VB_Name = "ExcelMerge"
'==============================================================
' フォルダ内の Excel / CSV を1つにまとめ、集計表を作るマクロ
'
' 使い方：
'   1. このモジュールを入れたブック（.xlsm）を開く
'   2. 「MergeAndSummarize」マクロを実行する
'   3. 結合したいファイルが入ったフォルダを選ぶ
'   → 「結合データ」シートと「〇〇別集計」シートが作られます
'
' 集計の設定は、下の2つの定数を書き換えてください。
'==============================================================
Option Explicit

Private Const GROUP_HEADER As String = "商品名"      ' この列の値ごとに集計する
Private Const SUM_HEADERS As String = "数量,売上"    ' 合計する列（カンマ区切り）
Private Const SOURCE_HEADER As String = "元ファイル"

'--- ボタンやマクロ一覧から実行する入口 ---
Public Sub MergeAndSummarize()
    Dim folderPath As String
    With Application.FileDialog(4) ' msoFileDialogFolderPicker
        .Title = "結合するファイルが入ったフォルダを選んでください"
        If .Show <> -1 Then Exit Sub
        folderPath = .SelectedItems(1)
    End With
    RunMerge folderPath, True
End Sub

'--- 本体（フォルダを指定して実行） ---
Public Function RunMerge(ByVal folderPath As String, Optional ByVal showMessage As Boolean = False) As Long
    Dim wsData As Worksheet, src As Workbook, ws As Worksheet
    Dim headers As Object, files As Collection, f As Variant
    Dim outRow As Long, fileCount As Long

    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"
    Set files = ListFiles(folderPath)
    If files.Count = 0 Then
        If showMessage Then MsgBox "フォルダに Excel / CSV ファイルがありません。" & vbCrLf & folderPath, vbExclamation
        Exit Function
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo Fail

    Set wsData = GetCleanSheet("結合データ")
    Set headers = CreateObject("Scripting.Dictionary")
    headers.Add SOURCE_HEADER, 1
    wsData.Cells(1, 1).Value = SOURCE_HEADER
    outRow = 2

    For Each f In files
        Set src = Workbooks.Open(Filename:=folderPath & f, ReadOnly:=True, UpdateLinks:=0, Local:=True)
        For Each ws In src.Worksheets
            outRow = CopySheet(ws, wsData, headers, outRow, CStr(f))
        Next ws
        src.Close SaveChanges:=False
        Set src = Nothing
        fileCount = fileCount + 1
    Next f

    FormatSheet wsData, headers.Count
    wsData.Range("A1").Resize(outRow - 1, headers.Count).AutoFilter

    Dim summaryName As String
    If headers.Exists(GROUP_HEADER) Then summaryName = BuildSummary(wsData, headers, outRow - 1)

    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    RunMerge = outRow - 2

    If showMessage Then
        MsgBox fileCount & " 個のファイルから " & (outRow - 2) & " 行をまとめました。" & _
               IIf(summaryName <> "", vbCrLf & "「" & summaryName & "」シートに集計結果があります。", ""), vbInformation
    End If
    Exit Function

Fail:
    Dim msg As String: msg = Err.Description
    If Not src Is Nothing Then src.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    If showMessage Then MsgBox "エラーが発生しました：" & msg, vbCritical Else Err.Raise vbObjectError + 1, , msg
    RunMerge = -1
End Function

'--- 対象ファイルの一覧（このブック自身と一時ファイルは除く） ---
Private Function ListFiles(ByVal folderPath As String) As Collection
    Dim result As New Collection, name As String, ext As String
    name = Dir(folderPath & "*.*")
    Do While name <> ""
        ext = LCase$(Mid$(name, InStrRev(name, ".") + 1))
        If (ext = "xlsx" Or ext = "xlsm" Or ext = "xls" Or ext = "csv") _
           And Left$(name, 2) <> "~$" _
           And LCase$(folderPath & name) <> LCase$(ThisWorkbook.FullName) Then
            result.Add name
        End If
        name = Dir()
    Loop
    Set ListFiles = result
End Function

'--- 1シート分を、列名をそろえて書き写す ---
Private Function CopySheet(ByVal ws As Worksheet, ByVal wsData As Worksheet, ByVal headers As Object, _
                           ByVal outRow As Long, ByVal fileName As String) As Long
    Dim data As Variant, r As Long, c As Long, k As Long, h As String, isBlank As Boolean
    CopySheet = outRow
    If Application.WorksheetFunction.CountA(ws.UsedRange) = 0 Then Exit Function
    data = ws.UsedRange.Value
    If Not IsArray(data) Then Exit Function
    If UBound(data, 1) < 2 Then Exit Function

    Dim colMap() As Long: ReDim colMap(1 To UBound(data, 2))
    For c = 1 To UBound(data, 2)
        h = Trim$(CStr(data(1, c)))
        If h <> "" Then
            If Not headers.Exists(h) Then
                headers.Add h, headers.Count + 1
                wsData.Cells(1, headers(h)).Value = h
            End If
            colMap(c) = headers(h)
        End If
    Next c

    Dim outArr() As Variant: ReDim outArr(1 To UBound(data, 1) - 1, 1 To headers.Count)
    For r = 2 To UBound(data, 1)
        isBlank = True
        For c = 1 To UBound(data, 2)
            If Not IsEmpty(data(r, c)) Then isBlank = False: Exit For
        Next c
        If Not isBlank Then
            k = k + 1
            outArr(k, 1) = fileName
            For c = 1 To UBound(data, 2)
                If colMap(c) > 0 Then outArr(k, colMap(c)) = data(r, c)
            Next c
        End If
    Next r

    If k > 0 Then wsData.Cells(outRow, 1).Resize(k, headers.Count).Value = outArr
    CopySheet = outRow + k
End Function

'--- 集計シートを作る ---
Private Function BuildSummary(ByVal wsData As Worksheet, ByVal headers As Object, ByVal lastRow As Long) As String
    Dim sumCols As Variant, sumIdx() As Long, i As Long, n As Long
    sumCols = Split(SUM_HEADERS, ",")
    ReDim sumIdx(0 To UBound(sumCols))
    For i = 0 To UBound(sumCols)
        sumCols(i) = Trim$(sumCols(i))
        If headers.Exists(sumCols(i)) Then sumIdx(i) = headers(sumCols(i))
    Next i

    Dim groups As Object: Set groups = CreateObject("Scripting.Dictionary")
    Dim data As Variant, r As Long, key As String, vals As Variant
    data = wsData.Range("A1").Resize(lastRow, headers.Count).Value
    For r = 2 To lastRow
        key = CStr(data(r, headers(GROUP_HEADER)))
        If Not groups.Exists(key) Then
            ReDim vals(0 To UBound(sumCols) + 1)
            For i = 0 To UBound(vals): vals(i) = 0: Next i
        Else
            vals = groups(key)
        End If
        vals(0) = vals(0) + 1
        For i = 0 To UBound(sumCols)
            If sumIdx(i) > 0 Then
                If IsNumeric(data(r, sumIdx(i))) And Not IsEmpty(data(r, sumIdx(i))) Then vals(i + 1) = vals(i + 1) + CDbl(data(r, sumIdx(i)))
            End If
        Next i
        groups(key) = vals
    Next r

    Dim ws As Worksheet, name As String, keys As Variant
    name = GROUP_HEADER & "別集計"
    Set ws = GetCleanSheet(name)
    ws.Move Before:=ThisWorkbook.Worksheets(1)

    n = UBound(sumCols) + 3
    ws.Cells(1, 1).Value = GROUP_HEADER
    ws.Cells(1, 2).Value = "件数"
    For i = 0 To UBound(sumCols): ws.Cells(1, i + 3).Value = sumCols(i): Next i

    keys = groups.keys
    SortStrings keys
    Dim outArr() As Variant: ReDim outArr(1 To groups.Count, 1 To n)
    For r = 0 To UBound(keys)
        vals = groups(keys(r))
        outArr(r + 1, 1) = keys(r)
        For i = 0 To UBound(vals): outArr(r + 1, i + 2) = vals(i): Next i
    Next r
    ws.Cells(2, 1).Resize(groups.Count, n).Value = outArr

    Dim totalRow As Long: totalRow = groups.Count + 2
    ws.Cells(totalRow, 1).Value = "合計"
    For i = 2 To n
        ws.Cells(totalRow, i).Formula = "=SUM(" & ws.Cells(2, i).Address(False, False) & ":" & ws.Cells(totalRow - 1, i).Address(False, False) & ")"
    Next i

    FormatSheet ws, n
    ws.Range(ws.Cells(2, 2), ws.Cells(totalRow, n)).NumberFormatLocal = "#,##0"
    With ws.Range(ws.Cells(totalRow, 1), ws.Cells(totalRow, n))
        .Interior.Color = RGB(221, 235, 247)
        .Font.Bold = True
    End With
    ws.Activate
    BuildSummary = name
End Function

'--- 見た目を整える ---
Private Sub FormatSheet(ByVal ws As Worksheet, ByVal nCols As Long)
    Dim rng As Range
    Set rng = ws.Range("A1").CurrentRegion
    rng.Borders.LineStyle = 1
    rng.Borders.Color = RGB(191, 191, 191)
    With ws.Range("A1").Resize(1, nCols)
        .Interior.Color = RGB(31, 78, 120)
        .Font.Color = vbWhite
        .Font.Bold = True
        .HorizontalAlignment = -4108 ' xlCenter
    End With
    ws.Columns("A").Resize(, nCols).AutoFit
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

'--- シートを用意する（あれば中身を消す） ---
Private Function GetCleanSheet(ByVal name As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(name)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.name = name
    Else
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
        ws.Cells.Clear
    End If
    Set GetCleanSheet = ws
End Function

'--- 文字列の並べ替え（件数が少ない前提の単純な方法） ---
Private Sub SortStrings(ByRef arr As Variant)
    Dim i As Long, j As Long, tmp As Variant
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If StrComp(arr(i), arr(j), vbTextCompare) > 0 Then tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
        Next j
    Next i
End Sub
