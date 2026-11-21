Attribute VB_Name = "modSetup"
Option Explicit
'==========================================================
' 簡易版ブックを作る（build.ps1 から1回だけ呼ぶ。作成後このモジュールは削除される）
'==========================================================

Private Const N_INPUT As Long = 500

Public Sub SetupSimple(ByVal path As String)
    Dim wb As Workbook
    Set wb = ThisWorkbook
    Application.DisplayAlerts = False
    Do While wb.Worksheets.Count < 5
        wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    Loop
    Do While wb.Worksheets.Count > 5
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    wb.Worksheets(1).Name = SH_RSV
    wb.Worksheets(2).Name = SH_GANTT
    wb.Worksheets(3).Name = SH_PGANTT
    wb.Worksheets(4).Name = SH_MONTH
    wb.Worksheets(5).Name = SH_SET

    SetupSettings wb.Worksheets(SH_SET)
    wb.Names.Add Name:="炉一覧", RefersTo:="=OFFSET('" & SH_SET & "'!$A$4,0,0,MAX(1,COUNTA('" & SH_SET & "'!$A$4:$A$43)),1)"
    wb.Names.Add Name:="治具一覧", RefersTo:="=OFFSET('" & SH_SET & "'!$E$4,0,0,MAX(1,COUNTA('" & SH_SET & "'!$E$4:$E$43)),1)"
    SetupReserve wb.Worksheets(SH_RSV)
    SetupGantt wb.Worksheets(SH_GANTT), 0
    SetupGantt wb.Worksheets(SH_PGANTT), 1
    SetupGantt wb.Worksheets(SH_MONTH), 2

    wb.Worksheets(SH_RSV).Activate
    wb.SaveAs path, FileFormat:=52
    Application.DisplayAlerts = True
End Sub

'--- 設定 ---
Private Sub SetupSettings(ByVal ws As Worksheet)
    Dim y As Long, i As Long, hol As Variant
    Title ws, "設定（炉・治具・稼働時間・休日）", _
        "ここに登録した炉と治具が、予約シートのプルダウンに出ます。炉が使えない期間は使用可否を×にしてください。色の列はセルを塗りつぶすと、その色でガントに描きます（塗りなし＝自動）。"

    HeadCells ws.Range("A3:D3"), Array("炉名", "使用可否", "メモ", "色")
    HeadCells ws.Range("E3:G3"), Array("治具名", "保有数", "色")
    HeadCells ws.Range("H3:I3"), Array("項目", "値")
    HeadCells ws.Range("K3"), Array("休日一覧")
    ws.Columns("A").ColumnWidth = 16
    ws.Columns("B").ColumnWidth = 8
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D").ColumnWidth = 5
    ws.Columns("E").ColumnWidth = 16
    ws.Columns("F").ColumnWidth = 8
    ws.Columns("G").ColumnWidth = 5
    ws.Columns("H").ColumnWidth = 22
    ws.Columns("I").ColumnWidth = 8
    ws.Columns("J").ColumnWidth = 2
    ws.Columns("K").ColumnWidth = 14

    PutRow ws, 4, 1, Array("真空炉1号", "○", "〜1200℃")
    PutRow ws, 5, 1, Array("雰囲気炉(N2)", "○", "〜1000℃")
    PutRow ws, 6, 1, Array("焼戻し炉", "○", "〜700℃")
    PutRow ws, 4, 5, Array("焼入れラック", 2)
    PutRow ws, 5, 5, Array("真空トレイ", 1)
    PutRow ws, 6, 5, Array("焼戻しカゴ", 4)
    ' 色（サンプル。塗りなしにすると自動の色）
    ws.Range("D4").Interior.Color = RGB(91, 155, 213)
    ws.Range("D5").Interior.Color = RGB(112, 173, 71)
    ws.Range("D6").Interior.Color = RGB(237, 125, 49)
    ws.Range("G4").Interior.Color = RGB(142, 105, 184)
    ws.Range("G5").Interior.Color = RGB(70, 170, 170)
    ws.Range("G6").Interior.Color = RGB(230, 130, 170)
    With ws.Range("D4:D43,G4:G43").Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
    End With

    ws.Range("H4").Value = "始業"
    ws.Range("I4").Value = TimeSerial(8, 0, 0)
    ws.Range("H5").Value = "終業"
    ws.Range("I5").Value = TimeSerial(17, 0, 0)
    ws.Range("I4:I5").NumberFormatLocal = "h:mm"
    ws.Range("H6").Value = "土日休み"
    ws.Range("I6").Value = "○"
    ws.Range("H7").Value = "ガントの夜・休日を詰める"
    ws.Range("I7").Value = "○"
    ws.Range("H9").Value = "※ 1時間単位。始業・終業は「8:00」のように入れる。"
    ws.Range("H9").Font.Size = 9
    ws.Range("H9").Font.Color = RGB(89, 89, 89)

    y = Year(Date)
    hol = Array(DateSerial(y, 12, 29), DateSerial(y, 12, 30), DateSerial(y, 12, 31), _
                DateSerial(y + 1, 1, 1), DateSerial(y + 1, 1, 2), DateSerial(y + 1, 1, 3))
    For i = 0 To UBound(hol)
        ws.Cells(4 + i, 11).Value = hol(i)
    Next i
    ws.Range("K4:K203").NumberFormatLocal = "yyyy/m/d(aaa)"

    InputFill ws.Range("A4:C43")
    InputFill ws.Range("E4:F43")
    InputFill ws.Range("I4:I7")
    InputFill ws.Range("K4:K203")
    ListValidation ws.Range("B4:B43"), "○,×"
    ListValidation ws.Range("I6:I7"), "○,×"
    With ws.Range("F4:F43").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlGreaterEqual, Formula1:="1"
    End With
    FreezeAt ws, 4, 1
End Sub

'--- 予約 ---
Private Sub SetupReserve(ByVal ws As Worksheet)
    Dim hdr As Variant, w As Variant, i As Long, d0 As Date, r As Long, last As Long, b As Object

    Title ws, "予約（1行＝熱処理1回）", _
        "黄色を入力 →［自動割付］。開始・終了・取出しはマクロが入れます。開始は手で直してもよく、直したら［チェック］。ロックに○の行は自動割付で動きません。納期・開始はダブルクリックでカレンダー。"
    hdr = Array("No", "品番", "処理", "炉", "治具", "個数", "処理時間(h)", "納期", "優先", _
                "開始", "終了", "取出し", "ロック", "チェック")
    w = Array(5, 10, 11, 14, 13, 5, 8, 11, 5, 14, 14, 14, 6, 34)
    For i = 0 To UBound(hdr)
        ws.Cells(R_HDR, i + 1).Value = hdr(i)
        ws.Columns(i + 1).ColumnWidth = w(i)
    Next i
    With ws.Range(ws.Cells(R_HDR, 1), ws.Cells(R_HDR, N_COLS))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(68, 84, 106)
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Range(ws.Cells(R_HDR, C_START), ws.Cells(R_HDR, C_REL)).Interior.Color = RGB(47, 85, 151)
    ws.Rows(R_HDR).RowHeight = 30

    last = R_ROW0 + N_INPUT - 1
    ' No は自動
    ws.Range(ws.Cells(R_ROW0, C_NO), ws.Cells(last, C_NO)).Formula = "=IF(B" & R_ROW0 & "="""","""",ROW()-" & (R_ROW0 - 1) & ")"
    ws.Range(ws.Cells(R_ROW0, C_NO), ws.Cells(last, C_NO)).HorizontalAlignment = xlCenter
    InputFill ws.Range(ws.Cells(R_ROW0, C_PART), ws.Cells(last, C_PRI))
    InputFill ws.Range(ws.Cells(R_ROW0, C_LOCK), ws.Cells(last, C_LOCK))
    ws.Range(ws.Cells(R_ROW0, C_START), ws.Cells(last, C_REL)).Font.Color = RGB(0, 70, 170)
    ws.Range(ws.Cells(R_ROW0, C_DUE), ws.Cells(last, C_DUE)).NumberFormatLocal = "m/d(aaa)"
    ws.Range(ws.Cells(R_ROW0, C_START), ws.Cells(last, C_REL)).NumberFormatLocal = "m/d(aaa) h:mm"
    ws.Range(ws.Cells(R_ROW0, C_QTY), ws.Cells(last, C_PRI)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(R_ROW0, C_LOCK), ws.Cells(last, C_LOCK)).HorizontalAlignment = xlCenter

    ListValidation ws.Range(ws.Cells(R_ROW0, C_FURN), ws.Cells(last, C_FURN)), "=炉一覧"
    ListValidation ws.Range(ws.Cells(R_ROW0, C_JIG), ws.Cells(last, C_JIG)), "=治具一覧"
    ListValidation ws.Range(ws.Cells(R_ROW0, C_PRI), ws.Cells(last, C_PRI)), "1,2,3,4,5"
    ListValidation ws.Range(ws.Cells(R_ROW0, C_LOCK), ws.Cells(last, C_LOCK)), LOCK_MARK
    With ws.Range(ws.Cells(R_ROW0, C_QTY), ws.Cells(last, C_QTY)).Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlGreaterEqual, Formula1:="1"
    End With
    With ws.Range(ws.Cells(R_ROW0, C_HOURS), ws.Cells(last, C_HOURS)).Validation
        .Delete
        .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlGreater, Formula1:="0"
    End With

    ' サンプル（明日以降の最初の平日を d0 とする）
    d0 = Date + 1
    Do While Weekday(d0, vbMonday) >= 6
        d0 = d0 + 1
    Loop
    r = R_ROW0
    SampleRow ws, r + 0, "A-1001", "焼入れ", "雰囲気炉(N2)", "焼入れラック", 1, 7, d0 + 6, 2
    SampleRow ws, r + 1, "B-2001", "真空焼入れ", "真空炉1号", "真空トレイ", 1, 12, d0 + 5, 1
    SampleRow ws, r + 2, "A-1002", "焼入れ", "雰囲気炉(N2)", "焼入れラック", 2, 7, d0 + 7, 3
    SampleRow ws, r + 3, "A-1001", "焼戻し", "焼戻し炉", "焼戻しカゴ", 1, 5, d0 + 6, 2
    SampleRow ws, r + 4, "C-3001", "焼鈍", "真空炉1号", "真空トレイ", 1, 10, d0 + 2, 3
    SampleRow ws, r + 5, "B-2001", "焼戻し", "焼戻し炉", "焼戻しカゴ", 1, 4, d0 + 6, 1
    SampleRow ws, r + 6, "D-4001", "浸炭", "雰囲気炉(N2)", "焼入れラック", 1, 16, d0 + 8, 2
    SampleRow ws, r + 7, "A-1002", "焼戻し", "焼戻し炉", "焼戻しカゴ", 2, 5, d0 + 7, 3
    ' 2行目はロック（d0 の 8:00 開始）
    ws.Cells(r + 1, C_START).Value = d0 + TimeSerial(8, 0, 0)
    ws.Cells(r + 1, C_LOCK).Value = LOCK_MARK

    ' ボタン
    Set b = ws.Buttons.Add(ws.Cells(1, C_START).Left, 3, 100, 26)
    b.Caption = "自動割付"
    b.OnAction = "AutoScheduleButton"
    Set b = ws.Buttons.Add(ws.Cells(1, C_START).Left + 106, 3, 80, 26)
    b.Caption = "チェック"
    b.OnAction = "CheckButton"
    Set b = ws.Buttons.Add(ws.Cells(1, C_START).Left + 192, 3, 90, 26)
    b.Caption = "ガント更新"
    b.OnAction = "DrawGanttButton"
    ws.Rows(1).RowHeight = 24

    FreezeAt ws, R_ROW0, 3
End Sub

Private Sub SampleRow(ByVal ws As Worksheet, ByVal r As Long, ByVal part As String, ByVal proc As String, _
                      ByVal furn As String, ByVal jig As String, ByVal qty As Long, ByVal hrs As Double, _
                      ByVal due As Date, ByVal pri As Long)
    ws.Cells(r, C_PART).Value = part
    ws.Cells(r, C_PROC).Value = proc
    ws.Cells(r, C_FURN).Value = furn
    ws.Cells(r, C_JIG).Value = jig
    ws.Cells(r, C_QTY).Value = qty
    ws.Cells(r, C_HOURS).Value = hrs
    ws.Cells(r, C_DUE).Value = due
    ws.Cells(r, C_PRI).Value = pri
End Sub

'--- ガント（kind: 0 = ガント、1 = 品番ガント、2 = 月間）---
Private Sub SetupGantt(ByVal ws As Worksheet, ByVal kind As Long)
    Dim x As Double, lc As Long
    ws.Range("A1").Value = "表示開始日"
    ws.Range("A2").Value = "日数"
    ws.Range("B1").NumberFormatLocal = "yyyy/m/d"
    If kind = 2 Then ws.Range("B2").Value = 42 Else ws.Range("B2").Value = 14
    InputFill ws.Range("B1:B2")
    ws.Range("A1:A2").Font.Size = 9
    ws.Columns(1).ColumnWidth = 16
    ws.Columns(2).ColumnWidth = 14
    If kind = 2 Then
        ws.Range(ws.Columns(3), ws.Columns(3 + 92)).ColumnWidth = 7
        lc = 10
    Else
        ws.Range(ws.Columns(3), ws.Columns(3 + 31 * 24)).ColumnWidth = 2.2
        lc = 26
    End If
    ws.Rows("1:2").RowHeight = 16
    x = ws.Cells(1, 3).Left + 4
    AddButton ws, x, 90, "ガント更新", "DrawGanttButton"
    AddButton ws, x + 96, 56, "← 前週", "PrevWeek"
    AddButton ws, x + 156, 44, "今日", "GoToday"
    AddButton ws, x + 204, 56, "次週 →", "NextWeek"
    Select Case kind
    Case 0
        ws.Cells(1, lc).Value = "表示開始日が空欄なら前日から（日数は最大31）。夜・休日を1列に詰めるかは設定シートで切り替え。"
        ws.Cells(2, lc).Value = "塗り＝処理中　斜線＝取出し待ち　灰色＝稼働時間外（夜・休）　赤＝炉の重なり・治具不足　治具は保有数の分だけ行を分け、使っている品番を表示（足りない分は「不足」の行）"
    Case 1
        ws.Cells(1, lc).Value = "表示開始日が空欄なら前日から（日数は最大31）。夜・休日を1列に詰めるかは設定シートで切り替え。"
        ws.Cells(2, lc).Value = "1行＝1品番。塗り＝処理中　斜線＝取出し待ち　灰色＝稼働時間外（夜・休）　赤い縦線＝納期　赤字＝納期遅れ"
    Case Else
        ws.Cells(1, lc).Value = "1列＝1日。表示開始日が空欄なら今週の月曜から（日数は最大92）。"
        ws.Cells(2, lc).Value = "炉の行＝その日に処理する品番　品番の行＝その日の処理　斜線＝取出し待ちだけの日　赤＝炉の重なり　赤い縦線＝納期　赤字＝納期遅れ"
    End Select
    ws.Range(ws.Cells(1, lc), ws.Cells(2, lc)).Font.Size = 9
    ws.Range(ws.Cells(1, lc), ws.Cells(2, lc)).Font.Color = RGB(89, 89, 89)
    FreezeAt ws, 5, 3
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal x As Double, ByVal w As Double, ByVal cap As String, ByVal macro As String)
    Dim b As Object
    Set b = ws.Buttons.Add(x, 2, w, 28)
    b.Caption = cap
    b.OnAction = macro
End Sub

'--- 共通 ---
Private Sub Title(ByVal ws As Worksheet, ByVal t As String, ByVal note As String)
    ws.Range("A1").Value = t
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A2").Value = note
    ws.Range("A2").Font.Size = 9
    ws.Range("A2").Font.Color = RGB(89, 89, 89)
End Sub

Private Sub HeadCells(ByVal rng As Range, ByVal names As Variant)
    Dim i As Long
    For i = 0 To UBound(names)
        rng.Cells(1, i + 1).Value = names(i)
    Next i
    With rng
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(68, 84, 106)
        .HorizontalAlignment = xlCenter
    End With
End Sub

Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal vals As Variant)
    Dim i As Long
    For i = 0 To UBound(vals)
        ws.Cells(r, c + i).Value = vals(i)
    Next i
End Sub

Private Sub InputFill(ByVal rng As Range)
    rng.Interior.Color = RGB(255, 242, 204)
End Sub

Private Sub ListValidation(ByVal rng As Range, ByVal lst As String)
    On Error Resume Next
    rng.Validation.Delete
    On Error GoTo 0
    With rng.Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=lst
        .IgnoreBlank = True
    End With
End Sub

Private Sub FreezeAt(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitColumn = c - 1
    ActiveWindow.SplitRow = r - 1
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub
