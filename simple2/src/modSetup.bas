Attribute VB_Name = "modSetup"
Option Explicit
'==========================================================
' 簡易版2のブックを作る（build.ps1 から1回だけ呼ぶ。作成後このモジュールは削除される）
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
    ListValidation wb.Worksheets(SH_SET).Range("M4:M43"), "=炉一覧"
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
    Dim y As Long, i As Long, hol As Variant, d As Date
    Title ws, "設定（炉・治具・稼働時間・休日・炉の停止期間）", _
        "ここに登録した炉と治具が、予定シートのプルダウンに出ます。炉が使えない期間（点検・故障など）は右の「炉の停止期間」に時間単位で入れてください（ずっと使えないときは停止終了を遠い先の日付に）。色の列はセルを塗りつぶすと、その色で予定表に描きます（塗りなし＝自動）。"

    HeadCells ws.Range("A3:C3"), Array("炉名", "メモ", "色")
    HeadCells ws.Range("E3:G3"), Array("治具名", "保有数", "色")
    HeadCells ws.Range("H3:I3"), Array("項目", "値")
    HeadCells ws.Range("K3"), Array("休日一覧")
    HeadCells ws.Range("M3:Q3"), Array("停止する炉", "停止開始", "停止終了", "理由", "エラー")
    ws.Columns("A").ColumnWidth = 16
    ws.Columns("B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 5
    ws.Columns("D").ColumnWidth = 2
    ws.Columns("E").ColumnWidth = 16
    ws.Columns("F").ColumnWidth = 8
    ws.Columns("G").ColumnWidth = 5
    ws.Columns("H").ColumnWidth = 22
    ws.Columns("I").ColumnWidth = 8
    ws.Columns("J").ColumnWidth = 2
    ws.Columns("K").ColumnWidth = 14
    ws.Columns("L").ColumnWidth = 2
    ws.Columns("M").ColumnWidth = 14
    ws.Columns("N").ColumnWidth = 15
    ws.Columns("O").ColumnWidth = 15
    ws.Columns("P").ColumnWidth = 14
    ws.Columns("Q").ColumnWidth = 18

    PutRow ws, 4, 1, Array("真空炉1号", "〜1200℃")
    PutRow ws, 5, 1, Array("雰囲気炉(N2)", "〜1000℃")
    PutRow ws, 6, 1, Array("焼戻し炉", "〜700℃")
    PutRow ws, 4, 5, Array("焼入れラック", 2)
    PutRow ws, 5, 5, Array("真空トレイ", 1)
    PutRow ws, 6, 5, Array("焼戻しカゴ", 4)
    ' 色（サンプル。塗りなしにすると自動の色）
    ws.Range("C4").Interior.Color = RGB(91, 155, 213)
    ws.Range("C5").Interior.Color = RGB(112, 173, 71)
    ws.Range("C6").Interior.Color = RGB(237, 125, 49)
    ws.Range("G4").Interior.Color = RGB(142, 105, 184)
    ws.Range("G5").Interior.Color = RGB(70, 170, 170)
    ws.Range("G6").Interior.Color = RGB(230, 130, 170)
    With ws.Range("C4:C43,G4:G43").Borders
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
    ws.Range("H7").Value = "予定表の夜・休日を詰める"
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

    ' 炉の停止期間（サンプル：3営業日目の 8:00〜17:00 に真空炉1号を点検）
    ws.Range("N4:O43").NumberFormatLocal = "m/d(aaa) h:mm"
    d = NextWorkday(NextWorkday(NextWorkday(Date)))
    PutRow ws, 4, ST_COL0, Array("真空炉1号", d + TimeSerial(8, 0, 0), d + TimeSerial(17, 0, 0), "定期点検")
    ws.Range("M45").Value = "※ 停止期間にかかる予約は［問題を確認］でエラー列に「炉停止中」。開始・終了はダブルクリックでカレンダー（時刻は0〜23時）。Q 列のエラーが出た行は使われません。"
    ws.Range("M45").Font.Size = 9
    ws.Range("M45").Font.Color = RGB(89, 89, 89)

    InputFill ws.Range("A4:B43")
    InputFill ws.Range("E4:F43")
    InputFill ws.Range("I4:I7")
    InputFill ws.Range("K4:K203")
    InputFill ws.Range("M4:P43")
    ListValidation ws.Range("I6:I7"), "○,×"
    With ws.Range("F4:F43").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, Operator:=xlGreaterEqual, Formula1:="1"
    End With
    FreezeAt ws, 4, 1
End Sub

'--- 予約 ---
Private Sub SetupReserve(ByVal ws As Worksheet)
    Dim hdr As Variant, w As Variant, i As Long, d0 As Date, d1 As Date, r As Long, last As Long, b As Object

    Title ws, "予定（1行＝熱処理1回）", _
        "黄色を入力（開始も手で入れる）。終了は 開始＋処理時間 で自動（手では変えられません）。入れたら［問題を確認］で炉・治具の重なりなどをエラー列に出します。納期・開始はダブルクリックでカレンダー。終わったら 完了 をダブルクリックで「済」（行が灰色になり、その行は確認しません）。"
    hdr = Array("No", "品番", "処理", "炉", "治具", "処理時間(h)", "納期", "開始", "終了(自動)", "完了", "エラー")
    w = Array(5, 10, 11, 14, 13, 8, 11, 14, 14, 6, 40)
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
    ws.Cells(R_HDR, C_END).Interior.Color = RGB(47, 85, 151)
    ws.Rows(R_HDR).RowHeight = 30

    last = R_ROW0 + N_INPUT - 1
    ' No は自動（マクロが入れる。手で変えても戻る）。入力欄でないことが分かるよう灰色に
    With ws.Range(ws.Cells(R_ROW0, C_NO), ws.Cells(last, C_NO))
        .HorizontalAlignment = xlCenter
        .Interior.Color = RGB(242, 242, 242)
    End With
    ' 終了 = 開始 + 処理時間（マクロが入れる。手で変えても戻る）。入力欄でないことが分かるよう灰色に
    With ws.Range(ws.Cells(R_ROW0, C_END), ws.Cells(last, C_END))
        .Font.Color = RGB(0, 70, 170)
        .Interior.Color = RGB(242, 242, 242)
    End With
    InputFill ws.Range(ws.Cells(R_ROW0, C_PART), ws.Cells(last, C_START))
    ws.Range(ws.Cells(R_ROW0, C_DUE), ws.Cells(last, C_DUE)).NumberFormatLocal = "m/d(aaa)"
    ws.Range(ws.Cells(R_ROW0, C_START), ws.Cells(last, C_END)).NumberFormatLocal = "m/d(aaa) h:mm"
    ws.Range(ws.Cells(R_ROW0, C_HOURS), ws.Cells(last, C_HOURS)).HorizontalAlignment = xlCenter
    ' 完了（ダブルクリックで「済」。プルダウンでも選べる）
    InputFill ws.Range(ws.Cells(R_ROW0, C_DONE), ws.Cells(last, C_DONE))
    ws.Range(ws.Cells(R_ROW0, C_DONE), ws.Cells(last, C_DONE)).HorizontalAlignment = xlCenter
    ListValidation ws.Range(ws.Cells(R_ROW0, C_DONE), ws.Cells(last, C_DONE)), "済"
    ' 完了した行は灰色（条件付き書式。J 列 = 完了）
    With ws.Range(ws.Cells(R_ROW0, 1), ws.Cells(last, N_COLS)).FormatConditions.Add( _
            Type:=xlExpression, Formula1:="=$J" & R_ROW0 & "<>""""")
        .Interior.Color = RGB(217, 217, 217)
        .Font.Color = RGB(128, 128, 128)
    End With

    ListValidation ws.Range(ws.Cells(R_ROW0, C_FURN), ws.Cells(last, C_FURN)), "=炉一覧"
    ListValidation ws.Range(ws.Cells(R_ROW0, C_JIG), ws.Cells(last, C_JIG)), "=治具一覧"
    With ws.Range(ws.Cells(R_ROW0, C_HOURS), ws.Cells(last, C_HOURS)).Validation
        .Delete
        .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlGreater, Formula1:="0"
    End With

    ' サンプル（d0 = 明日以降の最初の平日、d1 = その次の平日）
    d0 = NextWorkday(Date)
    d1 = NextWorkday(d0)
    r = R_ROW0
    SampleRow ws, r + 0, "A-1001", "焼入れ", "雰囲気炉(N2)", "焼入れラック", 7, d0 + 6, d0 + TimeSerial(8, 0, 0)
    SampleRow ws, r + 1, "B-2001", "真空焼入れ", "真空炉1号", "真空トレイ", 12, d0 + 5, d0 + TimeSerial(8, 0, 0)
    ' 3行目はわざと1行目と炉が重なる（チェックで「炉重複」が出る例）
    SampleRow ws, r + 2, "A-1002", "焼入れ", "雰囲気炉(N2)", "焼入れラック", 7, d0 + 7, d0 + TimeSerial(13, 0, 0)
    SampleRow ws, r + 3, "A-1001", "焼戻し", "焼戻し炉", "焼戻しカゴ", 5, d0 + 6, d0 + TimeSerial(15, 0, 0)
    SampleRow ws, r + 4, "C-3001", "焼鈍", "真空炉1号", "真空トレイ", 10, d0 + 2, d1 + TimeSerial(8, 0, 0)
    SampleRow ws, r + 5, "B-2001", "焼戻し", "焼戻し炉", "焼戻しカゴ", 4, d0 + 6, d1 + TimeSerial(9, 0, 0)
    SampleRow ws, r + 6, "D-4001", "浸炭", "雰囲気炉(N2)", "焼入れラック", 16, d0 + 8, d1 + TimeSerial(8, 0, 0)
    ' 8行目は開始なし（「開始未入力」の例）
    SampleRow ws, r + 7, "A-1002", "焼戻し", "焼戻し炉", "焼戻しカゴ", 5, d0 + 7, Empty

    ' ボタン（行の高さを先に決める。あとで変えるとボタンも伸びる）
    ws.Rows(1).RowHeight = 32           ' ボタン（上3＋高さ26）が2行目にはみ出さない高さ
    Set b = ws.Buttons.Add(ws.Cells(1, C_START).Left, 3, 90, 26)
    b.Caption = "問題を確認"
    b.OnAction = "CheckButton"
    Set b = ws.Buttons.Add(ws.Cells(1, C_START).Left + 96, 3, 90, 26)
    b.Caption = "予定を更新"
    b.OnAction = "DrawGanttButton"
    For Each b In ws.Buttons
        b.Placement = xlFreeFloating     ' 行の高さ・列幅を変えてもボタンを動かさない
    Next b

    FreezeAt ws, R_ROW0, 3
End Sub

Private Function NextWorkday(ByVal d As Date) As Date
    d = d + 1
    Do While Weekday(d, vbMonday) >= 6
        d = d + 1
    Loop
    NextWorkday = d
End Function

Private Sub SampleRow(ByVal ws As Worksheet, ByVal r As Long, ByVal part As String, ByVal proc As String, _
                      ByVal furn As String, ByVal jig As String, ByVal hrs As Double, _
                      ByVal due As Date, ByVal st As Variant)
    ws.Cells(r, C_PART).Value = part
    ws.Cells(r, C_PROC).Value = proc
    ws.Cells(r, C_FURN).Value = furn
    ws.Cells(r, C_JIG).Value = jig
    ws.Cells(r, C_HOURS).Value = hrs
    ws.Cells(r, C_DUE).Value = due
    If Not IsEmpty(st) Then ws.Cells(r, C_START).Value = st
End Sub

'--- 予定表（kind: 0 = 炉・治具、1 = 品番、2 = 月間）---
'   1行目 = ボタン（A〜B 列は固定なので、横にスクロールしても動かない）
'   A2/B2 = 表示開始日、A3/B3 = 日数、4〜5行目 = 見出し（マクロが描く）
Private Sub SetupGantt(ByVal ws As Worksheet, ByVal kind As Long)
    Dim x As Double, lc As Long
    ws.Range("A2").Value = "表示開始日"
    ws.Range("A3").Value = "日数"
    ws.Range(G_START_CELL).NumberFormatLocal = "yyyy/m/d"
    If kind = 2 Then ws.Range(G_DAYS_CELL).Value = 42 Else ws.Range(G_DAYS_CELL).Value = 7
    InputFill ws.Range(G_START_CELL & ":" & G_DAYS_CELL)
    ws.Range("A2:A3").Font.Size = 9
    ws.Columns(1).ColumnWidth = 16
    ws.Columns(2).ColumnWidth = 16
    If kind = 2 Then
        ws.Range(ws.Columns(3), ws.Columns(3 + 92)).ColumnWidth = 7
    Else
        ws.Range(ws.Columns(3), ws.Columns(3 + 31 * 24)).ColumnWidth = 2.2
    End If
    lc = 3
    ws.Rows(1).RowHeight = 30
    ws.Rows("2:3").RowHeight = 16
    ' ボタンは A〜B 列の幅に収める
    x = ws.Cells(1, 1).Left + 2
    ' ボタンが固定部分（A〜B 列）からはみ出さないよう B 列を広げる
    Do While ws.Cells(1, 3).Left < x + 167 + 52 + 4
        ws.Columns(2).ColumnWidth = ws.Columns(2).ColumnWidth + 1
    Loop
    AddButton ws, x, 66, "予定を更新", "DrawGanttButton"
    AddButton ws, x + 69, 52, "← 前週", "PrevWeek"
    AddButton ws, x + 124, 40, "今日", "GoToday"
    AddButton ws, x + 167, 52, "次週 →", "NextWeek"
    Select Case kind
    Case 0
        ws.Cells(2, lc).Value = "表示開始日が空欄なら前日から（日数は最大31）。夜・休日を1列に詰めるかは設定シートで切り替え。"
        ws.Cells(3, lc).Value = "塗り＝処理中（開始〜終了）　灰色＝稼働時間外（夜・休）　■炉・■治具 の見出しの下がそれぞれの行　斜線＝炉の停止期間　赤＝炉の重なり・停止中の予約・治具不足　「済」＋灰色＝完了　治具は保有数の分だけ行を分け、使っている品番を表示（足りない分は「不足」の行）"
    Case 1
        ws.Cells(2, lc).Value = "表示開始日が空欄なら前日から（日数は最大31）。夜・休日を1列に詰めるかは設定シートで切り替え。"
        ws.Cells(3, lc).Value = "1行＝1品番。帯に [炉] と [治具] を表示。塗り＝処理中（開始〜終了）　灰色＝稼働時間外（夜・休）　赤い縦線＝納期　赤字＝納期遅れ・納期超過（未完了）　「済」＋灰色＝完了　B列＝全件数・未完の件数"
    Case Else
        ws.Cells(2, lc).Value = "1列＝1日。表示開始日が空欄なら今週の月曜から（日数は最大92）。"
        ws.Cells(3, lc).Value = "■炉 の行＝その日に処理する品番　■品番 の行＝その日の処理　斜線＋停止＝炉の停止期間　赤＝炉の重なり・停止中の予約　赤い縦線＝納期　赤字＝納期遅れ・納期超過（未完了）　「済」＋灰色＝完了　B列＝全件数・未完の件数"
    End Select
    ws.Range(ws.Cells(2, lc), ws.Cells(3, lc)).Font.Size = 9
    ws.Range(ws.Cells(2, lc), ws.Cells(3, lc)).Font.Color = RGB(89, 89, 89)
    FreezeAt ws, G_ROW0, 3
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal x As Double, ByVal w As Double, ByVal cap As String, ByVal macro As String)
    Dim b As Object
    Set b = ws.Buttons.Add(x, 2, w, 26)
    b.Caption = cap
    b.OnAction = macro
    b.Placement = xlFreeFloating   ' 列幅を変えてもボタンの大きさを変えない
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
