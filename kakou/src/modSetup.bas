Attribute VB_Name = "modSetup"
Option Explicit
'==========================================================
' 金属加工用のブックを作る（build.ps1 から1回だけ呼ぶ。作成後このモジュールは削除される）
'==========================================================

Private Const N_INPUT As Long = 500

Public Sub SetupSimple(ByVal path As String)
    Dim wb As Workbook, sh As String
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
    sh = "'" & SH_SET & "'!"
    wb.Names.Add Name:="ライン一覧", RefersTo:="=OFFSET(" & sh & "$A$4,0,0,MAX(1,COUNTA(" & sh & "$A$4:$A$43)),1)"
    wb.Names.Add Name:="区分一覧", RefersTo:="=OFFSET(" & sh & "$U$4,0,0,MAX(1,COUNTA(" & sh & "$U$4:$U$43)),1)"
    wb.Names.Add Name:="対象一覧", RefersTo:="=OFFSET(" & sh & "$Z$4,0,0,MAX(1,COUNTA(" & sh & "$Z$4:$Z$83)),1)"
    ListValidation wb.Worksheets(SH_SET).Range("F4:F43"), "=ライン一覧"
    ListValidation wb.Worksheets(SH_SET).Range("O4:O43"), "=対象一覧"
    RebuildChoices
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
    Title ws, "設定（ライン・設備・稼働時間・休日・停止期間・区分）", _
        "ラインと設備を登録すると、予定シートの「設備/ライン」のプルダウンに出ます。設備は F 列でラインを選ぶとそのラインの下に入ります（空欄＝単独の設備）。" & _
        "メンテなどで止める期間は右の「停止期間」に、ラインか設備を選んで時間単位で入れてください。区分（試作・改造など）は U 列に自由に足せます。色の列はセルを塗りつぶすと、その色で予定表に描きます（区分の色 → 設備の色 → ラインの色の順。塗りなし＝自動）。"

    HeadCells ws.Range("A3:C3"), Array("ライン名", "メモ", "色")
    HeadCells ws.Range("E3:H3"), Array("設備名", "ライン", "メモ", "色")
    HeadCells ws.Range("J3:K3"), Array("項目", "値")
    HeadCells ws.Range("M3"), Array("休日一覧")
    HeadCells ws.Range("O3:S3"), Array("停止する対象", "停止開始", "停止終了", "理由", "エラー")
    HeadCells ws.Range("U3:V3"), Array("区分", "色")
    HeadCells ws.Range("Z3"), Array("選択肢")
    ws.Columns("A").ColumnWidth = 14
    ws.Columns("B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 5
    ws.Columns("D").ColumnWidth = 2
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 12
    ws.Columns("G").ColumnWidth = 12
    ws.Columns("H").ColumnWidth = 5
    ws.Columns("I").ColumnWidth = 2
    ws.Columns("J").ColumnWidth = 22
    ws.Columns("K").ColumnWidth = 8
    ws.Columns("L").ColumnWidth = 2
    ws.Columns("M").ColumnWidth = 14
    ws.Columns("N").ColumnWidth = 2
    ws.Columns("O").ColumnWidth = 14
    ws.Columns("P").ColumnWidth = 15
    ws.Columns("Q").ColumnWidth = 15
    ws.Columns("R").ColumnWidth = 14
    ws.Columns("S").ColumnWidth = 16
    ws.Columns("T").ColumnWidth = 2
    ws.Columns("U").ColumnWidth = 10
    ws.Columns("V").ColumnWidth = 5

    ' 区分（サンプル。色は塗りなし＝設備・ラインの色）
    ws.Range("U4").Value = "試作"
    ws.Range("U5").Value = "改造"
    ws.Range("U6").Value = "その他"
    ws.Range("V5").Interior.Color = RGB(142, 105, 184)

    ' ライン（サンプル）
    PutRow ws, 4, 1, Array("Aライン", "プレス〜洗浄")
    PutRow ws, 5, 1, Array("Bライン", "プレス〜溶接")
    ws.Range("C4").Interior.Color = RGB(91, 155, 213)
    ws.Range("C5").Interior.Color = RGB(112, 173, 71)
    ' 設備（サンプル。色は塗りなし＝ラインの色）
    PutRow ws, 4, 5, Array("プレス1", "Aライン", "200t")
    PutRow ws, 5, 5, Array("切削1", "Aライン", "MC")
    PutRow ws, 6, 5, Array("洗浄1", "Aライン", "")
    PutRow ws, 7, 5, Array("プレス2", "Bライン", "300t")
    PutRow ws, 8, 5, Array("溶接1", "Bライン", "ロボット")
    PutRow ws, 9, 5, Array("測定機", "", "三次元測定")
    ws.Range("H9").Interior.Color = RGB(237, 125, 49)
    With ws.Range("C4:C43,H4:H43,V4:V43").Borders
        .LineStyle = xlContinuous
        .Color = RGB(191, 191, 191)
    End With

    ws.Range("J4").Value = "始業"
    ws.Range(W_START).Value = TimeSerial(8, 0, 0)
    ws.Range("J5").Value = "終業"
    ws.Range(W_END).Value = TimeSerial(17, 0, 0)
    ws.Range(W_START & ":" & W_END).NumberFormatLocal = "h:mm"
    ws.Range("J6").Value = "土日休み"
    ws.Range(W_WEEKEND).Value = "○"
    ws.Range("J7").Value = "予定表の夜・休日を詰める"
    ws.Range(W_COMPRESS).Value = "○"
    ws.Range("J9").Value = "※ 1時間単位。始業・終業は「8:00」のように入れる。"
    ws.Range("J9").Font.Size = 9
    ws.Range("J9").Font.Color = RGB(89, 89, 89)

    y = Year(Date)
    hol = Array(DateSerial(y, 12, 29), DateSerial(y, 12, 30), DateSerial(y, 12, 31), _
                DateSerial(y + 1, 1, 1), DateSerial(y + 1, 1, 2), DateSerial(y + 1, 1, 3))
    For i = 0 To UBound(hol)
        ws.Cells(4 + i, HOL_COL).Value = hol(i)
    Next i
    ws.Range("M4:M203").NumberFormatLocal = "yyyy/m/d(aaa)"

    ' 停止期間（サンプル：3営業日目に切削1のメンテ、4営業日目の午前に Bライン の段取り替え）
    ws.Range("P4:Q43").NumberFormatLocal = "m/d(aaa) h:mm"
    d = NextWorkday(NextWorkday(NextWorkday(Date)))
    PutRow ws, 4, ST_COL0, Array("切削1", d + TimeSerial(8, 0, 0), d + TimeSerial(17, 0, 0), "メンテ")
    d = NextWorkday(d)
    PutRow ws, 5, ST_COL0, Array("Bライン", d + TimeSerial(8, 0, 0), d + TimeSerial(12, 0, 0), "段取り替え")
    ws.Range("O45").Value = "※ ラインを選ぶとラインの全設備、設備を選ぶとその1台が止まる。かかる予約は［問題を確認］でエラー列に「停止中」。開始・終了はダブルクリックでカレンダー（時刻は0〜23時）。S 列にエラーが出た行は使われません。"
    ws.Range("O45").Font.Size = 9
    ws.Range("O45").Font.Color = RGB(89, 89, 89)

    InputFill ws.Range("A4:B43")
    InputFill ws.Range("E4:G43")
    InputFill ws.Range(W_START & ":" & W_COMPRESS)
    InputFill ws.Range("M4:M203")
    InputFill ws.Range("O4:R43")
    InputFill ws.Range("U4:U43")
    ListValidation ws.Range(W_WEEKEND & ":" & W_COMPRESS), "○,×"
    ' 選択肢の列はマクロが作るので隠す
    ws.Columns(CH_COL).Hidden = True
    FreezeAt ws, 4, 1
End Sub

'--- 予定 ---
Private Sub SetupReserve(ByVal ws As Worksheet)
    Dim hdr As Variant, w As Variant, i As Long, d0 As Date, d1 As Date, r As Long, last As Long, b As Object

    Title ws, "予定（1行＝試作・改造など1回）", _
        "黄色を入力（開始も手で入れる）。区分（試作・改造など）は設定シートで足せます。改造など品番のないものは 品番・件名 に件名を。設備/ライン はラインを選ぶとラインの全設備、設備を選ぶとその1台を使います。終了は 開始＋処理時間 で自動（手では変えられません）。" & _
        "入れたら［問題を確認］で重なりなどをエラー列に出します。納期・開始はダブルクリックでカレンダー。終わったら 完了 をダブルクリックで「済」（行が灰色になり、その行は確認しません）。"
    hdr = Array("No", "区分", "品番・件名", "工程・内容", "設備/ライン", "時間(h)", "納期", "開始", "終了(自動)", "完了", "エラー")
    w = Array(5, 8, 16, 12, 14, 7, 11, 14, 14, 6, 40)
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
    InputFill ws.Range(ws.Cells(R_ROW0, C_KIND), ws.Cells(last, C_START))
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

    ListValidation ws.Range(ws.Cells(R_ROW0, C_TGT), ws.Cells(last, C_TGT)), "=対象一覧"
    ListValidation ws.Range(ws.Cells(R_ROW0, C_KIND), ws.Cells(last, C_KIND)), "=区分一覧"
    With ws.Range(ws.Cells(R_ROW0, C_HOURS), ws.Cells(last, C_HOURS)).Validation
        .Delete
        .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlGreater, Formula1:="0"
    End With

    ' サンプル（d0 = 明日以降の最初の平日、d1 = その次の平日）
    d0 = NextWorkday(Date)
    d1 = NextWorkday(d0)
    r = R_ROW0
    SampleRow ws, r + 0, "試作", "P-101", "初回試作", "Aライン", 6, d0 + 5, d0 + TimeSerial(8, 0, 0)
    SampleRow ws, r + 1, "試作", "P-201", "初回試作", "Bライン", 8, d0 + 5, d0 + TimeSerial(8, 0, 0)
    SampleRow ws, r + 2, "その他", "P-101", "寸法測定", "測定機", 2, d0 + 5, d0 + TimeSerial(15, 0, 0)
    ' 4行目はわざと1行目（Aライン）と切削1が重なる（確認で「重複」が出る例）
    SampleRow ws, r + 3, "試作", "P-102", "単品加工", "切削1", 3, d0 + 6, d0 + TimeSerial(10, 0, 0)
    SampleRow ws, r + 4, "試作", "P-102", "2回目試作", "Aライン", 6, d0 + 7, d1 + TimeSerial(8, 0, 0)
    SampleRow ws, r + 5, "その他", "P-201", "寸法測定", "測定機", 2, d0 + 6, d1 + TimeSerial(9, 0, 0)
    ' 改造（品番がないので件名を入れる）
    SampleRow ws, r + 6, "改造", "溶接1 治具改造", "治具の作り直し", "溶接1", 4, d0 + 6, d1 + TimeSerial(13, 0, 0)
    ' 8行目は開始なし（「開始未入力」の例）
    SampleRow ws, r + 7, "試作", "P-103", "初回試作", "Aライン", 5, d0 + 8, Empty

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

Private Sub SampleRow(ByVal ws As Worksheet, ByVal r As Long, ByVal kind As String, ByVal part As String, ByVal proc As String, _
                      ByVal tgt As String, ByVal hrs As Double, ByVal due As Date, ByVal st As Variant)
    ws.Cells(r, C_KIND).Value = kind
    ws.Cells(r, C_PART).Value = part
    ws.Cells(r, C_PROC).Value = proc
    ws.Cells(r, C_TGT).Value = tgt
    ws.Cells(r, C_HOURS).Value = hrs
    ws.Cells(r, C_DUE).Value = due
    If Not IsEmpty(st) Then ws.Cells(r, C_START).Value = st
End Sub

'--- 予定表（kind: 0 = 設備、1 = 件名、2 = 月間）---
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
        ws.Cells(3, lc).Value = "■ライン の見出しの下がそのラインの設備（最後に単独の設備）　塗り＝使用中（ラインの予約はラインの全設備に）　灰色＝稼働時間外（夜・休）　斜線＝停止期間　赤＝重なり・停止中の予約　「済」＋灰色＝完了　色＝区分の色（なければ設備・ラインの色）"
    Case 1
        ws.Cells(2, lc).Value = "表示開始日が空欄なら前日から（日数は最大31）。夜・休日を1列に詰めるかは設定シートで切り替え。"
        ws.Cells(3, lc).Value = "1行＝1つの品番・件名。帯に 区分 と [設備/ライン] を表示。塗り＝使用中（開始〜終了）　灰色＝稼働時間外（夜・休）　赤い縦線＝納期　赤字＝納期遅れ・納期超過（未完了）　「済」＋灰色＝完了　B列＝全件数・未完の件数"
    Case Else
        ws.Cells(2, lc).Value = "1列＝1日。表示開始日が空欄なら今週の月曜から（日数は最大92）。"
        ws.Cells(3, lc).Value = "設備の行＝その日に使う品番・件名　■件名 の行＝その日の工程・内容　斜線＋停止＝停止期間　赤＝重なり・停止中の予約　赤い縦線＝納期　赤字＝納期遅れ・納期超過（未完了）　「済」＋灰色＝完了　B列＝全件数・未完の件数"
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
        If NzStrS(vals(i)) <> "" Then ws.Cells(r, c + i).Value = vals(i)
    Next i
End Sub

Private Function NzStrS(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    NzStrS = CStr(v)
End Function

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
