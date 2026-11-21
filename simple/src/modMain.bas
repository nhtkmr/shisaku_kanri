Attribute VB_Name = "modMain"
Option Explicit
'==========================================================
' 試作日程 簡易版（1行 = 熱処理1回）
'   設定シート : 炉・治具・稼働時間・休日を登録
'   予約シート : 予約を入力 →［自動割付］［チェック］
'   ガント     : ［ガント更新］
'
' 時間は「基準日 0:00 からの何時間目か（スロット）」で扱う。
'   開始 s 〜 終了 e = s + 処理時間
'   取出し rel = e 以降で最初に人がいる時刻（終業時刻ちょうども可）
'   炉と治具は s 〜 rel の間ふさがる
'==========================================================

Public Const SH_SET As String = "設定"
Public Const SH_RSV As String = "予約"
Public Const SH_GANTT As String = "ガント"
Public Const SH_PGANTT As String = "品番ガント"
Public Const SH_MONTH As String = "月間"

' 設定シート（4行目からデータ）
Public Const S_ROW0 As Long = 4
Public Const S_ROWS As Long = 40
Public Const S_HOLROWS As Long = 200

' 予約シート（3行目が見出し、4行目からデータ）
Public Const R_HDR As Long = 3
Public Const R_ROW0 As Long = 4
Public Const C_NO As Long = 1
Public Const C_PART As Long = 2
Public Const C_PROC As Long = 3
Public Const C_FURN As Long = 4
Public Const C_JIG As Long = 5
Public Const C_QTY As Long = 6
Public Const C_HOURS As Long = 7
Public Const C_DUE As Long = 8
Public Const C_PRI As Long = 9
Public Const C_START As Long = 10
Public Const C_END As Long = 11
Public Const C_REL As Long = 12
Public Const C_LOCK As Long = 13
Public Const C_CHECK As Long = 14
Public Const N_COLS As Long = 14
Public Const LOCK_MARK As String = "○"

' ガントシート
Private Const G_ROW0 As Long = 5
Private Const G_COL0 As Long = 3
Private Const G_MAXDAYS As Long = 31
Private Const M_MAXDAYS As Long = 92

Private gQuiet As Boolean
Private gLastMsg As String
Private gSpeed As Long
Private gErr As String

Private gBase As Date
Private gSlots As Long
Private gWork() As Boolean
Private gSCol() As Long        ' ガントの列の対応表（スロット → 列）
Private gCHour() As Long       ' 列の時刻（-1 = まとめた列）
Private gNCol As Long

Private gNF As Long
Private gFName() As String
Private gFOK() As Boolean
Private gFColor() As Long     ' 炉の色（設定シート D 列の塗り。-1 = 未設定）
Private gNJ As Long
Private gJName() As String
Private gJStock() As Long
Private gJColor() As Long     ' 治具の色（設定シート G 列の塗り。-1 = 未設定）
Private gFBusy() As Long      ' (炉, t)  0=空き / >0=使っている予約の番号
Private gJUse() As Long       ' (治具, t) 使用数

Private gN As Long            ' 予約の行数
Private gV As Variant         ' 予約シートの値 (1..gN, 1..N_COLS)
Private gF() As Long          ' 炉の番号  0=空欄 / -1=未登録
Private gJ() As Long          ' 治具の番号 0=空欄 / -1=未登録
Private gQ() As Long          ' 治具の個数
Private gH() As Long          ' 処理時間(h)
Private gS() As Long          ' 開始スロット -1=なし
Private gRel() As Long        ' 取出しスロット

'==========================================================
' ボタン
'==========================================================
Public Sub AutoScheduleButton()
    gSpeed = 0
    AutoSchedule
End Sub

Public Sub CheckButton()
    Dim n As Long
    gSpeed = 0
    n = CheckAll()
    If n < 0 Then Exit Sub
    DrawGantt False
    If n = 0 Then
        Notify "チェック完了：問題はありません。"
    Else
        Notify "チェック完了：問題が " & n & " 件あります。予約シートのチェック列を見てください。", vbExclamation
    End If
End Sub

Public Sub DrawGanttButton()
    gSpeed = 0
    DrawGantt True
End Sub

Public Sub SetQuiet(ByVal q As Boolean)
    gQuiet = q
End Sub

Public Function LastMessage() As String
    LastMessage = gLastMsg
End Function

'==========================================================
' 自動割付
'==========================================================
Public Sub AutoSchedule()
    Dim ws As Worksheet, ord() As Long, n As Long, k As Long, i As Long, r As Long
    Dim s As Long, rel As Long, nowS As Long, nOK As Long, nNG As Long, nIssue As Long

    On Error GoTo EH
    If Not LoadSettings() Then Notify gErr, vbExclamation: Exit Sub
    If gN = 0 Then Notify "予約シートに入力がありません。", vbExclamation: Exit Sub
    SpeedOn

    ' ① ロック行を先に登録
    RegisterStarts True

    ' ② 残りを 優先 → 納期 → 行番号 の順に並べる
    ReDim ord(1 To gN)
    For i = 1 To gN
        If Not RowBlank(i) And Not IsLocked(i) Then
            n = n + 1
            ord(n) = i
        End If
    Next i
    SortRows ord, n

    ' ③ 1行ずつ、一番早く置ける時間をさがす
    nowS = SlotCeil(Now)
    For k = 1 To n
        i = ord(k)
        gS(i) = -1
        gRel(i) = -1
        If CanTry(i) Then
            For s = nowS To gSlots - 1
                If CanPlace(i, s, rel) Then
                    Mark i, s, rel
                    Exit For
                End If
            Next s
        End If
        If gS(i) >= 0 Then nOK = nOK + 1 Else nNG = nNG + 1
    Next k

    ' ④ 開始を書き戻す（終了・取出しはチェックで計算）
    Set ws = ThisWorkbook.Worksheets(SH_RSV)
    For k = 1 To n
        i = ord(k)
        r = R_ROW0 + i - 1
        If gS(i) >= 0 Then
            ws.Cells(r, C_START).Value = SlotDate(gS(i))
        Else
            ws.Range(ws.Cells(r, C_START), ws.Cells(r, C_REL)).ClearContents
        End If
    Next k

    nIssue = CheckAll(True)
    DrawGantt False
    SpeedOff

    Notify "自動割付が終わりました。" & vbLf & _
           "　割り付けた行：" & nOK & vbLf & _
           "　置けなかった行：" & nNG & vbLf & _
           "　チェックで問題のある行：" & nIssue, IIf(nIssue > 0, vbExclamation, vbInformation)
    Exit Sub
EH:
    gSpeed = 1
    SpeedOff
    Notify "エラー：" & Err.Description, vbCritical
End Sub

' 自動で置ける条件がそろっているか
Private Function CanTry(ByVal i As Long) As Boolean
    If gF(i) <= 0 Or gH(i) <= 0 Or gJ(i) < 0 Then Exit Function
    If Not gFOK(gF(i)) Then Exit Function
    If gJ(i) > 0 Then
        If gQ(i) > gJStock(gJ(i)) Then Exit Function
    End If
    CanTry = True
End Function

' s に置いたとき、炉が空いていて治具が足りるか（取出しを rel に返す）
Private Function CanPlace(ByVal i As Long, ByVal s As Long, ByRef rel As Long) As Boolean
    Dim t As Long, f As Long, j As Long
    If Not IsWorkTime(s) Then Exit Function
    rel = CalcRel(s, gH(i))
    If rel >= gSlots Then Exit Function
    f = gF(i)
    j = gJ(i)
    For t = s To rel - 1
        If gFBusy(f, t) <> 0 Then Exit Function
        If j > 0 Then
            If gJUse(j, t) + gQ(i) > gJStock(j) Then Exit Function
        End If
    Next t
    CanPlace = True
End Function

' 炉と治具を s 〜 rel の間「使用中」にする
Private Sub Mark(ByVal i As Long, ByVal s As Long, ByVal rel As Long)
    Dim t As Long
    If s < 0 Then Exit Sub
    If rel > gSlots Then rel = gSlots
    For t = s To rel - 1
        If gF(i) > 0 Then
            If gFBusy(gF(i), t) = 0 Then gFBusy(gF(i), t) = i
        End If
        If gJ(i) > 0 Then gJUse(gJ(i), t) = gJUse(gJ(i), t) + gQ(i)
    Next t
    gS(i) = s
    gRel(i) = rel
End Sub

' 開始が入っている行を登録（lockedOnly = True ならロック行だけ）
Private Sub RegisterStarts(ByVal lockedOnly As Boolean)
    Dim i As Long, s As Long
    For i = 1 To gN
        gS(i) = -1
        gRel(i) = -1
        If Not RowBlank(i) And gH(i) > 0 And IsDateV(gV(i, C_START)) Then
            If (Not lockedOnly) Or IsLocked(i) Then
                s = SlotFloor(gV(i, C_START))
                If s >= 0 And s < gSlots Then Mark i, s, CalcRel(s, gH(i))
            End If
        End If
    Next i
End Sub

' 優先（小さいほど先）→ 納期 → 行番号
Private Sub SortRows(ByRef ord() As Long, ByVal n As Long)
    Dim a As Long, b As Long, x As Long
    For a = 2 To n
        x = ord(a)
        b = a - 1
        Do While b >= 1
            If Not RowLess(x, ord(b)) Then Exit Do
            ord(b + 1) = ord(b)
            b = b - 1
        Loop
        ord(b + 1) = x
    Next a
End Sub

Private Function RowLess(ByVal p As Long, ByVal q As Long) As Boolean
    Dim pp As Double, pq As Double, dp As Double, dq As Double
    pp = NzNum(gV(p, C_PRI), 3)
    pq = NzNum(gV(q, C_PRI), 3)
    If pp <> pq Then RowLess = (pp < pq): Exit Function
    dp = 1E+30
    dq = 1E+30
    If IsDateV(gV(p, C_DUE)) Then dp = CDbl(CDate(gV(p, C_DUE)))
    If IsDateV(gV(q, C_DUE)) Then dq = CDbl(CDate(gV(q, C_DUE)))
    If dp <> dq Then RowLess = (dp < dq): Exit Function
    RowLess = (p < q)
End Function

'==========================================================
' チェック（戻り値 = 問題のある行数、-1 = 設定エラー）
'==========================================================
Public Function CheckAll(Optional ByVal silent As Boolean = True) As Long
    Dim ws As Worksheet, i As Long, k As Long, r As Long, t As Long
    Dim msg As String, nIssue As Long, over As Boolean, rng As Range

    If Not LoadSettings() Then
        Notify gErr, vbExclamation
        CheckAll = -1
        Exit Function
    End If
    RegisterStarts False
    Set ws = ThisWorkbook.Worksheets(SH_RSV)
    SpeedOn

    For i = 1 To gN
        r = R_ROW0 + i - 1
        msg = ""
        If Not RowBlank(i) Then
            If gF(i) = 0 Or gH(i) <= 0 Then AddMsg msg, "入力不足"
            If gF(i) = -1 Then AddMsg msg, "炉が未登録"
            If gJ(i) = -1 Then AddMsg msg, "治具が未登録"
            If gF(i) > 0 Then
                If Not gFOK(gF(i)) Then AddMsg msg, "炉が使用不可"
            End If
            If gJ(i) > 0 Then
                If gQ(i) > gJStock(gJ(i)) Then AddMsg msg, "個数が保有数より多い"
            End If

            If gS(i) < 0 Then
                If NzStr(gV(i, C_START)) = "" Then
                    AddMsg msg, "未割付"
                ElseIf Not IsDateV(gV(i, C_START)) Then
                    AddMsg msg, "開始が日時でない"
                End If
            Else
                If Not IsWorkTime(gS(i)) Then AddMsg msg, "時間外"
                ' 炉の重なり
                If gF(i) > 0 Then
                    For k = 1 To gN
                        If k <> i And gS(k) >= 0 And gF(k) = gF(i) Then
                            If gS(k) < gRel(i) And gS(i) < gRel(k) Then AddMsg msg, "炉重複(" & RowLabel(k) & ")"
                        End If
                    Next k
                End If
                ' 治具不足
                If gJ(i) > 0 Then
                    over = False
                    For t = gS(i) To gRel(i) - 1
                        If gJUse(gJ(i), t) > gJStock(gJ(i)) Then
                            over = True
                            Exit For
                        End If
                    Next t
                    If over Then AddMsg msg, "治具不足(" & gJName(gJ(i)) & ")"
                End If
                ' 納期遅れ（取出しが納期日の終わりより後）
                If IsDateV(gV(i, C_DUE)) Then
                    If gRel(i) > DueSlot(i) Then AddMsg msg, "納期遅れ"
                End If
            End If
        End If

        ' 終了・取出し・チェックを書く
        If gS(i) >= 0 Then
            ws.Cells(r, C_END).Value = SlotDate(gS(i) + gH(i))
            ws.Cells(r, C_REL).Value = SlotDate(gRel(i))
        Else
            ws.Range(ws.Cells(r, C_END), ws.Cells(r, C_REL)).ClearContents
        End If
        ws.Cells(r, C_CHECK).Value = msg

        ' 色
        Set rng = ws.Range(ws.Cells(r, C_START), ws.Cells(r, C_REL))
        If IsLocked(i) And Not RowBlank(i) Then
            rng.Interior.Color = RGB(221, 235, 247)
        Else
            rng.Interior.Pattern = xlNone
        End If
        With ws.Cells(r, C_CHECK)
            If msg = "" Then
                .Interior.Pattern = xlNone
                .Font.Color = RGB(0, 0, 0)
            ElseIf msg = "未割付" Then
                .Interior.Color = RGB(255, 235, 156)
                .Font.Color = RGB(156, 87, 0)
            Else
                .Interior.Color = RGB(255, 199, 206)
                .Font.Color = RGB(156, 0, 6)
            End If
        End With
        If msg <> "" Then nIssue = nIssue + 1
    Next i

    SpeedOff
    CheckAll = nIssue
    If Not silent Then Notify "チェック完了：問題 " & nIssue & " 件"
End Function

Private Sub AddMsg(ByRef msg As String, ByVal s As String)
    If InStr(1, "・" & msg & "・", "・" & s & "・") > 0 Then Exit Sub
    If msg = "" Then msg = s Else msg = msg & "・" & s
End Sub

Private Function RowLabel(ByVal i As Long) As String
    If NzStr(gV(i, C_NO)) <> "" Then
        RowLabel = "No." & NzStr(gV(i, C_NO))
    Else
        RowLabel = (R_ROW0 + i - 1) & "行目"
    End If
End Function
'==========================================================
' ガント
'   ガント     : 行 = 炉と治具（1列 = 1時間。設定シート I7=○ なら夜・休日を1列に詰める）
'   品番ガント : 行 = 品番（同上、納期の赤線つき）
'   月間       : 1列 = 1日、行 = 炉と品番
'   どのシートも B1 = 表示開始日（空欄なら既定）、B2 = 日数
'==========================================================
Public Sub DrawGantt(Optional ByVal show As Boolean = False)
    Dim cur As String
    On Error GoTo EH
    cur = ActiveSheet.Name
    If Not DrawSheet(SH_GANTT, False) Then Exit Sub
    If Not DrawSheet(SH_PGANTT, True) Then Exit Sub
    If Not DrawMonth() Then Exit Sub
    If show Then
        If cur = SH_PGANTT Or cur = SH_MONTH Then
            ThisWorkbook.Worksheets(cur).Activate
        Else
            ThisWorkbook.Worksheets(SH_GANTT).Activate
        End If
        ActiveWindow.ScrollColumn = 1
    End If
    Exit Sub
EH:
    gSpeed = 1
    SpeedOff
    Notify "エラー：" & Err.Description, vbCritical
End Sub

'--- 前後移動ボタン（アクティブなガント系シートの B1 を動かす）---
Public Sub PrevWeek()
    ShiftStart -7
End Sub

Public Sub NextWeek()
    ShiftStart 7
End Sub

Public Sub GoToday()
    Dim ws As Worksheet
    gSpeed = 0
    Set ws = GanttSheetOrDefault()
    ws.Range("B1").ClearContents
    DrawGantt True
End Sub

Private Sub ShiftStart(ByVal n As Long)
    Dim ws As Worksheet
    gSpeed = 0
    Set ws = GanttSheetOrDefault()
    ws.Range("B1").Value = StartDate(ws) + n
    DrawGantt True
End Sub

Private Function GanttSheetOrDefault() As Worksheet
    Dim nm As String
    nm = ActiveSheet.Name
    If nm = SH_GANTT Or nm = SH_PGANTT Or nm = SH_MONTH Then
        Set GanttSheetOrDefault = ThisWorkbook.Worksheets(nm)
    Else
        Set GanttSheetOrDefault = ThisWorkbook.Worksheets(SH_GANTT)
    End If
End Function

' 表示開始日（B1 が空欄なら、時間ガントは前日、月間は今週の月曜）
Private Function StartDate(ByVal ws As Worksheet) As Date
    If IsDateV(ws.Range("B1").Value) Then
        StartDate = CDate(Int(CDbl(CDate(ws.Range("B1").Value))))
    ElseIf ws.Name = SH_MONTH Then
        StartDate = Date - Weekday(Date, vbMonday) + 1
    Else
        StartDate = Date - 1
    End If
End Function

'--- 列の対応表：スロット（表示開始からの時間）→ 列 ---
'   compress = True なら、稼働時間は1時間1列、日の中で続く稼働時間外は1列にまとめる
Private Sub BuildColumns(ByVal s0 As Long, ByVal nC As Long, ByVal compress As Boolean)
    Dim x As Long, t As Long, col As Long
    ReDim gSCol(0 To MaxL(nC, 1) - 1)
    ReDim gCHour(0 To MaxL(nC, 1) - 1)
    col = -1
    For x = 0 To nC - 1
        t = s0 + x
        If Not compress Or IsWorkTime(t) Or x = 0 Or (t Mod 24 = 0) Then
            col = col + 1
        ElseIf IsWorkTime(t - 1) Then
            col = col + 1
        End If
        gSCol(x) = col
        If IsWorkTime(t) Or Not compress Then
            gCHour(col) = t Mod 24
        Else
            gCHour(col) = -1
        End If
    Next x
    gNCol = col + 1
End Sub

' スロットのオフセット x（0 〜 nC-1）のシート上の列
Private Function ColOf(ByVal x As Long) As Long
    ColOf = G_COL0 + gSCol(x)
End Function

Private Function DrawSheet(ByVal sheetName As String, ByVal parts As Boolean) As Boolean
    Dim ws As Worksheet, d0 As Date, days As Long, s0 As Long, nC As Long, compress As Boolean
    Dim f As Long, j As Long, i As Long, d As Long, c As Long, x As Long, lastC As Long
    Dim a As Long, b As Long, r As Long, lastR As Long, v As Long
    Dim fRow() As Long, jRow() As Long, fc() As Long
    Dim pRow As Object, nm As String, lbl As String, late As Boolean, isWork As Boolean
    Dim jN() As Long, lanes() As String, sp As Variant, k As Long, rr As Long, t As Long

    Set ws = ThisWorkbook.Worksheets(sheetName)
    d0 = StartDate(ws)
    days = CLng(NzNum(ws.Range("B2").Value, 14))
    If days < 1 Then days = 1
    If days > G_MAXDAYS Then days = G_MAXDAYS
    compress = (NzStr(ThisWorkbook.Worksheets(SH_SET).Range("I7").Value) <> "×")
    If Not LoadSettings(d0) Then
        Notify gErr, vbExclamation
        Exit Function
    End If
    RegisterStarts False
    s0 = SlotFloor(d0)
    nC = days * 24
    If s0 + nC > gSlots Then nC = gSlots - s0
    BuildColumns s0, nC, compress
    lastC = G_COL0 + gNCol - 1

    SpeedOn
    ws.Range(ws.Rows(3), ws.Rows(ws.Rows.Count)).Clear
    ws.Range(ws.Columns(G_COL0), ws.Columns(G_COL0 + G_MAXDAYS * 24)).ColumnWidth = 2.2

    '--- 見出し（日付・時刻）---
    For d = 0 To days - 1
        If d * 24 < nC Then
            a = ColOf(d * 24)
            b = ColOf(MinL(d * 24 + 23, nC - 1))
            isWork = DayHasWork(s0 + d * 24)
            With ws.Range(ws.Cells(3, a), ws.Cells(3, b))
                .Merge
                .Value = d0 + d
                If a = b Then .NumberFormatLocal = "d(aaa)" Else .NumberFormatLocal = "m/d(aaa)"
                .HorizontalAlignment = xlCenter
                .ShrinkToFit = True
                .Font.Bold = True
                If Not isWork Then .Interior.Color = RGB(252, 228, 214)
            End With
        End If
    Next d
    For c = 0 To gNCol - 1
        With ws.Cells(4, G_COL0 + c)
            If gCHour(c) >= 0 Then
                .Value = gCHour(c)
            Else
                ' まとめた列：その日に稼働があれば「夜」、なければ「休」
                t = s0 + FirstSlotOfCol(c, nC)
                If DayHasWork(t - (t Mod 24)) Then
                    .Value = "夜"
                    ws.Columns(G_COL0 + c).ColumnWidth = 1.6
                Else
                    .Value = "休"
                    ws.Columns(G_COL0 + c).ColumnWidth = 4.5
                End If
            End If
        End With
    Next c
    With ws.Range(ws.Cells(4, G_COL0), ws.Cells(4, lastC))
        .Font.Size = 6
        .HorizontalAlignment = xlCenter
        .ShrinkToFit = True
        .Interior.Color = RGB(242, 242, 242)
    End With
    If parts Then ws.Cells(3, 1).Value = "品番" Else ws.Cells(3, 1).Value = "炉 / 治具"
    ws.Cells(4, 1).Value = "（数字＝時）"
    ws.Cells(4, 1).Font.Size = 8

    '--- 行 ---
    r = G_ROW0
    ReDim fRow(1 To MaxL(gNF, 1))
    ReDim jRow(1 To MaxL(gNJ, 1))
    Set pRow = CreateObject("Scripting.Dictionary")
    If parts Then
        ' 品番（予約シートに出てくる順）
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If nm <> "" Then
                If Not pRow.Exists(nm) Then
                    pRow(nm) = r
                    ws.Cells(r, 1).Value = nm
                    ws.Cells(r, 2).Value = PartNote(nm)
                    r = r + 1
                End If
            End If
        Next i
    Else
        For f = 1 To gNF
            fRow(f) = r
            ws.Cells(r, 1).Value = gFName(f)
            If gFOK(f) Then ws.Cells(r, 2).Value = "炉" Else ws.Cells(r, 2).Value = "炉（使用不可）"
            r = r + 1
        Next f
        ' 治具：保有数の分だけ行（レーン）を作り、どの予約が使うかを割り当てる
        AssignJigLanes s0, nC, jN, lanes
        For j = 1 To gNJ
            jRow(j) = r
            For k = 1 To jN(j)
                If k = 1 Then ws.Cells(r, 1).Value = gJName(j)
                If k <= gJStock(j) Then
                    ws.Cells(r, 2).Value = "治具 " & k & "/" & gJStock(j)
                Else
                    ws.Cells(r, 2).Value = "治具 不足"
                    ws.Cells(r, 2).Font.Color = RGB(192, 0, 0)
                    ws.Cells(r, 2).Font.Bold = True
                End If
                r = r + 1
            Next k
        Next j
    End If
    lastR = MaxL(r - 1, G_ROW0)
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC))
        .Font.Size = 7
        .RowHeight = 18
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, 2)).Font.Size = 9
    If Not parts Then
        For j = 1 To gNJ
            With ws.Range(ws.Cells(jRow(j), 1), ws.Cells(jRow(j), lastC)).Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                If j = 1 Then .Weight = xlMedium Else .Weight = xlThin
                .Color = RGB(128, 128, 128)
            End With
        Next j
    End If

    '--- 稼働時間外の列（灰色）---
    c = 0
    Do While c < gNCol
        If gCHour(c) < 0 Or Not IsWorkTime(s0 + FirstSlotOfCol(c, nC)) Then
            a = c
            Do While c < gNCol
                If gCHour(c) >= 0 And IsWorkTime(s0 + FirstSlotOfCol(c, nC)) Then Exit Do
                c = c + 1
            Loop
            ws.Range(ws.Cells(G_ROW0, G_COL0 + a), ws.Cells(lastR, G_COL0 + c - 1)).Interior.Color = RGB(230, 230, 230)
        Else
            c = c + 1
        End If
    Loop

    If parts Then
        '--- 品番の行：予約（処理中＝塗り、取出し待ち＝斜線）---
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If gS(i) >= 0 And nm <> "" Then
                late = False
                If IsDateV(gV(i, C_DUE)) Then late = (gRel(i) > DueSlot(i))
                lbl = RowLabel(i) & " " & NzStr(gV(i, C_PROC)) & "(" & NzStr(gV(i, C_FURN)) & ")"
                If late Then lbl = lbl & " 納期遅れ"
                PaintBar ws, pRow(nm), i, s0, nC, lbl, late, FurnColor(i)
            End If
        Next i
    Else
        '--- 使用不可の炉 ---
        For f = 1 To gNF
            If Not gFOK(f) Then
                With ws.Range(ws.Cells(fRow(f), G_COL0), ws.Cells(fRow(f), lastC)).Interior
                    .Color = RGB(166, 166, 166)
                    .Pattern = xlPatternLightUp
                    .PatternColor = RGB(89, 89, 89)
                End With
            End If
        Next f

        '--- 炉の行：予約 ---
        ReDim fc(1 To MaxL(gNF, 1), 0 To MaxL(nC, 1) - 1)
        For i = 1 To gN
            If gS(i) >= 0 And gF(i) > 0 Then
                f = gF(i)
                PaintBar ws, fRow(f), i, s0, nC, RowLabel(i) & " " & NzStr(gV(i, C_PART)) & " " & NzStr(gV(i, C_PROC)), False, FurnColor(i)
                a = MaxL(gS(i), s0) - s0
                b = MinL(gRel(i), s0 + nC) - s0 - 1
                For x = a To b
                    fc(f, x) = fc(f, x) + 1
                Next x
            End If
        Next i

        '--- 炉の重なり（赤）---
        For f = 1 To gNF
            x = 0
            Do While x < nC
                If fc(f, x) > 1 Then
                    a = x
                    Do While x < nC
                        If fc(f, x) <= 1 Then Exit Do
                        x = x + 1
                    Loop
                    With ws.Range(ws.Cells(fRow(f), ColOf(a)), ws.Cells(fRow(f), ColOf(x - 1)))
                        .Interior.Pattern = xlSolid
                        .Interior.Color = RGB(255, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                        .Font.Bold = True
                    End With
                    ws.Cells(fRow(f), ColOf(a)).Value = "重複!"
                Else
                    x = x + 1
                End If
            Loop
        Next f

        '--- 治具の行：使っている予約（品番）。保有数を超えた分は「不足」の行に赤 ---
        For i = 1 To gN
            If lanes(i) <> "" Then
                j = gJ(i)
                sp = Split(lanes(i), ",")
                For v = 0 To UBound(sp)
                    k = CLng(sp(v))
                    rr = jRow(j) + k - 1
                    PaintBar ws, rr, i, s0, nC, RowLabel(i) & " " & NzStr(gV(i, C_PART)), False, JigColor(i)
                    If k > gJStock(j) Then
                        a = MaxL(gS(i), s0) - s0
                        b = MinL(gRel(i), s0 + nC) - s0 - 1
                        If a <= b Then
                            With ws.Range(ws.Cells(rr, ColOf(a)), ws.Cells(rr, ColOf(b)))
                                .Interior.Pattern = xlSolid
                                .Interior.Color = RGB(255, 0, 0)
                                .Font.Color = RGB(255, 255, 255)
                                .Font.Bold = True
                            End With
                        End If
                    End If
                Next v
            End If
        Next i
    End If

    '--- 日の区切り・横線 ---
    For d = 0 To days - 1
        If d * 24 < nC Then
            With ws.Range(ws.Cells(3, ColOf(d * 24)), ws.Cells(lastR, ColOf(d * 24))).Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Color = RGB(128, 128, 128)
            End With
        End If
    Next d
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC)).Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Color = RGB(200, 200, 200)
    End With

    '--- 納期（品番の行に、納期日の終わりで赤い縦線）---
    If parts Then
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If nm <> "" And IsDateV(gV(i, C_DUE)) Then
                x = DueSlot(i) - s0
                If x > 0 And x <= nC Then
                    With ws.Cells(pRow(nm), ColOf(x - 1)).Borders(xlEdgeRight)
                        .LineStyle = xlContinuous
                        .Color = RGB(192, 0, 0)
                        .Weight = xlThick
                    End With
                End If
            End If
        Next i
    End If

    '--- 現在時刻 ---
    x = Int((CDbl(Now) - CDbl(gBase)) * 24) - s0
    If x >= 0 And x < nC Then
        With ws.Range(ws.Cells(4, ColOf(x)), ws.Cells(lastR, ColOf(x))).Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Color = RGB(255, 0, 0)
            .Weight = xlMedium
        End With
    End If

    SpeedOff
    DrawSheet = True
End Function

' 列 c に入っている最初のスロット（表示開始からのオフセット）
Private Function FirstSlotOfCol(ByVal c As Long, ByVal nC As Long) As Long
    Dim lo As Long, hi As Long, m As Long
    ' gSCol は単調増加なので二分探索
    lo = 0
    hi = nC - 1
    Do While lo < hi
        m = (lo + hi) \ 2
        If gSCol(m) < c Then lo = m + 1 Else hi = m
    Loop
    FirstSlotOfCol = lo
End Function

'==========================================================
' 月間ガント（1列 = 1日）
'==========================================================
Private Function DrawMonth() As Boolean
    Dim ws As Worksheet, d0 As Date, days As Long, s0 As Long, ds As Long, de As Long
    Dim f As Long, i As Long, k As Long, d As Long, c As Long, r As Long, lastR As Long
    Dim pRow As Object, nm As String, txt As String, first As Long, nProc As Long, nWait As Long
    Dim clash As Boolean, late As Boolean, lastC As Long, dd As Date
    Dim hit() As Long, nh As Long, a As Long, b As Long

    Set ws = ThisWorkbook.Worksheets(SH_MONTH)
    d0 = StartDate(ws)
    days = CLng(NzNum(ws.Range("B2").Value, 42))
    If days < 1 Then days = 1
    If days > M_MAXDAYS Then days = M_MAXDAYS
    If Not LoadSettings(d0) Then
        Notify gErr, vbExclamation
        Exit Function
    End If
    RegisterStarts False
    s0 = SlotFloor(d0)
    If s0 + days * 24 > gSlots Then days = (gSlots - s0) \ 24
    lastC = G_COL0 + days - 1

    SpeedOn
    ws.Range(ws.Rows(3), ws.Rows(ws.Rows.Count)).Clear
    ws.Range(ws.Columns(G_COL0), ws.Columns(G_COL0 + M_MAXDAYS)).ColumnWidth = 7

    '--- 見出し ---
    For d = 0 To days - 1
        dd = d0 + d
        ws.Cells(3, G_COL0 + d).Value = dd
        ws.Cells(4, G_COL0 + d).Value = Format(dd, "aaa")
        If Not DayHasWork(s0 + d * 24) Then
            ws.Range(ws.Cells(3, G_COL0 + d), ws.Cells(4, G_COL0 + d)).Interior.Color = RGB(252, 228, 214)
        End If
    Next d
    With ws.Range(ws.Cells(3, G_COL0), ws.Cells(3, lastC))
        .NumberFormatLocal = "m/d"
        .Font.Bold = True
    End With
    With ws.Range(ws.Cells(3, G_COL0), ws.Cells(4, lastC))
        .HorizontalAlignment = xlCenter
        .Font.Size = 9
    End With
    ws.Range(ws.Cells(4, G_COL0), ws.Cells(4, lastC)).Interior.Color = RGB(242, 242, 242)
    ws.Cells(3, 1).Value = "炉 / 品番"
    ws.Cells(4, 1).Value = "（1列＝1日）"
    ws.Cells(4, 1).Font.Size = 8

    '--- 行 ---
    r = G_ROW0
    For f = 1 To gNF
        ws.Cells(r + f - 1, 1).Value = gFName(f)
        If gFOK(f) Then ws.Cells(r + f - 1, 2).Value = "炉" Else ws.Cells(r + f - 1, 2).Value = "炉（使用不可）"
    Next f
    r = r + gNF
    Set pRow = CreateObject("Scripting.Dictionary")
    For i = 1 To gN
        nm = NzStr(gV(i, C_PART))
        If nm <> "" Then
            If Not pRow.Exists(nm) Then
                pRow(nm) = r
                ws.Cells(r, 1).Value = nm
                ws.Cells(r, 2).Value = PartNote(nm)
                r = r + 1
            End If
        End If
    Next i
    lastR = MaxL(r - 1, G_ROW0)
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC))
        .Font.Size = 7
        .RowHeight = 18
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, 2)).Font.Size = 9
    If pRow.Count > 0 Then
        ws.Range(ws.Cells(G_ROW0 + gNF, 1), ws.Cells(G_ROW0 + gNF, lastC)).Borders(xlEdgeTop).Weight = xlMedium
    End If

    '--- 休日の列 ---
    For d = 0 To days - 1
        If Not DayHasWork(s0 + d * 24) Then
            ws.Range(ws.Cells(G_ROW0, G_COL0 + d), ws.Cells(lastR, G_COL0 + d)).Interior.Color = RGB(230, 230, 230)
        End If
    Next d

    ReDim hit(1 To MaxL(gN, 1))
    For d = 0 To days - 1
        ds = s0 + d * 24
        de = ds + 24
        c = G_COL0 + d

        '--- 炉の行：その日に処理がかかる予約の品番 ---
        For f = 1 To gNF
            nh = 0
            nProc = 0
            nWait = 0
            For i = 1 To gN
                If gS(i) >= 0 And gF(i) = f And gS(i) < de And gRel(i) > ds Then
                    nh = nh + 1
                    hit(nh) = i
                    If gS(i) < de And gS(i) + gH(i) > ds Then nProc = nProc + 1 Else nWait = nWait + 1
                End If
            Next i
            If nh > 0 Then
                txt = ""
                first = 0
                For k = 1 To nh
                    i = hit(k)
                    If gS(i) + gH(i) > ds Then
                        If first = 0 Then first = i
                        If InStr(1, "/" & txt & "/", "/" & NzStr(gV(i, C_PART)) & "/") = 0 Then
                            If txt = "" Then txt = NzStr(gV(i, C_PART)) Else txt = txt & "/" & NzStr(gV(i, C_PART))
                        End If
                    End If
                Next k
                ' 同じ炉で時間が重なっていないか
                clash = False
                For a = 1 To nh - 1
                    For b = a + 1 To nh
                        If gS(hit(a)) < gRel(hit(b)) And gS(hit(b)) < gRel(hit(a)) Then clash = True
                    Next b
                Next a
                With ws.Cells(G_ROW0 + f - 1, c)
                    If first > 0 Then
                        .Value = txt
                        .Interior.Pattern = xlSolid
                        .Interior.Color = FurnColor(first)
                    Else
                        ' 取出し待ちだけ
                        .Interior.Color = Lighten(FurnColor(hit(1)), 0.7)
                        .Interior.Pattern = xlPatternLightUp
                        .Interior.PatternColor = FurnColor(hit(1))
                    End If
                    If clash Then
                        .Interior.Pattern = xlSolid
                        .Interior.Color = RGB(255, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                        .Font.Bold = True
                        If .Value = "" Then .Value = "重複!"
                    End If
                End With
            End If
        Next f

        '--- 品番の行：その日の処理名 ---
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If gS(i) >= 0 And nm <> "" And gS(i) < de And gRel(i) > ds Then
                With ws.Cells(pRow(nm), c)
                    late = False
                    If IsDateV(gV(i, C_DUE)) Then late = (gRel(i) > DueSlot(i))
                    If gS(i) + gH(i) > ds Then
                        txt = NzStr(gV(i, C_PROC))
                        If .Value <> "" Then
                            If InStr(1, "/" & .Value & "/", "/" & txt & "/") = 0 Then txt = .Value & "/" & txt Else txt = .Value
                        End If
                        .Value = txt
                        .Interior.Pattern = xlSolid
                        .Interior.Color = FurnColor(i)
                    ElseIf .Value = "" Then
                        .Interior.Color = Lighten(FurnColor(i), 0.7)
                        .Interior.Pattern = xlPatternLightUp
                        .Interior.PatternColor = FurnColor(i)
                    End If
                    If late Then
                        .Font.Color = RGB(192, 0, 0)
                        .Font.Bold = True
                    End If
                End With
            End If
        Next i
    Next d

    '--- 週の区切り（月曜）・横線 ---
    For d = 0 To days - 1
        If Weekday(d0 + d, vbMonday) = 1 Then
            With ws.Range(ws.Cells(3, G_COL0 + d), ws.Cells(lastR, G_COL0 + d)).Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Weight = xlMedium
                .Color = RGB(128, 128, 128)
            End With
        End If
    Next d
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC)).Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Color = RGB(200, 200, 200)
    End With
    With ws.Range(ws.Cells(G_ROW0, G_COL0), ws.Cells(lastR, lastC)).Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .Color = RGB(220, 220, 220)
    End With

    '--- 納期（品番の行、納期日の右に赤い太線）---
    For i = 1 To gN
        nm = NzStr(gV(i, C_PART))
        If nm <> "" And IsDateV(gV(i, C_DUE)) Then
            d = CLng(Int(CDbl(CDate(gV(i, C_DUE))))) - CLng(CDbl(d0))
            If d >= 0 And d < days Then
                With ws.Cells(pRow(nm), G_COL0 + d).Borders(xlEdgeRight)
                    .LineStyle = xlContinuous
                    .Color = RGB(192, 0, 0)
                    .Weight = xlThick
                End With
            End If
        End If
    Next i

    '--- 今日 ---
    d = CLng(Date) - CLng(CDbl(d0))
    If d >= 0 And d < days Then
        With ws.Range(ws.Cells(3, G_COL0 + d), ws.Cells(lastR, G_COL0 + d))
            .Borders(xlEdgeLeft).Color = RGB(255, 0, 0)
            .Borders(xlEdgeLeft).Weight = xlMedium
            .Borders(xlEdgeRight).Color = RGB(255, 0, 0)
            .Borders(xlEdgeRight).Weight = xlMedium
        End With
    End If

    SpeedOff
    DrawMonth = True
End Function

' 治具のレーン割り当て
'   表示範囲にかかる予約を開始順に並べ、空いているレーン（行）に個数分入れる。
'   保有数を超えて必要になったレーンは「不足」の行になる。
'   jN(j) = 治具 j の行数、lanes(i) = 予約 i が使うレーン番号（"1,2" の形）
Private Sub AssignJigLanes(ByVal s0 As Long, ByVal nC As Long, ByRef jN() As Long, ByRef lanes() As String)
    Dim j As Long, i As Long, n As Long, a As Long, b As Long, x As Long, k As Long
    Dim need As Long, tq As Long, ord() As Long, le() As Long

    ReDim jN(1 To MaxL(gNJ, 1))
    ReDim lanes(1 To MaxL(gN, 1))
    ReDim ord(1 To MaxL(gN, 1))
    For j = 1 To gNJ
        n = 0
        tq = 0
        For i = 1 To gN
            If gS(i) >= 0 And gJ(i) = j Then
                If gRel(i) > s0 And gS(i) < s0 + nC Then
                    n = n + 1
                    ord(n) = i
                    tq = tq + gQ(i)
                End If
            End If
        Next i
        ' 開始順（同じなら行順）
        For a = 2 To n
            x = ord(a)
            b = a - 1
            Do While b >= 1
                If gS(ord(b)) <= gS(x) Then Exit Do
                ord(b + 1) = ord(b)
                b = b - 1
            Loop
            ord(b + 1) = x
        Next a
        jN(j) = MaxL(gJStock(j), 1)
        ReDim le(1 To jN(j) + tq)
        For k = 1 To UBound(le)
            le(k) = -1
        Next k
        For a = 1 To n
            i = ord(a)
            need = gQ(i)
            For k = 1 To UBound(le)
                If le(k) <= gS(i) Then
                    le(k) = gRel(i)
                    If lanes(i) = "" Then lanes(i) = CStr(k) Else lanes(i) = lanes(i) & "," & k
                    If k > jN(j) Then jN(j) = k
                    need = need - 1
                    If need = 0 Then Exit For
                End If
            Next k
        Next a
    Next j
End Sub

' 品番の行の B 列：予約の件数と、一番早い納期
Private Function PartNote(ByVal nm As String) As String
    Dim i As Long, n As Long, due As Double
    due = 0
    For i = 1 To gN
        If NzStr(gV(i, C_PART)) = nm Then
            n = n + 1
            If IsDateV(gV(i, C_DUE)) Then
                If due = 0 Or CDbl(CDate(gV(i, C_DUE))) < due Then due = CDbl(CDate(gV(i, C_DUE)))
            End If
        End If
    Next i
    PartNote = n & "件"
    If due > 0 Then PartNote = PartNote & " 納期" & Format(CDate(due), "m/d")
End Function

' 予約 i を1行に描く（処理中＝塗り、取出し待ち＝斜線、先頭にラベル）
Private Sub PaintBar(ByVal ws As Worksheet, ByVal row As Long, ByVal i As Long, ByVal s0 As Long, _
                     ByVal nC As Long, ByVal lbl As String, ByVal warn As Boolean, ByVal col As Long)
    Dim a As Long, b As Long, e As Long
    e = gS(i) + gH(i)
    a = MaxL(gS(i), s0) - s0
    b = MinL(e, s0 + nC) - s0 - 1
    If a <= b Then
        With ws.Range(ws.Cells(row, ColOf(a)), ws.Cells(row, ColOf(b))).Interior
            .Pattern = xlSolid
            .Color = col
        End With
    End If
    a = MaxL(e, s0) - s0
    b = MinL(gRel(i), s0 + nC) - s0 - 1
    If a <= b Then
        With ws.Range(ws.Cells(row, ColOf(a)), ws.Cells(row, ColOf(b))).Interior
            .Color = Lighten(col, 0.7)
            .Pattern = xlPatternLightUp
            .PatternColor = col
        End With
    End If
    a = MaxL(gS(i), s0) - s0
    b = MinL(gRel(i), s0 + nC) - s0 - 1
    If a <= b Then
        With ws.Cells(row, ColOf(a))
            .Value = lbl
            If IsLocked(i) Then .Font.Bold = True
            If warn Then
                .Font.Bold = True
                .Font.Color = RGB(192, 0, 0)
            End If
        End With
    End If
End Sub

' 納期日の終わり（翌日 0:00）のスロット
Private Function DueSlot(ByVal i As Long) As Long
    DueSlot = SlotFloor(CDate(Int(CDbl(CDate(gV(i, C_DUE)))) + 1))
End Function

Private Function DayHasWork(ByVal s As Long) As Boolean
    Dim h As Long
    For h = 0 To 23
        If IsWorkTime(s + h) Then
            DayHasWork = True
            Exit Function
        End If
    Next h
End Function

' 予約 i の色：設定シートで炉に色を塗っていればその色、なければ行ごとの自動の色
Private Function FurnColor(ByVal i As Long) As Long
    FurnColor = -1
    If gF(i) > 0 Then FurnColor = gFColor(gF(i))
    If FurnColor < 0 Then FurnColor = RowColor(i)
End Function

' 治具の行の色：治具に色を塗っていればその色、なければ炉の色
Private Function JigColor(ByVal i As Long) As Long
    JigColor = -1
    If gJ(i) > 0 Then JigColor = gJColor(gJ(i))
    If JigColor < 0 Then JigColor = FurnColor(i)
End Function

' セルの塗りの色（塗りなし = -1）
Private Function CellFill(ByVal c As Range) As Long
    If c.Interior.ColorIndex = xlColorIndexNone Then
        CellFill = -1
    Else
        CellFill = c.Interior.Color
    End If
End Function

Private Function RowColor(ByVal i As Long) As Long
    Dim p As Variant
    p = Array(RGB(91, 155, 213), RGB(237, 125, 49), RGB(112, 173, 71), RGB(255, 192, 0), _
              RGB(142, 105, 184), RGB(70, 170, 170), RGB(190, 130, 80), RGB(230, 130, 170), _
              RGB(90, 120, 190), RGB(160, 170, 60))
    RowColor = p((i - 1) Mod (UBound(p) + 1))
End Function

Private Function Lighten(ByVal c As Long, ByVal k As Double) As Long
    Dim r As Long, g As Long, b As Long
    r = c Mod 256
    g = (c \ 256) Mod 256
    b = (c \ 65536) Mod 256
    r = r + (255 - r) * k
    g = g + (255 - g) * k
    b = b + (255 - b) * k
    Lighten = RGB(r, g, b)
End Function

'==========================================================
' カレンダー入力（日付のセルをダブルクリック）
'   各シートの Worksheet_BeforeDoubleClick から呼ぶ（build.ps1 が入れる）
'   対象：予約の納期・開始（開始は時刻も）、設定の休日一覧、ガント系の B1
'   戻り値 True = 処理した（通常のセル編集はしない）
'==========================================================
Public Function OnDateDoubleClick(ByVal ws As Worksheet, ByVal Target As Range) As Boolean
    Dim c As Range, kind As Long, st As Long, v As Variant, n As Long

    If Target.Cells.Count <> 1 Then Exit Function
    Set c = Target
    Select Case ws.Name
    Case SH_RSV
        If c.Row < R_ROW0 Then Exit Function
        If c.Column = C_DUE Then
            kind = 1
        ElseIf c.Column = C_START Then
            kind = 2
        Else
            Exit Function
        End If
    Case SH_SET
        If c.Column <> 11 Or c.Row < S_ROW0 Or c.Row >= S_ROW0 + S_HOLROWS Then Exit Function
        kind = 3
    Case SH_GANTT, SH_PGANTT, SH_MONTH
        If c.Address <> "$B$1" Then Exit Function
        kind = 4
    Case Else
        Exit Function
    End Select
    OnDateDoubleClick = True

    st = PickDate(c.Value, (kind = 2), v)
    If st = 0 Then Exit Function
    If st = 1 Then c.Value = v Else c.ClearContents

    gSpeed = 0
    Select Case kind
    Case 2
        ' 開始を変えたら［チェック］と同じ（終了・取出し・チェック列・ガントを更新）
        n = CheckAll()
        If n >= 0 Then DrawGantt False
    Case 4
        DrawGantt True
    End Select
End Function

' カレンダーを出す。戻り値 0 = キャンセル / 1 = 選んだ（result に日付） / 2 = クリア
Private Function PickDate(ByVal cur As Variant, ByVal withTime As Boolean, ByRef result As Variant) As Long
    Dim f As Object, ws As Worksheet, hol As Object, v As Variant, i As Long, hs As Long, he As Long

    Set ws = ThisWorkbook.Worksheets(SH_SET)
    hs = HourOf(ws.Range("I4").Value, 8)
    he = HourOf(ws.Range("I5").Value, 17)
    If he > 24 Then he = 24
    If hs < 0 Or he <= hs Then
        hs = 0
        he = 24
    End If
    Set hol = CreateObject("Scripting.Dictionary")
    v = ws.Range(ws.Cells(S_ROW0, 11), ws.Cells(S_ROW0 + S_HOLROWS - 1, 11)).Value
    For i = 1 To S_HOLROWS
        If IsDateV(v(i, 1)) Then hol(CLng(Int(CDbl(CDate(v(i, 1)))))) = True
    Next i

    Set f = VBA.UserForms.Add("frmCalendar")
    If Not IsDateV(cur) Then cur = Empty
    f.Setup cur, withTime, hs, he, hol
    f.Show
    PickDate = f.GetState()
    result = f.GetResult()
    f.Cleanup
    Unload f
End Function

'==========================================================
' 設定と予約を読む
'==========================================================
Private Function LoadSettings(Optional ByVal extra As Variant) As Boolean
    Dim ws As Worksheet, v As Variant, i As Long, nm As String, last As Long
    Dim hs As Long, he As Long, wkEnd As Boolean, hol As Object, fIdx As Object, jIdx As Object
    Dim minD As Double, maxD As Double, x As Double, dd As Long, hr As Long, d As Date, c As Variant

    gErr = ""
    '--- 炉 ---
    Set ws = ThisWorkbook.Worksheets(SH_SET)
    v = ws.Range(ws.Cells(S_ROW0, 1), ws.Cells(S_ROW0 + S_ROWS - 1, 2)).Value
    Set fIdx = CreateObject("Scripting.Dictionary")
    gNF = 0
    ReDim gFName(1 To S_ROWS)
    ReDim gFOK(1 To S_ROWS)
    ReDim gFColor(1 To S_ROWS)
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If Not fIdx.Exists(nm) Then
                gNF = gNF + 1
                gFName(gNF) = nm
                gFOK(gNF) = (NzStr(v(i, 2)) <> "×")
                gFColor(gNF) = CellFill(ws.Cells(S_ROW0 + i - 1, 4))
                fIdx(nm) = gNF
            End If
        End If
    Next i

    '--- 治具 ---
    v = ws.Range(ws.Cells(S_ROW0, 5), ws.Cells(S_ROW0 + S_ROWS - 1, 6)).Value
    Set jIdx = CreateObject("Scripting.Dictionary")
    gNJ = 0
    ReDim gJName(1 To S_ROWS)
    ReDim gJStock(1 To S_ROWS)
    ReDim gJColor(1 To S_ROWS)
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If Not jIdx.Exists(nm) Then
                gNJ = gNJ + 1
                gJName(gNJ) = nm
                gJStock(gNJ) = CLng(NzNum(v(i, 2), 1))
                gJColor(gNJ) = CellFill(ws.Cells(S_ROW0 + i - 1, 7))
                jIdx(nm) = gNJ
            End If
        End If
    Next i

    '--- 稼働時間・休日 ---
    hs = HourOf(ws.Range("I4").Value, 8)
    he = HourOf(ws.Range("I5").Value, 17)
    If he > 24 Then he = 24
    If hs < 0 Or he <= hs Then
        gErr = "設定シートの始業・終業を確認してください（始業 < 終業）。"
        Exit Function
    End If
    wkEnd = (NzStr(ws.Range("I6").Value) <> "×")
    Set hol = CreateObject("Scripting.Dictionary")
    v = ws.Range(ws.Cells(S_ROW0, 11), ws.Cells(S_ROW0 + S_HOLROWS - 1, 11)).Value
    For i = 1 To S_HOLROWS
        If IsDateV(v(i, 1)) Then hol(CLng(Int(CDbl(CDate(v(i, 1)))))) = True
    Next i

    '--- 予約 ---
    Set ws = ThisWorkbook.Worksheets(SH_RSV)
    last = LastDataRow(ws)
    gN = last - R_ROW0 + 1
    If gN < 0 Then gN = 0
    If gN > 0 Then gV = ws.Range(ws.Cells(R_ROW0, 1), ws.Cells(last, N_COLS)).Value

    '--- 基準日と期間 ---
    minD = CDbl(Date)
    maxD = CDbl(Date)
    If Not IsMissing(extra) Then
        If IsDateV(extra) Then
            x = CDbl(CDate(extra))
            If x < minD Then minD = x
            If x + M_MAXDAYS > maxD Then maxD = x + M_MAXDAYS
        End If
    End If
    For i = 1 To gN
        For Each c In Array(C_START, C_DUE)
            If IsDateV(gV(i, c)) Then
                x = CDbl(CDate(gV(i, c)))
                If x < minD Then minD = x
                If x > maxD Then maxD = x
            End If
        Next c
    Next i
    gBase = CDate(Int(minD))
    gSlots = (CLng(Int(maxD)) - CLng(Int(minD)) + 180) * 24

    ReDim gWork(0 To gSlots - 1)
    For dd = 0 To gSlots \ 24 - 1
        d = gBase + dd
        If Not (hol.Exists(CLng(CDbl(d))) Or (wkEnd And Weekday(d, vbMonday) >= 6)) Then
            For hr = hs To he - 1
                gWork(dd * 24 + hr) = True
            Next hr
        End If
    Next dd

    '--- 各行を数値にする ---
    If gN > 0 Then
        ReDim gF(1 To gN)
        ReDim gJ(1 To gN)
        ReDim gQ(1 To gN)
        ReDim gH(1 To gN)
        ReDim gS(1 To gN)
        ReDim gRel(1 To gN)
        For i = 1 To gN
            nm = NzStr(gV(i, C_FURN))
            If nm = "" Then
                gF(i) = 0
            ElseIf fIdx.Exists(nm) Then
                gF(i) = fIdx(nm)
            Else
                gF(i) = -1
            End If
            nm = NzStr(gV(i, C_JIG))
            If nm = "" Then
                gJ(i) = 0
            ElseIf jIdx.Exists(nm) Then
                gJ(i) = jIdx(nm)
            Else
                gJ(i) = -1
            End If
            gQ(i) = CLng(NzNum(gV(i, C_QTY), 1))
            If gQ(i) < 1 Then gQ(i) = 1
            x = NzNum(gV(i, C_HOURS), 0)
            If x > 0 Then gH(i) = -Int(-x) Else gH(i) = 0
            gS(i) = -1
            gRel(i) = -1
        Next i
    End If

    ReDim gFBusy(1 To MaxL(gNF, 1), 0 To gSlots - 1)
    ReDim gJUse(1 To MaxL(gNJ, 1), 0 To gSlots - 1)
    LoadSettings = True
End Function

Private Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim c As Variant, r As Long, m As Long
    m = R_ROW0 - 1
    For Each c In Array(C_PART, C_PROC, C_FURN, C_JIG, C_HOURS, C_DUE, C_START, C_LOCK)
        r = ws.Cells(ws.Rows.Count, CLng(c)).End(xlUp).Row
        If r > m Then m = r
    Next c
    LastDataRow = m
End Function

Private Function RowBlank(ByVal i As Long) As Boolean
    RowBlank = (NzStr(gV(i, C_PART)) = "" And NzStr(gV(i, C_FURN)) = "" And NzStr(gV(i, C_HOURS)) = "")
End Function

Private Function IsLocked(ByVal i As Long) As Boolean
    IsLocked = (NzStr(gV(i, C_LOCK)) <> "")
End Function

'==========================================================
' 時間の計算
'==========================================================
' その1時間が稼働時間か
Private Function IsWorkTime(ByVal t As Long) As Boolean
    If t < 0 Or t >= gSlots Then Exit Function
    IsWorkTime = gWork(t)
End Function

' 開始 s・処理時間 h のときの取出し時刻
Private Function CalcRel(ByVal s As Long, ByVal h As Long) As Long
    Dim t As Long
    t = s + h
    Do While t < gSlots
        If IsWorkTime(t) Or IsWorkTime(t - 1) Then Exit Do
        t = t + 1
    Loop
    CalcRel = t
End Function

Private Function SlotFloor(ByVal d As Variant) As Long
    SlotFloor = CLng(Int((CDbl(CDate(d)) - CDbl(gBase)) * 24# + 0.0001))
End Function

Private Function SlotCeil(ByVal d As Date) As Long
    SlotCeil = -CLng(Int(-((CDbl(d) - CDbl(gBase)) * 24# - 0.0001)))
End Function

Private Function SlotDate(ByVal t As Long) As Date
    SlotDate = DateAdd("h", t, gBase)
End Function

Private Function HourOf(ByVal v As Variant, ByVal def As Long) As Long
    Dim x As Double
    If IsError(v) Then HourOf = def: Exit Function
    If VarType(v) = vbDate Then HourOf = Hour(v): Exit Function
    x = NzNum(v, -1)
    If x < 0 Then
        HourOf = def
    ElseIf x < 1 Then
        HourOf = CLng(Round(x * 24, 0))
    Else
        HourOf = CLng(Int(x))
    End If
End Function

'==========================================================
' 小物
'==========================================================
Private Function NzStr(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    NzStr = Trim$(CStr(v))
End Function

Private Function NzNum(ByVal v As Variant, ByVal def As Double) As Double
    NzNum = def
    If IsError(v) Then Exit Function
    If NzStr(v) = "" Then Exit Function
    If IsNumeric(v) Then NzNum = CDbl(v)
End Function

Private Function IsDateV(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    IsDateV = IsDate(v)
End Function

Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function

Private Function MinL(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinL = a Else MinL = b
End Function

Private Sub SpeedOn()
    If gSpeed = 0 Then Application.ScreenUpdating = False
    gSpeed = gSpeed + 1
End Sub

Private Sub SpeedOff()
    gSpeed = gSpeed - 1
    If gSpeed <= 0 Then
        gSpeed = 0
        Application.ScreenUpdating = True
    End If
End Sub

Private Sub Notify(ByVal msg As String, Optional ByVal icon As VbMsgBoxStyle = vbInformation)
    gLastMsg = msg
    If gQuiet Then
        Debug.Print msg
    Else
        MsgBox msg, icon, "試作日程 簡易版"
    End If
End Sub
