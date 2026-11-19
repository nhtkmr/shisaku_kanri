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
Public Const C_READY As Long = 8
Public Const C_DUE As Long = 9
Public Const C_PRI As Long = 10
Public Const C_START As Long = 11
Public Const C_END As Long = 12
Public Const C_REL As Long = 13
Public Const C_LOCK As Long = 14
Public Const C_CHECK As Long = 15
Public Const N_COLS As Long = 15
Public Const LOCK_MARK As String = "○"

' ガントシート
Private Const G_ROW0 As Long = 5
Private Const G_COL0 As Long = 3
Private Const G_MAXDAYS As Long = 31

Private gQuiet As Boolean
Private gLastMsg As String
Private gSpeed As Long
Private gErr As String

Private gBase As Date
Private gSlots As Long
Private gWork() As Boolean

Private gNF As Long
Private gFName() As String
Private gFOK() As Boolean
Private gNJ As Long
Private gJName() As String
Private gJStock() As Long
Private gFBusy() As Long      ' (炉, t)  0=空き / >0=使っている予約の番号
Private gJUse() As Long       ' (治具, t) 使用数

Private gN As Long            ' 予約の行数
Private gV As Variant         ' 予約シートの値 (1..gN, 1..N_COLS)
Private gF() As Long          ' 炉の番号  0=空欄 / -1=未登録
Private gJ() As Long          ' 治具の番号 0=空欄 / -1=未登録
Private gQ() As Long          ' 治具の個数
Private gH() As Long          ' 処理時間(h)
Private gReady() As Long      ' 着手可能スロット -1=空欄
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
    Dim s As Long, s0 As Long, rel As Long, nowS As Long, nOK As Long, nNG As Long, nIssue As Long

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
            s0 = gReady(i)
            If s0 < nowS Then s0 = nowS
            For s = s0 To gSlots - 1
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
    If gF(i) <= 0 Or gH(i) <= 0 Or gReady(i) < 0 Or gJ(i) < 0 Then Exit Function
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
            If gF(i) = 0 Or gH(i) <= 0 Or gReady(i) < 0 Then AddMsg msg, "入力不足"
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
                If gReady(i) >= 0 And gS(i) < gReady(i) Then AddMsg msg, "着手可能日より前"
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
' ガント（1列 = 1時間）
'   ガント     : 行 = 炉と治具
'   品番ガント : 行 = 品番（納期の赤線つき）
'   どちらも B1 = 表示開始日（空欄＝今日）、B2 = 日数
'==========================================================
Public Sub DrawGantt(Optional ByVal show As Boolean = False)
    Dim cur As String
    On Error GoTo EH
    cur = ActiveSheet.Name
    If Not DrawSheet(SH_GANTT, False) Then Exit Sub
    If Not DrawSheet(SH_PGANTT, True) Then Exit Sub
    If show Then
        If cur = SH_PGANTT Then
            ThisWorkbook.Worksheets(SH_PGANTT).Activate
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

Private Function DrawSheet(ByVal sheetName As String, ByVal parts As Boolean) As Boolean
    Dim ws As Worksheet, d0 As Date, days As Long, s0 As Long, nC As Long
    Dim f As Long, j As Long, i As Long, d As Long, c As Long, x As Long
    Dim a As Long, b As Long, r As Long, lastR As Long, v As Long
    Dim fRow() As Long, jRow() As Long, fc() As Long, hrs() As Variant
    Dim pRow As Object, nm As String, lbl As String, late As Boolean
    Dim jN() As Long, lanes() As String, sp As Variant, k As Long, rr As Long

    Set ws = ThisWorkbook.Worksheets(sheetName)
    If IsDateV(ws.Range("B1").Value) Then
        d0 = CDate(Int(CDbl(CDate(ws.Range("B1").Value))))
    Else
        d0 = Date
    End If
    days = CLng(NzNum(ws.Range("B2").Value, 14))
    If days < 1 Then days = 1
    If days > G_MAXDAYS Then days = G_MAXDAYS
    If Not LoadSettings(d0) Then
        Notify gErr, vbExclamation
        Exit Function
    End If
    RegisterStarts False
    s0 = SlotFloor(d0)
    nC = days * 24
    If s0 + nC > gSlots Then nC = gSlots - s0

    SpeedOn
    ws.Range(ws.Rows(3), ws.Rows(ws.Rows.Count)).Clear
    ws.Range(ws.Columns(G_COL0), ws.Columns(G_COL0 + G_MAXDAYS * 24)).ColumnWidth = 2.2

    '--- 見出し ---
    For d = 0 To days - 1
        c = G_COL0 + d * 24
        With ws.Range(ws.Cells(3, c), ws.Cells(3, c + 23))
            .Merge
            .Value = d0 + d
            .NumberFormatLocal = "m/d(aaa)"
            .HorizontalAlignment = xlCenter
            .Font.Bold = True
            If Not DayHasWork(s0 + d * 24) Then .Interior.Color = RGB(252, 228, 214)
        End With
    Next d
    ReDim hrs(1 To 1, 1 To nC)
    For x = 0 To nC - 1
        hrs(1, x + 1) = x Mod 24
    Next x
    With ws.Range(ws.Cells(4, G_COL0), ws.Cells(4, G_COL0 + nC - 1))
        .Value = hrs
        .Font.Size = 6
        .HorizontalAlignment = xlCenter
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
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, G_COL0 + nC - 1))
        .Font.Size = 7
        .RowHeight = 18
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, 2)).Font.Size = 9
    If Not parts Then
        For j = 1 To gNJ
            With ws.Range(ws.Cells(jRow(j), 1), ws.Cells(jRow(j), G_COL0 + nC - 1)).Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                If j = 1 Then .Weight = xlMedium Else .Weight = xlThin
                .Color = RGB(128, 128, 128)
            End With
        Next j
    End If

    '--- 稼働時間外（灰色）---
    x = 0
    Do While x < nC
        If Not IsWorkTime(s0 + x) Then
            a = x
            Do While x < nC
                If IsWorkTime(s0 + x) Then Exit Do
                x = x + 1
            Loop
            ws.Range(ws.Cells(G_ROW0, G_COL0 + a), ws.Cells(lastR, G_COL0 + x - 1)).Interior.Color = RGB(230, 230, 230)
        Else
            x = x + 1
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
                PaintBar ws, pRow(nm), i, s0, nC, lbl, late
            End If
        Next i
    Else
        '--- 使用不可の炉 ---
        For f = 1 To gNF
            If Not gFOK(f) Then
                With ws.Range(ws.Cells(fRow(f), G_COL0), ws.Cells(fRow(f), G_COL0 + nC - 1)).Interior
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
                PaintBar ws, fRow(f), i, s0, nC, RowLabel(i) & " " & NzStr(gV(i, C_PART)) & " " & NzStr(gV(i, C_PROC)), False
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
                    With ws.Range(ws.Cells(fRow(f), G_COL0 + a), ws.Cells(fRow(f), G_COL0 + x - 1))
                        .Interior.Color = RGB(255, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                        .Font.Bold = True
                    End With
                    ws.Cells(fRow(f), G_COL0 + a).Value = "重複!"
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
                    PaintBar ws, rr, i, s0, nC, RowLabel(i) & " " & NzStr(gV(i, C_PART)), False
                    If k > gJStock(j) Then
                        a = MaxL(gS(i), s0) - s0
                        b = MinL(gRel(i), s0 + nC) - s0 - 1
                        If a <= b Then
                            With ws.Range(ws.Cells(rr, G_COL0 + a), ws.Cells(rr, G_COL0 + b))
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
        c = G_COL0 + d * 24
        With ws.Range(ws.Cells(3, c), ws.Cells(lastR, c)).Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Color = RGB(128, 128, 128)
        End With
    Next d
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, G_COL0 + nC - 1)).Borders(xlInsideHorizontal)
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
                    With ws.Cells(pRow(nm), G_COL0 + x - 1).Borders(xlEdgeRight)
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
        With ws.Range(ws.Cells(4, G_COL0 + x), ws.Cells(lastR, G_COL0 + x)).Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Color = RGB(255, 0, 0)
            .Weight = xlMedium
        End With
    End If

    SpeedOff
    DrawSheet = True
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
                     ByVal nC As Long, ByVal lbl As String, ByVal warn As Boolean)
    Dim a As Long, b As Long, e As Long, col As Long
    col = RowColor(i)
    e = gS(i) + gH(i)
    a = MaxL(gS(i), s0) - s0
    b = MinL(e, s0 + nC) - s0 - 1
    If a <= b Then
        ws.Range(ws.Cells(row, G_COL0 + a), ws.Cells(row, G_COL0 + b)).Interior.Color = col
    End If
    a = MaxL(e, s0) - s0
    b = MinL(gRel(i), s0 + nC) - s0 - 1
    If a <= b Then
        With ws.Range(ws.Cells(row, G_COL0 + a), ws.Cells(row, G_COL0 + b)).Interior
            .Color = Lighten(col, 0.7)
            .Pattern = xlPatternLightUp
            .PatternColor = col
        End With
    End If
    a = MaxL(gS(i), s0) - s0
    b = MinL(gRel(i), s0 + nC) - s0 - 1
    If a <= b Then
        With ws.Cells(row, G_COL0 + a)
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
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If Not fIdx.Exists(nm) Then
                gNF = gNF + 1
                gFName(gNF) = nm
                gFOK(gNF) = (NzStr(v(i, 2)) <> "×")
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
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If Not jIdx.Exists(nm) Then
                gNJ = gNJ + 1
                gJName(gNJ) = nm
                gJStock(gNJ) = CLng(NzNum(v(i, 2), 1))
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
            If x + G_MAXDAYS > maxD Then maxD = x + G_MAXDAYS
        End If
    End If
    For i = 1 To gN
        For Each c In Array(C_READY, C_START, C_DUE)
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
        ReDim gReady(1 To gN)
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
            If IsDateV(gV(i, C_READY)) Then gReady(i) = SlotCeil(CDate(gV(i, C_READY))) Else gReady(i) = -1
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
    For Each c In Array(C_PART, C_PROC, C_FURN, C_JIG, C_HOURS, C_READY, C_DUE, C_START, C_LOCK)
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
