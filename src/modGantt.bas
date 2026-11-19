Attribute VB_Name = "modGantt"
Option Explicit
'==========================================================
' ガント描画（1列 = 1時間）
'   A2: 表示開始日 / B2: 表示日数
'   行: 炉 → 治具（使用数）→ 依頼別
'==========================================================

Private Const R_DATE As Long = 3
Private Const R_HOUR As Long = 4
Private Const R0 As Long = 5
Private Const C0 As Long = 3

Public Sub DrawGanttButton()
    DrawGantt False
End Sub

Public Sub DrawGantt(Optional ByVal fromMacro As Boolean = False)
    Dim ws As Worksheet, d0 As Date, days As Long, s0 As Long, nC As Long
    Dim f As Long, j As Long, i As Long, d As Long, c As Long, x As Long, a As Long, b As Long
    Dim r As Long, lastR As Long, furnRow() As Long, jigRow() As Long
    Dim rv As Variant, nr As Long, id As String, s As Long, rel As Long, fi As Long
    Dim reqRow As Object, reqCol As Object, col As Long, nj As Long, idx() As Long, cnt() As Long
    Dim fc() As Long, v As Long, hours() As Variant, lbl As String

    If Not LoadModel() Then Notify gErr, vbExclamation: Exit Sub
    Set ws = Sh(SH_GANTT)

    If IsDate(ws.Range("A2").Value) Then d0 = DateValue(CDate(ws.Range("A2").Value)) Else d0 = Date
    days = CLng(NzNum(ws.Range("B2").Value, 14))
    If days < 1 Then days = 1
    If days > 62 Then days = 62
    s0 = SlotOf(d0)
    If s0 < 0 Then s0 = 0: d0 = gBase
    If s0 >= gSlots Then Notify "表示開始日がカレンダーの範囲外です。", vbExclamation: Exit Sub
    nC = days * 24
    If s0 + nC > gSlots Then nC = gSlots - s0: days = -Int(-nC / 24)

    SpeedOn
    Application.StatusBar = "ガント描画中..."

    '--- 消去 ---
    ws.Range(ws.Rows(R_DATE), ws.Rows(ws.Rows.Count)).Clear
    ws.Range(ws.Columns(C0), ws.Columns(C0 + 62 * 24)).ColumnWidth = 2.2
    ws.Columns(1).ColumnWidth = 22
    ws.Columns(2).ColumnWidth = 6

    '--- 見出し ---
    For d = 0 To days - 1
        c = C0 + d * 24
        With ws.Range(ws.Cells(R_DATE, c), ws.Cells(R_DATE, MinL(c + 23, C0 + nC - 1)))
            .Merge
            .Value = SlotDate(s0 + d * 24)
            .NumberFormatLocal = "m/d(aaa)"
            .HorizontalAlignment = xlCenter
            .Font.Bold = True
            If Not DayHasWork(s0 + d * 24) Then .Interior.Color = RGB(252, 228, 214)
        End With
    Next d
    ReDim hours(1 To 1, 1 To nC)
    For x = 0 To nC - 1
        hours(1, x + 1) = (s0 + x) Mod 24
    Next x
    With ws.Range(ws.Cells(R_HOUR, C0), ws.Cells(R_HOUR, C0 + nC - 1))
        .Value = hours
        .Font.Size = 6
        .HorizontalAlignment = xlCenter
        .Interior.Color = RGB(242, 242, 242)
    End With
    ws.Cells(R_DATE, 1).Value = "資源 / 依頼"
    ws.Cells(R_HOUR, 1).Value = "（灰色＝稼働時間外）"
    ws.Cells(R_HOUR, 1).Font.Size = 8

    '--- 行の割り当て ---
    r = R0
    ReDim furnRow(1 To MaxL(gNF, 1)): ReDim jigRow(1 To MaxL(gNJ, 1))
    For f = 1 To gNF
        furnRow(f) = r
        ws.Cells(r, 1).Value = gFId(f) & " " & gFName(f)
        ws.Cells(r, 2).Value = "炉"
        If Not gFUsable(f) Then ws.Cells(r, 2).Value = "炉(不可)"
        r = r + 1
    Next f
    For j = 1 To gNJ
        jigRow(j) = r
        ws.Cells(r, 1).Value = gJId(j) & " " & gJName(j) & "（" & gJStock(j) & "）"
        ws.Cells(r, 2).Value = "治具"
        r = r + 1
    Next j
    r = r + 1

    rv = ReadTable(Sh(SH_RES), RS_COLS, nr)
    Set reqRow = NewDict(): Set reqCol = NewDict()
    For i = 1 To nr
        id = NzStr(rv(i, RS_REQ))
        If id <> "" And Not reqRow.Exists(id) Then
            reqRow(id) = r
            reqCol(id) = ReqColor(reqCol.Count)
            ws.Cells(r, 1).Value = id & " " & NzStr(rv(i, RS_PART))
            ws.Cells(r, 2).Value = "依頼"
            r = r + 1
        End If
    Next i
    lastR = MaxL(r - 1, R0)

    With ws.Range(ws.Cells(R0, 1), ws.Cells(lastR, C0 + nC - 1))
        .Font.Size = 7
        .RowHeight = 15
    End With
    ws.Range(ws.Cells(R0, 1), ws.Cells(lastR, 2)).Font.Size = 9

    '--- 稼働時間外の網掛け ---
    x = 0
    Do While x < nC
        If Not gWork(s0 + x) Then
            a = x
            Do While x < nC
                If gWork(s0 + x) Then Exit Do
                x = x + 1
            Loop
            ws.Range(ws.Cells(R0, C0 + a), ws.Cells(lastR, C0 + x - 1)).Interior.Color = RGB(235, 235, 235)
        Else
            x = x + 1
        End If
    Loop

    '--- 炉停止 ---
    For f = 1 To gNF
        x = 0
        Do While x < nC
            If gFBusy(f, s0 + x) = -1 Then
                a = x
                Do While x < nC
                    If gFBusy(f, s0 + x) <> -1 Then Exit Do
                    x = x + 1
                Loop
                With ws.Range(ws.Cells(furnRow(f), C0 + a), ws.Cells(furnRow(f), C0 + x - 1))
                    .Interior.Color = RGB(89, 89, 89)
                    .Interior.Pattern = xlPatternLightUp
                    .Interior.PatternColor = RGB(166, 166, 166)
                End With
                ws.Cells(furnRow(f), C0 + a).Value = "停止"
            Else
                x = x + 1
            End If
        Loop
    Next f

    '--- 予約 ---
    ReDim fc(1 To MaxL(gNF, 1), 0 To nC - 1)
    For i = 1 To nr
        id = NzStr(rv(i, RS_REQ))
        If id <> "" And IsDate(rv(i, RS_START)) And IsDate(rv(i, RS_REL)) Then
            s = SlotOf(rv(i, RS_START)): rel = SlotOf(rv(i, RS_REL))
            col = reqCol(id)
            fi = 0
            If NzStr(rv(i, RS_KIND)) = KIND_HEAT And gFIdx.Exists(NzStr(rv(i, RS_FURN))) Then fi = gFIdx(NzStr(rv(i, RS_FURN)))
            ' 治具使用数（期間全体で集計）
            nj = ParseJigs(NzStr(rv(i, RS_JIG)), idx, cnt)
            If nj < 0 Then nj = 0
            MarkStep 0, s, rel, nj, idx, cnt, 0, 1

            a = MaxL(s, s0) - s0
            b = MinL(rel, s0 + nC) - s0 - 1
            If a <= b Then
                If fi > 0 Then
                    ws.Range(ws.Cells(furnRow(fi), C0 + a), ws.Cells(furnRow(fi), C0 + b)).Interior.Color = col
                    ws.Cells(furnRow(fi), C0 + a).Value = id & " " & NzStr(rv(i, RS_NAME))
                    For x = a To b
                        fc(fi, x) = fc(fi, x) + 1
                    Next x
                End If
                If NzStr(rv(i, RS_KIND)) = KIND_HEAT Then
                    ws.Range(ws.Cells(reqRow(id), C0 + a), ws.Cells(reqRow(id), C0 + b)).Interior.Color = col
                    lbl = NzStr(rv(i, RS_NAME)) & "(" & NzStr(rv(i, RS_FURN)) & ")"
                Else
                    ws.Range(ws.Cells(reqRow(id), C0 + a), ws.Cells(reqRow(id), C0 + b)).Interior.Color = Lighten(col, 0.6)
                    lbl = NzStr(rv(i, RS_NAME))
                End If
                ws.Cells(reqRow(id), C0 + a).Value = lbl
                If NzStr(rv(i, RS_LOCK)) <> "" Then
                    ws.Range(ws.Cells(reqRow(id), C0 + a), ws.Cells(reqRow(id), C0 + b)).Font.Bold = True
                End If
            End If
        End If
    Next i

    '--- 炉の重複（赤） ---
    For f = 1 To gNF
        x = 0
        Do While x < nC
            If fc(f, x) > 1 Then
                a = x
                Do While x < nC
                    If fc(f, x) <= 1 Then Exit Do
                    x = x + 1
                Loop
                With ws.Range(ws.Cells(furnRow(f), C0 + a), ws.Cells(furnRow(f), C0 + x - 1))
                    .Interior.Color = RGB(255, 0, 0)
                    .Font.Color = RGB(255, 255, 255)
                    .Font.Bold = True
                End With
                ws.Cells(furnRow(f), C0 + a).Value = "重複!"
            Else
                x = x + 1
            End If
        Loop
    Next f

    '--- 治具の使用数 ---
    For j = 1 To gNJ
        x = 0
        Do While x < nC
            v = gJUse(j, s0 + x)
            If v > 0 Then
                a = x
                Do While x < nC
                    If gJUse(j, s0 + x) <> v Then Exit Do
                    x = x + 1
                Loop
                With ws.Range(ws.Cells(jigRow(j), C0 + a), ws.Cells(jigRow(j), C0 + x - 1))
                    If v > gJStock(j) Then
                        .Interior.Color = RGB(255, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                    Else
                        .Interior.Color = RGB(255, 230, 153)
                    End If
                End With
                ws.Cells(jigRow(j), C0 + a).Value = v
            Else
                x = x + 1
            End If
        Loop
    Next j

    '--- 罫線（日の区切り・現在時刻） ---
    For d = 0 To days - 1
        c = C0 + d * 24
        With ws.Range(ws.Cells(R_DATE, c), ws.Cells(lastR, c)).Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Color = RGB(128, 128, 128)
        End With
    Next d
    With ws.Range(ws.Cells(R0, 1), ws.Cells(lastR, C0 + nC - 1)).Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Color = RGB(217, 217, 217)
    End With
    x = Int((CDbl(Now) - CDbl(gBase)) * 24) - s0
    If x >= 0 And x < nC Then
        With ws.Range(ws.Cells(R_HOUR, C0 + x), ws.Cells(lastR, C0 + x)).Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Color = RGB(255, 0, 0)
            .Weight = xlMedium
        End With
    End If

    SpeedOff
    ws.Activate
    If Not fromMacro Then ActiveWindow.ScrollColumn = C0
End Sub

Private Function DayHasWork(ByVal s As Long) As Boolean
    Dim h As Long
    For h = 0 To 23
        If IsWork(s + h) Then DayHasWork = True: Exit Function
    Next h
    DayHasWork = False
End Function
