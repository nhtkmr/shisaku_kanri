Attribute VB_Name = "modQuery"
Option Explicit
'==========================================================
' 空き検索：今の割付状況のまま、テンプレを入れたら
'   いつ終わるかを炉の候補ごとに試算する（シートは変更しない）
'   B3: テンプレID / B4: 着手可能日時 / B5: 除外する依頼ID（任意）
'==========================================================

Private Const OUT_ROW As Long = 9

Public Sub RunQuery()
    Dim ws As Worksheet, tpl As String, cur As Long, excl As String
    Dim rv As Variant, nr As Long, i As Long, r As Variant, nj As Long, idx() As Long, cnt() As Long
    Dim steps As Collection, stp As Variant, k As Long, firstHeat As Long, f As Long
    Dim res As Collection, rows As Collection, fin As Long, fm As String, it As Variant
    Dim out() As Variant, n As Long, detail As String, a As Variant, b As Variant, j As Long

    Set ws = Sh(SH_QRY)
    If Not LoadModel() Then Notify gErr, vbExclamation: Exit Sub
    tpl = NzStr(ws.Range("B3").Value)
    excl = NzStr(ws.Range("B5").Value)
    If Not gTpl.Exists(tpl) Then Notify "B3 のテンプレID「" & tpl & "」が工程テンプレにありません。", vbExclamation: Exit Sub
    Set steps = gTpl(tpl)

    ' 現在の割付をすべて占有として登録
    rv = ReadTable(Sh(SH_RES), RS_COLS, nr)
    For i = 1 To nr
        If NzStr(rv(i, RS_REQ)) <> "" And (excl = "" Or StrComp(NzStr(rv(i, RS_REQ)), excl, vbTextCompare) <> 0) Then
            r = RowFromSheet(rv, i)
            If r(RS_S) >= 0 Then
                nj = ParseJigs(NzStr(r(RS_JIG)), idx, cnt)
                If nj < 0 Then nj = 0
                MarkStep r(RS_FIDX), r(RS_S), r(RS_RELS), nj, idx, cnt, 1, 1
            End If
        End If
    Next i

    cur = MaxL(SlotCeil(Now), 0)
    If IsDate(ws.Range("B4").Value) Then cur = MaxL(cur, SlotCeil(CDate(ws.Range("B4").Value)))

    ' 最初の熱処理工程の炉ごとに試算
    firstHeat = 0
    For k = 1 To steps.Count
        stp = steps(k)
        If stp(SP_KIND) = KIND_HEAT Then firstHeat = k: Exit For
    Next k

    Set res = New Collection
    If firstHeat = 0 Then
        Set rows = New Collection
        fin = PlaceRequest("(検討)", "", steps, cur, 0, Nothing, rows, False, fm)
        If fin >= 0 Then res.Add Array(fin, "-", rows)
    Else
        stp = steps(firstHeat)
        For f = 1 To gNF
            If FurnaceOK(f, stp) Then
                Set rows = New Collection
                fin = PlaceRequest("(検討)", "", steps, cur, f, Nothing, rows, False, fm)
                If fin >= 0 Then res.Add Array(fin, gFId(f) & " " & gFName(f), rows)
            End If
        Next f
    End If

    ws.Range(ws.Cells(OUT_ROW, 1), ws.Cells(MaxL(LastRow(ws, 1), OUT_ROW), 5)).Clear
    If res.Count = 0 Then
        ws.Cells(OUT_ROW, 1).Value = "カレンダー期間内に入れられる枠がありません。" & fm
        Notify "入れられる枠が見つかりませんでした。", vbExclamation
        Exit Sub
    End If

    ' 完了の早い順
    n = res.Count
    ReDim out(1 To n)
    For i = 1 To n
        out(i) = res(i)
    Next i
    For i = 2 To n
        a = out(i)
        j = i - 1
        Do While j >= 1
            b = out(j)
            If b(0) <= a(0) Then Exit Do
            out(j + 1) = out(j)
            j = j - 1
        Loop
        out(j + 1) = a
    Next i

    For i = 1 To n
        a = out(i)
        Set rows = a(2)
        r = rows(1)
        detail = ""
        For Each it In rows
            If detail <> "" Then detail = detail & " → "
            detail = detail & it(RS_NAME)
            If NzStr(it(RS_FURN)) <> "" Then detail = detail & "[" & it(RS_FURN) & "]"
            detail = detail & " " & Format(it(RS_START), "m/d hh:mm") & "～" & Format(it(RS_REL), "m/d hh:mm")
        Next it
        ws.Cells(OUT_ROW + i - 1, 1).Value = "候補" & i
        ws.Cells(OUT_ROW + i - 1, 2).Value = a(1)
        ws.Cells(OUT_ROW + i - 1, 3).Value = r(RS_START)
        ws.Cells(OUT_ROW + i - 1, 4).Value = SlotDate(a(0))
        ws.Cells(OUT_ROW + i - 1, 5).Value = detail
    Next i
    ws.Range(ws.Cells(OUT_ROW, 3), ws.Cells(OUT_ROW + n - 1, 4)).NumberFormatLocal = DT_FMT
    ws.Range(ws.Cells(OUT_ROW, 1), ws.Cells(OUT_ROW + n - 1, 5)).Borders.LineStyle = xlContinuous
    ws.Range(ws.Cells(OUT_ROW, 1), ws.Cells(OUT_ROW, 5)).Interior.Color = RGB(226, 239, 218)
End Sub
