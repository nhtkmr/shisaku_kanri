Attribute VB_Name = "modCheck"
Option Explicit
'==========================================================
' 競合チェック
'   割付結果の開始日時から終了・解放時刻を計算し直し、
'   炉の重なり／炉停止との重なり／治具不足／稼働時間外の投入／
'   工程順の逆転／炉の条件不適合／納期遅れ を一覧にする
'==========================================================

Private mIssues As Collection
Private mRowMsg() As String

' ボタン用：チェックしてガントも描き直す
Public Sub CheckAndGantt()
    Dim n As Long
    n = RunCheck(True)
    If n < 0 Then Exit Sub
    DrawGantt True
    If n = 0 Then
        Notify "問題は見つかりませんでした。"
    Else
        Notify "問題が " & n & " 件あります。「競合チェック」シートを見てください。" & vbCrLf & _
               "（割付結果シートで赤い行が該当します）", vbExclamation
        Sh(SH_CHK).Activate
    End If
End Sub

' 戻り値: 問題の件数（読み込み失敗は -1）
Public Function RunCheck(Optional ByVal silent As Boolean = False) As Long
    Dim wsR As Worksheet, wsQ As Worksheet, wsC As Worksheet
    Dim rv As Variant, nr As Long, qv As Variant, nq As Long
    Dim tplOf As Object, stateOf As Object, rowOf As Object, finOf As Object
    Dim i As Long, j As Long, k As Long, id As String, tpl As String, fid As String
    Dim stp As Variant, steps As Collection, kind As String, f As Long
    Dim s As Long, e As Long, rel As Long, conf As Long, reason As String, hrs As Long
    Dim nj As Long, idx() As Long, cnt() As Long, t As Long, t0 As Long, mx As Long
    Dim sArr() As Long, relArr() As Long, prevNo As Variant, key As String

    RunCheck = -1
    If Not LoadModel() Then Notify gErr, vbExclamation: Exit Function
    Set wsR = Sh(SH_RES): Set wsQ = Sh(SH_REQ): Set wsC = Sh(SH_CHK)
    rv = ReadTable(wsR, RS_COLS, nr)
    qv = ReadTable(wsQ, RQ_COLS, nq)

    SpeedOn
    Set mIssues = New Collection
    Set tplOf = NewDict(): Set stateOf = NewDict(): Set rowOf = NewDict(): Set finOf = NewDict()
    For i = 1 To nq
        id = NzStr(qv(i, RQ_ID))
        If id <> "" Then
            tplOf(id) = NzStr(qv(i, RQ_TPL))
            stateOf(id) = NzStr(qv(i, RQ_STATE))
        End If
    Next i

    If nr > 0 Then
        ReDim mRowMsg(1 To nr): ReDim sArr(1 To nr): ReDim relArr(1 To nr)

        '--- 各行：時刻の再計算と占有表への登録 ---
        For i = 1 To nr
            id = NzStr(rv(i, RS_REQ))
            sArr(i) = -1: relArr(i) = -1
            If id = "" Then GoTo NextRow
            If Not IsDate(rv(i, RS_START)) Then
                AddIssue i, "入力不備", id, "", "開始日時が入っていません"
                GoTo NextRow
            End If
            s = SlotOf(rv(i, RS_START))
            stp = Empty
            tpl = ""
            If tplOf.Exists(id) Then tpl = tplOf(id) Else AddIssue i, "入力不備", id, "", "依頼一覧に無い依頼IDです"
            If gTpl.Exists(tpl) Then
                Set steps = gTpl(tpl)
                k = StepIndex(steps, CLng(NzNum(rv(i, RS_STEP), -1)))
                If k > 0 Then stp = steps(k)
            End If
            If IsArray(stp) Then
                kind = stp(SP_KIND)
                hrs = stp(SP_HRS)
            Else
                kind = NzStr(rv(i, RS_KIND))
                hrs = -1
            End If

            f = 0
            If kind = KIND_HEAT Then
                fid = NzStr(rv(i, RS_FURN))
                If gFIdx.Exists(fid) Then
                    f = gFIdx(fid)
                Else
                    AddIssue i, "入力不備", id, Fmt(s), "炉ID「" & fid & "」が炉マスタにありません"
                End If
                If f > 0 And IsArray(stp) Then
                    reason = FurnaceReason(f, stp)
                    If reason <> "" Then AddIssue i, "炉の条件", id, Fmt(s), fid & ": " & reason
                End If
                If Not IsWork(s) Then AddIssue i, "時間外", id, Fmt(s), "稼働時間外に投入しています"
                If f > 0 And hrs >= 0 Then
                    e = s + gFSetup(f) + hrs
                    rel = NextUnload(e)
                    If rel < 0 Then rel = e
                Else
                    e = SlotOrDefault(rv(i, RS_END), s)
                    rel = SlotOrDefault(rv(i, RS_REL), e)
                End If
            Else
                If hrs >= 0 Then
                    If hrs > 0 And Not IsWork(s) Then AddIssue i, "時間外", id, Fmt(s), "稼働時間外に開始しています"
                    e = WorkEnd(s, hrs)
                    If e < 0 Then e = s + hrs
                Else
                    e = SlotOrDefault(rv(i, RS_END), s)
                End If
                rel = e
            End If
            rv(i, RS_KIND) = kind
            rv(i, RS_END) = SlotDate(e)
            rv(i, RS_REL) = SlotDate(rel)
            If s < 0 Or rel > gSlots Then AddIssue i, "期間外", id, Fmt(s), "カレンダーの範囲外です（カレンダーを延長してください）"

            nj = ParseJigs(NzStr(rv(i, RS_JIG)), idx, cnt)
            If nj < 0 Then
                AddIssue i, "入力不備", id, Fmt(s), gErr
                nj = 0
            End If
            conf = MarkStep(f, s, rel, nj, idx, cnt, i, 1)
            If conf = -1 Then
                AddIssue i, "炉停止", id, Fmt(s), gFId(f) & " の停止期間（メンテ等）と重なっています"
            ElseIf conf > 0 Then
                AddIssue i, "炉の重複", id, Fmt(s), gFId(f) & " で " & rv(conf, RS_REQ) & " 工程" & rv(conf, RS_STEP) & " と重なっています"
                mRowMsg(conf) = JoinMsg(mRowMsg(conf), "炉の重複(" & id & ")")
            End If
            sArr(i) = s: relArr(i) = rel
            rowOf(id & "|" & NzStr(rv(i, RS_STEP))) = i
            If Not finOf.Exists(id) Then
                finOf(id) = rel
            ElseIf rel > finOf(id) Then
                finOf(id) = rel
            End If
NextRow:
        Next i

        '--- 工程順 ---
        For i = 1 To nr
            id = NzStr(rv(i, RS_REQ))
            If sArr(i) >= 0 And tplOf.Exists(id) Then
                If gTpl.Exists(tplOf(id)) Then
                    Set steps = gTpl(tplOf(id))
                    k = StepIndex(steps, CLng(NzNum(rv(i, RS_STEP), -1)))
                    If k > 1 Then
                        stp = steps(k - 1)
                        key = id & "|" & stp(SP_NO)
                        If rowOf.Exists(key) Then
                            j = rowOf(key)
                            If relArr(j) >= 0 And sArr(i) < relArr(j) Then
                                AddIssue i, "工程順", id, Fmt(sArr(i)), "前工程(" & stp(SP_NAME) & ")が " & Fmt(relArr(j)) & " に終わる前に開始しています"
                            End If
                        End If
                    End If
                End If
            End If
        Next i

        '--- 治具不足 ---
        For j = 1 To gNJ
            t = 0
            Do While t < gSlots
                If gJUse(j, t) > gJStock(j) Then
                    t0 = t: mx = 0
                    Do While t < gSlots
                        If gJUse(j, t) <= gJStock(j) Then Exit Do
                        If gJUse(j, t) > mx Then mx = gJUse(j, t)
                        t = t + 1
                    Loop
                    AddIssue 0, "治具不足", "", Fmt(t0) & "～" & Fmt(t), gJId(j) & " " & gJName(j) & "：最大 " & mx & " 個使用 / 保有 " & gJStock(j) & " 個"
                    MarkJigRows rv, nr, sArr, relArr, j, t0, t
                Else
                    t = t + 1
                End If
            Loop
        Next j
    End If

    '--- 依頼ごとの完了予定・納期判定 ---
    Dim fin() As Variant, jud() As Variant, due As Date
    If nq > 0 Then
        ReDim fin(1 To nq, 1 To 1): ReDim jud(1 To nq, 1 To 1)
        For i = 1 To nq
            id = NzStr(qv(i, RQ_ID))
            If id <> "" And finOf.Exists(id) Then
                fin(i, 1) = SlotDate(finOf(id))
                If IsDate(qv(i, RQ_DUE)) Then
                    due = DateValue(CDate(qv(i, RQ_DUE))) + 1
                    If fin(i, 1) > due + 0.0001 Then
                        jud(i, 1) = "遅れ"
                        AddIssue 0, "納期遅れ", id, Fmt(finOf(id)), "完了予定が希望納期 " & Format(due - 1, "m/d") & " を過ぎています"
                    Else
                        jud(i, 1) = "OK"
                    End If
                Else
                    jud(i, 1) = "-"
                End If
            Else
                fin(i, 1) = Empty: jud(i, 1) = "-"
            End If
        Next i
        wsQ.Range(wsQ.Cells(2, RQ_FINISH), wsQ.Cells(nq + 1, RQ_FINISH)).Value = fin
        wsQ.Range(wsQ.Cells(2, RQ_JUDGE), wsQ.Cells(nq + 1, RQ_JUDGE)).Value = jud
        wsQ.Range(wsQ.Cells(2, RQ_FINISH), wsQ.Cells(nq + 1, RQ_FINISH)).NumberFormatLocal = DT_FMT
    End If

    '--- 割付結果へ書き戻し・色付け ---
    If nr > 0 Then
        For i = 1 To nr
            rv(i, RS_CHK) = mRowMsg(i)
        Next i
        wsR.Range(wsR.Cells(2, 1), wsR.Cells(nr + 1, RS_COLS)).Value = rv
        wsR.Range(wsR.Cells(2, 1), wsR.Cells(nr + 1, RS_COLS)).Interior.Pattern = xlNone
        FormatResultSheet wsR, nr
        For i = 1 To nr
            If NzStr(rv(i, RS_LOCK)) <> "" Or stateOf(NzStr(rv(i, RS_REQ))) = ST_FIXED Or stateOf(NzStr(rv(i, RS_REQ))) = ST_DONE Then
                wsR.Range(wsR.Cells(i + 1, 1), wsR.Cells(i + 1, RS_COLS)).Interior.Color = RGB(221, 235, 247)
            End If
            If mRowMsg(i) <> "" Then
                wsR.Range(wsR.Cells(i + 1, 1), wsR.Cells(i + 1, RS_COLS)).Interior.Color = RGB(255, 199, 206)
            End If
        Next i
    End If

    WriteIssues wsC
    SpeedOff
    RunCheck = mIssues.Count
    If Not silent Then
        If mIssues.Count = 0 Then Notify "問題は見つかりませんでした。" Else Notify "問題が " & mIssues.Count & " 件あります。", vbExclamation
    End If
End Function

Private Sub AddIssue(ByVal row As Long, ByVal kind As String, ByVal reqId As String, ByVal when As String, ByVal msg As String)
    mIssues.Add Array(kind, reqId, when, msg, IIf(row > 0, row + 1, ""))
    If row > 0 Then mRowMsg(row) = JoinMsg(mRowMsg(row), kind)
End Sub

Private Function JoinMsg(ByVal a As String, ByVal b As String) As String
    If a = "" Then
        JoinMsg = b
    ElseIf InStr(a, b) > 0 Then
        JoinMsg = a
    Else
        JoinMsg = a & "／" & b
    End If
End Function

Private Function Fmt(ByVal s As Long) As String
    Fmt = Format(SlotDate(s), "m/d hh:mm")
End Function

Private Function SlotOrDefault(ByVal v As Variant, ByVal def As Long) As Long
    If IsDate(v) Then SlotOrDefault = SlotOf(v) Else SlotOrDefault = def
End Function

' 治具 j を [t0,t1) に使っている行へ印
Private Sub MarkJigRows(ByVal rv As Variant, ByVal nr As Long, sArr() As Long, relArr() As Long, _
                        ByVal j As Long, ByVal t0 As Long, ByVal t1 As Long)
    Dim i As Long, nj As Long, idx() As Long, cnt() As Long, k As Long
    For i = 1 To nr
        If sArr(i) >= 0 Then
            nj = ParseJigs(NzStr(rv(i, RS_JIG)), idx, cnt)
            For k = 1 To nj
                If idx(k) = j Then
                    If sArr(i) < t1 And relArr(i) + gJWait(j) > t0 Then
                        mRowMsg(i) = JoinMsg(mRowMsg(i), "治具不足(" & gJId(j) & ")")
                    End If
                End If
            Next k
        End If
    Next i
End Sub

Private Sub WriteIssues(ByVal ws As Worksheet)
    Dim n As Long, out() As Variant, i As Long, k As Long, it As Variant
    ws.Range(ws.Cells(2, 1), ws.Cells(MaxL(LastRow(ws, 1), 2), 5)).Clear
    ws.Range("G1").Value = "チェック日時: " & Format(Now, "yyyy/mm/dd hh:mm")
    n = mIssues.Count
    If n = 0 Then
        ws.Range("A2").Value = "問題なし"
        Exit Sub
    End If
    ReDim out(1 To n, 1 To 5)
    i = 0
    For Each it In mIssues
        i = i + 1
        For k = 0 To 4
            out(i, k + 1) = it(k)
        Next k
    Next it
    ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, 5)).Value = out
    With ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, 5)).Borders
        .LineStyle = xlContinuous
        .Color = RGB(200, 200, 200)
    End With
End Sub
