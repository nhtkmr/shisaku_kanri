Attribute VB_Name = "modScheduler"
Option Explicit
'==========================================================
' 自動割付（再割付）
'   1) ロック行・確定/完了の依頼の行は動かさず、先に占有表へ登録
'   2) 未割付・仮 の依頼を 優先度→希望納期→登録順 に並べる
'   3) 工程ごとに最早の空き枠へ割り付け（modModel.PlaceRequest）
'==========================================================

Public Sub RunSchedule()
    Dim wsR As Worksheet, wsQ As Worksheet
    Dim rv As Variant, nr As Long, qv As Variant, nq As Long
    Dim i As Long, c As Long, id As String, st As String, tpl As String
    Dim stateOf As Object, lockDict As Object
    Dim kept As Collection, newRows As Collection, tmp As Collection
    Dim r As Variant, nj As Long, idx() As Long, cnt() As Long
    Dim order() As Long, nCand As Long, nowSlot As Long, cur As Long, fin As Long, fm As String
    Dim okCnt As Long, ngCnt As Long, ngMsg As String, issues As Long
    Dim steps As Collection

    If Not LoadModel() Then Notify gErr, vbExclamation: Exit Sub
    Set wsR = Sh(SH_RES): Set wsQ = Sh(SH_REQ)
    rv = ReadTable(wsR, RS_COLS, nr)
    qv = ReadTable(wsQ, RQ_COLS, nq)
    If nq = 0 Then Notify "依頼一覧に依頼がありません。", vbExclamation: Exit Sub

    SpeedOn
    Application.StatusBar = "自動割付中..."

    Set stateOf = NewDict()
    For i = 1 To nq
        id = NzStr(qv(i, RQ_ID))
        If id <> "" Then stateOf(id) = NzStr(qv(i, RQ_STATE))
    Next i

    '--- 1) 動かさない行 ---
    Set kept = New Collection
    Set lockDict = NewDict()
    For i = 1 To nr
        id = NzStr(rv(i, RS_REQ))
        If id <> "" Then
            st = ""
            If stateOf.Exists(id) Then st = stateOf(id)
            If NzStr(rv(i, RS_LOCK)) <> "" Or st = ST_FIXED Or st = ST_DONE Then
                r = RowFromSheet(rv, i)
                If r(RS_S) >= 0 Then
                    nj = ParseJigs(NzStr(r(RS_JIG)), idx, cnt)
                    If nj < 0 Then nj = 0
                    MarkStep r(RS_FIDX), r(RS_S), r(RS_RELS), nj, idx, cnt, 1, 1
                    lockDict(id & "|" & r(RS_STEP)) = r(RS_RELS)
                End If
                kept.Add r
            End If
        End If
    Next i

    '--- 2) 対象依頼の並べ替え ---
    ReDim order(1 To nq)
    nCand = 0
    For i = 1 To nq
        st = NzStr(qv(i, RQ_STATE))
        If NzStr(qv(i, RQ_ID)) <> "" And (st = "" Or st = ST_UNASSIGNED Or st = ST_TENTATIVE) Then
            nCand = nCand + 1
            order(nCand) = i
        End If
    Next i
    SortOrder qv, order, nCand

    '--- 3) 割付 ---
    nowSlot = MaxL(SlotCeil(Now), 0)
    Set newRows = New Collection
    For c = 1 To nCand
        i = order(c)
        id = NzStr(qv(i, RQ_ID))
        tpl = NzStr(qv(i, RQ_TPL))
        If Not gTpl.Exists(tpl) Then
            qv(i, RQ_STATE) = ST_UNASSIGNED
            qv(i, RQ_NOTE) = "テンプレID「" & tpl & "」が工程テンプレにありません"
            ngCnt = ngCnt + 1
            ngMsg = ngMsg & vbCrLf & id & ": " & qv(i, RQ_NOTE)
        Else
            cur = nowSlot
            If IsDate(qv(i, RQ_START)) Then cur = MaxL(cur, SlotCeil(CDate(qv(i, RQ_START))))
            Set steps = gTpl(tpl)
            Set tmp = New Collection
            fin = PlaceRequest(id, NzStr(qv(i, RQ_PART)), steps, cur, 0, lockDict, tmp, True, fm)
            If fin < 0 Then
                qv(i, RQ_STATE) = ST_UNASSIGNED
                qv(i, RQ_NOTE) = fm
                ngCnt = ngCnt + 1
                ngMsg = ngMsg & vbCrLf & id & ": " & fm
            Else
                For Each r In tmp
                    newRows.Add r
                Next r
                qv(i, RQ_STATE) = ST_TENTATIVE
                qv(i, RQ_NOTE) = ""
                okCnt = okCnt + 1
            End If
        End If
    Next c

    '--- 4) 書き戻し ---
    For Each r In newRows
        kept.Add r
    Next r
    WriteResultRows kept
    WriteReqStates wsQ, qv, nq

    SpeedOff
    issues = RunCheck(True)
    DrawGantt True

    Dim msg As String
    msg = "自動割付が終わりました。" & vbCrLf & _
          "  割付: " & okCnt & " 件 / 割付できず: " & ngCnt & " 件" & vbCrLf & _
          "  競合チェック: " & issues & " 件"
    If ngMsg <> "" Then msg = msg & vbCrLf & vbCrLf & "【割付できなかった依頼】" & ngMsg
    If issues > 0 Then msg = msg & vbCrLf & vbCrLf & "詳細は「競合チェック」シートを見てください。"
    Notify msg
End Sub

' シートの1行を内部形式（炉番号・スロット付き）に変換
Public Function RowFromSheet(ByVal rv As Variant, ByVal i As Long) As Variant
    Dim r() As Variant, k As Long, fid As String
    ReDim r(1 To RS_ALL)
    For k = 1 To RS_COLS
        r(k) = rv(i, k)
    Next k
    fid = NzStr(r(RS_FURN))
    r(RS_FIDX) = 0
    If fid <> "" Then
        If gFIdx.Exists(fid) Then r(RS_FIDX) = gFIdx(fid)
    End If
    If IsDate(r(RS_START)) Then r(RS_S) = SlotOf(r(RS_START)) Else r(RS_S) = -1
    If IsDate(r(RS_REL)) Then
        r(RS_RELS) = SlotOf(r(RS_REL))
    ElseIf IsDate(r(RS_END)) Then
        r(RS_RELS) = SlotOf(r(RS_END))
    Else
        r(RS_RELS) = r(RS_S)
    End If
    RowFromSheet = r
End Function

' 優先度(小さいほど先) → 希望納期 → 登録順
Private Sub SortOrder(ByVal qv As Variant, ByRef order() As Long, ByVal n As Long)
    Dim i As Long, j As Long, x As Long
    For i = 2 To n
        x = order(i)
        j = i - 1
        Do While j >= 1
            If Not ReqLess(qv, x, order(j)) Then Exit Do
            order(j + 1) = order(j)
            j = j - 1
        Loop
        order(j + 1) = x
    Next i
End Sub

Private Function ReqLess(ByVal qv As Variant, ByVal a As Long, ByVal b As Long) As Boolean
    Dim pa As Double, pb As Double, da As Double, db As Double
    pa = NzNum(qv(a, RQ_PRI), 3): pb = NzNum(qv(b, RQ_PRI), 3)
    If pa <> pb Then ReqLess = (pa < pb): Exit Function
    If IsDate(qv(a, RQ_DUE)) Then da = CDbl(CDate(qv(a, RQ_DUE))) Else da = 1E+15
    If IsDate(qv(b, RQ_DUE)) Then db = CDbl(CDate(qv(b, RQ_DUE))) Else db = 1E+15
    If da <> db Then ReqLess = (da < db): Exit Function
    ReqLess = (a < b)
End Function

' 割付結果シートへ（依頼ID→工程No順）
Public Sub WriteResultRows(ByVal rows As Collection)
    Dim ws As Worksheet, n As Long, a() As Variant, keys() As String
    Dim i As Long, j As Long, k As Long, tv As Variant, tk As String, out() As Variant, r As Variant
    Set ws = Sh(SH_RES)
    n = rows.Count
    ws.Range(ws.Cells(2, 1), ws.Cells(MaxL(LastRow(ws, 1), 2), RS_COLS)).Clear
    If n = 0 Then Exit Sub
    ReDim a(1 To n): ReDim keys(1 To n)
    i = 0
    For Each r In rows
        i = i + 1
        a(i) = r
        keys(i) = NzStr(r(RS_REQ)) & "|" & Format(NzNum(r(RS_STEP), 0), "0000")
    Next r
    For i = 2 To n
        tv = a(i): tk = keys(i)
        j = i - 1
        Do While j >= 1
            If StrComp(keys(j), tk, vbTextCompare) <= 0 Then Exit Do
            a(j + 1) = a(j): keys(j + 1) = keys(j)
            j = j - 1
        Loop
        a(j + 1) = tv: keys(j + 1) = tk
    Next i
    ReDim out(1 To n, 1 To RS_COLS)
    For i = 1 To n
        For k = 1 To RS_COLS
            out(i, k) = a(i)(k)
        Next k
    Next i
    ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, RS_COLS)).Value = out
    FormatResultSheet ws, n
End Sub

Public Sub FormatResultSheet(ByVal ws As Worksheet, ByVal n As Long)
    If n <= 0 Then Exit Sub
    ws.Range(ws.Cells(2, RS_START), ws.Cells(n + 1, RS_REL)).NumberFormatLocal = DT_FMT
    ws.Range(ws.Cells(2, RS_LOCK), ws.Cells(n + 1, RS_LOCK)).HorizontalAlignment = xlCenter
    With ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, RS_COLS)).Borders
        .LineStyle = xlContinuous
        .Color = RGB(200, 200, 200)
    End With
    With ws.Range(ws.Cells(2, RS_LOCK), ws.Cells(n + 1, RS_LOCK)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=LOCK_MARK
        .IgnoreBlank = True
    End With
End Sub

' 依頼一覧の 状態・割付メモ 列だけ書き戻す
Private Sub WriteReqStates(ByVal ws As Worksheet, ByVal qv As Variant, ByVal nq As Long)
    Dim a() As Variant, b() As Variant, i As Long
    ReDim a(1 To nq, 1 To 1): ReDim b(1 To nq, 1 To 1)
    For i = 1 To nq
        a(i, 1) = qv(i, RQ_STATE)
        b(i, 1) = qv(i, RQ_NOTE)
    Next i
    ws.Range(ws.Cells(2, RQ_STATE), ws.Cells(nq + 1, RQ_STATE)).Value = a
    ws.Range(ws.Cells(2, RQ_NOTE), ws.Cells(nq + 1, RQ_NOTE)).Value = b
End Sub
