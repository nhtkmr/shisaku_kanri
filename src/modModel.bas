Attribute VB_Name = "modModel"
Option Explicit
'==========================================================
' マスタ読み込みと「1時間単位の占有表」による割付計算
'   スロット = カレンダー先頭日 0:00 からの経過時間（h）
'==========================================================

Public gBase As Date            ' スロット0の日時
Public gSlots As Long           ' スロット総数
Public gWork() As Boolean       ' 稼働時間か
Public gNF As Long
Public gFId() As String, gFName() As String, gFAtm() As String
Public gFMaxT() As Double, gFSetup() As Long, gFUsable() As Boolean
Public gFBusy() As Long         ' (炉, スロット) 0=空き / -1=停止 / >0=使用者
Public gNJ As Long
Public gJId() As String, gJName() As String
Public gJStock() As Long, gJWait() As Long
Public gJUse() As Long          ' (治具, スロット) 使用数
Public gFIdx As Object, gJIdx As Object  ' ID -> 番号
Public gTpl As Object           ' テンプレID -> Collection(工程配列)
Public gTplName As Object       ' テンプレID -> 名称
Public gErr As String

' 工程配列の要素
Public Const SP_NO As Long = 0
Public Const SP_NAME As Long = 1
Public Const SP_KIND As Long = 2
Public Const SP_HRS As Long = 3
Public Const SP_TEMP As Long = 4
Public Const SP_ATM As Long = 5
Public Const SP_CAND As Long = 6
Public Const SP_JIG As Long = 7

Public Function LoadModel() As Boolean
    Dim ws As Worksheet, v As Variant, n As Long, i As Long, h As Long
    Dim st As Double, en As Double, lr As Long, r As Long, f As Long
    Dim s As Long, e As Long, t As Long, id As String

    LoadModel = False
    gErr = ""
    Set gFIdx = NewDict(): Set gJIdx = NewDict()
    Set gTpl = NewDict(): Set gTplName = NewDict()

    '--- カレンダー ---
    Set ws = Sh(SH_CAL)
    v = ReadTable(ws, 5, n)
    If n = 0 Then gErr = "カレンダーシートに日付がありません。": Exit Function
    If Not IsDate(v(1, 1)) Then gErr = "カレンダーの先頭(A2)が日付ではありません。": Exit Function
    gBase = DateValue(CDate(v(1, 1)))
    gSlots = n * 24
    ReDim gWork(0 To gSlots - 1)
    For i = 1 To n
        If Not IsDate(v(i, 1)) Then gErr = "カレンダー " & (i + 1) & " 行目が日付ではありません。": Exit Function
        If CLng(CDbl(DateValue(CDate(v(i, 1)))) - CDbl(gBase)) <> i - 1 Then
            gErr = "カレンダーの日付が連続していません（" & (i + 1) & " 行目）。": Exit Function
        End If
        If NzStr(v(i, 3)) = "稼働" Then
            st = NzNum(v(i, 4), 8): en = NzNum(v(i, 5), 17)
            For h = 0 To 23
                gWork((i - 1) * 24 + h) = (h >= st And h + 1 <= en)
            Next h
        End If
    Next i

    '--- 炉マスタ ---
    Set ws = Sh(SH_FURN)
    v = ReadTable(ws, 7, n)
    gNF = 0
    ReDim gFId(1 To MaxL(n, 1)): ReDim gFName(1 To MaxL(n, 1)): ReDim gFAtm(1 To MaxL(n, 1))
    ReDim gFMaxT(1 To MaxL(n, 1)): ReDim gFSetup(1 To MaxL(n, 1)): ReDim gFUsable(1 To MaxL(n, 1))
    For i = 1 To n
        id = NzStr(v(i, 1))
        If id <> "" Then
            gNF = gNF + 1
            gFId(gNF) = id
            gFName(gNF) = NzStr(v(i, 2))
            gFMaxT(gNF) = NzNum(v(i, 3), 0)
            gFAtm(gNF) = NzStr(v(i, 4))
            gFSetup(gNF) = CLng(NzNum(v(i, 5), 0))
            gFUsable(gNF) = (NzStr(v(i, 6)) <> "×")
            gFIdx(id) = gNF
        End If
    Next i
    ReDim gFBusy(1 To MaxL(gNF, 1), 0 To gSlots - 1)

    '--- 炉停止（カレンダーシート H:K）---
    Set ws = Sh(SH_CAL)
    lr = LastRow(ws, 8)
    For r = 2 To lr
        id = NzStr(ws.Cells(r, 8).Value)
        If id <> "" And gFIdx.Exists(id) And IsDate(ws.Cells(r, 9).Value) And IsDate(ws.Cells(r, 10).Value) Then
            f = gFIdx(id)
            s = SlotOf(ws.Cells(r, 9).Value): e = SlotOf(ws.Cells(r, 10).Value)
            For t = MaxL(s, 0) To MinL(e, gSlots) - 1
                gFBusy(f, t) = -1
            Next t
        End If
    Next r

    '--- 治具マスタ ---
    Set ws = Sh(SH_JIG)
    v = ReadTable(ws, 5, n)
    gNJ = 0
    ReDim gJId(1 To MaxL(n, 1)): ReDim gJName(1 To MaxL(n, 1))
    ReDim gJStock(1 To MaxL(n, 1)): ReDim gJWait(1 To MaxL(n, 1))
    For i = 1 To n
        id = NzStr(v(i, 1))
        If id <> "" Then
            gNJ = gNJ + 1
            gJId(gNJ) = id
            gJName(gNJ) = NzStr(v(i, 2))
            gJStock(gNJ) = CLng(NzNum(v(i, 3), 1))
            gJWait(gNJ) = CLng(NzNum(v(i, 4), 0))
            gJIdx(id) = gNJ
        End If
    Next i
    ReDim gJUse(1 To MaxL(gNJ, 1), 0 To gSlots - 1)

    '--- 工程テンプレ ---
    Set ws = Sh(SH_TPL)
    v = ReadTable(ws, 10, n)
    Dim stp As Variant, col As Collection, k As Long, ins As Boolean, tmp As Variant
    For i = 1 To n
        id = NzStr(v(i, 1))
        If id <> "" Then
            stp = Array(CLng(NzNum(v(i, 3), i)), NzStr(v(i, 4)), NzStr(v(i, 5)), CLng(NzNum(v(i, 6), 0)), _
                        NzNum(v(i, 7), 0), NzStr(v(i, 8)), NzStr(v(i, 9)), NzStr(v(i, 10)))
            If stp(SP_KIND) <> KIND_HEAT Then stp(SP_KIND) = KIND_WORK
            If Not gTpl.Exists(id) Then
                Set col = New Collection
                gTpl.Add id, col
                gTplName(id) = NzStr(v(i, 2))
            End If
            Set col = gTpl(id)
            ins = False
            For k = 1 To col.Count
                tmp = col(k)
                If tmp(SP_NO) > stp(SP_NO) Then
                    col.Add stp, Before:=k
                    ins = True
                    Exit For
                End If
            Next k
            If Not ins Then col.Add stp
        End If
    Next i

    LoadModel = True
End Function

'---------------- 時刻 <-> スロット ----------------
Public Function SlotOf(ByVal d As Variant) As Long
    SlotOf = CLng(Round((CDbl(CDate(d)) - CDbl(gBase)) * 24#, 0))
End Function

' 端数は切り上げ（現在時刻など）
Public Function SlotCeil(ByVal d As Date) As Long
    Dim x As Double
    x = (CDbl(d) - CDbl(gBase)) * 24#
    SlotCeil = -Int(-(x - 0.0001))
End Function

Public Function SlotDate(ByVal s As Long) As Date
    SlotDate = CDate(CDbl(gBase) + s / 24#)
End Function

Public Function IsWork(ByVal s As Long) As Boolean
    If s < 0 Or s >= gSlots Then
        IsWork = False
    Else
        IsWork = gWork(s)
    End If
End Function

' 時刻 t に取り出しできるか（稼働時間中、または稼働時間の終わりちょうど）
Public Function CanUnload(ByVal t As Long) As Boolean
    CanUnload = IsWork(t) Or IsWork(t - 1)
End Function

Public Function NextUnload(ByVal t As Long) As Long
    Do While t < gSlots
        If CanUnload(t) Then NextUnload = t: Exit Function
        t = t + 1
    Loop
    NextUnload = -1
End Function

' 稼働時間だけを数えて hrs 時間後の終了スロット（範囲外は -1）
Public Function WorkEnd(ByVal s As Long, ByVal hrs As Long) As Long
    Dim e As Long, c As Long
    e = s: c = 0
    Do While c < hrs
        If e >= gSlots Then WorkEnd = -1: Exit Function
        If gWork(e) Then c = c + 1
        e = e + 1
    Loop
    WorkEnd = e
End Function

'---------------- 治具・炉の条件 ----------------
' "J01:2,J03" 形式を解析。戻り値=件数、未登録IDがあれば -1
Public Function ParseJigs(ByVal s As String, ByRef idx() As Long, ByRef cnt() As Long) As Long
    Dim parts As Variant, i As Long, n As Long, p As String, id As String, c As Long, k As Long
    s = Replace(s, "、", ","): s = Replace(s, ";", ","): s = Replace(s, "，", ",")
    s = Replace(s, "：", ":"): s = Replace(s, "*", ":"): s = Replace(s, "×", ":")
    ReDim idx(1 To 1): ReDim cnt(1 To 1)
    If Trim$(s) = "" Then ParseJigs = 0: Exit Function
    parts = Split(s, ",")
    ReDim idx(1 To UBound(parts) + 1): ReDim cnt(1 To UBound(parts) + 1)
    n = 0
    For i = 0 To UBound(parts)
        p = Trim$(parts(i))
        If p <> "" Then
            k = InStr(p, ":")
            If k > 0 Then
                id = Trim$(Left$(p, k - 1))
                c = CLng(Val(Mid$(p, k + 1)))
            Else
                id = p
                c = 1
            End If
            If c < 1 Then c = 1
            If Not gJIdx.Exists(id) Then
                gErr = "未登録の治具ID: " & id
                ParseJigs = -1
                Exit Function
            End If
            n = n + 1
            idx(n) = gJIdx(id)
            cnt(n) = c
        End If
    Next i
    ParseJigs = n
End Function

Public Function InList(ByVal id As String, ByVal lst As String) As Boolean
    Dim a As Variant, i As Long
    lst = Replace(Replace(lst, "、", ","), "，", ",")
    a = Split(lst, ",")
    For i = 0 To UBound(a)
        If StrComp(Trim$(a(i)), id, vbTextCompare) = 0 Then InList = True: Exit Function
    Next i
    InList = False
End Function

' 炉が工程の条件を満たさない理由（満たすときは ""）
Public Function FurnaceReason(ByVal f As Long, ByVal stp As Variant) As String
    FurnaceReason = ""
    If Not gFUsable(f) Then FurnaceReason = "使用不可の炉": Exit Function
    If stp(SP_CAND) <> "" Then
        If Not InList(gFId(f), stp(SP_CAND)) Then FurnaceReason = "候補炉(" & stp(SP_CAND) & ")以外": Exit Function
    End If
    If stp(SP_TEMP) > 0 And gFMaxT(f) > 0 And stp(SP_TEMP) > gFMaxT(f) Then
        FurnaceReason = "処理温度" & stp(SP_TEMP) & "℃が炉の上限" & gFMaxT(f) & "℃を超過": Exit Function
    End If
    If stp(SP_ATM) <> "" Then
        If StrComp(stp(SP_ATM), gFAtm(f), vbTextCompare) <> 0 Then
            FurnaceReason = "雰囲気が不一致(" & stp(SP_ATM) & "/" & gFAtm(f) & ")": Exit Function
        End If
    End If
End Function

Public Function FurnaceOK(ByVal f As Long, ByVal stp As Variant) As Boolean
    FurnaceOK = (FurnaceReason(f, stp) = "")
End Function

Public Function FurnFree(ByVal f As Long, ByVal s As Long, ByVal e As Long) As Boolean
    Dim t As Long
    FurnFree = False
    If s < 0 Or e > gSlots Then Exit Function
    For t = s To e - 1
        If gFBusy(f, t) <> 0 Then Exit Function
    Next t
    FurnFree = True
End Function

' 治具が [s, rel+待ち時間) で足りるか（期間外は空きとみなす）
Public Function JigsFree(ByVal nj As Long, idx() As Long, cnt() As Long, ByVal s As Long, ByVal rel As Long) As Boolean
    Dim k As Long, t As Long, j As Long
    JigsFree = False
    For k = 1 To nj
        j = idx(k)
        For t = MaxL(s, 0) To MinL(rel + gJWait(j), gSlots) - 1
            If gJUse(j, t) + cnt(k) > gJStock(j) Then Exit Function
        Next t
    Next k
    JigsFree = True
End Function

' 占有表へ登録(sign=1)・解除(sign=-1)。登録時、重なった相手(停止は -1)を返す
Public Function MarkStep(ByVal f As Long, ByVal s As Long, ByVal rel As Long, ByVal nj As Long, _
                         idx() As Long, cnt() As Long, ByVal owner As Long, ByVal sign As Long) As Long
    Dim t As Long, k As Long, conf As Long
    conf = 0
    If f > 0 Then
        For t = MaxL(s, 0) To MinL(rel, gSlots) - 1
            If sign > 0 Then
                If gFBusy(f, t) <> 0 Then
                    If conf = 0 Then conf = gFBusy(f, t)
                Else
                    gFBusy(f, t) = owner
                End If
            Else
                If gFBusy(f, t) = owner Then gFBusy(f, t) = 0
            End If
        Next t
    End If
    For k = 1 To nj
        For t = MaxL(s, 0) To MinL(rel + gJWait(idx(k)), gSlots) - 1
            gJUse(idx(k), t) = gJUse(idx(k), t) + sign * cnt(k)
        Next t
    Next k
    MarkStep = conf
End Function

' 1工程の最早の置き場所を探す
'   熱処理: 候補炉ごとに「稼働時間内に投入でき、炉と治具が取り出しまで空いている」最早枠。最も早く空く炉を採用
'   作業  : 稼働時間だけで所要時間を消化
Public Function PlaceStep(ByVal stp As Variant, ByVal cur As Long, ByVal forceF As Long, _
                          ByRef rF As Long, ByRef rS As Long, ByRef rEnd As Long, ByRef rRel As Long) As Boolean
    Dim nj As Long, idx() As Long, cnt() As Long
    Dim f As Long, s As Long, e As Long, rel As Long, hrs As Long, bestRel As Long

    PlaceStep = False
    gErr = ""
    nj = ParseJigs(CStr(stp(SP_JIG)), idx, cnt)
    If nj < 0 Then Exit Function
    hrs = stp(SP_HRS)
    If cur < 0 Then cur = 0

    If stp(SP_KIND) = KIND_HEAT Then
        bestRel = -1
        For f = 1 To gNF
            If (forceF = 0 Or f = forceF) And FurnaceOK(f, stp) Then
                For s = cur To gSlots - 1
                    If bestRel >= 0 And s >= bestRel Then Exit For
                    If gWork(s) Then
                        e = s + gFSetup(f) + hrs
                        If e >= gSlots Then Exit For
                        rel = NextUnload(e)
                        If rel < 0 Then Exit For
                        If FurnFree(f, s, rel) Then
                            If JigsFree(nj, idx, cnt, s, rel) Then
                                If bestRel < 0 Or rel < bestRel Then
                                    bestRel = rel: rF = f: rS = s: rEnd = e: rRel = rel
                                End If
                                Exit For
                            End If
                        End If
                    End If
                Next s
            End If
        Next f
        PlaceStep = (bestRel >= 0)
    Else
        For s = cur To gSlots - 1
            If gWork(s) Or hrs = 0 Then
                e = WorkEnd(s, hrs)
                If e < 0 Then Exit For
                If JigsFree(nj, idx, cnt, s, e) Then
                    rF = 0: rS = s: rEnd = e: rRel = e
                    PlaceStep = True
                    Exit Function
                End If
            End If
        Next s
    End If
End Function

Public Function MakeRow(ByVal reqId As String, ByVal part As String, ByVal stp As Variant, _
                        ByVal f As Long, ByVal s As Long, ByVal e As Long, ByVal rel As Long) As Variant
    Dim r() As Variant
    ReDim r(1 To RS_ALL)
    r(RS_REQ) = reqId
    r(RS_PART) = part
    r(RS_STEP) = stp(SP_NO)
    r(RS_NAME) = stp(SP_NAME)
    r(RS_KIND) = stp(SP_KIND)
    If f > 0 Then r(RS_FURN) = gFId(f) Else r(RS_FURN) = ""
    r(RS_JIG) = stp(SP_JIG)
    r(RS_START) = SlotDate(s)
    r(RS_END) = SlotDate(e)
    r(RS_REL) = SlotDate(rel)
    r(RS_LOCK) = ""
    r(RS_CHK) = ""
    r(RS_FIDX) = f
    r(RS_S) = s
    r(RS_RELS) = rel
    MakeRow = r
End Function

Public Sub UndoPlaced(ByVal placed As Collection)
    Dim r As Variant, nj As Long, idx() As Long, cnt() As Long
    For Each r In placed
        nj = ParseJigs(CStr(r(RS_JIG)), idx, cnt)
        If nj < 0 Then nj = 0
        MarkStep r(RS_FIDX), r(RS_S), r(RS_RELS), nj, idx, cnt, 1, -1
    Next r
End Sub

' 依頼1件の全工程を順に割り付ける
'   lockDict: "依頼ID|工程No" -> 解放スロット（ロック済み工程は飛ばす）
'   keepMarks=False なら試算のみ（占有表を元に戻す）
'   戻り値: 完了スロット（失敗 -1、理由は failMsg）
Public Function PlaceRequest(ByVal reqId As String, ByVal part As String, ByVal steps As Collection, _
                             ByVal cur As Long, ByVal forceFirstHeat As Long, ByVal lockDict As Object, _
                             ByVal outRows As Collection, ByVal keepMarks As Boolean, ByRef failMsg As String) As Long
    Dim placed As Collection, k As Long, stp As Variant, key As String, it As Variant
    Dim f As Long, s As Long, e As Long, rel As Long, firstHeat As Boolean, ff As Long
    Dim nj As Long, idx() As Long, cnt() As Long, lastRel As Long

    Set placed = New Collection
    firstHeat = True
    lastRel = cur
    failMsg = ""
    For k = 1 To steps.Count
        stp = steps(k)
        key = reqId & "|" & stp(SP_NO)
        If Not lockDict Is Nothing Then
            If lockDict.Exists(key) Then
                If lockDict(key) > cur Then cur = lockDict(key)
                If cur > lastRel Then lastRel = cur
                If stp(SP_KIND) = KIND_HEAT Then firstHeat = False
                GoTo NextStep
            End If
        End If
        ff = 0
        If stp(SP_KIND) = KIND_HEAT And firstHeat Then ff = forceFirstHeat
        If Not PlaceStep(stp, cur, ff, f, s, e, rel) Then
            If gErr <> "" Then
                failMsg = "工程" & stp(SP_NO) & "「" & stp(SP_NAME) & "」: " & gErr
            Else
                failMsg = "工程" & stp(SP_NO) & "「" & stp(SP_NAME) & "」をカレンダー期間内に割り付けできません（条件に合う炉が無い／空きが無い）"
            End If
            UndoPlaced placed
            PlaceRequest = -1
            Exit Function
        End If
        If stp(SP_KIND) = KIND_HEAT Then firstHeat = False
        nj = ParseJigs(CStr(stp(SP_JIG)), idx, cnt)
        MarkStep f, s, rel, nj, idx, cnt, 1, 1
        placed.Add MakeRow(reqId, part, stp, f, s, e, rel)
        cur = rel
        lastRel = rel
NextStep:
    Next k
    If Not keepMarks Then UndoPlaced placed
    For Each it In placed
        outRows.Add it
    Next it
    PlaceRequest = lastRel
End Function

' テンプレ内で工程No の位置（無ければ 0）
Public Function StepIndex(ByVal steps As Collection, ByVal no As Long) As Long
    Dim k As Long, tmp As Variant
    For k = 1 To steps.Count
        tmp = steps(k)
        If tmp(SP_NO) = no Then StepIndex = k: Exit Function
    Next k
    StepIndex = 0
End Function
