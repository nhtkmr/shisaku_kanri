Attribute VB_Name = "modImport"
Option Explicit
'==========================================================
' 依頼取り込み
'   「依頼受付」フォルダの依頼票(xlsx)を読み、依頼一覧へ追記
'   取り込んだファイルは「依頼受付\取込済」へ移動
'==========================================================

Public Sub ImportRequests()
    Dim inDir As String, doneDir As String, fn As String, files As Collection, it As Variant
    Dim wb As Workbook, ws As Worksheet, wsQ As Worksheet, r As Long
    Dim user As String, part As String, tpl As String, qty As Variant, st As Variant, due As Variant
    Dim pri As Variant, note As String, errs As String, okCnt As Long, newId As String, dst As String

    If ThisWorkbook.Path = "" Then Notify "先にこのブックを保存してください。", vbExclamation: Exit Sub
    If Not LoadModel() Then Notify gErr, vbExclamation: Exit Sub
    inDir = ThisWorkbook.Path & "\依頼受付"
    doneDir = inDir & "\取込済"
    EnsureFolder inDir
    EnsureFolder doneDir

    Set files = New Collection
    fn = Dir(inDir & "\*.xls*")
    Do While fn <> ""
        If Left$(fn, 2) <> "~$" Then files.Add fn
        fn = Dir()
    Loop
    If files.Count = 0 Then
        Notify "「依頼受付」フォルダに依頼票がありません。" & vbCrLf & inDir
        Exit Sub
    End If

    Set wsQ = Sh(SH_REQ)
    Application.ScreenUpdating = False
    For Each it In files
        Set wb = Nothing
        On Error Resume Next
        Set wb = Workbooks.Open(inDir & "\" & it, UpdateLinks:=0, ReadOnly:=True)
        On Error GoTo 0
        If wb Is Nothing Then
            errs = errs & vbCrLf & it & ": 開けませんでした"
        Else
            Set ws = Nothing
            On Error Resume Next
            Set ws = wb.Worksheets("依頼票")
            On Error GoTo 0
            If ws Is Nothing Then Set ws = wb.Worksheets(1)
            user = NzStr(ws.Range("C3").Value)
            part = NzStr(ws.Range("C4").Value)
            tpl = TplIdOf(NzStr(ws.Range("C5").Value))
            qty = ws.Range("C6").Value
            st = ws.Range("C7").Value
            due = ws.Range("C8").Value
            pri = ws.Range("C9").Value
            note = NzStr(ws.Range("C10").Value)
            wb.Close SaveChanges:=False

            If part = "" Then
                errs = errs & vbCrLf & it & ": 品番が空です"
            ElseIf Not gTpl.Exists(tpl) Then
                errs = errs & vbCrLf & it & ": テンプレID「" & tpl & "」が工程テンプレにありません"
            ElseIf Not IsDate(due) Then
                errs = errs & vbCrLf & it & ": 希望納期が日付ではありません"
            Else
                newId = NextReqId(wsQ)
                r = LastRow(wsQ, 1) + 1
                wsQ.Cells(r, RQ_ID).Value = newId
                wsQ.Cells(r, RQ_DATE).Value = Date
                wsQ.Cells(r, RQ_USER).Value = user
                wsQ.Cells(r, RQ_PART).Value = part
                wsQ.Cells(r, RQ_TPL).Value = tpl
                wsQ.Cells(r, RQ_QTY).Value = qty
                If IsDate(st) Then wsQ.Cells(r, RQ_START).Value = CDate(st)
                wsQ.Cells(r, RQ_DUE).Value = CDate(due)
                wsQ.Cells(r, RQ_PRI).Value = NzNum(pri, 3)
                wsQ.Cells(r, RQ_STATE).Value = ST_UNASSIGNED
                wsQ.Cells(r, RQ_NOTE).Value = IIf(note = "", "", "依頼者メモ: " & note)
                okCnt = okCnt + 1

                dst = doneDir & "\" & it
                If Dir(dst) <> "" Then dst = doneDir & "\" & Format(Now, "yyyymmdd_hhnnss_") & it
                On Error Resume Next
                Name inDir & "\" & it As dst
                If Err.Number <> 0 Then errs = errs & vbCrLf & it & ": 取り込みましたが、ファイルを移動できませんでした（二重取り込みに注意）"
                On Error GoTo 0
            End If
        End If
    Next it
    Application.ScreenUpdating = True

    Dim msg As String
    msg = okCnt & " 件の依頼を取り込みました。"
    If errs <> "" Then msg = msg & vbCrLf & vbCrLf & "【取り込めなかったファイル】" & errs
    Notify msg, IIf(errs = "", vbInformation, vbExclamation)
    If okCnt > 0 Then
        If Ask("続けて自動割付を実行しますか？", False) Then RunSchedule
    End If
End Sub

' "T01 焼入れ" や "T01:焼入れ" から ID 部分だけ取り出す
Private Function TplIdOf(ByVal s As String) As String
    Dim k As Long, seps As Variant, i As Long
    seps = Array(" ", "　", ":", "：")
    For i = 0 To UBound(seps)
        k = InStr(s, seps(i))
        If k > 0 Then s = Left$(s, k - 1)
    Next i
    TplIdOf = Trim$(s)
End Function

' R0001 形式の次番号
Public Function NextReqId(ByVal ws As Worksheet) As String
    Dim lr As Long, r As Long, s As String, mx As Long, n As Long
    lr = LastRow(ws, 1)
    For r = 2 To lr
        s = NzStr(ws.Cells(r, 1).Value)
        If UCase$(Left$(s, 1)) = "R" And IsNumeric(Mid$(s, 2)) Then
            n = CLng(Mid$(s, 2))
            If n > mx Then mx = n
        End If
    Next r
    NextReqId = "R" & Format(mx + 1, "0000")
End Function
