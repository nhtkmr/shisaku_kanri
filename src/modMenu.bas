Attribute VB_Name = "modMenu"
Option Explicit
'==========================================================
' メニューのボタンから呼ぶ操作
'==========================================================

Public Sub ConfirmSelected()
    SetConfirm True
End Sub

Public Sub UnconfirmSelected()
    SetConfirm False
End Sub

' 依頼一覧／割付結果で選んだ行の依頼を 確定(ロック) または 仮(ロック解除) にする
Private Sub SetConfirm(ByVal doFix As Boolean)
    Dim ws As Worksheet, rng As Range, cell As Range, ids As Object, id As String
    Dim wsQ As Worksheet, wsR As Worksheet, r As Long, lr As Long, k As Variant, lst As String

    Set ws = ActiveSheet
    If ws.Name <> SH_REQ And ws.Name <> SH_RES Then
        Notify "「依頼一覧」か「割付結果」シートで対象の行（どのセルでも可）を選んでから実行してください。", vbExclamation
        Exit Sub
    End If
    Set rng = Intersect(Selection, ws.UsedRange)
    If rng Is Nothing Then Exit Sub
    Set ids = NewDict()
    For Each cell In Intersect(rng.EntireRow, ws.Columns(1)).Cells
        If cell.Row >= 2 Then
            id = NzStr(cell.Value)
            If id <> "" Then ids(id) = True
        End If
    Next cell
    If ids.Count = 0 Then Notify "依頼が選ばれていません。", vbExclamation: Exit Sub
    For Each k In ids.Keys
        lst = lst & k & " "
    Next k
    If doFix Then
        If Not Ask("次の依頼を「確定」にします（再割付で動かなくなります）。" & vbCrLf & lst) Then Exit Sub
    Else
        If Not Ask("次の依頼の確定を解除して「仮」に戻します（再割付で動く対象になります）。" & vbCrLf & lst) Then Exit Sub
    End If

    Set wsQ = Sh(SH_REQ): Set wsR = Sh(SH_RES)
    lr = LastRow(wsQ, 1)
    For r = 2 To lr
        id = NzStr(wsQ.Cells(r, RQ_ID).Value)
        If ids.Exists(id) Then
            If doFix Then
                wsQ.Cells(r, RQ_STATE).Value = ST_FIXED
            ElseIf wsQ.Cells(r, RQ_STATE).Value = ST_FIXED Then
                wsQ.Cells(r, RQ_STATE).Value = ST_TENTATIVE
            End If
        End If
    Next r
    lr = LastRow(wsR, 1)
    For r = 2 To lr
        id = NzStr(wsR.Cells(r, RS_REQ).Value)
        If ids.Exists(id) Then
            If doFix Then wsR.Cells(r, RS_LOCK).Value = LOCK_MARK Else wsR.Cells(r, RS_LOCK).Value = ""
        End If
    Next r
    RunCheck True
    ws.Activate
    Notify IIf(doFix, "確定しました。", "確定を解除しました。")
End Sub

' カレンダーを3か月延長（土日は休日、時間は最終行と同じ）
Public Sub ExtendCalendar()
    Dim ws As Worksheet, lr As Long, d As Date, i As Long, st As Variant, en As Variant, r As Long
    Set ws = Sh(SH_CAL)
    lr = LastRow(ws, 1)
    If Not IsDate(ws.Cells(lr, 1).Value) Then Notify "カレンダー最終行が日付ではありません。", vbExclamation: Exit Sub
    d = CDate(ws.Cells(lr, 1).Value)
    st = 8: en = 17
    For r = lr To 2 Step -1
        If ws.Cells(r, 3).Value = "稼働" Then st = ws.Cells(r, 4).Value: en = ws.Cells(r, 5).Value: Exit For
    Next r
    FillCalendar ws, lr + 1, d + 1, DateAdd("m", 3, d), st, en
    Notify "カレンダーを " & Format(DateAdd("m", 3, d), "yyyy/mm/dd") & " まで延長しました。祝日は区分を「休日」に変えてください。"
End Sub

Public Sub FillCalendar(ByVal ws As Worksheet, ByVal startRow As Long, ByVal d1 As Date, ByVal d2 As Date, _
                        ByVal st As Variant, ByVal en As Variant)
    Dim n As Long, i As Long, out() As Variant, d As Date
    n = CLng(d2 - d1) + 1
    If n <= 0 Then Exit Sub
    ReDim out(1 To n, 1 To 5)
    For i = 1 To n
        d = d1 + i - 1
        out(i, 1) = d
        out(i, 2) = Format(d, "aaa")
        If Weekday(d) = vbSaturday Or Weekday(d) = vbSunday Then
            out(i, 3) = "休日"
        Else
            out(i, 3) = "稼働"
        End If
        out(i, 4) = st
        out(i, 5) = en
    Next i
    ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow + n - 1, 5)).Value = out
    ws.Range(ws.Cells(startRow, 1), ws.Cells(startRow + n - 1, 1)).NumberFormatLocal = "yyyy/mm/dd"
    With ws.Range(ws.Cells(startRow, 3), ws.Cells(startRow + n - 1, 3)).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="稼働,休日"
    End With
    With ws.Range(ws.Cells(startRow, 3), ws.Cells(startRow + n - 1, 3)).FormatConditions
        .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""休日""").Interior.Color = RGB(252, 228, 214)
    End With
End Sub

Public Sub GoGantt()
    Sh(SH_GANTT).Activate
End Sub

Public Sub GoRequests()
    Sh(SH_REQ).Activate
End Sub

Public Sub GoResults()
    Sh(SH_RES).Activate
End Sub

Public Sub GoQuery()
    Sh(SH_QRY).Activate
End Sub

Public Sub GoMenu()
    Sh(SH_MENU).Activate
End Sub
