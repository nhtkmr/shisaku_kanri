Attribute VB_Name = "modCalDemo"
Option Explicit
'==========================================================
' カレンダーの練習用：カレンダー（frmCalendar）を呼び出す側のコード
'
'   練習シート
'     B 列（5行目から） : ダブルクリック → 日付だけ選ぶ
'     C 列（5行目から） : ダブルクリック → 日付＋時刻を選ぶ
'     F2 / F3           : 時刻の候補（始業・終業。終業の時刻は候補に入らない）
'     G 列（5行目から） : 休日（カレンダーで赤くなる）
'     I〜L 列            : ログ（カレンダーが何を返したか）
'     ［カレンダーで入力］ボタン : 選んでいるセルにカレンダーで入力
'
'   カレンダーとのやりとりは PickDate の中だけ。ここを読めば使い方が分かる。
'==========================================================

Public Const SH_DEMO As String = "練習"
Public Const ROW0 As Long = 5          ' データの最初の行
Public Const COL_DATE As Long = 2      ' B：日付だけ
Public Const COL_DT As Long = 3        ' C：日付＋時刻
Public Const COL_HOL As Long = 7       ' G：休日
Public Const COL_LOG As Long = 9       ' I：ログ（I〜L の4列）

'----------------------------------------------------------
' シートのダブルクリック（練習シートの Worksheet_BeforeDoubleClick から呼ぶ。build.ps1 が入れる）
'   戻り値 True = カレンダーを出した（Excel の普通の編集はしない）
'----------------------------------------------------------
Public Function OnDemoDoubleClick(ByVal Target As Range) As Boolean
    If Target.Cells.Count <> 1 Then Exit Function
    If Target.Row < ROW0 Then Exit Function
    Select Case Target.Column
    Case COL_DATE, COL_HOL
        OnDemoDoubleClick = True
        InputWithCalendar Target, False
    Case COL_DT
        OnDemoDoubleClick = True
        InputWithCalendar Target, True
    End Select
End Function

'----------------------------------------------------------
' ［カレンダーで入力］ボタン：選んでいるセルに入れる（C 列なら時刻も）
'----------------------------------------------------------
Public Sub CalendarButton()
    If TypeName(Selection) <> "Range" Then Exit Sub
    InputWithCalendar ActiveCell, (ActiveCell.Column = COL_DT)
End Sub

' カレンダーを出して、結果をセルに書き、ログを残す
Public Sub InputWithCalendar(ByVal c As Range, ByVal withTime As Boolean)
    Dim st As Long, v As Variant
    st = PickDate(c.Value, withTime, v)
    Select Case st
    Case 1
        c.Value = v              ' 日付（時刻）を選んで OK
    Case 2
        c.ClearContents          ' クリア
    End Select                   ' 0 = キャンセルは何もしない
    WriteLog c, st, v
End Sub

'==========================================================
' カレンダーを出す（ここがカレンダーの使い方のすべて）
'   cur      : 今の値（日付でなければ「選んでいない」状態で開く）
'   withTime : True なら時刻のプルダウンも出す
'   result   : 選んだ日付（時刻つき）が入る
'   戻り値   : 0 = キャンセル / 1 = 選んだ / 2 = クリア
'==========================================================
Public Function PickDate(ByVal cur As Variant, ByVal withTime As Boolean, ByRef result As Variant) As Long
    Dim f As Object, ws As Worksheet, hol As Object, v As Variant, i As Long, hs As Long, he As Long

    Set ws = ThisWorkbook.Worksheets(SH_DEMO)

    ' ① 時刻の候補（F2 = 始業、F3 = 終業。8 と 17 なら 8:00〜16:00 が出る）
    hs = HourOf(ws.Range("F2").Value, 8)
    he = HourOf(ws.Range("F3").Value, 17)
    If he > 24 Then he = 24
    If hs < 0 Or he <= hs Then
        hs = 0
        he = 24
    End If

    ' ② 休日（キー = 日付の数値。カレンダーで赤くなる）
    Set hol = CreateObject("Scripting.Dictionary")
    v = ws.Range(ws.Cells(ROW0, COL_HOL), ws.Cells(ROW0 + 199, COL_HOL)).Value
    For i = 1 To 200
        If IsDateV(v(i, 1)) Then hol(CLng(Int(CDbl(CDate(v(i, 1)))))) = True
    Next i

    ' ③ フォームを作って渡す → 表示（閉じるまでここで止まる）
    Set f = VBA.UserForms.Add("frmCalendar")
    If Not IsDateV(cur) Then cur = Empty
    f.Setup cur, withTime, hs, he, hol
    f.Show

    ' ④ 結果を受け取る → 後片付け
    PickDate = f.GetState()
    result = f.GetResult()
    f.Cleanup
    Unload f
End Function

'----------------------------------------------------------
' ログ（I〜L 列）：時刻・セル・State・Result
'----------------------------------------------------------
Private Sub WriteLog(ByVal c As Range, ByVal st As Long, ByVal v As Variant)
    Dim ws As Worksheet, r As Long, s As String
    Set ws = ThisWorkbook.Worksheets(SH_DEMO)
    r = ws.Cells(ws.Rows.Count, COL_LOG).End(xlUp).Row + 1
    If r < ROW0 Then r = ROW0
    Select Case st
    Case 0: s = "0（キャンセル）"
    Case 1: s = "1（選んだ）"
    Case 2: s = "2（クリア）"
    End Select
    ws.Cells(r, COL_LOG).Value = Now
    ws.Cells(r, COL_LOG + 1).Value = c.Address(False, False)
    ws.Cells(r, COL_LOG + 2).Value = s
    If st = 1 Then ws.Cells(r, COL_LOG + 3).Value = v
End Sub

'----------------------------------------------------------
' 小物
'----------------------------------------------------------
' 「8:00」や 8 から時（0〜24）を取り出す
Private Function HourOf(ByVal v As Variant, ByVal def As Long) As Long
    If IsError(v) Or IsEmpty(v) Then HourOf = def: Exit Function
    If VarType(v) = vbDate Then HourOf = Hour(v): Exit Function
    If Not IsNumeric(v) Then HourOf = def: Exit Function
    If CDbl(v) < 1 Then
        HourOf = CLng(Round(CDbl(v) * 24, 0))   ' 0.333… = 8:00
    Else
        HourOf = CLng(Int(CDbl(v)))
    End If
End Function

Private Function IsDateV(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    IsDateV = IsDate(v)
End Function
