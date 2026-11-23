Attribute VB_Name = "modSetupDemo"
Option Explicit
'==========================================================
' 練習用ブックを作る（build.ps1 から1回だけ呼ぶ。作成後このモジュールは削除される）
'==========================================================

Public Sub SetupDemo(ByVal path As String)
    Dim wb As Workbook, ws As Worksheet, b As Object, d As Date, i As Long
    Set wb = ThisWorkbook
    Application.DisplayAlerts = False
    Do While wb.Worksheets.Count > 1
        wb.Worksheets(wb.Worksheets.Count).Delete
    Loop
    Set ws = wb.Worksheets(1)
    ws.Name = SH_DEMO

    ws.Range("A1").Value = "カレンダーの練習"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A2").Value = "B 列・C 列・G 列のセルをダブルクリック（または選んで［カレンダーで入力］）"
    ws.Range("A2").Font.Size = 9

    ' 見出し
    ws.Range("B4").Value = "日付だけ"
    ws.Range("C4").Value = "日付＋時刻"
    ws.Range("G4").Value = "休日"
    ws.Range("I4").Value = "ログ：時刻"
    ws.Range("J4").Value = "セル"
    ws.Range("K4").Value = "State"
    ws.Range("L4").Value = "Result"
    With ws.Range("B4:C4,G4,I4:L4")
        .Font.Bold = True
        .Interior.Color = RGB(242, 242, 242)
    End With

    ' 時刻の候補
    ws.Range("E2").Value = "始業"
    ws.Range("F2").Value = TimeSerial(8, 0, 0)
    ws.Range("E3").Value = "終業"
    ws.Range("F3").Value = TimeSerial(17, 0, 0)
    ws.Range("F2:F3").NumberFormatLocal = "h:mm"

    ' 書式
    ws.Range("B5:B204").NumberFormatLocal = "yyyy/m/d(aaa)"
    ws.Range("C5:C204").NumberFormatLocal = "yyyy/m/d(aaa) h:mm"
    ws.Range("G5:G204").NumberFormatLocal = "yyyy/m/d(aaa)"
    ws.Range("I5:I1000").NumberFormatLocal = "h:mm:ss"
    ws.Range("L5:L1000").NumberFormatLocal = "yyyy/m/d(aaa) h:mm"
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 16
    ws.Columns("C").ColumnWidth = 20
    ws.Columns("D").ColumnWidth = 3
    ws.Columns("E").ColumnWidth = 6
    ws.Columns("F").ColumnWidth = 8
    ws.Columns("G").ColumnWidth = 16
    ws.Columns("H").ColumnWidth = 3
    ws.Columns("I").ColumnWidth = 10
    ws.Columns("J").ColumnWidth = 6
    ws.Columns("K").ColumnWidth = 14
    ws.Columns("L").ColumnWidth = 20

    ' サンプル：B5 に今日、G 列に今月の休日を2つ（カレンダーで赤くなるのを見る用）
    ws.Range("B5").Value = Date
    d = DateSerial(Year(Date), Month(Date), 1)
    i = 0
    Do While i < 2
        If Weekday(d, vbMonday) <= 5 And d <> Date Then
            ws.Cells(5 + i, 7).Value = d
            i = i + 1
        End If
        d = d + 3
    Loop

    ' ボタン
    Set b = ws.Buttons.Add(ws.Range("I1").Left, 4, 110, 26)
    b.Caption = "カレンダーで入力"
    b.OnAction = "CalendarButton"

    ws.Range("B5").Select
    wb.SaveAs path, FileFormat:=52
    Application.DisplayAlerts = True
End Sub
