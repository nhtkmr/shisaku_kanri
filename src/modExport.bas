Attribute VB_Name = "modExport"
Option Explicit
'==========================================================
' 閲覧用ファイル出力と依頼票テンプレートの作成
'==========================================================

' 出力\最新_試作日程.xlsx（上書き）と 出力\試作日程_日時.xlsx、回答日程PDF を作る
Public Sub ExportView()
    Dim outDir As String, stamp As String, wb As Workbook, ws As Worksheet, shp As Shape
    Dim latest As String, msg As String

    If ThisWorkbook.Path = "" Then Notify "先にこのブックを保存してください。", vbExclamation: Exit Sub
    outDir = ThisWorkbook.Path & "\出力"
    EnsureFolder outDir
    stamp = Format(Now, "yyyymmdd_hhnn")
    latest = outDir & "\最新_試作日程.xlsx"

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets(Array(SH_GANTT, SH_REQ, SH_RES, SH_CHK)).Copy
    Set wb = ActiveWorkbook
    For Each ws In wb.Worksheets
        For Each shp In ws.Shapes
            shp.Delete
        Next shp
        On Error Resume Next
        ws.Cells.Validation.Delete
        On Error GoTo 0
    Next ws
    wb.Worksheets(1).Range("A1").Value = "出力日時"
    wb.Worksheets(1).Range("A2").Value = Now
    wb.Worksheets(1).Range("A2").NumberFormatLocal = DT_FMT
    wb.Worksheets(1).Range("B1:B2").ClearContents

    wb.SaveAs outDir & "\試作日程_" & stamp & ".xlsx", FileFormat:=51
    msg = "出力しました。" & vbCrLf & outDir & "\試作日程_" & stamp & ".xlsx"

    On Error Resume Next
    wb.SaveCopyAs latest
    If Err.Number <> 0 Then
        msg = msg & vbCrLf & vbCrLf & "※ 最新_試作日程.xlsx は誰かが開いているため更新できませんでした。"
    Else
        msg = msg & vbCrLf & latest
    End If
    Err.Clear

    With wb.Worksheets(SH_REQ).PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHeader = "試作日程 回答一覧（" & Format(Now, "yyyy/mm/dd hh:mm") & " 時点）"
    End With
    wb.Worksheets(SH_REQ).ExportAsFixedFormat Type:=xlTypePDF, Filename:=outDir & "\回答日程_" & stamp & ".pdf"
    If Err.Number = 0 Then msg = msg & vbCrLf & outDir & "\回答日程_" & stamp & ".pdf"
    On Error GoTo 0

    wb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ThisWorkbook.Activate
    Notify msg
End Sub

' 依頼者が使う依頼票テンプレートを作る（工程テンプレの一覧付き）
Public Sub CreateRequestTemplate()
    Dim wb As Workbook, ws As Worksheet, wl As Worksheet, k As Variant, r As Long
    Dim steps As Collection, i As Long, stp As Variant, flow As String, path As String
    Dim labels As Variant, hints As Variant

    If ThisWorkbook.Path = "" Then Notify "先にこのブックを保存してください。", vbExclamation: Exit Sub
    If Not LoadModel() Then Notify gErr, vbExclamation: Exit Sub
    path = ThisWorkbook.Path & "\依頼票テンプレート.xlsx"

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "依頼票"
    Set wl = wb.Worksheets.Add(After:=ws)
    wl.Name = "テンプレ一覧"

    ' テンプレ一覧
    wl.Range("A1:C1").Value = Array("テンプレID", "名称", "工程の流れ")
    wl.Range("A1:C1").Font.Bold = True
    r = 2
    For Each k In gTpl.Keys
        Set steps = gTpl(k)
        flow = ""
        For i = 1 To steps.Count
            stp = steps(i)
            If flow <> "" Then flow = flow & " → "
            flow = flow & stp(SP_NAME) & "(" & stp(SP_HRS) & "h)"
        Next i
        wl.Cells(r, 1).Value = k
        wl.Cells(r, 2).Value = gTplName(k)
        wl.Cells(r, 3).Value = flow
        r = r + 1
    Next k
    wl.Columns("A:C").AutoFit

    ' 依頼票
    ws.Range("B1").Value = "試作依頼票"
    ws.Range("B1").Font.Size = 16
    ws.Range("B1").Font.Bold = True
    labels = Array("依頼者（部署・氏名）", "品番", "テンプレID", "数量・内容", "着手可能日", "希望納期", "優先度（1=最優先～5）", "備考")
    hints = Array("", "必須", "必須。「テンプレ一覧」シート参照", "", "材料が揃う日など。空欄なら最短", "必須", "空欄なら 3", "")
    For i = 0 To 7
        ws.Cells(3 + i, 2).Value = labels(i)
        ws.Cells(3 + i, 4).Value = hints(i)
    Next i
    With ws.Range("C3:C10")
        .Interior.Color = RGB(255, 242, 204)
        .Borders.LineStyle = xlContinuous
    End With
    ws.Range("C7:C8").NumberFormatLocal = "yyyy/mm/dd"
    ws.Range("D3:D10").Font.Color = RGB(128, 128, 128)
    ws.Columns("B").ColumnWidth = 24
    ws.Columns("C").ColumnWidth = 30
    ws.Columns("D").ColumnWidth = 34
    If r > 2 Then
        With ws.Range("C5").Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=テンプレ一覧!$A$2:$A$" & (r - 1)
        End With
    End If
    With ws.Range("C9").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="1,2,3,4,5"
    End With
    ws.Range("B12").Value = "記入後、ファイル名を「依頼_品番_氏名.xlsx」などにして「依頼受付」フォルダへ保存してください。"
    ws.Activate
    ws.Range("C3").Select

    wb.SaveAs path, FileFormat:=51
    wb.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Notify "依頼票テンプレートを作成しました。" & vbCrLf & path
End Sub
