Attribute VB_Name = "modSetup"
Option Explicit
'==========================================================
' 初期構築：シート作成・見出し・サンプルデータ・ボタン
'   build.ps1 から SetupWorkbook(保存先フォルダ) を呼ぶ
'==========================================================

Private Const HDR_COLOR As Long = 7949855   ' RGB(31,78,121)

Public Sub SetupWorkbook(ByVal folder As String)
    Dim wb As Workbook, names As Variant, i As Long
    Set wb = ThisWorkbook
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    names = Array(SH_MENU, SH_REQ, SH_RES, SH_GANTT, SH_CHK, SH_QRY, SH_FURN, SH_JIG, SH_CAL, SH_TPL)
    Do While wb.Worksheets.Count < UBound(names) + 1
        wb.Worksheets.Add After:=wb.Worksheets(wb.Worksheets.Count)
    Loop
    For i = 0 To UBound(names)
        wb.Worksheets(i + 1).Name = names(i)
        wb.Worksheets(i + 1).Cells.Font.Name = "Meiryo UI"
        wb.Worksheets(i + 1).Cells.Font.Size = 10
    Next i
    For i = 7 To 10
        wb.Worksheets(i).Tab.Color = RGB(169, 208, 142)   ' マスタ
    Next i
    wb.Worksheets(1).Tab.Color = RGB(31, 78, 121)

    SetupFurnace
    SetupJig
    SetupCalendar
    SetupTemplate
    SetupRequests
    SetupResults
    SetupCheck
    SetupGantt
    SetupQuery
    SetupMenu

    Sh(SH_MENU).Activate
    Application.ScreenUpdating = True
    EnsureFolder folder & "\依頼受付"
    EnsureFolder folder & "\出力"
    wb.SaveAs folder & "\試作日程管理.xlsm", FileFormat:=52
    Application.DisplayAlerts = True
End Sub

Private Sub Header(ByVal ws As Worksheet, ByVal hdr As Variant, ByVal widths As Variant)
    Dim i As Long
    For i = 0 To UBound(hdr)
        ws.Cells(1, i + 1).Value = hdr(i)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next i
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, UBound(hdr) + 1))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = HDR_COLOR
        .HorizontalAlignment = xlCenter
        .WrapText = True
    End With
    ws.Rows(1).RowHeight = 30
    FreezeTop ws, 2, 1
End Sub

Private Sub FreezeTop(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitColumn = c - 1
    ActiveWindow.SplitRow = r - 1
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub Note(ByVal ws As Worksheet, ByVal addr As String, ByVal lines As Variant)
    Dim i As Long, c As Range
    Set c = ws.Range(addr)
    For i = 0 To UBound(lines)
        c.Offset(i, 0).Value = lines(i)
        c.Offset(i, 0).Font.Color = RGB(89, 89, 89)
        c.Offset(i, 0).Font.Size = 9
    Next i
End Sub

Private Sub ListValidation(ByVal rng As Range, ByVal lst As String)
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=lst
        .IgnoreBlank = True
    End With
End Sub

Private Sub PutRows(ByVal ws As Worksheet, ByVal rows As Variant)
    Dim i As Long, j As Long
    For i = 0 To UBound(rows)
        For j = 0 To UBound(rows(i))
            ws.Cells(i + 2, j + 1).Value = rows(i)(j)
        Next j
    Next i
End Sub

Private Sub SetupFurnace()
    Dim ws As Worksheet
    Set ws = Sh(SH_FURN)
    Header ws, Array("炉ID", "炉名", "最高温度(℃)", "雰囲気", "段取り時間(h)", "使用可否", "備考"), _
               Array(8, 18, 11, 10, 11, 8, 24)
    PutRows ws, Array( _
        Array("F01", "真空炉1号", 1200, "真空", 2, "○", "サンプル"), _
        Array("F02", "雰囲気炉(N2)", 1000, "N2", 1, "○", "サンプル"), _
        Array("F03", "焼戻し炉", 700, "大気", 1, "○", "サンプル"))
    ListValidation ws.Range("F2:F100"), "○,×"
    Note ws, "I1", Array( _
        "【説明】", _
        "・段取り時間：投入から処理開始までの準備（昇温前の段取りなど）。", _
        "・熱処理は稼働時間内に投入し、処理後の最初の稼働時間（終業時刻ちょうども可）に取り出す想定。", _
        "  取り出しまで炉は占有扱い（夜間に終わった場合は翌朝まで）。", _
        "・使用可否を × にすると割付対象から外れます。", _
        "・メンテ等の停止予定は「カレンダー」シート右側の表に入力。")
End Sub

Private Sub SetupJig()
    Dim ws As Worksheet
    Set ws = Sh(SH_JIG)
    Header ws, Array("治具ID", "治具名", "保有数", "使用後の待ち時間(h)", "備考"), Array(8, 20, 8, 12, 24)
    PutRows ws, Array( _
        Array("J01", "焼入れラック大", 2, 4, "サンプル"), _
        Array("J02", "焼入れラック小", 3, 2, "サンプル"), _
        Array("J03", "真空炉用トレイ", 1, 8, "サンプル"), _
        Array("J04", "焼鈍用治具", 1, 8, "サンプル"), _
        Array("J05", "焼戻し用カゴ", 4, 2, "サンプル"))
    Note ws, "G1", Array( _
        "【説明】", _
        "・保有数：同時に使える数。超えると競合チェックで「治具不足」。", _
        "・使用後の待ち時間：炉から取り出した後、冷却・洗浄などで次に使えるまでの時間。")
End Sub

Private Sub SetupCalendar()
    Dim ws As Worksheet, d1 As Date, d2 As Date
    Set ws = Sh(SH_CAL)
    Header ws, Array("日付", "曜日", "区分", "始業(時)", "終業(時)"), Array(12, 6, 8, 9, 9)
    d1 = DateSerial(Year(Date), Month(Date), 1)
    d2 = DateAdd("m", 6, d1) - 1
    FillCalendar ws, 2, d1, d2, 8, 17

    ws.Range("H1:K1").Value = Array("炉ID", "停止開始", "停止終了", "理由")
    ws.Columns("H").ColumnWidth = 8
    ws.Columns("I:J").ColumnWidth = 17
    ws.Columns("K").ColumnWidth = 20
    With ws.Range("H1:K1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(89, 89, 89)
        .HorizontalAlignment = xlCenter
    End With
    ws.Range("H2").Value = "F01"
    ws.Range("I2").Value = Date + 5 + TimeSerial(8, 0, 0)
    ws.Range("J2").Value = Date + 6 + TimeSerial(17, 0, 0)
    ws.Range("K2").Value = "定期点検（サンプル）"
    ws.Range("I2:J200").NumberFormatLocal = DT_FMT
    Note ws, "M1", Array( _
        "【説明】", _
        "・日付は連続させてください（先頭行の日付が計算の基準）。", _
        "・祝日・会社休日は区分を「休日」に変更。", _
        "・始業/終業は時（0～24）。例 8 と 17 なら 8:00～17:00 が稼働時間。", _
        "・右の表（H～K列）は炉の停止予定。期間中はその炉に割り付けません。", _
        "・期間が足りなくなったらメニューの「カレンダー延長」。")
End Sub

Private Sub SetupTemplate()
    Dim ws As Worksheet
    Set ws = Sh(SH_TPL)
    Header ws, Array("テンプレID", "テンプレ名", "工程No", "工程名", "種別", "時間(h)", "処理温度(℃)", "雰囲気", "候補炉", "必要治具"), _
               Array(9, 16, 7, 14, 8, 8, 10, 8, 12, 14)
    PutRows ws, Array( _
        Array("T01", "焼入れ焼戻し", 1, "前加工", "作業", 8, "", "", "", ""), _
        Array("T01", "焼入れ焼戻し", 2, "焼入れ", "熱処理", 6, 850, "", "F01,F02", "J01:1"), _
        Array("T01", "焼入れ焼戻し", 3, "焼戻し", "熱処理", 4, 180, "大気", "", "J05:1"), _
        Array("T01", "焼入れ焼戻し", 4, "検査", "作業", 4, "", "", "", ""), _
        Array("T02", "真空焼入れ", 1, "洗浄", "作業", 2, "", "", "", ""), _
        Array("T02", "真空焼入れ", 2, "真空焼入れ", "熱処理", 10, 1050, "真空", "", "J03:1"), _
        Array("T02", "真空焼入れ", 3, "焼戻し", "熱処理", 6, 550, "大気", "", "J02:1"), _
        Array("T02", "真空焼入れ", 4, "検査", "作業", 4, "", "", "", ""), _
        Array("T03", "焼鈍", 1, "焼鈍", "熱処理", 12, 650, "", "", "J04:1"), _
        Array("T03", "焼鈍", 2, "検査", "作業", 2, "", "", "", ""), _
        Array("T04", "浸炭焼入れ", 1, "前加工", "作業", 4, "", "", "", ""), _
        Array("T04", "浸炭焼入れ", 2, "浸炭焼入れ", "熱処理", 20, 930, "N2", "", "J01:2"), _
        Array("T04", "浸炭焼入れ", 3, "焼戻し", "熱処理", 4, 180, "大気", "", "J05:2"), _
        Array("T04", "浸炭焼入れ", 4, "検査", "作業", 6, "", "", "", ""))
    ListValidation ws.Range("E2:E500"), "作業,熱処理"
    Note ws, "L1", Array( _
        "【説明】", _
        "・同じテンプレIDの行が1つの工程の流れ。工程No順に進みます。", _
        "・種別=作業：稼働時間だけで進む（炉は使わない）。", _
        "・種別=熱処理：炉を使い、投入後は時間外も連続で進む。", _
        "・候補炉：空欄なら、温度・雰囲気が合うすべての炉から最も早く空く炉を選ぶ。複数はカンマ区切り。", _
        "・雰囲気：空欄なら条件なし。入れると炉マスタの雰囲気と一致する炉だけ。", _
        "・必要治具：J01:2,J05 のように「ID:個数」をカンマ区切り（個数省略は1）。作業工程にも指定可。")
End Sub

Private Sub SetupRequests()
    Dim ws As Worksheet, d As Date
    Set ws = Sh(SH_REQ)
    Header ws, Array("依頼ID", "受付日", "依頼者", "品番", "テンプレID", "数量・内容", "着手可能日", "希望納期", _
                     "優先度(1高～5低)", "状態", "完了予定", "納期判定", "割付メモ"), _
               Array(8, 10, 12, 12, 9, 12, 11, 11, 9, 8, 16, 8, 40)
    d = Date
    PutRows ws, Array( _
        Array("R0001", d, "設計1課", "A-1001", "T01", "5個", d, d + 7, 2, ST_UNASSIGNED), _
        Array("R0002", d, "設計1課", "A-1002", "T01", "5個", d + 1, d + 8, 3, ST_UNASSIGNED), _
        Array("R0003", d, "開発2課", "B-2001", "T02", "3個", d, d + 6, 1, ST_UNASSIGNED), _
        Array("R0004", d, "開発2課", "B-2002", "T02", "2個", d + 2, d + 10, 3, ST_UNASSIGNED), _
        Array("R0005", d, "生技課", "C-3001", "T03", "10個", d, d + 5, 2, ST_UNASSIGNED), _
        Array("R0006", d, "設計1課", "A-1003", "T04", "4個", d + 1, d + 12, 2, ST_UNASSIGNED), _
        Array("R0007", d, "開発2課", "B-2003", "T01", "6個", d + 3, d + 10, 4, ST_UNASSIGNED), _
        Array("R0008", d, "生技課", "C-3002", "T03", "8個", d + 2, d + 9, 3, ST_UNASSIGNED), _
        Array("R0009", d, "設計3課", "D-4001", "T04", "2個", d + 4, d + 14, 3, ST_UNASSIGNED), _
        Array("R0010", d, "設計3課", "D-4002", "T02", "1個", d + 5, d + 9, 1, ST_UNASSIGNED))
    ws.Range("B2:B1000,G2:H1000").NumberFormatLocal = "yyyy/mm/dd"
    ws.Range("K2:K1000").NumberFormatLocal = DT_FMT
    ws.Range("I2:J1000,L2:L1000").HorizontalAlignment = xlCenter
    ListValidation ws.Range("J2:J1000"), "未割付,仮,確定,完了,保留"
    ListValidation ws.Range("I2:I1000"), "1,2,3,4,5"
    With ws.Range("L2:L1000").FormatConditions
        .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""遅れ""").Interior.Color = RGB(255, 199, 206)
    End With
    With ws.Range("J2:J1000").FormatConditions
        .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""確定""").Interior.Color = RGB(221, 235, 247)
        .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""未割付""").Interior.Color = RGB(255, 235, 156)
        .Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""完了""").Interior.Color = RGB(217, 217, 217)
    End With
End Sub

Private Sub SetupResults()
    Dim ws As Worksheet
    Set ws = Sh(SH_RES)
    Header ws, Array("依頼ID", "品番", "工程No", "工程名", "種別", "炉ID", "必要治具", "開始", "処理終了", _
                     "解放（取出し）", "ロック", "チェック"), _
               Array(8, 10, 6, 12, 7, 7, 10, 16, 16, 16, 6, 30)
    Note ws, "N1", Array( _
        "【手直しのしかた】", _
        "・開始 と 炉ID を書き換え、ロック欄に ○ を付ける（○ の行は再割付で動きません）。", _
        "・処理終了・解放 は「チェック＆ガント更新」で自動計算し直します。", _
        "・青い行＝ロック／確定、赤い行＝問題あり（チェック列に内容）。")
End Sub

Private Sub SetupCheck()
    Dim ws As Worksheet
    Set ws = Sh(SH_CHK)
    Header ws, Array("種類", "依頼ID", "日時", "内容", "割付結果の行"), Array(10, 8, 22, 70, 10)
End Sub

Private Sub SetupGantt()
    Dim ws As Worksheet, b As Object
    Set ws = Sh(SH_GANTT)
    ws.Range("A1").Value = "表示開始日"
    ws.Range("A2").Value = Date
    ws.Range("A2").NumberFormatLocal = "yyyy/mm/dd"
    ws.Range("B1").Value = "日数"
    ws.Range("B2").Value = 14
    ws.Range("A2:B2").Interior.Color = RGB(255, 242, 204)
    ws.Range("A1:B1").Font.Size = 8
    ws.Columns(1).ColumnWidth = 22
    ws.Columns(2).ColumnWidth = 6
    ws.Range(ws.Columns(3), ws.Columns(3 + 62 * 24)).ColumnWidth = 2.2
    ws.Rows("1:2").RowHeight = 16
    Set b = ws.Buttons.Add(ws.Cells(1, 3).Left + 2, 2, 110, 28)
    b.Caption = "ガント更新"
    b.OnAction = "DrawGanttButton"
    Set b = ws.Buttons.Add(ws.Cells(1, 3).Left + 120, 2, 90, 28)
    b.Caption = "メニューへ"
    b.OnAction = "GoMenu"
    FreezeTop ws, 5, 3
End Sub

Private Sub SetupQuery()
    Dim ws As Worksheet, b As Object
    Set ws = Sh(SH_QRY)
    ws.Range("A1").Value = "空き検索（今の割付を変えずに、いつ入れられるかを試算）"
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Bold = True
    ws.Range("A3").Value = "テンプレID"
    ws.Range("B3").Value = "T01"
    ws.Range("A4").Value = "着手可能日時"
    ws.Range("B4").Value = Date + 1 + TimeSerial(8, 0, 0)
    ws.Range("B4").NumberFormatLocal = DT_FMT
    ws.Range("A5").Value = "除外する依頼ID（任意）"
    ws.Range("B3:B5").Interior.Color = RGB(255, 242, 204)
    ws.Range("A6").Value = "※ 除外する依頼ID：その依頼の枠が空いたと仮定して試算（入れ替えの検討用）"
    ws.Range("A6").Font.Color = RGB(89, 89, 89)
    ws.Range("A6").Font.Size = 9
    ws.Range("A8:E8").Value = Array("候補", "最初の熱処理の炉", "着手", "完了予定", "工程の内訳")
    With ws.Range("A8:E8")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = HDR_COLOR
    End With
    ws.Columns("A").ColumnWidth = 22
    ws.Columns("B").ColumnWidth = 20
    ws.Columns("C:D").ColumnWidth = 16
    ws.Columns("E").ColumnWidth = 120
    Set b = ws.Buttons.Add(ws.Range("C3").Left + 4, ws.Range("C3").Top, 100, 30)
    b.Caption = "検索"
    b.OnAction = "RunQuery"
    Set b = ws.Buttons.Add(ws.Range("D3").Left + 4, ws.Range("D3").Top, 90, 30)
    b.Caption = "メニューへ"
    b.OnAction = "GoMenu"
End Sub

Private Sub SetupMenu()
    Dim ws As Worksheet, items As Variant, i As Long, b As Object, top As Double, r As Long
    Set ws = Sh(SH_MENU)
    ws.Cells.Interior.Color = RGB(255, 255, 255)
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 30
    ws.Columns("C").ColumnWidth = 90
    ws.Range("B1").Value = "試作日程管理"
    ws.Range("B1").Font.Size = 18
    ws.Range("B1").Font.Bold = True
    ws.Range("B2").Value = "熱処理の炉・治具が重ならないように試作の日程を半自動で組みます。"
    ws.Range("B2").Font.Color = RGB(89, 89, 89)

    items = Array( _
        Array("① 依頼取り込み", "ImportRequests", "「依頼受付」フォルダの依頼票を依頼一覧に追加します。"), _
        Array("② 自動割付（再割付）", "RunSchedule", "未割付・仮の依頼を、空いている炉・治具へ割り付けます。ロック行と確定済みの依頼は動かしません。"), _
        Array("③ チェック＆ガント更新", "CheckAndGantt", "手直しの後に実行。炉の重なり・治具不足・時間外・納期遅れを確認し、ガントを描き直します。"), _
        Array("④ 選択した依頼を確定", "ConfirmSelected", "依頼一覧か割付結果で行を選んで実行。以後の再割付で動かなくなります。"), _
        Array("確定を解除", "UnconfirmSelected", "選んだ依頼を「仮」に戻します。"), _
        Array("⑤ 閲覧用ファイル出力", "ExportView", "出力\最新_試作日程.xlsx と回答日程PDFを作ります。他の人はこちらを見ます。"), _
        Array("空き検索", "GoQuery", "「この工程なら、いつ入れられるか」を、今の割付を変えずに試算します。"), _
        Array("ガントを見る", "GoGantt", "炉・治具・依頼ごとの1時間単位のガントチャート。"), _
        Array("依頼票テンプレート作成", "CreateRequestTemplate", "依頼者に配る 依頼票テンプレート.xlsx を作ります（工程テンプレを変えたら作り直し）。"), _
        Array("カレンダー延長（3か月）", "ExtendCalendar", "カレンダーの期間を延ばします。祝日は区分を「休日」に変えてください。"))

    r = 4
    For i = 0 To UBound(items)
        ws.Rows(r).RowHeight = 30
        top = ws.Cells(r, 2).Top + 2
        Set b = ws.Buttons.Add(ws.Cells(r, 2).Left + 2, top, ws.Cells(r, 2).Width - 4, 26)
        b.Caption = items(i)(0)
        b.OnAction = items(i)(1)
        b.Font.Size = 10
        ws.Cells(r, 3).Value = items(i)(2)
        ws.Cells(r, 3).VerticalAlignment = xlCenter
        r = r + 1
    Next i

    r = r + 1
    Note ws, "B" & r, Array( _
        "【使い方の流れ】", _
        "1. 依頼者：依頼票テンプレート.xlsx をコピーして記入し、「依頼受付」フォルダに保存する。", _
        "2. 管理者：① 依頼取り込み → ② 自動割付。依頼一覧に直接書き込んでもかまいません（状態は「未割付」）。", _
        "3. ガントで確認する。直したいときは 割付結果 シートの 開始・炉ID を書き換え、ロック欄に ○ を付けて ③ を実行。", _
        "4. 問題がなければ、依頼を選んで ④ 確定。依頼者には ⑤ の出力（回答日程PDF）で返答する。", _
        "5. 処理が終わった依頼は 依頼一覧 の状態を「完了」にする。", _
        "", _
        "【割付のルール】", _
        "・優先度（小さいほど先）→ 希望納期 → 登録順 の順に、空いている最も早い枠へ入れます。", _
        "・熱処理は稼働時間内に投入し、取り出し（処理後の最初の稼働時間）まで炉を占有します。", _
        "・治具は取り出し後の待ち時間（冷却・洗浄）まで使用中として数えます。", _
        "・炉は 候補炉・最高温度・雰囲気 の条件に合うものから、最も早く空く炉を選びます。", _
        "", _
        "【共有フォルダでの使い方】", _
        "・このファイルを編集するのは担当者1人にしてください（同時に開くと後の人は読み取り専用）。", _
        "・他の人は「出力」フォルダの 最新_試作日程.xlsx を見ます。")
    ws.Range("B" & r).Font.Bold = True
    ws.Range("B" & (r + 7)).Font.Bold = True
    ws.Range("B" & (r + 13)).Font.Bold = True
    On Error Resume Next
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
End Sub
