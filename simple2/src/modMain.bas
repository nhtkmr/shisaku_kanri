Attribute VB_Name = "modMain"
Option Explicit
'==========================================================
' 試作日程 簡易版2（1行 = 熱処理1回）
'   設定シート : 炉・治具・稼働時間・休日を登録
'   予定シート : 予約と開始を手で入力 →［問題を確認］。終わったら 完了 に「済」
'   予定表     : ［予定を更新］（炉・治具 / 品番 / 月間）
'
'   終了 = 開始 + 処理時間（マクロが値で入れる。終了を手で書き換えても計算し直して戻す）
'   炉と治具は 開始〜終了 の間ふさがる。重なったらエラー列に出すだけ
'   （自動で並べることはしない）
'
' ガントは「基準日 0:00 からの何時間目か（スロット）」で描く。
' 確認は開始・終了の実際の時刻で比べる。
'==========================================================

Public Const SH_SET As String = "設定"
Public Const SH_RSV As String = "予定"
Public Const SH_GANTT As String = "炉・治具"
Public Const SH_PGANTT As String = "品番"
Public Const SH_MONTH As String = "月間"

' 設定シート（4行目からデータ）
Public Const S_ROW0 As Long = 4
Public Const S_ROWS As Long = 40
Public Const S_HOLROWS As Long = 200
' 炉の停止期間（設定シート M〜P 列 = 炉・停止開始・停止終了・理由、Q 列 = エラー）
Public Const ST_COL0 As Long = 13
Public Const ST_ROWS As Long = 40

' 予定シート（3行目が見出し、4行目からデータ）
Public Const R_HDR As Long = 3
Public Const R_ROW0 As Long = 4
Public Const C_NO As Long = 1
Public Const C_PART As Long = 2
Public Const C_PROC As Long = 3
Public Const C_FURN As Long = 4
Public Const C_JIG As Long = 5
Public Const C_HOURS As Long = 6
Public Const C_DUE As Long = 7
Public Const C_START As Long = 8
Public Const C_END As Long = 9
Public Const C_DONE As Long = 10      ' 完了（空欄以外 = 完了。ダブルクリックで「済」を入れる・消す）
Public Const C_CHECK As Long = 11
Public Const N_COLS As Long = 11

' ガントシート
' 1行目 = ボタン（A〜B 列は固定なので横にスクロールしても動かない）
' B2 = 表示開始日、B3 = 日数、4行目 = 日付、5行目 = 時刻、6行目からデータ
Public Const G_START_CELL As String = "B2"
Public Const G_DAYS_CELL As String = "B3"
Public Const G_H1 As Long = 4
Public Const G_H2 As Long = 5
Public Const G_ROW0 As Long = 6
Private Const G_COL0 As Long = 3
Private Const G_MAXDAYS As Long = 31
Private Const M_MAXDAYS As Long = 92

' 区分けの見出し行の色（淡い色。文字は濃い灰色）
Private Const CLR_F_HEAD As Long = 16446186     ' RGB(234, 242, 250)  炉
Private Const CLR_J_HEAD As Long = 15134973     ' RGB(253, 240, 230)  治具
Private Const CLR_P_HEAD As Long = 15267309     ' RGB(237, 245, 232)  品番
' 完了した予約の帯の色（灰色）
Private Const CLR_DONE As Long = 12632256       ' RGB(192, 192, 192)

' 時刻の比較の誤差（30秒）。終了と次の開始がぴったりなら重なりにしない
Private Const EPS As Double = 30# / 86400#

Private gQuiet As Boolean
Private gLastMsg As String
Private gSpeed As Long
Private gErr As String

Private gBase As Date
Private gSlots As Long
Private gWork() As Boolean
Private gSCol() As Long        ' ガントの列の対応表（スロット → 列）
Private gCHour() As Long       ' 列の時刻（-1 = まとめた列）
Private gNCol As Long

Private gNF As Long
Private gFName() As String
Private gFColor() As Long     ' 炉の色（設定シート C 列の塗り。-1 = 未設定）
Private gNJ As Long
Private gJName() As String
Private gJStock() As Long
Private gJColor() As Long     ' 治具の色（設定シート G 列の塗り。-1 = 未設定）
Private gNSt As Long          ' 炉の停止期間の数（正しく入っている行だけ）
Private gStF() As Long        ' 停止する炉の番号
Private gStS() As Double      ' 停止開始
Private gStE() As Double      ' 停止終了
Private gStWhy() As String    ' 理由
Private gStMsg() As String    ' 設定シートの停止期間の各行のエラー（1..ST_ROWS）

Private gN As Long            ' 予約の行数
Private gV As Variant         ' 予定シートの値 (1..gN, 1..N_COLS)
Private gF() As Long          ' 炉の番号  0=空欄 / -1=未登録
Private gJ() As Long          ' 治具の番号 0=空欄 / -1=未登録
Private gH() As Double        ' 処理時間(h)
Private gSd() As Double       ' 開始の日時（確認用）
Private gEd() As Double       ' 終了の日時（確認用）
Private gS() As Long          ' 開始スロット（切り捨て） -1=なし
Private gE() As Long          ' 終了スロット（切り上げ）

'==========================================================
' ボタン
'==========================================================
Public Sub CheckButton()
    Dim n As Long
    gSpeed = 0
    n = CheckAll()
    If n < 0 Then Exit Sub
    DrawGantt False
    If n = 0 Then
        Notify "確認完了：エラーはありません。"
    Else
        Notify "確認完了：エラーが " & n & " 件あります。予定シートのエラー列を見てください。", vbExclamation
    End If
End Sub

Public Sub DrawGanttButton()
    gSpeed = 0
    DrawGantt True
End Sub

' build.ps1 用（確認とガント更新。メッセージは LastMessage で読む）
Public Sub CheckAndDraw()
    Dim n As Long
    gSpeed = 0
    n = CheckAll()
    If n < 0 Then Exit Sub
    DrawGantt False
    gLastMsg = "確認：エラー " & n & " 件"
End Sub

Public Sub SetQuiet(ByVal q As Boolean)
    gQuiet = q
End Sub

Public Function LastMessage() As String
    LastMessage = gLastMsg
End Function

' 各行の開始・終了を求める（開始か処理時間がなければ gS = -1）
Private Sub RegisterStarts()
    Dim i As Long
    For i = 1 To gN
        gS(i) = -1
        gE(i) = -1
        If Not RowBlank(i) And gH(i) > 0 And IsDateV(gV(i, C_START)) Then
            gSd(i) = CDbl(CDate(gV(i, C_START)))
            gEd(i) = gSd(i) + gH(i) / 24#
            gS(i) = SlotFloor(gSd(i))
            gE(i) = SlotCeil(gEd(i))
            If gE(i) <= gS(i) Then gE(i) = gS(i) + 1
            If gS(i) < 0 Or gS(i) >= gSlots Then
                gS(i) = -1
                gE(i) = -1
            ElseIf gE(i) > gSlots Then
                gE(i) = gSlots
            End If
        End If
    Next i
End Sub

' 予約 p と q の時間が重なっているか
Private Function Overlap(ByVal p As Long, ByVal q As Long) As Boolean
    If gS(p) < 0 Or gS(q) < 0 Then Exit Function
    Overlap = (gSd(p) < gEd(q) - EPS And gSd(q) < gEd(p) - EPS)
End Function

'==========================================================
' 確認（戻り値 = エラーのある行数、-1 = 設定エラー）
'==========================================================
Public Function CheckAll(Optional ByVal silent As Boolean = True) As Long
    Dim ws As Worksheet, i As Long, k As Long, m As Long, r As Long
    Dim msg As String, nIssue As Long, over As Boolean
    Dim lst() As Long, nl As Long, a As Long, cnt As Long, p As Double

    If Not LoadSettings() Then
        Notify gErr, vbExclamation
        CheckAll = -1
        Exit Function
    End If
    RegisterStarts
    Set ws = ThisWorkbook.Worksheets(SH_RSV)
    SpeedOn
    ReDim lst(1 To MaxL(gN, 1))

    For i = 1 To gN
        r = R_ROW0 + i - 1
        msg = ""
        If Not RowBlank(i) And Not IsDone(i) Then    ' 完了した行は確認しない
            If gF(i) = 0 Or gH(i) <= 0 Then AddMsg msg, "入力不足"
            If gF(i) = -1 Then AddMsg msg, "炉が未登録"
            If gJ(i) = -1 Then AddMsg msg, "治具が未登録"
            If gF(i) > 0 Then
                ' 炉の停止期間と重なっていないか
                If gS(i) >= 0 Then
                    For k = 1 To gNSt
                        If gStF(k) = gF(i) Then
                            If gSd(i) < gStE(k) - EPS And gStS(k) < gEd(i) - EPS Then
                                If gStWhy(k) = "" Then AddMsg msg, "炉停止中" Else AddMsg msg, "炉停止中(" & gStWhy(k) & ")"
                            End If
                        End If
                    Next k
                End If
            End If

            ' 納期超過（完了していないのに、今日が納期日を過ぎている。開始が空でも出す）
            If PastDue(i) Then AddMsg msg, "納期超過(未完了)"

            If gS(i) < 0 Then
                If NzStr(gV(i, C_START)) = "" Then
                    AddMsg msg, "開始未入力"
                ElseIf Not IsDateV(gV(i, C_START)) Then
                    AddMsg msg, "開始が日時でない"
                End If
            Else
                If Not IsWorkTime(gS(i)) Then AddMsg msg, "時間外"
                ' 炉の重なり
                If gF(i) > 0 Then
                    For k = 1 To gN
                        If k <> i And gF(k) = gF(i) Then
                            If Overlap(i, k) Then AddMsg msg, "炉重複(" & RowLabel(k) & ")"
                        End If
                    Next k
                End If
                ' 治具：この行と重なる同じ治具の行を集める
                If gJ(i) > 0 Then
                    nl = 1
                    lst(1) = i
                    For k = 1 To gN
                        If k <> i And gJ(k) = gJ(i) Then
                            If Overlap(i, k) Then
                                nl = nl + 1
                                lst(nl) = k
                            End If
                        End If
                    Next k
                    If nl > 1 Then
                        If gJStock(gJ(i)) <= 1 Then
                            ' 保有数1：炉と同じく相手を出す
                            For a = 2 To nl
                                AddMsg msg, "治具重複(" & RowLabel(lst(a)) & ")"
                            Next a
                        Else
                            ' 保有数2以上：この行の時間内の各開始時刻で、同時に使う数を数える
                            over = False
                            For a = 1 To nl
                                p = gSd(lst(a))
                                If p < gSd(i) Then p = gSd(i)
                                cnt = 0
                                For m = 1 To nl
                                    If gSd(lst(m)) <= p + EPS And gEd(lst(m)) > p + EPS Then cnt = cnt + 1
                                Next m
                                If cnt > gJStock(gJ(i)) Then
                                    over = True
                                    Exit For
                                End If
                            Next a
                            If over Then AddMsg msg, "治具不足(" & gJName(gJ(i)) & ")"
                        End If
                    End If
                End If
                ' 納期遅れ（終了が納期日の終わりより後。納期超過のときはそちらだけ出す）
                If IsDateV(gV(i, C_DUE)) And Not PastDue(i) Then
                    If gEd(i) > DueEnd(i) + EPS Then AddMsg msg, "納期遅れ"
                End If
            End If
        End If

        ' No・終了（念のためここでも入れ直す）・エラー列
        ws.Cells(r, C_NO).Value = NoValue(r, ws.Cells(r, C_PART).Value)
        ws.Cells(r, C_END).Value = EndValue(ws.Cells(r, C_START).Value, ws.Cells(r, C_HOURS).Value)
        ws.Cells(r, C_CHECK).Value = msg
        With ws.Cells(r, C_CHECK)
            If msg = "" Then
                .Interior.Pattern = xlNone
                .Font.Color = RGB(0, 0, 0)
            ElseIf msg = "開始未入力" Then
                .Interior.Color = RGB(255, 235, 156)
                .Font.Color = RGB(156, 87, 0)
            Else
                .Interior.Color = RGB(255, 199, 206)
                .Font.Color = RGB(156, 0, 6)
            End If
        End With
        If msg <> "" Then nIssue = nIssue + 1
    Next i
    ' 最後のデータ行より下のエラー欄（消した行に残った文字・塗り）を消す
    ClearErrCells ws, R_ROW0 + gN, ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1

    ' 設定シートの停止期間のエラー列
    With ThisWorkbook.Worksheets(SH_SET)
        For k = 1 To ST_ROWS
            .Cells(S_ROW0 + k - 1, ST_COL0 + 4).Value = gStMsg(k)
            If gStMsg(k) = "" Then
                .Cells(S_ROW0 + k - 1, ST_COL0 + 4).Interior.Pattern = xlNone
            Else
                .Cells(S_ROW0 + k - 1, ST_COL0 + 4).Interior.Color = RGB(255, 199, 206)
                .Cells(S_ROW0 + k - 1, ST_COL0 + 4).Font.Color = RGB(156, 0, 6)
            End If
        Next k
    End With

    SpeedOff
    CheckAll = nIssue
    If Not silent Then Notify "確認完了：エラー " & nIssue & " 件"
End Function

Private Sub AddMsg(ByRef msg As String, ByVal s As String)
    If InStr(1, "・" & msg & "・", "・" & s & "・") > 0 Then Exit Sub
    If msg = "" Then msg = s Else msg = msg & "・" & s
End Sub

Private Function RowLabel(ByVal i As Long) As String
    If NzStr(gV(i, C_NO)) <> "" Then
        RowLabel = "No." & NzStr(gV(i, C_NO))
    Else
        RowLabel = (R_ROW0 + i - 1) & "行目"
    End If
End Function
'==========================================================
' ガント
'   炉・治具 : 行 = 炉と治具（1列 = 1時間。設定シート I7=○ なら夜・休日を1列に詰める）
'   品番     : 行 = 品番（同上、納期の赤線つき）
'   月間     : 1列 = 1日、行 = 炉と品番
'   どのシートも B2 = 表示開始日（空欄なら既定）、B3 = 日数
'==========================================================
Public Sub DrawGantt(Optional ByVal show As Boolean = False)
    Dim cur As String
    On Error GoTo EH
    cur = ActiveSheet.Name
    If Not DrawSheet(SH_GANTT, False) Then Exit Sub
    If Not DrawSheet(SH_PGANTT, True) Then Exit Sub
    If Not DrawMonth() Then Exit Sub
    If show Then
        If cur = SH_PGANTT Or cur = SH_MONTH Then
            ThisWorkbook.Worksheets(cur).Activate
        Else
            ThisWorkbook.Worksheets(SH_GANTT).Activate
        End If
        ActiveWindow.ScrollColumn = 1
    End If
    Exit Sub
EH:
    gSpeed = 1
    SpeedOff
    Notify "エラー：" & Err.Description, vbCritical
End Sub

'--- 前後移動ボタン（アクティブなガント系シートの 表示開始日を動かす）---
Public Sub PrevWeek()
    ShiftStart -7
End Sub

Public Sub NextWeek()
    ShiftStart 7
End Sub

Public Sub GoToday()
    Dim ws As Worksheet
    gSpeed = 0
    Set ws = GanttSheetOrDefault()
    SetCell ws.Range(G_START_CELL), Empty
    DrawGantt True
End Sub

Private Sub ShiftStart(ByVal n As Long)
    Dim ws As Worksheet
    gSpeed = 0
    Set ws = GanttSheetOrDefault()
    SetCell ws.Range(G_START_CELL), StartDate(ws) + n
    DrawGantt True
End Sub

' セルに書く（書いたことで Worksheet_Change が走らないようにする）
Private Sub SetCell(ByVal c As Range, ByVal v As Variant)
    Application.EnableEvents = False
    If IsEmpty(v) Then c.ClearContents Else c.Value = v
    Application.EnableEvents = True
End Sub

'==========================================================
' セルを手で書き換えたとき（各シートの Worksheet_Change から呼ぶ。build.ps1 が入れる）
'   予定シート : 処理時間・開始・終了 が変わったら、その行の終了を計算し直す
'                （終了を手で書き換えても、すぐ 開始＋処理時間 に戻る）
'                No・品番 が変わったり行を挿入・削除したら、No を振り直す
'                （No を手で書き換えても、すぐ戻る）
'   ガント系   : 表示開始日・日数 を書き換えたら、すぐ描き直す
'==========================================================
Public Sub OnSheetChange(ByVal ws As Worksheet, ByVal Target As Range)
    Dim hit As Range, ar As Range, r1 As Long, r2 As Long
    Select Case ws.Name
    Case SH_RSV
        ' No（No・品番の列、行の挿入・削除）
        Set hit = Intersect(Target, ws.Range(ws.Cells(R_ROW0, C_NO), ws.Cells(ws.Rows.Count, C_PART)))
        If Not hit Is Nothing Then
            r2 = R_ROW0
            For Each ar In hit.Areas
                r2 = MaxL(r2, MinL(ar.Row + ar.Rows.Count - 1, MaxL(LastDataRow(ws), ar.Row) + 1))
            Next ar
            RecalcNos ws, R_ROW0, MaxL(r2, LastDataRow(ws) + 1)
        End If
        ' 終了（処理時間・納期・開始・終了の列）
        Set hit = Intersect(Target, ws.Range(ws.Cells(R_ROW0, C_HOURS), ws.Cells(ws.Rows.Count, C_END)))
        If Not hit Is Nothing Then
            For Each ar In hit.Areas
                r1 = ar.Row
                r2 = MinL(ar.Row + ar.Rows.Count - 1, MaxL(LastDataRow(ws), r1) + 1)
                If r2 >= r1 Then RecalcEnds ws, r1, r2
            Next ar
        End If
        ' 入力欄を消して空になった行は、エラー欄も消す（Delete キーでは塗りが残るため）
        ClearBlankRowErrs ws, Target
        ' No・終了の列だけを手で書き換えたときは、自動であることを知らせる
        If Target.Columns.Count = 1 And Target.Row >= R_ROW0 Then
            If Target.Column = C_END Then
                Notify "終了は 開始＋処理時間 で自動で入ります（手では変えられません）。" & vbLf & _
                       "変えたいときは 開始 か 処理時間 を直してください。", vbExclamation
            ElseIf Target.Column = C_NO Then
                Notify "No は品番を入れた行に自動で振られます（手では変えられません）。", vbExclamation
            End If
        End If
    Case SH_GANTT, SH_PGANTT, SH_MONTH
        If Intersect(Target, ws.Range(G_START_CELL & ":" & G_DAYS_CELL)) Is Nothing Then Exit Sub
        gSpeed = 0
        DrawGantt True
    End Select
End Sub

' r1〜r2 行のエラー欄を消す（文字・塗り・文字色）
Private Sub ClearErrCells(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    Dim ev As Boolean
    If r1 < R_ROW0 Then r1 = R_ROW0
    If r2 < r1 Then Exit Sub
    ev = Application.EnableEvents
    Application.EnableEvents = False
    With ws.Range(ws.Cells(r1, C_CHECK), ws.Cells(r2, C_CHECK))
        .ClearContents
        .Interior.Pattern = xlNone
        .Font.Color = RGB(0, 0, 0)
    End With
    Application.EnableEvents = ev
End Sub

' 書き換えた範囲の行のうち、入力欄（品番〜開始）が全部空になった行のエラー欄を消す
Private Sub ClearBlankRowErrs(ByVal ws As Worksheet, ByVal Target As Range)
    Dim ar As Range, r As Long, r1 As Long, r2 As Long, lastR As Long
    lastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    For Each ar In Target.Areas
        r1 = MaxL(ar.Row, R_ROW0)
        r2 = MinL(ar.Row + ar.Rows.Count - 1, lastR)
        For r = r1 To r2
            If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, C_PART), ws.Cells(r, C_START))) = 0 Then
                If NzStr(ws.Cells(r, C_CHECK).Value) <> "" Or ws.Cells(r, C_CHECK).Interior.ColorIndex <> xlColorIndexNone Then
                    ClearErrCells ws, r, r
                End If
            End If
        Next r
    Next ar
End Sub

' r1〜r2 行の No を振り直す（品番のある行 = 行番号 − 見出しの行数）
Private Sub RecalcNos(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    Dim pt As Variant, nos() As Variant, k As Long, n As Long
    n = r2 - r1 + 1
    pt = ws.Range(ws.Cells(r1, C_PART), ws.Cells(r2, C_PART)).Value
    If n = 1 Then pt = Array2(pt)
    ReDim nos(1 To n, 1 To 1)
    For k = 1 To n
        nos(k, 1) = NoValue(r1 + k - 1, pt(k, 1))
    Next k
    Application.EnableEvents = False
    ws.Range(ws.Cells(r1, C_NO), ws.Cells(r2, C_NO)).Value = nos
    Application.EnableEvents = True
End Sub

Private Function NoValue(ByVal r As Long, ByVal part As Variant) As Variant
    If NzStr(part) = "" Then NoValue = Empty Else NoValue = r - R_ROW0 + 1
End Function

' r1〜r2 行の終了を 開始＋処理時間 で入れ直す
Private Sub RecalcEnds(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    Dim st As Variant, hr As Variant, ed() As Variant, k As Long, n As Long
    n = r2 - r1 + 1
    st = ws.Range(ws.Cells(r1, C_START), ws.Cells(r2, C_START)).Value
    hr = ws.Range(ws.Cells(r1, C_HOURS), ws.Cells(r2, C_HOURS)).Value
    If n = 1 Then
        st = Array2(st)
        hr = Array2(hr)
    End If
    ReDim ed(1 To n, 1 To 1)
    For k = 1 To n
        ed(k, 1) = EndValue(st(k, 1), hr(k, 1))
    Next k
    Application.EnableEvents = False
    ws.Range(ws.Cells(r1, C_END), ws.Cells(r2, C_END)).Value = ed
    Application.EnableEvents = True
End Sub

' 1セルの .Value を (1,1) の配列にする
Private Function Array2(ByVal v As Variant) As Variant
    Dim a(1 To 1, 1 To 1) As Variant
    a(1, 1) = v
    Array2 = a
End Function

' 終了の値（開始が日時で処理時間が正の数なら 開始＋処理時間、そうでなければ空欄）
Private Function EndValue(ByVal st As Variant, ByVal hr As Variant) As Variant
    EndValue = Empty
    If Not IsDateV(st) Then Exit Function
    If NzNum(hr, 0) <= 0 Then Exit Function
    EndValue = CDate(CDbl(CDate(st)) + NzNum(hr, 0) / 24#)
End Function

Private Function GanttSheetOrDefault() As Worksheet
    Dim nm As String
    nm = ActiveSheet.Name
    If nm = SH_GANTT Or nm = SH_PGANTT Or nm = SH_MONTH Then
        Set GanttSheetOrDefault = ThisWorkbook.Worksheets(nm)
    Else
        Set GanttSheetOrDefault = ThisWorkbook.Worksheets(SH_GANTT)
    End If
End Function

' 表示開始日（表示開始日が空欄なら、時間ガントは前日、月間は今週の月曜）
Private Function StartDate(ByVal ws As Worksheet) As Date
    If IsDateV(ws.Range(G_START_CELL).Value) Then
        StartDate = CDate(Int(CDbl(CDate(ws.Range(G_START_CELL).Value))))
    ElseIf ws.Name = SH_MONTH Then
        StartDate = Date - Weekday(Date, vbMonday) + 1
    Else
        StartDate = Date - 1
    End If
End Function

'--- 列の対応表：スロット（表示開始からの時間）→ 列 ---
'   compress = True なら、稼働時間は1時間1列、日の中で続く稼働時間外は1列にまとめる
Private Sub BuildColumns(ByVal s0 As Long, ByVal nC As Long, ByVal compress As Boolean)
    Dim x As Long, t As Long, col As Long
    ReDim gSCol(0 To MaxL(nC, 1) - 1)
    ReDim gCHour(0 To MaxL(nC, 1) - 1)
    col = -1
    For x = 0 To nC - 1
        t = s0 + x
        If Not compress Or IsWorkTime(t) Or x = 0 Or (t Mod 24 = 0) Then
            col = col + 1
        ElseIf IsWorkTime(t - 1) Then
            col = col + 1
        End If
        gSCol(x) = col
        If IsWorkTime(t) Or Not compress Then
            gCHour(col) = t Mod 24
        Else
            gCHour(col) = -1
        End If
    Next x
    gNCol = col + 1
End Sub

' スロットのオフセット x（0 〜 nC-1）のシート上の列
Private Function ColOf(ByVal x As Long) As Long
    ColOf = G_COL0 + gSCol(x)
End Function

Private Function DrawSheet(ByVal sheetName As String, ByVal parts As Boolean) As Boolean
    Dim ws As Worksheet, d0 As Date, days As Long, s0 As Long, nC As Long, compress As Boolean
    Dim f As Long, j As Long, i As Long, d As Long, c As Long, x As Long, lastC As Long
    Dim a As Long, b As Long, r As Long, lastR As Long, v As Long, q As Long
    Dim fRow() As Long, jRow() As Long
    Dim pRow As Object, nm As String, lbl As String, late As Boolean, isWork As Boolean
    Dim jN() As Long, lanes() As Long, k As Long, rr As Long, t As Long, secF As Long, secJ As Long, gap As Long

    Set ws = ThisWorkbook.Worksheets(sheetName)
    d0 = StartDate(ws)
    days = CLng(NzNum(ws.Range(G_DAYS_CELL).Value, 7))
    If days < 1 Then days = 1
    If days > G_MAXDAYS Then days = G_MAXDAYS
    compress = (NzStr(ThisWorkbook.Worksheets(SH_SET).Range("I7").Value) <> "×")
    If Not LoadSettings(d0) Then
        Notify gErr, vbExclamation
        Exit Function
    End If
    RegisterStarts
    s0 = SlotFloor(d0)
    nC = days * 24
    If s0 + nC > gSlots Then nC = gSlots - s0
    BuildColumns s0, nC, compress
    lastC = G_COL0 + gNCol - 1

    SpeedOn
    ws.Range(ws.Rows(G_H1), ws.Rows(ws.Rows.Count)).Clear
    ws.Range(ws.Columns(G_COL0), ws.Columns(G_COL0 + G_MAXDAYS * 24)).ColumnWidth = 2.2

    '--- 見出し（日付・時刻）---
    For d = 0 To days - 1
        If d * 24 < nC Then
            a = ColOf(d * 24)
            b = ColOf(MinL(d * 24 + 23, nC - 1))
            isWork = DayHasWork(s0 + d * 24)
            With ws.Range(ws.Cells(G_H1, a), ws.Cells(G_H1, b))
                .Merge
                .Value = d0 + d
                If a = b Then .NumberFormatLocal = "d(aaa)" Else .NumberFormatLocal = "m/d(aaa)"
                .HorizontalAlignment = xlCenter
                .ShrinkToFit = True
                .Font.Bold = True
                If Not isWork Then .Interior.Color = RGB(252, 228, 214)
            End With
        End If
    Next d
    For c = 0 To gNCol - 1
        With ws.Cells(G_H2, G_COL0 + c)
            If gCHour(c) >= 0 Then
                .Value = gCHour(c)
            Else
                ' まとめた列：その日に稼働があれば「夜」、なければ「休」
                t = s0 + FirstSlotOfCol(c, nC)
                If DayHasWork(t - (t Mod 24)) Then
                    .Value = "夜"
                    ws.Columns(G_COL0 + c).ColumnWidth = 1.6
                Else
                    .Value = "休"
                    ws.Columns(G_COL0 + c).ColumnWidth = 4.5
                End If
            End If
        End With
    Next c
    With ws.Range(ws.Cells(G_H2, G_COL0), ws.Cells(G_H2, lastC))
        .Font.Size = 6
        .HorizontalAlignment = xlCenter
        .ShrinkToFit = True
        .Interior.Color = RGB(242, 242, 242)
    End With
    If parts Then ws.Cells(G_H1, 1).Value = "品番" Else ws.Cells(G_H1, 1).Value = "炉 / 治具"
    ws.Cells(G_H2, 1).Value = "（数字＝時）"
    ws.Cells(G_H2, 1).Font.Size = 8

    '--- 行 ---
    r = G_ROW0
    ReDim fRow(1 To MaxL(gNF, 1))
    ReDim jRow(1 To MaxL(gNJ, 1))
    Set pRow = CreateObject("Scripting.Dictionary")
    If parts Then
        ' 品番（予定シートに出てくる順）
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If nm <> "" Then
                If Not pRow.Exists(nm) Then
                    pRow(nm) = r
                    ws.Cells(r, 1).Value = nm
                    ws.Cells(r, 2).Value = PartNote(nm)
                    r = r + 1
                End If
            End If
        Next i
    Else
        ' 炉の区分け（見出し行 → 炉の行）
        secF = r
        r = r + 1
        For f = 1 To gNF
            fRow(f) = r
            ws.Cells(r, 1).Value = gFName(f)
            r = r + 1
        Next f
        ' 炉と治具の間は1行あける
        gap = r
        r = r + 1
        ' 治具の区分け：保有数の分だけ行（レーン）を作り、どの予約が使うかを割り当てる
        AssignJigLanes s0, nC, jN, lanes
        secJ = r
        r = r + 1
        For j = 1 To gNJ
            jRow(j) = r
            For k = 1 To jN(j)
                If k = 1 Then ws.Cells(r, 1).Value = gJName(j)
                If k <= gJStock(j) Then
                    ws.Cells(r, 2).Value = "'" & k & "/" & gJStock(j)   ' 先頭の ' は日付に変わらないように
                Else
                    ws.Cells(r, 2).Value = "不足"
                    ws.Cells(r, 2).Font.Color = RGB(192, 0, 0)
                    ws.Cells(r, 2).Font.Bold = True
                End If
                r = r + 1
            Next k
        Next j
    End If
    lastR = MaxL(r - 1, G_ROW0)
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC))
        .Font.Size = 7
        .RowHeight = 18
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, 2)).Font.Size = 9
    If Not parts Then
        For j = 2 To gNJ
            With ws.Range(ws.Cells(jRow(j), 1), ws.Cells(jRow(j), lastC)).Borders(xlEdgeTop)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = RGB(128, 128, 128)
            End With
        Next j
    End If

    '--- 稼働時間外の列（灰色）---
    c = 0
    Do While c < gNCol
        If gCHour(c) < 0 Or Not IsWorkTime(s0 + FirstSlotOfCol(c, nC)) Then
            a = c
            Do While c < gNCol
                If gCHour(c) >= 0 And IsWorkTime(s0 + FirstSlotOfCol(c, nC)) Then Exit Do
                c = c + 1
            Loop
            ws.Range(ws.Cells(G_ROW0, G_COL0 + a), ws.Cells(lastR, G_COL0 + c - 1)).Interior.Color = RGB(230, 230, 230)
        Else
            c = c + 1
        End If
    Loop

    '--- 炉と治具の区分け（見出し行と、A〜B 列の色）---
    If Not parts Then
        SectionHead ws, secF, lastC, "■ 炉（" & gNF & "台）", CLR_F_HEAD
        SectionHead ws, secJ, lastC, "■ 治具（" & gNJ & "種類）", CLR_J_HEAD
    End If

    If parts Then
        '--- 品番の行：予約 ---
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If gS(i) >= 0 And nm <> "" Then
                late = False
                If IsDateV(gV(i, C_DUE)) Then late = (gEd(i) > DueEnd(i) + EPS)
                lbl = RowLabel(i) & " " & NzStr(gV(i, C_PROC)) & " [炉]" & NzStr(gV(i, C_FURN))
                If NzStr(gV(i, C_JIG)) <> "" Then lbl = lbl & " [治具]" & NzStr(gV(i, C_JIG))
                If IsDone(i) Then
                    lbl = "済 " & lbl
                    late = False
                End If
                If PastDue(i) Then
                    lbl = lbl & " 納期超過"
                    late = True
                ElseIf late Then
                    lbl = lbl & " 納期遅れ"
                End If
                PaintBar ws, pRow(nm), i, s0, nC, lbl, late, BarColor(i)
            End If
        Next i
    Else

        '--- 炉の停止期間（斜線＋「停止」）---
        For k = 1 To gNSt
            a = MaxL(SlotFloor(gStS(k)), s0) - s0
            b = MinL(SlotCeil(gStE(k)), s0 + nC) - s0 - 1
            If a <= b Then
                With ws.Range(ws.Cells(fRow(gStF(k)), ColOf(a)), ws.Cells(fRow(gStF(k)), ColOf(b))).Interior
                    .Color = RGB(217, 217, 217)
                    .Pattern = xlPatternLightUp
                    .PatternColor = RGB(128, 128, 128)
                End With
                If gStWhy(k) = "" Then lbl = "停止" Else lbl = "停止：" & gStWhy(k)
                ws.Cells(fRow(gStF(k)), ColOf(a)).Value = lbl
            End If
        Next k

        '--- 炉の行：予約 ---
        For i = 1 To gN
            If gS(i) >= 0 And gF(i) > 0 Then
                PaintBar ws, fRow(gF(i)), i, s0, nC, DonePrefix(i) & RowLabel(i) & " " & NzStr(gV(i, C_PART)) & " " & NzStr(gV(i, C_PROC)), False, BarColor(i)
            End If
        Next i

        '--- 炉の重なり（赤）：本当に重なっている2件の、重なっている時間だけ ---
        For i = 1 To gN - 1
            If gS(i) >= 0 And gF(i) > 0 Then
                For q = i + 1 To gN
                    If gF(q) = gF(i) And Not (IsDone(i) And IsDone(q)) Then
                        If Overlap(i, q) Then
                            a = MaxL(MaxL(SlotFloor(MaxD(gSd(i), gSd(q))), s0) - s0, 0)
                            b = MinL(SlotCeil(MinD(gEd(i), gEd(q))), s0 + nC) - s0 - 1
                            If a <= b Then
                                With ws.Range(ws.Cells(fRow(gF(i)), ColOf(a)), ws.Cells(fRow(gF(i)), ColOf(b)))
                                    .Interior.Pattern = xlSolid
                                    .Interior.Color = RGB(255, 0, 0)
                                    .Font.Color = RGB(255, 255, 255)
                                    .Font.Bold = True
                                End With
                                ws.Cells(fRow(gF(i)), ColOf(a)).Value = "重複!"
                            End If
                        End If
                    End If
                Next q
            End If
        Next i

        '--- 停止期間に入っている予約（赤、「停止中!」。完了した予約は除く）---
        For i = 1 To gN
            If gS(i) >= 0 And gF(i) > 0 And Not IsDone(i) Then
                For k = 1 To gNSt
                    If gStF(k) = gF(i) And gSd(i) < gStE(k) - EPS And gStS(k) < gEd(i) - EPS Then
                        a = MaxL(SlotFloor(MaxD(gSd(i), gStS(k))), s0) - s0
                        b = MinL(SlotCeil(MinD(gEd(i), gStE(k))), s0 + nC) - s0 - 1
                        If a <= b Then
                            With ws.Range(ws.Cells(fRow(gF(i)), ColOf(a)), ws.Cells(fRow(gF(i)), ColOf(b)))
                                .Interior.Pattern = xlSolid
                                .Interior.Color = RGB(255, 0, 0)
                                .Font.Color = RGB(255, 255, 255)
                                .Font.Bold = True
                            End With
                            ws.Cells(fRow(gF(i)), ColOf(a)).Value = "停止中!"
                        End If
                    End If
                Next k
            End If
        Next i

        '--- 治具の行：使っている予約（品番）。保有数を超えた分は「不足」の行に赤 ---
        For i = 1 To gN
            If lanes(i) > 0 Then
                j = gJ(i)
                k = lanes(i)
                rr = jRow(j) + k - 1
                If IsDone(i) Then x = CLR_DONE Else x = JigColor(i)
                PaintBar ws, rr, i, s0, nC, DonePrefix(i) & RowLabel(i) & " " & NzStr(gV(i, C_PART)), False, x
                If k > gJStock(j) Then
                    a = MaxL(gS(i), s0) - s0
                    b = MinL(gE(i), s0 + nC) - s0 - 1
                    If a <= b Then
                        With ws.Range(ws.Cells(rr, ColOf(a)), ws.Cells(rr, ColOf(b)))
                            .Interior.Pattern = xlSolid
                            .Interior.Color = RGB(255, 0, 0)
                            .Font.Color = RGB(255, 255, 255)
                            .Font.Bold = True
                        End With
                    End If
                End If
            End If
        Next i
    End If

    '--- 日の区切り・横線 ---
    For d = 0 To days - 1
        If d * 24 < nC Then
            With ws.Range(ws.Cells(G_H1, ColOf(d * 24)), ws.Cells(lastR, ColOf(d * 24))).Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Color = RGB(128, 128, 128)
            End With
        End If
    Next d
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC)).Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Color = RGB(200, 200, 200)
    End With

    '--- 納期（品番の行に、納期日の終わりで赤い縦線）---
    If parts Then
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If nm <> "" And IsDateV(gV(i, C_DUE)) Then
                x = SlotFloor(DueEnd(i)) - s0
                If x > 0 And x <= nC Then
                    With ws.Cells(pRow(nm), ColOf(x - 1)).Borders(xlEdgeRight)
                        .LineStyle = xlContinuous
                        .Color = RGB(192, 0, 0)
                        .Weight = xlThick
                    End With
                End If
            End If
        Next i
    End If

    '--- 現在時刻 ---
    x = Int((CDbl(Now) - CDbl(gBase)) * 24) - s0
    If x >= 0 And x < nC Then
        With ws.Range(ws.Cells(G_H2, ColOf(x)), ws.Cells(lastR, ColOf(x))).Borders(xlEdgeLeft)
            .LineStyle = xlContinuous
            .Color = RGB(255, 0, 0)
            .Weight = xlMedium
        End With
    End If

    If gap > 0 Then GapRow ws, gap, lastC
    SpeedOff
    DrawSheet = True
End Function

' 区分けの見出し行（行全体を濃い色、白い太字）
Private Sub SectionHead(ByVal ws As Worksheet, ByVal r As Long, ByVal lastC As Long, ByVal txt As String, ByVal clr As Long)
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, lastC))
        .Interior.Pattern = xlSolid
        .Interior.Color = clr
        .Font.Color = RGB(64, 64, 64)
        .Font.Bold = True
        .RowHeight = 15
    End With
    ws.Cells(r, 1).Value = txt
    ws.Cells(r, 1).Font.Size = 9
End Sub

' 区分けの間のあけた行（色・線なし、低め）
Private Sub GapRow(ByVal ws As Worksheet, ByVal r As Long, ByVal lastC As Long)
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, lastC))
        .ClearContents
        .Interior.Pattern = xlNone
        .Borders(xlInsideVertical).LineStyle = xlNone
        .Borders(xlEdgeLeft).LineStyle = xlNone
        .Borders(xlEdgeRight).LineStyle = xlNone
        .RowHeight = 9
    End With
End Sub

' 列 c に入っている最初のスロット（表示開始からのオフセット）
Private Function FirstSlotOfCol(ByVal c As Long, ByVal nC As Long) As Long
    Dim lo As Long, hi As Long, m As Long
    ' gSCol は単調増加なので二分探索
    lo = 0
    hi = nC - 1
    Do While lo < hi
        m = (lo + hi) \ 2
        If gSCol(m) < c Then lo = m + 1 Else hi = m
    Loop
    FirstSlotOfCol = lo
End Function

'==========================================================
' 月間ガント（1列 = 1日）
'==========================================================
Private Function DrawMonth() As Boolean
    Dim ws As Worksheet, d0 As Date, days As Long, s0 As Long, ds As Long, de As Long
    Dim f As Long, i As Long, k As Long, d As Long, c As Long, r As Long, lastR As Long
    Dim fr0 As Long, secP As Long
    Dim pRow As Object, nm As String, txt As String
    Dim clash As Boolean, late As Boolean, allDone As Boolean, lastC As Long, dd As Date
    Dim hit() As Long, nh As Long, a As Long, b As Long

    Set ws = ThisWorkbook.Worksheets(SH_MONTH)
    d0 = StartDate(ws)
    days = CLng(NzNum(ws.Range(G_DAYS_CELL).Value, 42))
    If days < 1 Then days = 1
    If days > M_MAXDAYS Then days = M_MAXDAYS
    If Not LoadSettings(d0) Then
        Notify gErr, vbExclamation
        Exit Function
    End If
    RegisterStarts
    s0 = SlotFloor(d0)
    If s0 + days * 24 > gSlots Then days = (gSlots - s0) \ 24
    lastC = G_COL0 + days - 1

    SpeedOn
    ws.Range(ws.Rows(G_H1), ws.Rows(ws.Rows.Count)).Clear
    ws.Range(ws.Columns(G_COL0), ws.Columns(G_COL0 + M_MAXDAYS)).ColumnWidth = 7

    '--- 見出し ---
    For d = 0 To days - 1
        dd = d0 + d
        ws.Cells(G_H1, G_COL0 + d).Value = dd
        ws.Cells(G_H2, G_COL0 + d).Value = Format(dd, "aaa")
        If Not DayHasWork(s0 + d * 24) Then
            ws.Range(ws.Cells(G_H1, G_COL0 + d), ws.Cells(G_H2, G_COL0 + d)).Interior.Color = RGB(252, 228, 214)
        End If
    Next d
    With ws.Range(ws.Cells(G_H1, G_COL0), ws.Cells(G_H1, lastC))
        .NumberFormatLocal = "m/d"
        .Font.Bold = True
    End With
    With ws.Range(ws.Cells(G_H1, G_COL0), ws.Cells(G_H2, lastC))
        .HorizontalAlignment = xlCenter
        .Font.Size = 9
    End With
    ws.Range(ws.Cells(G_H2, G_COL0), ws.Cells(G_H2, lastC)).Interior.Color = RGB(242, 242, 242)
    ws.Cells(G_H1, 1).Value = "炉 / 品番"
    ws.Cells(G_H2, 1).Value = "（1列＝1日）"
    ws.Cells(G_H2, 1).Font.Size = 8

    '--- 行（■炉 の見出し → 炉、■品番 の見出し → 品番）---
    fr0 = G_ROW0 + 1
    For f = 1 To gNF
        ws.Cells(fr0 + f - 1, 1).Value = gFName(f)
    Next f
    secP = fr0 + gNF + 1          ' 炉と品番の間は1行あける
    r = secP + 1
    Set pRow = CreateObject("Scripting.Dictionary")
    For i = 1 To gN
        nm = NzStr(gV(i, C_PART))
        If nm <> "" Then
            If Not pRow.Exists(nm) Then
                pRow(nm) = r
                ws.Cells(r, 1).Value = nm
                ws.Cells(r, 2).Value = PartNote(nm)
                r = r + 1
            End If
        End If
    Next i
    lastR = MaxL(r - 1, G_ROW0)
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC))
        .Font.Size = 7
        .RowHeight = 18
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, 2)).Font.Size = 9

    '--- 休日の列 ---
    For d = 0 To days - 1
        If Not DayHasWork(s0 + d * 24) Then
            ws.Range(ws.Cells(G_ROW0, G_COL0 + d), ws.Cells(lastR, G_COL0 + d)).Interior.Color = RGB(230, 230, 230)
        End If
    Next d

    '--- 区分け（見出し行と、A〜B 列の色）---
    SectionHead ws, G_ROW0, lastC, "■ 炉（" & gNF & "台）", CLR_F_HEAD
    SectionHead ws, secP, lastC, "■ 品番（" & pRow.Count & "）", CLR_P_HEAD

    '--- 炉の停止期間（その日に少しでもかかれば斜線＋「停止」。予約があればその上に描く）---
    For k = 1 To gNSt
        For d = 0 To days - 1
            ds = s0 + d * 24
            If SlotFloor(gStS(k)) < ds + 24 And SlotCeil(gStE(k)) > ds Then
                With ws.Cells(fr0 + gStF(k) - 1, G_COL0 + d)
                    .Interior.Color = RGB(217, 217, 217)
                    .Interior.Pattern = xlPatternLightUp
                    .Interior.PatternColor = RGB(128, 128, 128)
                    .Value = "停止"
                End With
            End If
        Next d
    Next k

    ReDim hit(1 To MaxL(gN, 1))
    For d = 0 To days - 1
        ds = s0 + d * 24
        de = ds + 24
        c = G_COL0 + d

        '--- 炉の行：その日に処理がかかる予約の品番 ---
        For f = 1 To gNF
            nh = 0
            For i = 1 To gN
                If gS(i) >= 0 And gF(i) = f And gS(i) < de And gE(i) > ds Then
                    nh = nh + 1
                    hit(nh) = i
                End If
            Next i
            If nh > 0 Then
                txt = ""
                For k = 1 To nh
                    i = hit(k)
                    If InStr(1, "/" & txt & "/", "/" & NzStr(gV(i, C_PART)) & "/") = 0 Then
                        If txt = "" Then txt = NzStr(gV(i, C_PART)) Else txt = txt & "/" & NzStr(gV(i, C_PART))
                    End If
                Next k
                ' 同じ炉で時間が重なっていないか
                clash = False
                For a = 1 To nh - 1
                    For b = a + 1 To nh
                        If Not (IsDone(hit(a)) And IsDone(hit(b))) Then
                            If Overlap(hit(a), hit(b)) Then clash = True
                        End If
                    Next b
                Next a
                ' 停止期間に入っている予約（完了は除く）があれば赤
                For a = 1 To nh
                    If Not IsDone(hit(a)) Then
                        For b = 1 To gNSt
                            If gStF(b) = f And gSd(hit(a)) < gStE(b) - EPS And gStS(b) < gEd(hit(a)) - EPS Then clash = True
                        Next b
                    End If
                Next a
                ' その日の予約がすべて完了なら灰色
                allDone = True
                For a = 1 To nh
                    If Not IsDone(hit(a)) Then allDone = False
                Next a
                With ws.Cells(fr0 + f - 1, c)
                    .Value = txt
                    .Interior.Pattern = xlSolid
                    If allDone Then .Interior.Color = CLR_DONE Else .Interior.Color = FurnColor(hit(1))
                    If clash Then
                        .Interior.Color = RGB(255, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                        .Font.Bold = True
                        If .Value = "" Then .Value = "重複!"
                    End If
                End With
            End If
        Next f

        '--- 品番の行：その日の処理名 ---
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If gS(i) >= 0 And nm <> "" And gS(i) < de And gE(i) > ds Then
                With ws.Cells(pRow(nm), c)
                    late = False
                    If IsDateV(gV(i, C_DUE)) And Not IsDone(i) Then late = (gEd(i) > DueEnd(i) + EPS)
                    If PastDue(i) Then late = True
                    txt = DonePrefix(i) & NzStr(gV(i, C_PROC))
                    If .Value <> "" Then
                        If InStr(1, "/" & .Value & "/", "/" & txt & "/") = 0 Then txt = .Value & "/" & txt Else txt = .Value
                    End If
                    .Value = txt
                    .Interior.Pattern = xlSolid
                    .Interior.Color = BarColor(i)
                    If late Then
                        .Font.Color = RGB(192, 0, 0)
                        .Font.Bold = True
                    End If
                End With
            End If
        Next i
    Next d

    '--- 週の区切り（月曜）・横線 ---
    For d = 0 To days - 1
        If Weekday(d0 + d, vbMonday) = 1 Then
            With ws.Range(ws.Cells(G_H1, G_COL0 + d), ws.Cells(lastR, G_COL0 + d)).Borders(xlEdgeLeft)
                .LineStyle = xlContinuous
                .Weight = xlMedium
                .Color = RGB(128, 128, 128)
            End With
        End If
    Next d
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC)).Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .Color = RGB(200, 200, 200)
    End With
    With ws.Range(ws.Cells(G_ROW0, G_COL0), ws.Cells(lastR, lastC)).Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .Color = RGB(220, 220, 220)
    End With

    '--- 納期（品番の行、納期日の右に赤い太線）---
    For i = 1 To gN
        nm = NzStr(gV(i, C_PART))
        If nm <> "" And IsDateV(gV(i, C_DUE)) Then
            d = CLng(Int(CDbl(CDate(gV(i, C_DUE))))) - CLng(CDbl(d0))
            If d >= 0 And d < days Then
                With ws.Cells(pRow(nm), G_COL0 + d).Borders(xlEdgeRight)
                    .LineStyle = xlContinuous
                    .Color = RGB(192, 0, 0)
                    .Weight = xlThick
                End With
            End If
        End If
    Next i

    '--- 今日 ---
    d = CLng(Date) - CLng(CDbl(d0))
    If d >= 0 And d < days Then
        With ws.Range(ws.Cells(G_H1, G_COL0 + d), ws.Cells(lastR, G_COL0 + d))
            .Borders(xlEdgeLeft).Color = RGB(255, 0, 0)
            .Borders(xlEdgeLeft).Weight = xlMedium
            .Borders(xlEdgeRight).Color = RGB(255, 0, 0)
            .Borders(xlEdgeRight).Weight = xlMedium
        End With
    End If

    GapRow ws, secP - 1, lastC
    SpeedOff
    DrawMonth = True
End Function

' 治具のレーン割り当て
'   表示範囲にかかる予約を開始順に並べ、空いているレーン（行）に入れる（1予約 = 治具1個）。
'   保有数を超えて必要になったレーンは「不足」の行になる。
'   jN(j) = 治具 j の行数、lanes(i) = 予約 i が使うレーン番号（0 = なし）
Private Sub AssignJigLanes(ByVal s0 As Long, ByVal nC As Long, ByRef jN() As Long, ByRef lanes() As Long)
    Dim j As Long, i As Long, n As Long, a As Long, b As Long, x As Long, k As Long
    Dim ord() As Long, le() As Double

    ReDim jN(1 To MaxL(gNJ, 1))
    ReDim lanes(1 To MaxL(gN, 1))
    ReDim ord(1 To MaxL(gN, 1))
    For j = 1 To gNJ
        n = 0
        For i = 1 To gN
            If gS(i) >= 0 And gJ(i) = j Then
                If gE(i) > s0 And gS(i) < s0 + nC Then
                    n = n + 1
                    ord(n) = i
                End If
            End If
        Next i
        ' 開始順（同じなら行順）
        For a = 2 To n
            x = ord(a)
            b = a - 1
            Do While b >= 1
                If gSd(ord(b)) <= gSd(x) Then Exit Do
                ord(b + 1) = ord(b)
                b = b - 1
            Loop
            ord(b + 1) = x
        Next a
        jN(j) = MaxL(gJStock(j), 1)
        ReDim le(1 To jN(j) + n)
        For k = 1 To UBound(le)
            le(k) = -1E+30
        Next k
        For a = 1 To n
            i = ord(a)
            For k = 1 To UBound(le)
                If le(k) <= gSd(i) + EPS Then
                    le(k) = gEd(i)
                    lanes(i) = k
                    If k > jN(j) Then jN(j) = k
                    Exit For
                End If
            Next k
        Next a
    Next j
End Sub

' 品番の行の B 列：予約の全件数・未完の件数と、未完の中で一番早い納期
Private Function PartNote(ByVal nm As String) As String
    Dim i As Long, n As Long, nOpen As Long, due As Double
    due = 0
    For i = 1 To gN
        If NzStr(gV(i, C_PART)) = nm Then
            n = n + 1
            If Not IsDone(i) Then
                nOpen = nOpen + 1
                If IsDateV(gV(i, C_DUE)) Then
                    If due = 0 Or CDbl(CDate(gV(i, C_DUE))) < due Then due = CDbl(CDate(gV(i, C_DUE)))
                End If
            End If
        End If
    Next i
    PartNote = "全" & n & "件・未完" & nOpen & "件"
    If due > 0 Then PartNote = PartNote & " 納期" & Format(CDate(due), "m/d")
End Function

' 予約 i を1行に描く（開始〜終了を塗り、先頭にラベル）
Private Sub PaintBar(ByVal ws As Worksheet, ByVal row As Long, ByVal i As Long, ByVal s0 As Long, _
                     ByVal nC As Long, ByVal lbl As String, ByVal warn As Boolean, ByVal col As Long)
    Dim a As Long, b As Long
    a = MaxL(gS(i), s0) - s0
    b = MinL(gE(i), s0 + nC) - s0 - 1
    If a > b Then Exit Sub
    With ws.Range(ws.Cells(row, ColOf(a)), ws.Cells(row, ColOf(b))).Interior
        .Pattern = xlSolid
        .Color = col
    End With
    With ws.Cells(row, ColOf(a))
        .Value = lbl
        If warn Then
            .Font.Bold = True
            .Font.Color = RGB(192, 0, 0)
        End If
    End With
End Sub

' 納期日の終わり（翌日 0:00）
Private Function DueEnd(ByVal i As Long) As Double
    DueEnd = Int(CDbl(CDate(gV(i, C_DUE)))) + 1
End Function

' 納期超過：完了していない行で、今が納期日の終わり（翌日 0:00）を過ぎている
Private Function PastDue(ByVal i As Long) As Boolean
    If IsDone(i) Then Exit Function
    If Not IsDateV(gV(i, C_DUE)) Then Exit Function
    PastDue = (CDbl(Now) >= DueEnd(i))
End Function

Private Function DayHasWork(ByVal s As Long) As Boolean
    Dim h As Long
    For h = 0 To 23
        If IsWorkTime(s + h) Then
            DayHasWork = True
            Exit Function
        End If
    Next h
End Function

' 予約 i の色：設定シートで炉に色を塗っていればその色、なければ行ごとの自動の色
Private Function FurnColor(ByVal i As Long) As Long
    FurnColor = -1
    If gF(i) > 0 Then FurnColor = gFColor(gF(i))
    If FurnColor < 0 Then FurnColor = RowColor(i)
End Function

' 完了した予約か（完了の列が空欄でなければ完了）
Private Function IsDone(ByVal i As Long) As Boolean
    IsDone = (NzStr(gV(i, C_DONE)) <> "")
End Function

Private Function DonePrefix(ByVal i As Long) As String
    If IsDone(i) Then DonePrefix = "済 "
End Function

' 炉の行・品番の行の帯の色（完了なら灰色）
Private Function BarColor(ByVal i As Long) As Long
    If IsDone(i) Then BarColor = CLR_DONE Else BarColor = FurnColor(i)
End Function

' 治具の行の色：治具に色を塗っていればその色、なければ炉の色
Private Function JigColor(ByVal i As Long) As Long
    JigColor = -1
    If gJ(i) > 0 Then JigColor = gJColor(gJ(i))
    If JigColor < 0 Then JigColor = FurnColor(i)
End Function

' セルの塗りの色（塗りなし = -1）
Private Function CellFill(ByVal c As Range) As Long
    If c.Interior.ColorIndex = xlColorIndexNone Then
        CellFill = -1
    Else
        CellFill = c.Interior.Color
    End If
End Function

Private Function RowColor(ByVal i As Long) As Long
    Dim p As Variant
    p = Array(RGB(91, 155, 213), RGB(237, 125, 49), RGB(112, 173, 71), RGB(255, 192, 0), _
              RGB(142, 105, 184), RGB(70, 170, 170), RGB(190, 130, 80), RGB(230, 130, 170), _
              RGB(90, 120, 190), RGB(160, 170, 60))
    RowColor = p((i - 1) Mod (UBound(p) + 1))
End Function

'==========================================================
' カレンダー入力（日付のセルをダブルクリック）
'   各シートの Worksheet_BeforeDoubleClick から呼ぶ（build.ps1 が入れる）
'   対象：予定の納期・開始（開始は時刻も）、設定の休日一覧、ガント系の表示開始日
'         予定の完了の列はカレンダーではなく「済」を入れる・消す
'   戻り値 True = 処理した（通常のセル編集はしない）
'==========================================================
Public Function OnDateDoubleClick(ByVal ws As Worksheet, ByVal Target As Range) As Boolean
    Dim c As Range, kind As Long, st As Long, v As Variant, n As Long

    If Target.Cells.Count <> 1 Then Exit Function
    Set c = Target
    Select Case ws.Name
    Case SH_RSV
        If c.Row < R_ROW0 Then Exit Function
        If c.Column = C_DUE Then
            kind = 1
        ElseIf c.Column = C_START Then
            kind = 2
        ElseIf c.Column = C_DONE Then
            ' 完了：「済」を入れる・消す → 確認と予定表を更新
            OnDateDoubleClick = True
            If NzStr(c.Value) = "" Then SetCell c, "済" Else SetCell c, Empty
            gSpeed = 0
            n = CheckAll()
            If n >= 0 Then DrawGantt False
            Exit Function
        Else
            Exit Function
        End If
    Case SH_SET
        If c.Column = 11 And c.Row >= S_ROW0 And c.Row < S_ROW0 + S_HOLROWS Then
            kind = 3
        ElseIf (c.Column = ST_COL0 + 1 Or c.Column = ST_COL0 + 2) And c.Row >= S_ROW0 And c.Row < S_ROW0 + ST_ROWS Then
            kind = 5           ' 停止開始・停止終了（時刻つき、0〜23時）
        Else
            Exit Function
        End If
    Case SH_GANTT, SH_PGANTT, SH_MONTH
        If c.Address(False, False) <> G_START_CELL Then Exit Function
        kind = 4
    Case Else
        Exit Function
    End Select
    OnDateDoubleClick = True

    st = PickDate(c.Value, (kind = 2 Or kind = 5), v, (kind = 5))
    If st = 0 Then Exit Function
    If st = 1 Then SetCell c, v Else SetCell c, Empty

    gSpeed = 0
    Select Case kind
    Case 1, 2, 5
        ' 納期・開始・停止期間を変えたら［問題を確認］と同じ（エラー列・予定表を更新）
        n = CheckAll()
        If n >= 0 Then DrawGantt False
    Case 4
        DrawGantt True
    End Select
End Function

' カレンダーを出す。戻り値 0 = キャンセル / 1 = 選んだ（result に日付） / 2 = クリア
'   allHours = True なら時刻は 0〜23 時から選ぶ（停止期間用）。False なら始業〜終業
Private Function PickDate(ByVal cur As Variant, ByVal withTime As Boolean, ByRef result As Variant, _
                          Optional ByVal allHours As Boolean = False) As Long
    Dim f As Object, ws As Worksheet, hol As Object, v As Variant, i As Long, hs As Long, he As Long

    Set ws = ThisWorkbook.Worksheets(SH_SET)
    hs = HourOf(ws.Range("I4").Value, 8)
    he = HourOf(ws.Range("I5").Value, 17)
    If he > 24 Then he = 24
    If hs < 0 Or he <= hs Or allHours Then
        hs = 0
        he = 24
    End If
    Set hol = CreateObject("Scripting.Dictionary")
    v = ws.Range(ws.Cells(S_ROW0, 11), ws.Cells(S_ROW0 + S_HOLROWS - 1, 11)).Value
    For i = 1 To S_HOLROWS
        If IsDateV(v(i, 1)) Then hol(CLng(Int(CDbl(CDate(v(i, 1)))))) = True
    Next i

    Set f = VBA.UserForms.Add("frmCalendar")
    If Not IsDateV(cur) Then cur = Empty
    f.Setup cur, withTime, hs, he, hol
    f.Show
    PickDate = f.GetState()
    result = f.GetResult()
    f.Cleanup
    Unload f
End Function

'==========================================================
' 設定と予約を読む
'==========================================================
Private Function LoadSettings(Optional ByVal extra As Variant) As Boolean
    Dim ws As Worksheet, v As Variant, i As Long, nm As String, last As Long
    Dim hs As Long, he As Long, wkEnd As Boolean, hol As Object, fIdx As Object, jIdx As Object
    Dim minD As Double, maxD As Double, x As Double, dd As Long, hr As Long, d As Date

    gErr = ""
    '--- 炉 ---
    Set ws = ThisWorkbook.Worksheets(SH_SET)
    v = ws.Range(ws.Cells(S_ROW0, 1), ws.Cells(S_ROW0 + S_ROWS - 1, 2)).Value   ' A = 炉名（B = メモ）
    Set fIdx = CreateObject("Scripting.Dictionary")
    gNF = 0
    ReDim gFName(1 To S_ROWS)
    ReDim gFColor(1 To S_ROWS)
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If Not fIdx.Exists(nm) Then
                gNF = gNF + 1
                gFName(gNF) = nm
                gFColor(gNF) = CellFill(ws.Cells(S_ROW0 + i - 1, 3))   ' C 列の塗り
                fIdx(nm) = gNF
            End If
        End If
    Next i

    '--- 治具 ---
    v = ws.Range(ws.Cells(S_ROW0, 5), ws.Cells(S_ROW0 + S_ROWS - 1, 6)).Value
    Set jIdx = CreateObject("Scripting.Dictionary")
    gNJ = 0
    ReDim gJName(1 To S_ROWS)
    ReDim gJStock(1 To S_ROWS)
    ReDim gJColor(1 To S_ROWS)
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If Not jIdx.Exists(nm) Then
                gNJ = gNJ + 1
                gJName(gNJ) = nm
                gJStock(gNJ) = CLng(NzNum(v(i, 2), 1))
                If gJStock(gNJ) < 1 Then gJStock(gNJ) = 1
                gJColor(gNJ) = CellFill(ws.Cells(S_ROW0 + i - 1, 7))
                jIdx(nm) = gNJ
            End If
        End If
    Next i

    '--- 炉の停止期間 ---
    v = ws.Range(ws.Cells(S_ROW0, ST_COL0), ws.Cells(S_ROW0 + ST_ROWS - 1, ST_COL0 + 3)).Value
    gNSt = 0
    ReDim gStF(1 To ST_ROWS)
    ReDim gStS(1 To ST_ROWS)
    ReDim gStE(1 To ST_ROWS)
    ReDim gStWhy(1 To ST_ROWS)
    ReDim gStMsg(1 To ST_ROWS)
    For i = 1 To ST_ROWS
        nm = NzStr(v(i, 1))
        If nm = "" And NzStr(v(i, 2)) = "" And NzStr(v(i, 3)) = "" Then
            ' 空の行
        ElseIf nm = "" Then
            gStMsg(i) = "炉が空欄"
        ElseIf Not fIdx.Exists(nm) Then
            gStMsg(i) = "炉が未登録"
        ElseIf Not IsDateV(v(i, 2)) Or Not IsDateV(v(i, 3)) Then
            gStMsg(i) = "開始・終了を日時で"
        ElseIf CDbl(CDate(v(i, 3))) <= CDbl(CDate(v(i, 2))) Then
            gStMsg(i) = "終了が開始より前"
        Else
            gNSt = gNSt + 1
            gStF(gNSt) = fIdx(nm)
            gStS(gNSt) = CDbl(CDate(v(i, 2)))
            gStE(gNSt) = CDbl(CDate(v(i, 3)))
            gStWhy(gNSt) = NzStr(v(i, 4))
        End If
    Next i

    '--- 稼働時間・休日 ---
    hs = HourOf(ws.Range("I4").Value, 8)
    he = HourOf(ws.Range("I5").Value, 17)
    If he > 24 Then he = 24
    If hs < 0 Or he <= hs Then
        gErr = "設定シートの始業・終業を確認してください（始業 < 終業）。"
        Exit Function
    End If
    wkEnd = (NzStr(ws.Range("I6").Value) <> "×")
    Set hol = CreateObject("Scripting.Dictionary")
    v = ws.Range(ws.Cells(S_ROW0, 11), ws.Cells(S_ROW0 + S_HOLROWS - 1, 11)).Value
    For i = 1 To S_HOLROWS
        If IsDateV(v(i, 1)) Then hol(CLng(Int(CDbl(CDate(v(i, 1)))))) = True
    Next i

    '--- 予約 ---
    Set ws = ThisWorkbook.Worksheets(SH_RSV)
    last = LastDataRow(ws)
    gN = last - R_ROW0 + 1
    If gN < 0 Then gN = 0
    If gN > 0 Then gV = ws.Range(ws.Cells(R_ROW0, 1), ws.Cells(last, N_COLS)).Value

    '--- 各行を数値にする ---
    If gN > 0 Then
        ReDim gF(1 To gN)
        ReDim gJ(1 To gN)
        ReDim gH(1 To gN)
        ReDim gSd(1 To gN)
        ReDim gEd(1 To gN)
        ReDim gS(1 To gN)
        ReDim gE(1 To gN)
        For i = 1 To gN
            nm = NzStr(gV(i, C_FURN))
            If nm = "" Then
                gF(i) = 0
            ElseIf fIdx.Exists(nm) Then
                gF(i) = fIdx(nm)
            Else
                gF(i) = -1
            End If
            nm = NzStr(gV(i, C_JIG))
            If nm = "" Then
                gJ(i) = 0
            ElseIf jIdx.Exists(nm) Then
                gJ(i) = jIdx(nm)
            Else
                gJ(i) = -1
            End If
            gH(i) = NzNum(gV(i, C_HOURS), 0)
            If gH(i) < 0 Then gH(i) = 0
            gS(i) = -1
            gE(i) = -1
            gV(i, C_NO) = NoValue(R_ROW0 + i - 1, gV(i, C_PART))   ' 表示の No と合わせる
        Next i
    End If

    '--- 基準日と期間（開始〜終了と納期がすべて入るように）---
    minD = CDbl(Date)
    maxD = CDbl(Date)
    If Not IsMissing(extra) Then
        If IsDateV(extra) Then
            x = CDbl(CDate(extra))
            If x < minD Then minD = x
            If x + M_MAXDAYS > maxD Then maxD = x + M_MAXDAYS
        End If
    End If
    For i = 1 To gN
        If IsDateV(gV(i, C_START)) Then
            x = CDbl(CDate(gV(i, C_START)))
            If x < minD Then minD = x
            If x + gH(i) / 24# > maxD Then maxD = x + gH(i) / 24#
        End If
        If IsDateV(gV(i, C_DUE)) Then
            x = CDbl(CDate(gV(i, C_DUE)))
            If x < minD Then minD = x
            If x > maxD Then maxD = x
        End If
    Next i
    gBase = CDate(Int(minD))
    gSlots = (CLng(Int(maxD)) - CLng(Int(minD)) + 120) * 24

    ReDim gWork(0 To gSlots - 1)
    For dd = 0 To gSlots \ 24 - 1
        d = gBase + dd
        If Not (hol.Exists(CLng(CDbl(d))) Or (wkEnd And Weekday(d, vbMonday) >= 6)) Then
            For hr = hs To he - 1
                gWork(dd * 24 + hr) = True
            Next hr
        End If
    Next dd

    LoadSettings = True
End Function

' データのある最後の行（No・終了は自動なので見ない）
Private Function LastDataRow(ByVal ws As Worksheet) As Long
    Dim c As Variant, r As Long, m As Long
    m = R_ROW0 - 1
    For Each c In Array(C_PART, C_PROC, C_FURN, C_JIG, C_HOURS, C_DUE, C_START)
        r = ws.Cells(ws.Rows.Count, CLng(c)).End(xlUp).Row
        If r > m Then m = r
    Next c
    LastDataRow = m
End Function

Private Function RowBlank(ByVal i As Long) As Boolean
    RowBlank = (NzStr(gV(i, C_PART)) = "" And NzStr(gV(i, C_FURN)) = "" And _
                NzStr(gV(i, C_HOURS)) = "" And NzStr(gV(i, C_START)) = "")
End Function

'==========================================================
' 時間の計算
'==========================================================
' その1時間が稼働時間か
Private Function IsWorkTime(ByVal t As Long) As Boolean
    If t < 0 Or t >= gSlots Then Exit Function
    IsWorkTime = gWork(t)
End Function

Private Function SlotFloor(ByVal d As Variant) As Long
    SlotFloor = CLng(Int((CDbl(d) - CDbl(gBase)) * 24# + 0.0001))
End Function

Private Function SlotCeil(ByVal d As Variant) As Long
    SlotCeil = -CLng(Int(-((CDbl(d) - CDbl(gBase)) * 24# - 0.0001)))
End Function

Private Function HourOf(ByVal v As Variant, ByVal def As Long) As Long
    Dim x As Double
    If IsError(v) Then HourOf = def: Exit Function
    If VarType(v) = vbDate Then HourOf = Hour(v): Exit Function
    x = NzNum(v, -1)
    If x < 0 Then
        HourOf = def
    ElseIf x < 1 Then
        HourOf = CLng(Round(x * 24, 0))
    Else
        HourOf = CLng(Int(x))
    End If
End Function

'==========================================================
' 小物
'==========================================================
Private Function NzStr(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    NzStr = Trim$(CStr(v))
End Function

Private Function NzNum(ByVal v As Variant, ByVal def As Double) As Double
    NzNum = def
    If IsError(v) Then Exit Function
    If NzStr(v) = "" Then Exit Function
    If IsNumeric(v) Then NzNum = CDbl(v)
End Function

Private Function IsDateV(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    IsDateV = IsDate(v)
End Function

Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function

Private Function MinL(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinL = a Else MinL = b
End Function

Private Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

Private Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Private Sub SpeedOn()
    If gSpeed = 0 Then
        Application.ScreenUpdating = False
        Application.EnableEvents = False   ' マクロが書くたびに Worksheet_Change が走らないように
    End If
    gSpeed = gSpeed + 1
End Sub

Private Sub SpeedOff()
    gSpeed = gSpeed - 1
    If gSpeed <= 0 Then
        gSpeed = 0
        Application.ScreenUpdating = True
        Application.EnableEvents = True
    End If
End Sub

Private Sub Notify(ByVal msg As String, Optional ByVal icon As VbMsgBoxStyle = vbInformation)
    gLastMsg = msg
    If gQuiet Then
        Debug.Print msg
    Else
        MsgBox msg, icon, "試作日程 簡易版2"
    End If
End Sub
