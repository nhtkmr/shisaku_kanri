Attribute VB_Name = "modMain"
Option Explicit
'==========================================================
' 試作日程 金属加工（1行 = 試作・改造など1回。区分は設定シートで登録）
'   設定シート : ライン・設備・稼働時間・休日・停止期間を登録
'   予定シート : 予約と開始を手で入力 →［問題を確認］。終わったら 完了 に「済」
'   予定表     : ［予定を更新］（設備 / 件名 / 月間）
'
'   設備は「ライン」の下に登録する（1設備は1ラインだけ。ラインに入らない単独の設備も可）。
'   予約の対象はラインか設備：
'     ライン = そのラインの全設備が 開始〜終了 の間ふさがる
'     設備   = その1台だけふさがる
'   停止期間（メンテなど）も、ラインか設備を対象にできる。
'   終了 = 開始 + 処理時間（マクロが値で入れる。終了を手で書き換えても計算し直して戻す）
'   重なったらエラー列に出すだけ（自動で並べることはしない）
'
' ガントは「基準日 0:00 からの何時間目か（スロット）」で描く。
' 確認は開始・終了の実際の時刻で比べる。
'==========================================================

Public Const SH_SET As String = "設定"
Public Const SH_RSV As String = "予定"
Public Const SH_GANTT As String = "設備"
Public Const SH_PGANTT As String = "件名"
Public Const SH_MONTH As String = "月間"

' 設定シート（4行目からデータ）
Public Const S_ROW0 As Long = 4
Public Const S_ROWS As Long = 40
Public Const S_HOLROWS As Long = 200
' ライン表 A〜C（ライン名・メモ・色）
Public Const L_COL0 As Long = 1
' 設備表 E〜H（設備名・ライン・メモ・色）
Public Const E_COL0 As Long = 5
' 稼働時間（J = 項目、K = 値）
Public Const W_START As String = "K4"
Public Const W_END As String = "K5"
Public Const W_WEEKEND As String = "K6"
Public Const W_COMPRESS As String = "K7"
' 休日一覧（M 列）
Public Const HOL_COL As Long = 13
' 停止期間（O〜R = 対象・停止開始・停止終了・理由、S = エラー）
Public Const ST_COL0 As Long = 15
Public Const ST_ROWS As Long = 40
' 区分表 U〜V（区分名・色）
Public Const K_COL0 As Long = 21
' 予定シート・停止期間のプルダウンの選択肢（Z 列、非表示。ライン名 → 設備名。マクロが作る）
Public Const CH_COL As Long = 26
Public Const CH_ROWS As Long = 80

' 予定シート（3行目が見出し、4行目からデータ）
Public Const R_HDR As Long = 3
Public Const R_ROW0 As Long = 4
Public Const C_NO As Long = 1
Public Const C_KIND As Long = 2       ' 区分（試作・改造など）
Public Const C_PART As Long = 3       ' 品番・件名
Public Const C_PROC As Long = 4       ' 工程・内容
Public Const C_TGT As Long = 5        ' 設備/ライン
Public Const C_HOURS As Long = 6
Public Const C_DUE As Long = 7
Public Const C_START As Long = 8
Public Const C_END As Long = 9
Public Const C_DONE As Long = 10      ' 完了（空欄以外 = 完了。ダブルクリックで「済」を入れる・消す）
Public Const C_CHECK As Long = 11     ' エラー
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
Private Const CLR_L_HEAD As Long = 16446186     ' RGB(234, 242, 250)  ライン
Private Const CLR_S_HEAD As Long = 15134973     ' RGB(253, 240, 230)  単独の設備
Private Const CLR_P_HEAD As Long = 15267309     ' RGB(237, 245, 232)  件名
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

Private gNL As Long
Private gLName() As String
Private gLColor() As Long     ' ラインの色（設定シート C 列の塗り。-1 = 未設定）
Private gLNE() As Long        ' ラインの設備の台数
Private gNE As Long
Private gEName() As String
Private gELine() As Long      ' 設備のライン番号（0 = 単独）
Private gEColor() As Long     ' 設備の色（設定シート H 列の塗り。-1 = 未設定）
Private gNK As Long
Private gKName() As String
Private gKColor() As Long     ' 区分の色（設定シート V 列の塗り。-1 = 未設定）
Private gNSt As Long          ' 停止期間の数（正しく入っている行だけ）
Private gStTL() As Long       ' 停止の対象のライン番号（0 = 設備が対象）
Private gStTE() As Long       ' 停止の対象の設備番号（0 = ラインが対象）
Private gStS() As Double      ' 停止開始
Private gStEd() As Double     ' 停止終了
Private gStWhy() As String    ' 理由
Private gStMsg() As String    ' 設定シートの停止期間の各行のエラー（1..ST_ROWS）

Private gN As Long            ' 予約の行数
Private gV As Variant         ' 予定シートの値 (1..gN, 1..N_COLS)
Private gTL() As Long         ' 対象のライン番号（0 = ラインではない）
Private gTE() As Long         ' 対象の設備番号（0 = 設備ではない）
Private gTBad() As Boolean    ' 対象が未登録
Private gK() As Long          ' 区分の番号  0=空欄 / -1=未登録
Private gH() As Double        ' 処理時間(h)
Private gSd() As Double       ' 開始の日時（確認用）
Private gEd() As Double       ' 終了の日時（確認用）
Private gS() As Long          ' 開始スロット（切り捨て） -1=なし
Private gE() As Long          ' 終了スロット（切り上げ）

' 予定表の設備の行の並び（LayoutEquipRows が作る）
Private gERow() As Long       ' 設備の行
Private gNHd As Long
Private gHdRow() As Long      ' 見出し行
Private gHdTxt() As String
Private gHdClr() As Long
Private gNGap As Long
Private gGapRow() As Long     ' 区分けの間のあけた行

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
    If n < 0 Then
        gLastMsg = "設定エラー：" & gErr
        Exit Sub
    End If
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

' 予約 i と停止期間 k の時間が重なっているか
Private Function StopOverlap(ByVal i As Long, ByVal k As Long) As Boolean
    If gS(i) < 0 Then Exit Function
    StopOverlap = (gSd(i) < gStEd(k) - EPS And gStS(k) < gEd(i) - EPS)
End Function

'==========================================================
' 対象（ライン / 設備）
'==========================================================
' 予約 i が設備 e を使うか
Private Function Uses(ByVal i As Long, ByVal e As Long) As Boolean
    If gTE(i) > 0 Then
        Uses = (gTE(i) = e)
    ElseIf gTL(i) > 0 Then
        Uses = (gELine(e) = gTL(i))
    End If
End Function

' 停止期間 k が設備 e を止めるか
Private Function StopUses(ByVal k As Long, ByVal e As Long) As Boolean
    If gStTE(k) > 0 Then
        StopUses = (gStTE(k) = e)
    ElseIf gStTL(k) > 0 Then
        StopUses = (gELine(e) = gStTL(k))
    End If
End Function

' 予約 i と q が同じ設備を使うか
Private Function Shares(ByVal i As Long, ByVal q As Long) As Boolean
    Dim e As Long
    For e = 1 To gNE
        If Uses(i, e) And Uses(q, e) Then
            Shares = True
            Exit Function
        End If
    Next e
End Function

' 予約 i が使う設備のどれかを、停止期間 k が止めるか
Private Function StopHits(ByVal i As Long, ByVal k As Long) As Boolean
    Dim e As Long
    For e = 1 To gNE
        If Uses(i, e) And StopUses(k, e) Then
            StopHits = True
            Exit Function
        End If
    Next e
End Function

Private Function HasTarget(ByVal i As Long) As Boolean
    HasTarget = (gTL(i) > 0 Or gTE(i) > 0)
End Function

'==========================================================
' 確認（戻り値 = エラーのある行数、-1 = 設定エラー）
'==========================================================
Public Function CheckAll(Optional ByVal silent As Boolean = True) As Long
    Dim ws As Worksheet, i As Long, k As Long, r As Long
    Dim msg As String, nIssue As Long

    RebuildChoices
    If Not LoadSettings() Then
        Notify gErr, vbExclamation
        CheckAll = -1
        Exit Function
    End If
    RegisterStarts
    Set ws = ThisWorkbook.Worksheets(SH_RSV)
    SpeedOn

    For i = 1 To gN
        r = R_ROW0 + i - 1
        msg = ""
        If Not RowBlank(i) And Not IsDone(i) Then    ' 完了した行は確認しない
            If NzStr(gV(i, C_TGT)) = "" Or gH(i) <= 0 Then AddMsg msg, "入力不足"
            If gTBad(i) Then AddMsg msg, "設備・ラインが未登録"
            If gK(i) = -1 Then AddMsg msg, "区分が未登録"
            If gTL(i) > 0 Then
                If gLNE(gTL(i)) = 0 Then AddMsg msg, "ラインに設備がない"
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
                ' 停止期間と重なっていないか
                For k = 1 To gNSt
                    If StopOverlap(i, k) Then
                        If StopHits(i, k) Then
                            If gStWhy(k) = "" Then AddMsg msg, "停止中" Else AddMsg msg, "停止中(" & gStWhy(k) & ")"
                        End If
                    End If
                Next k
                ' 同じ設備を使う予約と重なっていないか（相手が完了でも出す）
                If HasTarget(i) Then
                    For k = 1 To gN
                        If k <> i Then
                            If Overlap(i, k) Then
                                If Shares(i, k) Then AddMsg msg, "重複(" & RowLabel(k) & ")"
                            End If
                        End If
                    Next k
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
' プルダウンの選択肢（設定シート Z 列 = ライン名 → 設備名）
'   名前「対象一覧」が指す。設定シートのライン・設備を変えたときと、確認のときに作り直す
'==========================================================
Public Sub RebuildChoices()
    Dim ws As Worksheet, v As Variant, out() As Variant, i As Long, n As Long, nm As String, seen As Object
    Dim ev As Boolean
    Set ws = ThisWorkbook.Worksheets(SH_SET)
    Set seen = CreateObject("Scripting.Dictionary")
    ReDim out(1 To CH_ROWS, 1 To 1)
    v = ws.Range(ws.Cells(S_ROW0, L_COL0), ws.Cells(S_ROW0 + S_ROWS - 1, L_COL0)).Value
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" And Not seen.Exists(nm) And n < CH_ROWS Then
            n = n + 1
            out(n, 1) = nm
            seen(nm) = True
        End If
    Next i
    v = ws.Range(ws.Cells(S_ROW0, E_COL0), ws.Cells(S_ROW0 + S_ROWS - 1, E_COL0)).Value
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" And Not seen.Exists(nm) And n < CH_ROWS Then
            n = n + 1
            out(n, 1) = nm
            seen(nm) = True
        End If
    Next i
    ev = Application.EnableEvents
    Application.EnableEvents = False
    ws.Range(ws.Cells(S_ROW0, CH_COL), ws.Cells(S_ROW0 + CH_ROWS - 1, CH_COL)).Value = out
    Application.EnableEvents = ev
End Sub

'==========================================================
' ガント
'   設備 : 行 = ラインごとの見出し → 設備（1列 = 1時間。設定シート K7=○ なら夜・休日を1列に詰める）
'   件名 : 行 = 品番・件名（同上、納期の赤線つき）
'   月間 : 1列 = 1日、行 = 設備と件名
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
'   設定シート : ライン名・設備名 が変わったら、プルダウンの選択肢を作り直す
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
                Notify "No は品番・件名を入れた行に自動で振られます（手では変えられません）。", vbExclamation
            End If
        End If
    Case SH_SET
        Set hit = Intersect(Target, ws.Range(ws.Cells(S_ROW0, L_COL0), ws.Cells(S_ROW0 + S_ROWS - 1, L_COL0)))
        If hit Is Nothing Then Set hit = Intersect(Target, ws.Range(ws.Cells(S_ROW0, E_COL0), ws.Cells(S_ROW0 + S_ROWS - 1, E_COL0)))
        If Not hit Is Nothing Then RebuildChoices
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

' 書き換えた範囲の行のうち、入力欄（区分〜開始）が全部空になった行のエラー欄を消す
Private Sub ClearBlankRowErrs(ByVal ws As Worksheet, ByVal Target As Range)
    Dim ar As Range, r As Long, r1 As Long, r2 As Long, lastR As Long
    lastR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    For Each ar In Target.Areas
        r1 = MaxL(ar.Row, R_ROW0)
        r2 = MinL(ar.Row + ar.Rows.Count - 1, lastR)
        For r = r1 To r2
            If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, C_KIND), ws.Cells(r, C_START))) = 0 Then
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

'--- 設備の行を並べる（ラインごとに見出し → 設備、最後に単独の設備。区分けの間は1行あける）---
'   A 列に設備名を書き、gERow・見出し行・あけた行を記録する。戻り値 = 次に使える行
Private Function LayoutEquipRows(ByVal ws As Worksheet, ByVal r As Long) As Long
    Dim idx As Long, ln As Long, e As Long, n As Long, nm As String
    ReDim gERow(1 To MaxL(gNE, 1))
    ReDim gHdRow(1 To gNL + 1)
    ReDim gHdTxt(1 To gNL + 1)
    ReDim gHdClr(1 To gNL + 1)
    ReDim gGapRow(1 To gNL + 1)
    gNHd = 0
    gNGap = 0
    For idx = 1 To gNL + 1
        If idx <= gNL Then ln = idx Else ln = 0      ' 最後が単独（ln = 0）
        n = 0
        For e = 1 To gNE
            If gELine(e) = ln Then n = n + 1
        Next e
        If ln > 0 Or n > 0 Then
            If gNHd > 0 Then
                gNGap = gNGap + 1
                gGapRow(gNGap) = r
                r = r + 1
            End If
            gNHd = gNHd + 1
            gHdRow(gNHd) = r
            If ln > 0 Then
                gHdTxt(gNHd) = "■ " & gLName(ln) & "（" & n & "台）"
                gHdClr(gNHd) = CLR_L_HEAD
            Else
                gHdTxt(gNHd) = "■ 単独の設備（" & n & "台）"
                gHdClr(gNHd) = CLR_S_HEAD
            End If
            r = r + 1
            For e = 1 To gNE
                If gELine(e) = ln Then
                    gERow(e) = r
                    ws.Cells(r, 1).Value = gEName(e)
                    r = r + 1
                End If
            Next e
        End If
    Next idx
    LayoutEquipRows = r
End Function

Private Sub PaintHeads(ByVal ws As Worksheet, ByVal lastC As Long)
    Dim h As Long
    For h = 1 To gNHd
        SectionHead ws, gHdRow(h), lastC, gHdTxt(h), gHdClr(h)
    Next h
End Sub

Private Sub PaintGaps(ByVal ws As Worksheet, ByVal lastC As Long)
    Dim g As Long
    For g = 1 To gNGap
        GapRow ws, gGapRow(g), lastC
    Next g
End Sub

' 赤（重なり・停止中）を塗り、先頭に文字
Private Sub RedCells(ByVal ws As Worksheet, ByVal row As Long, ByVal a As Long, ByVal b As Long, ByVal txt As String)
    With ws.Range(ws.Cells(row, ColOf(a)), ws.Cells(row, ColOf(b)))
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(255, 0, 0)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    ws.Cells(row, ColOf(a)).Value = txt
End Sub

Private Function DrawSheet(ByVal sheetName As String, ByVal parts As Boolean) As Boolean
    Dim ws As Worksheet, d0 As Date, days As Long, s0 As Long, nC As Long, compress As Boolean
    Dim e As Long, i As Long, d As Long, c As Long, x As Long, lastC As Long
    Dim a As Long, b As Long, r As Long, lastR As Long, q As Long, k As Long, t As Long
    Dim pRow As Object, nm As String, lbl As String, late As Boolean, isWork As Boolean

    Set ws = ThisWorkbook.Worksheets(sheetName)
    d0 = StartDate(ws)
    days = CLng(NzNum(ws.Range(G_DAYS_CELL).Value, 7))
    If days < 1 Then days = 1
    If days > G_MAXDAYS Then days = G_MAXDAYS
    compress = (NzStr(ThisWorkbook.Worksheets(SH_SET).Range(W_COMPRESS).Value) <> "×")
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
    If parts Then ws.Cells(G_H1, 1).Value = "品番・件名" Else ws.Cells(G_H1, 1).Value = "ライン / 設備"
    ws.Cells(G_H2, 1).Value = "（数字＝時）"
    ws.Cells(G_H2, 1).Font.Size = 8

    '--- 行 ---
    r = G_ROW0
    Set pRow = CreateObject("Scripting.Dictionary")
    If parts Then
        ' 品番・件名（予定シートに出てくる順）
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
        r = LayoutEquipRows(ws, r)
    End If
    lastR = MaxL(r - 1, G_ROW0)
    With ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, lastC))
        .Font.Size = 7
        .RowHeight = 18
        .VerticalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(G_ROW0, 1), ws.Cells(lastR, 2)).Font.Size = 9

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

    If parts Then
        '--- 件名の行：予約 ---
        For i = 1 To gN
            nm = NzStr(gV(i, C_PART))
            If gS(i) >= 0 And nm <> "" Then
                late = False
                If IsDateV(gV(i, C_DUE)) Then late = (gEd(i) > DueEnd(i) + EPS)
                lbl = RowLabel(i) & " " & KindPrefix(i) & NzStr(gV(i, C_PROC))
                If NzStr(gV(i, C_TGT)) <> "" Then lbl = lbl & " [" & NzStr(gV(i, C_TGT)) & "]"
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
        '--- ラインの見出し行 ---
        PaintHeads ws, lastC

        '--- 停止期間（対象の設備の行に斜線＋「停止」）---
        For k = 1 To gNSt
            a = MaxL(SlotFloor(gStS(k)), s0) - s0
            b = MinL(SlotCeil(gStEd(k)), s0 + nC) - s0 - 1
            If a <= b Then
                If gStWhy(k) = "" Then lbl = "停止" Else lbl = "停止：" & gStWhy(k)
                For e = 1 To gNE
                    If StopUses(k, e) Then
                        With ws.Range(ws.Cells(gERow(e), ColOf(a)), ws.Cells(gERow(e), ColOf(b))).Interior
                            .Color = RGB(217, 217, 217)
                            .Pattern = xlPatternLightUp
                            .PatternColor = RGB(128, 128, 128)
                        End With
                        ws.Cells(gERow(e), ColOf(a)).Value = lbl
                    End If
                Next e
            End If
        Next k

        '--- 設備の行：予約（ラインの予約はそのラインの全設備の行に）---
        For i = 1 To gN
            If gS(i) >= 0 And HasTarget(i) Then
                lbl = DonePrefix(i) & RowLabel(i) & " " & KindPrefix(i) & NzStr(gV(i, C_PART)) & " " & NzStr(gV(i, C_PROC))
                If gTL(i) > 0 Then lbl = lbl & " [" & gLName(gTL(i)) & "]"
                For e = 1 To gNE
                    If Uses(i, e) Then PaintBar ws, gERow(e), i, s0, nC, lbl, False, BarColor(i)
                Next e
            End If
        Next i

        '--- 重なり（赤）：同じ設備を使う2件の、重なっている設備・時間だけ ---
        For i = 1 To gN - 1
            If gS(i) >= 0 And HasTarget(i) Then
                For q = i + 1 To gN
                    If Not (IsDone(i) And IsDone(q)) Then
                        If Overlap(i, q) Then
                            a = MaxL(MaxL(SlotFloor(MaxD(gSd(i), gSd(q))), s0) - s0, 0)
                            b = MinL(SlotCeil(MinD(gEd(i), gEd(q))), s0 + nC) - s0 - 1
                            If a <= b Then
                                For e = 1 To gNE
                                    If Uses(i, e) And Uses(q, e) Then RedCells ws, gERow(e), a, b, "重複!"
                                Next e
                            End If
                        End If
                    End If
                Next q
            End If
        Next i

        '--- 停止期間に入っている予約（赤、「停止中!」。完了した予約は除く）---
        For i = 1 To gN
            If gS(i) >= 0 And HasTarget(i) And Not IsDone(i) Then
                For k = 1 To gNSt
                    If StopOverlap(i, k) Then
                        a = MaxL(SlotFloor(MaxD(gSd(i), gStS(k))), s0) - s0
                        b = MinL(SlotCeil(MinD(gEd(i), gStEd(k))), s0 + nC) - s0 - 1
                        If a <= b Then
                            For e = 1 To gNE
                                If Uses(i, e) And StopUses(k, e) Then RedCells ws, gERow(e), a, b, "停止中!"
                            Next e
                        End If
                    End If
                Next k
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

    If Not parts Then PaintGaps ws, lastC
    SpeedOff
    DrawSheet = True
End Function

' 区分けの見出し行（行全体を淡い色、濃い灰色の太字）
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
    Dim e As Long, i As Long, k As Long, d As Long, c As Long, r As Long, lastR As Long
    Dim secGap As Long, secP As Long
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
    ws.Cells(G_H1, 1).Value = "設備 / 件名"
    ws.Cells(G_H2, 1).Value = "（1列＝1日）"
    ws.Cells(G_H2, 1).Font.Size = 8

    '--- 行（ラインごとの見出し → 設備、■件名 の見出し → 件名）---
    r = LayoutEquipRows(ws, G_ROW0)
    secGap = 0
    If r > G_ROW0 Then
        secGap = r                ' 設備と件名の間は1行あける
        r = r + 1
    End If
    secP = r
    r = r + 1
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

    '--- 区分けの見出し行 ---
    PaintHeads ws, lastC
    SectionHead ws, secP, lastC, "■ 件名（" & pRow.Count & "）", CLR_P_HEAD

    '--- 停止期間（その日に少しでもかかれば斜線＋「停止」。予約があればその上に描く）---
    For k = 1 To gNSt
        For d = 0 To days - 1
            ds = s0 + d * 24
            If SlotFloor(gStS(k)) < ds + 24 And SlotCeil(gStEd(k)) > ds Then
                For e = 1 To gNE
                    If StopUses(k, e) Then
                        With ws.Cells(gERow(e), G_COL0 + d)
                            .Interior.Color = RGB(217, 217, 217)
                            .Interior.Pattern = xlPatternLightUp
                            .Interior.PatternColor = RGB(128, 128, 128)
                            .Value = "停止"
                        End With
                    End If
                Next e
            End If
        Next d
    Next k

    ReDim hit(1 To MaxL(gN, 1))
    For d = 0 To days - 1
        ds = s0 + d * 24
        de = ds + 24
        c = G_COL0 + d

        '--- 設備の行：その日にその設備を使う予約の件名 ---
        For e = 1 To gNE
            nh = 0
            For i = 1 To gN
                If gS(i) >= 0 And gS(i) < de And gE(i) > ds Then
                    If Uses(i, e) Then
                        nh = nh + 1
                        hit(nh) = i
                    End If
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
                ' 同じ設備で時間が重なっていないか（完了どうしは除く）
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
                            If StopUses(b, e) And StopOverlap(hit(a), b) Then clash = True
                        Next b
                    End If
                Next a
                ' その日の予約がすべて完了なら灰色
                allDone = True
                For a = 1 To nh
                    If Not IsDone(hit(a)) Then allDone = False
                Next a
                With ws.Cells(gERow(e), c)
                    .Value = txt
                    .Interior.Pattern = xlSolid
                    If allDone Then .Interior.Color = CLR_DONE Else .Interior.Color = BarColor(hit(1))
                    If clash Then
                        .Interior.Color = RGB(255, 0, 0)
                        .Font.Color = RGB(255, 255, 255)
                        .Font.Bold = True
                        If .Value = "" Then .Value = "重複!"
                    End If
                End With
            End If
        Next e

        '--- 件名の行：その日の工程・内容 ---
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

    PaintGaps ws, lastC
    If secGap > 0 Then GapRow ws, secGap, lastC
    SpeedOff
    DrawMonth = True
End Function

' 件名の行の B 列：予約の全件数・未完の件数と、未完の中で一番早い納期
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

' 完了した予約か（完了の列が空欄でなければ完了）
Private Function IsDone(ByVal i As Long) As Boolean
    IsDone = (NzStr(gV(i, C_DONE)) <> "")
End Function

' 区分（「改造 」のように後ろに空白。空欄なら何もなし）
Private Function KindPrefix(ByVal i As Long) As String
    If NzStr(gV(i, C_KIND)) <> "" Then KindPrefix = NzStr(gV(i, C_KIND)) & " "
End Function

Private Function DonePrefix(ByVal i As Long) As String
    If IsDone(i) Then DonePrefix = "済 "
End Function

' 帯の色（完了なら灰色）
Private Function BarColor(ByVal i As Long) As Long
    If IsDone(i) Then BarColor = CLR_DONE Else BarColor = TargetColor(i)
End Function

' 予約 i の色：区分に色があればその色。なければ 設備なら設備の色 → ラインの色、ラインならラインの色。
'   どれもなければ行ごとの自動の色
Private Function TargetColor(ByVal i As Long) As Long
    TargetColor = -1
    If gK(i) > 0 Then TargetColor = gKColor(gK(i))
    If TargetColor >= 0 Then Exit Function
    If gTE(i) > 0 Then
        TargetColor = gEColor(gTE(i))
        If TargetColor < 0 And gELine(gTE(i)) > 0 Then TargetColor = gLColor(gELine(gTE(i)))
    ElseIf gTL(i) > 0 Then
        TargetColor = gLColor(gTL(i))
    End If
    If TargetColor < 0 Then TargetColor = RowColor(i)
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
'   対象：予定の納期・開始（開始は時刻も）、設定の休日一覧・停止期間、ガント系の表示開始日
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
        If c.Column = HOL_COL And c.Row >= S_ROW0 And c.Row < S_ROW0 + S_HOLROWS Then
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
    hs = HourOf(ws.Range(W_START).Value, 8)
    he = HourOf(ws.Range(W_END).Value, 17)
    If he > 24 Then he = 24
    If hs < 0 Or he <= hs Or allHours Then
        hs = 0
        he = 24
    End If
    Set hol = CreateObject("Scripting.Dictionary")
    v = ws.Range(ws.Cells(S_ROW0, HOL_COL), ws.Cells(S_ROW0 + S_HOLROWS - 1, HOL_COL)).Value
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
' 設定と予定を読む
'==========================================================
Private Function LoadSettings(Optional ByVal extra As Variant) As Boolean
    Dim ws As Worksheet, v As Variant, i As Long, nm As String, ln As String, last As Long
    Dim hs As Long, he As Long, wkEnd As Boolean, hol As Object, lIdx As Object, eIdx As Object, kIdx As Object
    Dim minD As Double, maxD As Double, x As Double, dd As Long, hr As Long, d As Date

    gErr = ""
    Set ws = ThisWorkbook.Worksheets(SH_SET)

    '--- ライン（A = ライン名、B = メモ、C = 色）---
    v = ws.Range(ws.Cells(S_ROW0, L_COL0), ws.Cells(S_ROW0 + S_ROWS - 1, L_COL0)).Value
    Set lIdx = CreateObject("Scripting.Dictionary")
    gNL = 0
    ReDim gLName(1 To S_ROWS)
    ReDim gLColor(1 To S_ROWS)
    ReDim gLNE(1 To S_ROWS)
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If Not lIdx.Exists(nm) Then
                gNL = gNL + 1
                gLName(gNL) = nm
                gLColor(gNL) = CellFill(ws.Cells(S_ROW0 + i - 1, L_COL0 + 2))
                lIdx(nm) = gNL
            End If
        End If
    Next i

    '--- 設備（E = 設備名、F = ライン、G = メモ、H = 色）---
    v = ws.Range(ws.Cells(S_ROW0, E_COL0), ws.Cells(S_ROW0 + S_ROWS - 1, E_COL0 + 1)).Value
    Set eIdx = CreateObject("Scripting.Dictionary")
    gNE = 0
    ReDim gEName(1 To S_ROWS)
    ReDim gELine(1 To S_ROWS)
    ReDim gEColor(1 To S_ROWS)
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If lIdx.Exists(nm) Then
                gErr = "設定シート：「" & nm & "」がライン名にも設備名にもあります。別の名前にしてください。"
                Exit Function
            End If
            If Not eIdx.Exists(nm) Then
                ln = NzStr(v(i, 2))
                gNE = gNE + 1
                gEName(gNE) = nm
                If ln = "" Then
                    gELine(gNE) = 0
                ElseIf lIdx.Exists(ln) Then
                    gELine(gNE) = lIdx(ln)
                    gLNE(gELine(gNE)) = gLNE(gELine(gNE)) + 1
                Else
                    gErr = "設定シート：設備「" & nm & "」のライン「" & ln & "」がライン表にありません。"
                    Exit Function
                End If
                gEColor(gNE) = CellFill(ws.Cells(S_ROW0 + i - 1, E_COL0 + 3))
                eIdx(nm) = gNE
            End If
        End If
    Next i

    '--- 区分（U = 区分名、V = 色）---
    v = ws.Range(ws.Cells(S_ROW0, K_COL0), ws.Cells(S_ROW0 + S_ROWS - 1, K_COL0)).Value
    Set kIdx = CreateObject("Scripting.Dictionary")
    gNK = 0
    ReDim gKName(1 To S_ROWS)
    ReDim gKColor(1 To S_ROWS)
    For i = 1 To S_ROWS
        nm = NzStr(v(i, 1))
        If nm <> "" Then
            If Not kIdx.Exists(nm) Then
                gNK = gNK + 1
                gKName(gNK) = nm
                gKColor(gNK) = CellFill(ws.Cells(S_ROW0 + i - 1, K_COL0 + 1))
                kIdx(nm) = gNK
            End If
        End If
    Next i

    '--- 停止期間（O = 対象、P = 開始、Q = 終了、R = 理由）---
    v = ws.Range(ws.Cells(S_ROW0, ST_COL0), ws.Cells(S_ROW0 + ST_ROWS - 1, ST_COL0 + 3)).Value
    gNSt = 0
    ReDim gStTL(1 To ST_ROWS)
    ReDim gStTE(1 To ST_ROWS)
    ReDim gStS(1 To ST_ROWS)
    ReDim gStEd(1 To ST_ROWS)
    ReDim gStWhy(1 To ST_ROWS)
    ReDim gStMsg(1 To ST_ROWS)
    For i = 1 To ST_ROWS
        nm = NzStr(v(i, 1))
        If nm = "" And NzStr(v(i, 2)) = "" And NzStr(v(i, 3)) = "" Then
            ' 空の行
        ElseIf nm = "" Then
            gStMsg(i) = "対象が空欄"
        ElseIf Not lIdx.Exists(nm) And Not eIdx.Exists(nm) Then
            gStMsg(i) = "対象が未登録"
        ElseIf Not IsDateV(v(i, 2)) Or Not IsDateV(v(i, 3)) Then
            gStMsg(i) = "開始・終了を日時で"
        ElseIf CDbl(CDate(v(i, 3))) <= CDbl(CDate(v(i, 2))) Then
            gStMsg(i) = "終了が開始より前"
        Else
            gNSt = gNSt + 1
            If lIdx.Exists(nm) Then gStTL(gNSt) = lIdx(nm) Else gStTE(gNSt) = eIdx(nm)
            gStS(gNSt) = CDbl(CDate(v(i, 2)))
            gStEd(gNSt) = CDbl(CDate(v(i, 3)))
            gStWhy(gNSt) = NzStr(v(i, 4))
        End If
    Next i

    '--- 稼働時間・休日 ---
    hs = HourOf(ws.Range(W_START).Value, 8)
    he = HourOf(ws.Range(W_END).Value, 17)
    If he > 24 Then he = 24
    If hs < 0 Or he <= hs Then
        gErr = "設定シートの始業・終業を確認してください（始業 < 終業）。"
        Exit Function
    End If
    wkEnd = (NzStr(ws.Range(W_WEEKEND).Value) <> "×")
    Set hol = CreateObject("Scripting.Dictionary")
    v = ws.Range(ws.Cells(S_ROW0, HOL_COL), ws.Cells(S_ROW0 + S_HOLROWS - 1, HOL_COL)).Value
    For i = 1 To S_HOLROWS
        If IsDateV(v(i, 1)) Then hol(CLng(Int(CDbl(CDate(v(i, 1)))))) = True
    Next i

    '--- 予定 ---
    Set ws = ThisWorkbook.Worksheets(SH_RSV)
    last = LastDataRow(ws)
    gN = last - R_ROW0 + 1
    If gN < 0 Then gN = 0
    If gN > 0 Then gV = ws.Range(ws.Cells(R_ROW0, 1), ws.Cells(last, N_COLS)).Value

    '--- 各行を数値にする ---
    If gN > 0 Then
        ReDim gTL(1 To gN)
        ReDim gTE(1 To gN)
        ReDim gTBad(1 To gN)
        ReDim gK(1 To gN)
        ReDim gH(1 To gN)
        ReDim gSd(1 To gN)
        ReDim gEd(1 To gN)
        ReDim gS(1 To gN)
        ReDim gE(1 To gN)
        For i = 1 To gN
            nm = NzStr(gV(i, C_TGT))
            If nm = "" Then
                ' 空欄
            ElseIf lIdx.Exists(nm) Then
                gTL(i) = lIdx(nm)
            ElseIf eIdx.Exists(nm) Then
                gTE(i) = eIdx(nm)
            Else
                gTBad(i) = True
            End If
            nm = NzStr(gV(i, C_KIND))
            If nm = "" Then
                gK(i) = 0
            ElseIf kIdx.Exists(nm) Then
                gK(i) = kIdx(nm)
            Else
                gK(i) = -1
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
    For Each c In Array(C_KIND, C_PART, C_PROC, C_TGT, C_HOURS, C_DUE, C_START)
        r = ws.Cells(ws.Rows.Count, CLng(c)).End(xlUp).Row
        If r > m Then m = r
    Next c
    LastDataRow = m
End Function

Private Function RowBlank(ByVal i As Long) As Boolean
    RowBlank = (NzStr(gV(i, C_KIND)) = "" And NzStr(gV(i, C_PART)) = "" And NzStr(gV(i, C_TGT)) = "" And _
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
        MsgBox msg, icon, "試作日程 金属加工"
    End If
End Sub
