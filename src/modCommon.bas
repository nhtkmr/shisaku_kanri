Attribute VB_Name = "modCommon"
Option Explicit
'==========================================================
' 共通定義（シート名・列番号・状態値）とユーティリティ
'==========================================================

' ---- シート名 ----
Public Const SH_MENU As String = "メニュー"
Public Const SH_REQ As String = "依頼一覧"
Public Const SH_RES As String = "割付結果"
Public Const SH_GANTT As String = "ガント"
Public Const SH_CHK As String = "競合チェック"
Public Const SH_QRY As String = "空き検索"
Public Const SH_FURN As String = "炉マスタ"
Public Const SH_JIG As String = "治具マスタ"
Public Const SH_CAL As String = "カレンダー"
Public Const SH_TPL As String = "工程テンプレ"

' ---- 依頼一覧の列 ----
Public Const RQ_ID As Long = 1
Public Const RQ_DATE As Long = 2
Public Const RQ_USER As Long = 3
Public Const RQ_PART As Long = 4
Public Const RQ_TPL As Long = 5
Public Const RQ_QTY As Long = 6
Public Const RQ_START As Long = 7
Public Const RQ_DUE As Long = 8
Public Const RQ_PRI As Long = 9
Public Const RQ_STATE As Long = 10
Public Const RQ_FINISH As Long = 11
Public Const RQ_JUDGE As Long = 12
Public Const RQ_NOTE As Long = 13
Public Const RQ_COLS As Long = 13

' ---- 割付結果の列 ----
Public Const RS_REQ As Long = 1
Public Const RS_PART As Long = 2
Public Const RS_STEP As Long = 3
Public Const RS_NAME As Long = 4
Public Const RS_KIND As Long = 5
Public Const RS_FURN As Long = 6
Public Const RS_JIG As Long = 7
Public Const RS_START As Long = 8
Public Const RS_END As Long = 9
Public Const RS_REL As Long = 10
Public Const RS_LOCK As Long = 11
Public Const RS_CHK As Long = 12
Public Const RS_COLS As Long = 12
' 内部用（シートには書かない）
Public Const RS_FIDX As Long = 13
Public Const RS_S As Long = 14
Public Const RS_RELS As Long = 15
Public Const RS_ALL As Long = 15

' ---- 状態 ----
Public Const ST_UNASSIGNED As String = "未割付"
Public Const ST_TENTATIVE As String = "仮"
Public Const ST_FIXED As String = "確定"
Public Const ST_DONE As String = "完了"
Public Const ST_HOLD As String = "保留"

Public Const KIND_HEAT As String = "熱処理"
Public Const KIND_WORK As String = "作業"
Public Const LOCK_MARK As String = "○"

Public Const DT_FMT As String = "yyyy/mm/dd hh:mm"

' 自動実行（ビルド・テスト）時にメッセージを出さないためのフラグ
Public gQuiet As Boolean

Public Sub SetQuiet(ByVal q As Boolean)
    gQuiet = q
End Sub

Public Sub Notify(ByVal msg As String, Optional ByVal style As VbMsgBoxStyle = vbInformation)
    If gQuiet Then
        Debug.Print msg
    Else
        MsgBox msg, style, "試作日程管理"
    End If
End Sub

' はい/いいえ の確認。自動実行時は quietAnswer を返す
Public Function Ask(ByVal msg As String, Optional ByVal quietAnswer As Boolean = True) As Boolean
    If gQuiet Then
        Ask = quietAnswer
    Else
        Ask = (MsgBox(msg, vbYesNo + vbQuestion, "試作日程管理") = vbYes)
    End If
End Function

Public Function Sh(ByVal name As String) As Worksheet
    Set Sh = ThisWorkbook.Worksheets(name)
End Function

Public Function LastRow(ByVal ws As Worksheet, Optional ByVal col As Long = 1) As Long
    LastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' 2行目以降を2次元配列で返す。行数は n に入る（0 のとき Empty）
Public Function ReadTable(ByVal ws As Worksheet, ByVal nCols As Long, ByRef n As Long) As Variant
    Dim lr As Long
    lr = LastRow(ws, 1)
    n = lr - 1
    If n <= 0 Then
        n = 0
        ReadTable = Empty
        Exit Function
    End If
    ReadTable = ws.Range(ws.Cells(2, 1), ws.Cells(lr, nCols)).Value
End Function

Public Function NzStr(ByVal v As Variant) As String
    If IsError(v) Then
        NzStr = ""
    ElseIf IsEmpty(v) Or IsNull(v) Then
        NzStr = ""
    Else
        NzStr = Trim$(CStr(v))
    End If
End Function

Public Function NzNum(ByVal v As Variant, Optional ByVal def As Double = 0) As Double
    If IsError(v) Then
        NzNum = def
    ElseIf IsNumeric(v) And Not IsEmpty(v) Then
        NzNum = CDbl(v)
    Else
        NzNum = def
    End If
End Function

Public Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function

Public Function MinL(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinL = a Else MinL = b
End Function

Public Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1 ' TextCompare
    Set NewDict = d
End Function

Public Sub EnsureFolder(ByVal p As String)
    If Dir(p, vbDirectory) = "" Then MkDir p
End Sub

Public Sub SpeedOn()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
End Sub

Public Sub SpeedOff()
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub

' 依頼ごとの色（ガント用）
Public Function ReqColor(ByVal i As Long) As Long
    Dim p As Variant
    p = Array(RGB(91, 155, 213), RGB(237, 125, 49), RGB(112, 173, 71), RGB(255, 192, 0), _
              RGB(158, 72, 14), RGB(68, 114, 196), RGB(165, 105, 189), RGB(38, 166, 154), _
              RGB(214, 96, 132), RGB(127, 127, 127), RGB(99, 99, 199), RGB(166, 166, 0))
    ReqColor = p(i Mod (UBound(p) + 1))
End Function

' 色を白に近づける（ratio: 0=元の色, 1=白）
Public Function Lighten(ByVal c As Long, ByVal ratio As Double) As Long
    Dim r As Long, g As Long, b As Long
    r = c Mod 256: g = (c \ 256) Mod 256: b = (c \ 65536) Mod 256
    r = r + (255 - r) * ratio: g = g + (255 - g) * ratio: b = b + (255 - b) * ratio
    Lighten = RGB(r, g, b)
End Function

' 共有フォルダで他の人が開いている場合の案内
Public Sub OnOpenCheck()
    If ThisWorkbook.ReadOnly Then
        MsgBox "このファイルは他の人が編集中のため、読み取り専用で開いています。" & vbCrLf & _
               "閲覧だけなら「出力」フォルダの 最新_試作日程.xlsx を開いてください。", vbInformation, "試作日程管理"
    End If
End Sub
