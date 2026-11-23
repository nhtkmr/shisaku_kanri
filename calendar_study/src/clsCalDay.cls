VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCalDay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'==========================================================
' カレンダーの日付ボタン1個（クリック・ダブルクリックをフォームに伝える）
'==========================================================

Public WithEvents Btn As MSForms.CommandButton
Public Owner As Object
Public Idx As Long

Private Sub Btn_Click()
    If Not Owner Is Nothing Then Owner.DayClicked Idx
End Sub

Private Sub Btn_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Not Owner Is Nothing Then Owner.DayDblClicked Idx
End Sub
