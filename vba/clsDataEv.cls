VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsDataEv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Evenimentele calendarului: casutele de data (dublu click / F4), zilele si butoanele ferestrei Calendar (modCalendar)

Public WithEvents tb As MSForms.TextBox
Attribute tb.VB_VarHelpID = -1
Public WithEvents lb As MSForms.Label
Attribute lb.VB_VarHelpID = -1
Public WithEvents bt As MSForms.CommandButton
Attribute bt.VB_VarHelpID = -1

Private Sub tb_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True
    CalOpen tb.Name
End Sub

Private Sub tb_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 115 Then
        KeyCode = 0
        CalOpen tb.Name
    End If
End Sub

Private Sub lb_Click()
    CalPick lb.Tag
End Sub

Private Sub bt_Click()
    CalNav bt.Tag
End Sub
