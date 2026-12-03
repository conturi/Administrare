VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsSitEv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Evenimentele ferestrei Situatia soldurilor (modSituatie): butoanele, randurile grilei si casuta de data.
' Tag-ul controlului spune ce face: "D:A1" = detaliile randului Activ 1, "C:GO" = comanda Verifica etc.

Public WithEvents bt As MSForms.CommandButton
Attribute bt.VB_VarHelpID = -1
Public WithEvents lb As MSForms.Label
Attribute lb.VB_VarHelpID = -1
Public WithEvents tb As MSForms.TextBox
Attribute tb.VB_VarHelpID = -1

Private Sub bt_Click()
    SpClick bt.Tag
End Sub

Private Sub lb_Click()
    SpClick lb.Tag
End Sub

Private Sub tb_Change()
    SpTbChange tb.Name
End Sub
