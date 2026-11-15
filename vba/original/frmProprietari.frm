Attribute VB_Name = "frmProprietari"
Attribute VB_Base = "0{24C2D2EB-6083-4BF6-B888-700C0AEC2A48}{642515F4-7DEC-471F-878F-0264B0685A19}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
#If VBA7 Then
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetWindowLongA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function SetWindowLongA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare PtrSafe Function DrawMenuBar Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#Else
Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function GetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function DrawMenuBar Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#End If
Private wndSet As Boolean
Private inRs As Boolean
Private rsW0 As Double
Private rsH0 As Double
Private rsDW As Double
Private rsDH As Double

' ============================================================
'  Registru proprietari - asociatii, blocuri, scari, apartamente
'  Controalele se creeaza din cod, la deschiderea formularului.
' ============================================================

Private Const SH_A As String = "ASOCIATII"
Private Const SH_P As String = "APARTAMENTE"
Private Const MAXN As Long = 3000
Private Const SH_B As String = "BLOCURI"
Private Const SH_S As String = "STRUCTURA"
Private Const SH_I As String = "IBANURI"
Private Const SH_M As String = "CONTOARE"
Private Const SH_O As String = "APOMETRE"
Private Const SH_FZ As String = "FURNIZORI"
Private Const SH_FA As String = "FACTURI"
Private Const SH_PL As String = "PLATI"
Private Const SH_MJ As String = "MAJORARI"
Private Const SH_RP As String = "REPART"
Private Const SH_CT As String = "CITIRI"

Private reg As Collection
Private busy As Boolean

Private asId() As Long
Private asN As Long
Private apRow() As Long
Private apN As Long
Private curAp As Long
Private curAs As Long
Private lstAsRow() As Long
Private stRw() As Long
Private hdN As Long
Private curIb As Long
Private curMc As Long
Private curAo As Long
Private ncFa As Collection
Private curFa As Long
Private curPl As Long
Private curFz As Long
Private faAid As Long
Private faRw() As Long
Private plRw() As Long
Private fzRw() As Long
Private rpCat() As String
Private rpN As Long
Private frFz As MSForms.Frame
Private frPl As MSForms.Frame
Private frRp As MSForms.Frame
Private Const SH_IN As String = "INCASARI"
Private Const SH_LG As String = "INTRETINERE"
Private Const SH_MD As String = "MODIFICARI_LISTE"
Private Const SH_SE As String = "SETARI"
Private WithEvents btnTab1 As MSForms.CommandButton
Private WithEvents btnTab2 As MSForms.CommandButton
Private WithEvents btnTab3 As MSForms.CommandButton
Private WithEvents btnTab4 As MSForms.CommandButton
Private WithEvents btnTab5 As MSForms.CommandButton
Private WithEvents btnTab6 As MSForms.CommandButton
Private WithEvents btnTab7 As MSForms.CommandButton
Private WithEvents cboAvLuna As MSForms.ComboBox
Private WithEvents btnAvRep As MSForms.CommandButton
Private WithEvents btnAvView As MSForms.CommandButton
Private WithEvents btnAvOut As MSForms.CommandButton
Private WithEvents btnAvS1 As MSForms.CommandButton
Private WithEvents btnAvS2 As MSForms.CommandButton
Private WithEvents btnAvS3 As MSForms.CommandButton
Private WithEvents btnAvS4 As MSForms.CommandButton
Private WithEvents btnAvS5 As MSForms.CommandButton
Private WithEvents btnMlSave As MSForms.CommandButton
Private WithEvents btnMlList As MSForms.CommandButton
Private WithEvents btnMlTst As MSForms.CommandButton
Private WithEvents btnMlSnd As MSForms.CommandButton
Private frMl As Object
Private mlI() As Long
Private mlSum() As Double
Private mlN As Long
Private mlTip As Long
Private mlD As Date
Private mlPv As Variant
Private mlRws() As Long
Private mlM As Long
Private mlRest() As Double
Private mlPen() As Double
Private mlExp As String
Private Const SH_ML As String = "TRIMITERI_EMAIL"
Private WithEvents cboMjFond As MSForms.ComboBox
Private WithEvents cboMjDom As MSForms.ComboBox
Private WithEvents btnMjSave As MSForms.CommandButton
Private WithEvents btnMjCan As MSForms.CommandButton
Private WithEvents btnMjRoom As MSForms.CommandButton
Private WithEvents btnMjRep As MSForms.CommandButton
Private frMj As Object
Private frCt As Object
Private mjScK() As String
Private mjLstRw() As Long
Private frAv As Object
Private avSub As Long
Private noPrev As Boolean
Private avRw() As Long
Private WithEvents btnDcJur As MSForms.CommandButton
Private WithEvents btnDcCrea As MSForms.CommandButton
Private WithEvents btnDcAdev As MSForms.CommandButton
Private WithEvents btnDcSem As MSForms.CommandButton
Private WithEvents btnDcTer As MSForms.CommandButton
Private WithEvents btnDcBug As MSForms.CommandButton
Private WithEvents btnDcInv As MSForms.CommandButton
Private WithEvents btnDcPred As MSForms.CommandButton
Private WithEvents btnDcExc As MSForms.CommandButton
Private WithEvents btnRcAdd As MSForms.CommandButton
Private WithEvents btnRcDel As MSForms.CommandButton
Private docTab As Boolean
Private WithEvents btnFaCl As MSForms.CommandButton
Private WithEvents btnClSetG As MSForms.CommandButton
Private WithEvents btnClClrG As MSForms.CommandButton
Private WithEvents btnClAll As MSForms.CommandButton
Private WithEvents btnClNone As MSForms.CommandButton
Private WithEvents btnClClose As MSForms.CommandButton
Private frCl As MSForms.Frame
Private lstCl As MSForms.ListBox
Private clK() As String
Private clH() As String
Private clG() As String
Private clV() As Long
Private clN As Long
Private clNv As Long
Private WithEvents lstInAp As MSForms.ListBox
Private lstInPl As MSForms.ListBox
Private WithEvents btnInAdd As MSForms.CommandButton
Private WithEvents btnInDel As MSForms.CommandButton
Private WithEvents btnInRap As MSForms.CommandButton
Private inK() As String
Private inN As Long
Private inCur As Long
Private inPlRw() As Long
Private WithEvents btnInTip As MSForms.CommandButton
Private WithEvents btnInDsp As MSForms.CommandButton
Private WithEvents btnInReg As MSForms.CommandButton
Private frCh As MSForms.Frame
Private WithEvents lstChDat As MSForms.ListBox
Private WithEvents txtChSuma As MSForms.TextBox
Private WithEvents txtChPrim As MSForms.TextBox
Private WithEvents btnChOk As MSForms.CommandButton
Private WithEvents btnChBack As MSForms.CommandButton
Private WithEvents btnChAll As MSForms.CommandButton
Private WithEvents btnChNone As MSForms.CommandButton
Private chTyp() As String
Private chDue() As Double
Private chDsc() As String
Private chLbl() As String
Private chN As Long
Private chCur As Long
Private chMT() As String
Private chMU() As Double
Private chNM As Long
Private chPrev() As Boolean
Private WithEvents btnDpAdd As MSForms.CommandButton
Private WithEvents btnDpAn As MSForms.CommandButton
Private WithEvents btnDpTip As MSForms.CommandButton
Private WithEvents btnDpClose As MSForms.CommandButton
Private WithEvents cboDpTip As MSForms.ComboBox
Private WithEvents cboDpFa As MSForms.ComboBox
Private cboDpFond As MSForms.ComboBox
Private WithEvents cboDpPers As MSForms.ComboBox
Private cboDpCal As MSForms.ComboBox
Private dpPr() As Long
Private cxN As Long
Private cxNm(1 To 120) As String
Private cxL(1 To 120) As Single
Private asMode As Long
Private inTabs As Boolean
Private frRg As MSForms.Frame
Private pnMd As MSForms.Frame
Private pnPv As MSForms.Frame
Private pnCo As MSForms.Frame
Private pnNt As MSForms.Frame
Private WithEvents btnDcCond As MSForms.CommandButton
Private WithEvents btnRgBack As MSForms.CommandButton
Private WithEvents btnRgN1 As MSForms.CommandButton
Private WithEvents btnRgN2 As MSForms.CommandButton
Private WithEvents btnRgN3 As MSForms.CommandButton
Private WithEvents btnRgN4 As MSForms.CommandButton
Private WithEvents btnRgSalv As MSForms.CommandButton
Private WithEvents btnMdNew As MSForms.CommandButton
Private WithEvents btnMdDel As MSForms.CommandButton
Private WithEvents btnPvNew As MSForms.CommandButton
Private WithEvents btnPvDel As MSForms.CommandButton
Private WithEvents btnCoNew As MSForms.CommandButton
Private WithEvents btnCoDel As MSForms.CommandButton
Private WithEvents lstMd As MSForms.ListBox
Private WithEvents lstPv As MSForms.ListBox
Private WithEvents lstCo As MSForms.ListBox
Private WithEvents cboNtF As MSForms.ComboBox
Private rgSub As Long
Private mdRw(0 To 300) As Long
Private pvRw(0 To 300) As Long
Private coRw(0 To 300) As Long
Private mdSel As Long
Private pvSel As Long
Private coSel As Long
Private tabSt(0 To 3) As Boolean
Private WithEvents btnStSalv As MSForms.CommandButton
Private WithEvents btnAsMod As MSForms.CommandButton
Private dpPv As Variant
Private lstDp As MSForms.ListBox
Private frDp As MSForms.Frame
Private ncIn As Collection
Private WithEvents btnInDoc As MSForms.CommandButton
Private WithEvents btnDcFisa As MSForms.CommandButton
Private WithEvents btnDcNot As MSForms.CommandButton
Private WithEvents btnDcNotAll As MSForms.CommandButton
Private WithEvents btnDcSold As MSForms.CommandButton
Private WithEvents btnDcRap As MSForms.CommandButton
Private WithEvents btnDcCen As MSForms.CommandButton
Private WithEvents btnDcPen As MSForms.CommandButton
Private WithEvents btnRpOrar As MSForms.CommandButton
Private WithEvents btnDcReg As MSForms.CommandButton
Private WithEvents btnDcClose As MSForms.CommandButton
Private frDc As MSForms.Frame
Private frCs As MSForms.Frame
Private frRr As MSForms.Frame
Private WithEvents btnRrGo As MSForms.CommandButton
Private WithEvents txtInCauta As MSForms.TextBox
Private WithEvents btnInCaNxt As MSForms.CommandButton
Private inHit() As Long
Private inHitN As Long
Private inHitK As Long
Private WithEvents btnFzAnaf As MSForms.CommandButton
Private WithEvents btnFaCui As MSForms.CommandButton
Private fzAnafD As Date
Private WithEvents btnCsClose As MSForms.CommandButton
Private WithEvents btnSub1 As MSForms.CommandButton
Private WithEvents btnSub2 As MSForms.CommandButton
Private WithEvents btnSub3 As MSForms.CommandButton
Private WithEvents btnSub4 As MSForms.CommandButton
Private WithEvents btnSub5 As MSForms.CommandButton
Private WithEvents btnSub6 As MSForms.CommandButton
Private WithEvents btnSub7 As MSForms.CommandButton
Private frFp As MSForms.Frame
Private fraFpA As MSForms.Frame
Private fraFpB As MSForms.Frame
Private WithEvents cboFpFz As MSForms.ComboBox
Private WithEvents chkFpAll As MSForms.CheckBox
Private WithEvents lstFp As MSForms.ListBox
Private lstFpL As MSForms.ListBox
Private WithEvents btnFpMode As MSForms.CommandButton
Private WithEvents btnFpClose As MSForms.CommandButton
Private WithEvents btnFpAll As MSForms.CommandButton
Private WithEvents btnFpNone As MSForms.CommandButton
Private WithEvents btnFpDue As MSForms.CommandButton
Private WithEvents btnFpPay As MSForms.CommandButton
Private WithEvents btnFpDelPl As MSForms.CommandButton
Private WithEvents btnFpFisa As MSForms.CommandButton
Private WithEvents btnFpFisaAll As MSForms.CommandButton
Private fpMode As Long
Private fpN As Long
Private fpLn As Long
Private fpRw() As Long
Private fpSo() As Double
Private fpFz() As String
Private fpSc() As Date
Private fpLt() As Long
Private fpLr() As Long
Private acSub As Long
Private WithEvents cboFmt As MSForms.ComboBox
Private WithEvents cboFmt2 As MSForms.ComboBox
Private rgBal As Double
Private gCasa As Double
Private gBanca As Double
Private gFr As Double
Private gFrep As Double
Private gFpen As Double
Private gSs As Double
Private gDeb As Double
Private gPenC As Double
Private gAsOf As Date
Private WithEvents btnDcAp As MSForms.CommandButton
Private WithEvents btnOpChk As MSForms.CommandButton
Private WithEvents btnOpLock As MSForms.CommandButton
Private gF1 As Double
Private gF2 As Double
Private dpRw() As Long
Private dpFa() As Long
Private rgN As Long
Private rgC() As Boolean
Private rgT() As Boolean
Private gAlert As String
Private rgD() As Date
Private rgDoc() As String
Private rgEx() As String
Private rgIn() As Double
Private rgOut() As Double
Private Const SH_CH As String = "CHITANTE"
Private Const SH_DP As String = "DISPOZITII"
Private WithEvents btnSub8 As MSForms.CommandButton
Private WithEvents btnFaRp As MSForms.CommandButton
Private WithEvents btnFaCh As MSForms.CommandButton
Private WithEvents btnFaCt As MSForms.CommandButton
Private WithEvents btnFaIm As MSForms.CommandButton
Private WithEvents lstMcZ As MSForms.ListBox
Private zPrevAll As Boolean
Private cwAR() As Double
Private cwAC() As Double
Private cwAG() As Double
Private cRdR() As Double
Private cRdC() As Double
Private cTip() As Long
Private cSU() As Double
Private cPDeb As Double
Private cPCol As Double
Private cHeatGap As Double
Private WithEvents btnFaAdd As MSForms.CommandButton
Private WithEvents btnFaUpd As MSForms.CommandButton
Private WithEvents btnFaDel As MSForms.CommandButton
Private WithEvents btnFpFix As MSForms.CommandButton
Private WithEvents cboPlFact As MSForms.ComboBox
Private WithEvents chkPlAll As MSForms.CheckBox
Private plFaRw() As Long
Private WithEvents btnFzAdd As MSForms.CommandButton
Private WithEvents btnFzUpd As MSForms.CommandButton
Private WithEvents btnFzDel As MSForms.CommandButton
Private WithEvents btnFzRap As MSForms.CommandButton
Private WithEvents btnFzClose As MSForms.CommandButton
Private WithEvents btnPlAdd As MSForms.CommandButton
Private WithEvents btnPlUpd As MSForms.CommandButton
Private WithEvents btnPlDel As MSForms.CommandButton
Private WithEvents btnPlTot As MSForms.CommandButton
Private WithEvents btnPlClose As MSForms.CommandButton
Private WithEvents btnRpSet As MSForms.CommandButton
Private WithEvents btnRpReset As MSForms.CommandButton
Private WithEvents btnRpClose As MSForms.CommandButton
Private WithEvents cboFaLuna As MSForms.ComboBox
Private WithEvents chkFaAll As MSForms.CheckBox
Private WithEvents cboFaFz As MSForms.ComboBox
Private WithEvents cboFaCat As MSForms.ComboBox
Private WithEvents lstFa As MSForms.ListBox
Private WithEvents lstFz As MSForms.ListBox
Private WithEvents lstPl As MSForms.ListBox
Private WithEvents lstRp As MSForms.ListBox
Private fastDepth As Long
Private calcPrev As Long
Private ncSt As Collection
Private ncPr As Collection
Private aoRw() As Long
Private aoB As String
Private aoS As String
Private aoA As String
Private frAo As MSForms.Frame
Private mcRw() As Long
Private frMc As MSForms.Frame
Private ibAuto As String
Private ibRw() As Long
Private anafDate As Date
Private lstBlk As MSForms.ListBox
Private lstSt As MSForms.ListBox
Private blRw() As Long

Private WithEvents mp As MSForms.MultiPage
Private WithEvents txtAsF As MSForms.TextBox
Private WithEvents cboAs As MSForms.ComboBox
Private WithEvents txtCauta As MSForms.TextBox
Private WithEvents lstAp As MSForms.ListBox
Private WithEvents txtSup As MSForms.TextBox
Private WithEvents txtCnp As MSForms.TextBox
Private WithEvents chkMan As MSForms.CheckBox
Private WithEvents txtCotaM As MSForms.TextBox
Private WithEvents btnSalv As MSForms.CommandButton
Private WithEvents btnSterge As MSForms.CommandButton
Private WithEvents btnInchide As MSForms.CommandButton
Private WithEvents btnAsCui As MSForms.CommandButton
Private WithEvents btnAsNou As MSForms.CommandButton
Private WithEvents btnAsSalv As MSForms.CommandButton
Private WithEvents btnAsSterge As MSForms.CommandButton
Private WithEvents txtAsCauta As MSForms.TextBox
Private WithEvents lstAsoc As MSForms.ListBox
Private WithEvents btnBlAdd As MSForms.CommandButton
Private WithEvents btnBlDel As MSForms.CommandButton
Private WithEvents btnScAdd As MSForms.CommandButton
Private WithEvents btnScDel As MSForms.CommandButton
Private WithEvents btnGen As MSForms.CommandButton
Private frLp As MSForms.Frame
Private lpBusy As Boolean
Private WithEvents btnLpBack As MSForms.CommandButton
Private WithEvents btnUrm As MSForms.CommandButton
Private WithEvents btnSet As MSForms.CommandButton
Private WithEvents btnApo As MSForms.CommandButton
Private WithEvents btnAoAdd As MSForms.CommandButton
Private WithEvents btnAoUpd As MSForms.CommandButton
Private WithEvents btnAoDel As MSForms.CommandButton
Private WithEvents btnAoClose As MSForms.CommandButton
Private WithEvents btnAoCreate As MSForms.CommandButton
Private WithEvents btnAoCopy As MSForms.CommandButton
Private WithEvents btnAoRap As MSForms.CommandButton
Private WithEvents txtAoData As MSForms.TextBox
Private WithEvents cboAoTip As MSForms.ComboBox
Private WithEvents lstAo As MSForms.ListBox
Private WithEvents btnStA As MSForms.CommandButton
Private WithEvents btnStB As MSForms.CommandButton
Private ncBase As Collection
Private stView As Long
Private WithEvents btnMcAdd As MSForms.CommandButton
Private WithEvents btnMcUpd As MSForms.CommandButton
Private WithEvents btnMcDel As MSForms.CommandButton
Private WithEvents cboMcTip As MSForms.ComboBox
Private WithEvents lstMc As MSForms.ListBox
Private WithEvents btnCtSum As MSForms.CommandButton
Private WithEvents btnCasa As MSForms.CommandButton
Private WithEvents txtAsCui As MSForms.TextBox
Private WithEvents txtIban As MSForms.TextBox
Private WithEvents lstIb As MSForms.ListBox
Private WithEvents btnIbAdd As MSForms.CommandButton
Private WithEvents btnIbUpd As MSForms.CommandButton
Private WithEvents btnIbDel As MSForms.CommandButton
Private WithEvents cboStBloc As MSForms.ComboBox
Private Const SH_AN As String = "ANGAJATI"
Private Const SH_FU As String = "FUNCTII"
Private Const SH_PO As String = "PONTAJ"
Private Const SH_SB As String = "SARBATORI"
Private Const SH_SP As String = "STATPLATA"
Private Const SH_CO As String = "CONTRACTE"
Private Const SH_AD As String = "ADEVERINTE"
Private psSub As Long
Private peRw() As Long
Private peN As Long
Private curPe As Long
Private poRw() As Long
Private poN As Long
Private curPo As Long
Private pcRw() As Long
Private pcN As Long
Private curPc As Long
Private paRw() As Long
Private paN As Long
Private curPa As Long
Private WithEvents btnPs1 As MSForms.CommandButton
Private WithEvents btnPs2 As MSForms.CommandButton
Private WithEvents btnPs3 As MSForms.CommandButton
Private WithEvents btnPs4 As MSForms.CommandButton
Private WithEvents btnPs5 As MSForms.CommandButton
Private WithEvents btnPs6 As MSForms.CommandButton
Private WithEvents btnPeAdd As MSForms.CommandButton
Private WithEvents btnPeUpd As MSForms.CommandButton
Private WithEvents btnPeDel As MSForms.CommandButton
Private WithEvents lstPe As MSForms.ListBox
Private WithEvents btnPfSave As MSForms.CommandButton
Private WithEvents btnPfDel As MSForms.CommandButton
Private WithEvents btnPfDef As MSForms.CommandButton
Private WithEvents btnPfDoc As MSForms.CommandButton
Private WithEvents cboPfFn As MSForms.ComboBox
Private WithEvents cboPoLuna As MSForms.ComboBox
Private WithEvents btnPoGen As MSForms.CommandButton
Private WithEvents btnPoAp As MSForms.CommandButton
Private WithEvents btnPoTip As MSForms.CommandButton
Private WithEvents lstPo As MSForms.ListBox
Private WithEvents cboPsLuna As MSForms.ComboBox
Private WithEvents btnPsCalc As MSForms.CommandButton
Private WithEvents btnPsTip As MSForms.CommandButton
Private WithEvents btnPsFl As MSForms.CommandButton
Private WithEvents btnPsPrm As MSForms.CommandButton
Private WithEvents btnPsDef As MSForms.CommandButton
Private WithEvents cboPcAng As MSForms.ComboBox
Private WithEvents lstPc As MSForms.ListBox
Private WithEvents btnPcEmit As MSForms.CommandButton
Private WithEvents btnPcRe As MSForms.CommandButton
Private WithEvents btnPcFp As MSForms.CommandButton
Private WithEvents btnPcReg As MSForms.CommandButton
Private WithEvents btnPcInc As MSForms.CommandButton
Private WithEvents btnPcDel As MSForms.CommandButton
Private WithEvents btnPcMd As MSForms.CommandButton
Private WithEvents lstPa As MSForms.ListBox
Private WithEvents btnPaEmit As MSForms.CommandButton
Private WithEvents btnPaRe As MSForms.CommandButton
Private WithEvents btnPaAn As MSForms.CommandButton

' ------------------------------------------------------------
'  Initializare
' ------------------------------------------------------------

Private Sub UserForm_Initialize()
    fastDepth = 0
    calcPrev = 0
    inCur = -1
    EnsureFa
    Set reg = New Collection
    Me.Caption = "Registru proprietari - " & DbWb.Name
    Me.Width = 860
    Me.Height = 596
    busy = True
    BuildUi
    ReloadAsCombo "", 0
    ReloadAsList
    NewAsociatie
    NewAp
    busy = False
    If cboAs.ListCount > 0 Then
        If cboAs.ListIndex < 0 Then cboAs.ListIndex = 0
    End If
    If lstAsoc.ListCount > 0 Then
        lstAsoc.ListIndex = 0
        lstAsoc_Click
    End If
    OnAsChanged
    If apN > 0 Then
        mp.Value = 2
    ElseIf asN > 0 Then
        mp.Value = 1
    Else
        mp.Value = 0
    End If
    RefreshSteps
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then SaveData
    Set reg = Nothing
    If CloseMode = 0 Then QuitExcel
End Sub

Private Sub SaveData()
    On Error Resume Next
    If Not DbWb Is Nothing Then
        If Not DbWb.ReadOnly Then DbWb.Save
    End If
End Sub

Private Sub QuitExcel()
    On Error Resume Next
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!QuitNow"
End Sub

' ------------------------------------------------------------
'  Functii ajutatoare
' ------------------------------------------------------------

Private Function Ctl(ByVal nm As String) As Object
    Set Ctl = reg(nm)
End Function

Private Function Gt(ByVal nm As String) As String
    Gt = Trim$(CStr(Ctl(nm).Text))
End Function

Private Sub SetT(ByVal nm As String, ByVal v As String)
    Ctl(nm).Text = v
End Sub

Private Function WsA() As Worksheet
    Set WsA = DbWb.Worksheets(SH_A)
End Function

Private Function WsP() As Worksheet
    Set WsP = DbWb.Worksheets(SH_P)
End Function

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim r As Long
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If r < 1 Then r = 1
    LastRow = r
End Function

Private Function Norm(ByVal s As String) As String
    Dim f As Variant, t As Variant, i As Long
    f = Array(259, 226, 238, 537, 539, 351, 355, 258, 194, 206, 536, 538, 350, 354)
    t = Array("a", "a", "i", "s", "t", "s", "t", "a", "a", "i", "s", "t", "s", "t")
    s = LCase$(s)
    For i = 0 To UBound(f)
        s = Replace(s, ChrW(f(i)), t(i))
    Next i
    Norm = s
End Function

Private Function CellS(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim v As Variant
    v = ws.Cells(r, c).Value
    If IsError(v) Then
        CellS = ""
    ElseIf IsEmpty(v) Then
        CellS = ""
    Else
        CellS = Trim$(CStr(v))
    End If
End Function

Private Function CellD(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Double
    Dim v As Variant
    v = ws.Cells(r, c).Value
    CellD = 0
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then CellD = CDbl(v)
End Function

Private Function IsNum(ByVal s As String) As Boolean
    Dim i As Long, ch As String, dots As Long, digs As Long
    s = Replace(Trim$(s), ",", ".")
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "." Then
            dots = dots + 1
        ElseIf ch >= "0" And ch <= "9" Then
            digs = digs + 1
        Else
            Exit Function
        End If
    Next i
    IsNum = (dots <= 1 And digs > 0)
End Function

Private Function ToD(ByVal s As String) As Double
    ToD = Val(Replace(Trim$(s), ",", "."))
End Function

Private Function PadNum(ByVal s As String) As String
    Dim i As Long, d As String, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            d = d & ch
        Else
            Exit For
        End If
    Next i
    PadNum = Right$("000000" & d, 6) & Mid$(s, Len(d) + 1)
End Function

Private Function Blk(ByVal ws As Worksheet, ByVal n As Long) As Variant
    Blk = ws.Range(ws.Cells(1, 1), ws.Cells(n, 26)).Value
End Function

Private Function VS(ByRef v As Variant, ByVal r As Long, ByVal c As Long) As String
    Dim x As Variant
    x = v(r, c)
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    VS = Trim$(CStr(x))
End Function

Private Function VD(ByRef v As Variant, ByVal r As Long, ByVal c As Long) As Double
    Dim x As Variant
    x = v(r, c)
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    If IsNumeric(x) Then VD = CDbl(x)
End Function

Private Function SortKeyV(ByRef v As Variant, ByVal r As Long) As String
    SortKeyV = Norm(PadNum(VS(v, r, 3))) & "|" & Norm(PadNum(VS(v, r, 4))) & "|" & Norm(PadNum(VS(v, r, 5)))
End Function

Private Sub FastOn()
    If fastDepth = 0 Then
        calcPrev = Application.Calculation
        Application.ScreenUpdating = False
        Application.Calculation = xlCalculationManual
    End If
    fastDepth = fastDepth + 1
End Sub

Private Sub FastOff()
    If fastDepth > 0 Then fastDepth = fastDepth - 1
    If fastDepth = 0 Then FastReset
End Sub

Private Sub FastReset()
    fastDepth = 0
    If calcPrev <> 0 Then
        Application.Calculation = calcPrev
    Else
        Application.Calculation = xlCalculationAutomatic
    End If
    Application.ScreenUpdating = True
End Sub

Private Function SortKey(ByVal r As Long) As String
    Dim ws As Worksheet
    Set ws = WsP()
    SortKey = Norm(PadNum(CellS(ws, r, 3))) & "|" & Norm(PadNum(CellS(ws, r, 4))) & "|" & _
              Norm(PadNum(CellS(ws, r, 5)))
End Function

Private Sub Msg(ByVal s As String)
    Ctl("lblMsg").ForeColor = RGB(160, 0, 0)
    Ctl("lblMsg").Caption = s
End Sub

' ------------------------------------------------------------
'  Validari
' ------------------------------------------------------------

Private Function CnpOk(ByVal s As String) As Boolean
    Dim w As String, i As Long, tot As Long, ctrl As Long, mm As Long
    If Len(s) <> 13 Then Exit Function
    For i = 1 To 13
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    If Left$(s, 1) = "0" Then Exit Function
    mm = CLng(Mid$(s, 4, 2))
    If mm < 1 Or mm > 12 Then Exit Function
    w = "279146358279"
    For i = 1 To 12
        tot = tot + CLng(Mid$(s, i, 1)) * CLng(Mid$(w, i, 1))
    Next i
    ctrl = tot Mod 11
    If ctrl = 10 Then ctrl = 1
    CnpOk = (ctrl = CLng(Mid$(s, 13, 1)))
End Function

Private Function MailOk(ByVal s As String) As Boolean
    Dim p As Long
    If InStr(s, " ") > 0 Then Exit Function
    p = InStr(s, "@")
    If p < 2 Then Exit Function
    If InStr(p + 1, s, "@") > 0 Then Exit Function
    If InStr(p + 2, s, ".") = 0 Then Exit Function
    If Right$(s, 1) = "." Then Exit Function
    MailOk = True
End Function

Private Function CuiClean(ByVal s As String) As String
    Dim i As Long, ch As String, o As String
    s = UCase$(Trim$(s))
    If Left$(s, 2) = "RO" Then s = Mid$(s, 3)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then o = o & ch
    Next i
    CuiClean = o
End Function

' ------------------------------------------------------------
'  Interfata
' ------------------------------------------------------------

Private Function MkLbl(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.Label.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    reg.Add c, nm
    Set MkLbl = c
End Function

Private Function MkTxt(ByVal host As Object, ByVal nm As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.TextBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    reg.Add c, nm
    Set MkTxt = c
End Function

Private Function MkCbo(ByVal host As Object, ByVal nm As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                       ByVal editable As Boolean) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.ComboBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    If editable Then
        c.Style = 0
    Else
        c.Style = 2
    End If
    reg.Add c, nm
    Set MkCbo = c
End Function

Private Function MkChk(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.CheckBox.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    reg.Add c, nm
    Set MkChk = c
End Function

Private Function MkBtn(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.CommandButton.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    reg.Add c, nm
    Set MkBtn = c
End Function

Private Sub BuildUi()
    Dim pg As Object, c As Object

    Set mp = Me.Controls.Add("Forms.MultiPage.1", "mpMain", True)
    reg.Add mp, "mpMain"
    mp.Left = 6
    mp.Top = 62
    mp.Width = 842
    mp.Height = 452
    mp.Pages.Add
    mp.Pages(0).Caption = "1. Asociatie"
    mp.Pages(1).Caption = "2. Structura"
    mp.Pages.Add
    mp.Pages(2).Caption = "3. Proprietari"
    mp.Pages(3).Caption = "4. Facturi lunare"
    mp.Pages.Add
    mp.Pages(4).Caption = "5. Incasari"
    mp.Pages.Add
    mp.Pages(5).Caption = "6. Personal"
    mp.Pages.Add
    mp.Pages(6).Caption = "5. Avizier"
    mp.Style = 2
    BuildTabs
    BuildFa mp.Pages(6)
    BuildIn mp.Pages(4)
    BuildFz mp.Pages(4)
    BuildRr mp.Pages(4)
    BuildPl mp.Pages(4)
    BuildPers mp.Pages(5)
    BuildAv mp.Pages(6)
    BuildMj mp.Pages(6)
    BuildCt mp.Pages(6)
    BuildMl mp.Pages(6)

    ' ---------------- Pagina Proprietari ----------------
    Set pg = mp.Pages(2)
    Set txtAsF = MkTxt(pg, "txtAsF", 6, 17, 10, 10)
    txtAsF.Visible = False
    Set c = MkLbl(pg, "lbPrHint", "Pasul 2: pentru fiecare apartament completeaza numele proprietarului si suprafata utila, apoi apasa Salveaza.", 6, 3, 440, 24)
    c.ForeColor = RGB(0, 0, 160)
    Set c = MkLbl(Me, "lbAsTop", "ASOCIATIA IN LUCRU", 668, 2, 180, 11)
    c.Font.Bold = True
    c.Font.Size = 7
    Set cboAs = MkCbo(Me, "cboAs", 668, 13, 180, 20, False)
    cboAs.BackColor = RGB(255, 242, 204)
    cboAs.Font.Bold = True
    Set c = MkLbl(pg, "lblTot", "", 6, 37, 604, 23)
    c.Font.Bold = True

    MkLbl pg, "lbC", "Cauta apartament (nume, bloc, scara, ap, CNP, telefon)", 6, 60, 300, 12
    Set txtCauta = MkTxt(pg, "txtCauta", 6, 73, 300, 18)
    ColHead pg, "hA", 94, 8, "Bloc", 34
    ColHead pg, "hA", 94, 42, "Scara", 30
    ColHead pg, "hA", 94, 72, "Apart.", 40
    ColHead pg, "hA", 94, 112, "Nume proprietar", 100
    ColHead pg, "hA", 94, 212, "Suprafata", 50
    ColHead pg, "hA", 94, 262, "Cota", 42
    Set lstAp = pg.Controls.Add("Forms.ListBox.1", "lstAp", True)
    lstAp.Left = 6
    lstAp.Top = 107
    lstAp.Width = 300
    lstAp.Height = 255
    lstAp.ColumnCount = 6
    lstAp.ColumnWidths = "34;30;40;100;50;42"
    reg.Add lstAp, "lstAp"
    Set btnUrm = MkBtn(pg, "btnUrm", "Urmatorul necompletat >>", 6, 366, 300, 22)

    MkLbl pg, "lbBl", "Bloc", 316, 60, 54, 12
    MkCbo pg, "cboBloc", 316, 73, 54, 18, True
    MkLbl pg, "lbSc", "Scara", 374, 60, 54, 12
    MkCbo pg, "cboScara", 374, 73, 54, 18, True
    MkLbl pg, "lbNr", "Apartament", 432, 60, 46, 12
    MkTxt pg, "txtAp", 432, 73, 46, 18
    MkLbl pg, "lbSu", "Suprafata utila", 482, 60, 62, 12
    Set txtSup = MkTxt(pg, "txtSup", 482, 73, 62, 18)
    MkLbl pg, "lbSet", "Suprafata termica", 548, 60, 62, 12
    MkTxt pg, "txtSet", 548, 73, 62, 18
    reg.Add txtSup, "txtSup_"

    MkLbl pg, "lbNu", "Nume", 316, 100, 150, 12
    MkTxt pg, "txtNume", 316, 113, 150, 18
    MkLbl pg, "lbPr", "Prenume", 472, 100, 140, 12
    MkTxt pg, "txtPren", 472, 113, 138, 18

    MkLbl pg, "lbCn", "CNP", 316, 140, 150, 12
    Set txtCnp = MkTxt(pg, "txtCnp", 316, 153, 150, 18)
    txtCnp.MaxLength = 13
    reg.Add txtCnp, "txtCnp_"
    MkLbl pg, "lblCnp", "", 472, 156, 138, 14

    MkLbl pg, "lbTe", "Telefon", 316, 180, 150, 12
    MkTxt pg, "txtTel", 316, 193, 150, 18
    MkLbl pg, "lbEm", "Email", 472, 180, 140, 12
    MkTxt pg, "txtMail", 472, 193, 138, 18

    MkLbl pg, "lbCq", "Cota parte indiviza calculata automat (%)", 316, 222, 294, 12
    Set c = MkLbl(pg, "lblCotaC", "-", 316, 235, 294, 18)
    c.Font.Bold = True
    c.Font.Size = 12
    Set chkMan = MkChk(pg, "chkMan", "Cota-parte introdusa manual (in loc de cea calculata)", 316, 260, 294, 16)
    reg.Add chkMan, "chkMan_"
    MkLbl pg, "lbCm", "Cota-parte manuala (%)", 316, 280, 140, 12
    Set txtCotaM = MkTxt(pg, "txtCotaM", 316, 293, 100, 18)
    reg.Add txtCotaM, "txtCotaM_"
    txtCotaM.Enabled = False

    MkLbl pg, "lbTp", "Tip proprietate", 316, 318, 130, 12
    Set c = MkCbo(pg, "cboTip", 316, 331, 130, 18, False)
    c.AddItem "Apartament"
    c.AddItem "Spatiu comercial"
    c.AddItem "Garaj / boxa"
    c.ListIndex = 0
    MkLbl pg, "lbOb", "Observatii", 452, 318, 158, 12
    Set c = MkTxt(pg, "txtObs", 452, 331, 158, 40)
    c.MultiLine = True
    Set c = MkLbl(pg, "lbX0", "Date suplimentare", 622, 44, 166, 12)
    c.Font.Bold = True
    MkLbl pg, "lbCam", "Nr. camere", 622, 60, 70, 12
    MkTxt pg, "txtCam", 622, 73, 70, 18
    MkLbl pg, "lbPers", "Nr. persoane", 698, 60, 90, 12
    MkTxt pg, "txtPers", 698, 73, 90, 18
    MkLbl pg, "lbInc", "Tip incalzire", 622, 100, 166, 12
    Set c = MkCbo(pg, "cboInc", 622, 113, 166, 18, False)
    c.AddItem "Bransat"
    c.AddItem "Debransat"
    c.AddItem "Partial debransat"
    c.AddItem "Centrala proprie"
    c.AddItem "Contract furnizor"
    c.ListIndex = 0
    Set c = MkLbl(pg, "lbX1", "Preluare sold la luna de inceput", 622, 142, 166, 12)
    c.Font.Bold = True
    Set c = MkLbl(pg, "lbSoldNo", "Soldurile de inceput nu se mai pot modifica aici: prima luna a fost generata.", 622, 142, 166, 40)
    c.ForeColor = RGB(100, 100, 100)
    c.Visible = False
    MkLbl pg, "lbRe", "Restanta - datorie (lei)", 622, 158, 166, 12
    MkTxt pg, "txtRest", 622, 171, 166, 18
    MkLbl pg, "lbPe", "Restanta - penalitati (lei)", 622, 198, 166, 12
    MkTxt pg, "txtPenR", 622, 211, 166, 18
    MkLbl pg, "lbFr", "Fond rulment achitat (lei)", 622, 238, 166, 12
    MkTxt pg, "txtFr", 622, 251, 166, 18
    MkLbl pg, "lbFp", "Fond reparatii achitat (lei)", 622, 278, 166, 12
    MkTxt pg, "txtFrep", 622, 291, 166, 18
    MkLbl pg, "lbAl2", "Alte fonduri achitate (lei)", 622, 318, 166, 12
    MkTxt pg, "txtAlt", 622, 331, 166, 18
    MkLbl pg, "lbAd2", "Alte fonduri - denumire", 622, 358, 166, 12
    MkTxt pg, "txtAltD", 622, 371, 166, 18

    Set btnSalv = MkBtn(pg, "btnSalv", "Salveaza", 6, 392, 94, 24)
    reg.Add btnSalv, "btnSalv_"
    Set btnSterge = MkBtn(pg, "btnSterge", "Sterge", 106, 392, 94, 24)
    reg.Add btnSterge, "btnSterge_"
    Set c = MkLbl(pg, "lblMsg", "", 316, 378, 294, 28)
    c.ForeColor = RGB(160, 0, 0)
    Set btnApo = MkBtn(pg, "btnApo", "Apometre >>", 206, 392, 100, 24)
    Set c = MkLbl(pg, "lblApInfo", "", 316, 408, 294, 12)
    c.Font.Size = 7
    c.Font.Bold = True
    BuildApo pg
    BuildLp pg

    ' ---------------- Pagina Asociatii ----------------
    Set pg = mp.Pages(0)
    MkLbl pg, "lbCu", "Codul unic de inregistrare (codul de identificare fiscala)", 6, 6, 300, 12
    Set txtAsCui = MkTxt(pg, "txtAsCui", 6, 19, 120, 18)
    Set c = MkLbl(pg, "lblCuiSt", "", 6, 37, 300, 9)
    c.Font.Size = 7
    Set btnAsCui = MkBtn(pg, "btnAsCui", "Completeaza datele dupa codul unic de inregistrare", 132, 18, 262, 20)
    reg.Add btnAsCui, "btnAsCui_"
    MkLbl pg, "lbAd", "Denumire asociatie", 6, 46, 300, 12
    MkTxt pg, "txtAsDen", 6, 59, 300, 18
    MkLbl pg, "lbAa", "Adresa", 6, 86, 300, 12
    MkTxt pg, "txtAsAdr", 6, 99, 300, 18
    MkLbl pg, "lbAl", "Localitate", 6, 126, 145, 12
    MkTxt pg, "txtAsLoc", 6, 139, 145, 18
    MkLbl pg, "lbAj", "Judet", 157, 126, 149, 12
    MkTxt pg, "txtAsJud", 157, 139, 149, 18

    MkLbl pg, "lbAt", "Telefon", 316, 46, 140, 12
    MkTxt pg, "txtAsTel", 316, 59, 140, 18
    MkLbl pg, "lbAe", "Email", 462, 46, 152, 12
    MkTxt pg, "txtAsMail", 462, 59, 152, 18
    MkLbl pg, "lbAi", "Stare asociatie (fiscala si comerciala), modificabila", 316, 86, 298, 12
    MkTxt pg, "txtAsStare", 316, 99, 100, 18
    MkTxt pg, "txtAsStareD", 422, 99, 192, 18
    MkLbl pg, "lbAo", "Observatii", 316, 126, 298, 12
    MkTxt pg, "txtAsObs", 316, 139, 298, 18

    Set btnAsNou = MkBtn(Me, "btnAsNou", "Asociatie noua", 6, 520, 106, 24)
    reg.Add btnAsNou, "btnAsNou_"
    Set btnAsSalv = MkBtn(Me, "btnAsSalv", "Salveaza", 118, 520, 100, 24)
    reg.Add btnAsSalv, "btnAsSalv_"
    Set btnAsSterge = MkBtn(Me, "btnAsSterge", "Sterge", 224, 520, 90, 24)
    Set btnRgSalv = MkBtn(Me, "btnRgSalv", "Salveaza", 6, 520, 100, 24)
    reg.Add btnRgSalv, "btnRgSalv_"
    Set btnStSalv = MkBtn(Me, "btnStSalv", "Salveaza", 6, 520, 100, 24)
    reg.Add btnStSalv, "btnStSalv_"
    Set btnAsMod = MkBtn(Me, "btnAsMod", "Modifica date", 118, 520, 110, 24)
    reg.Add btnAsMod, "btnAsMod_"
    reg.Add btnAsSterge, "btnAsSterge_"
    Set c = MkLbl(pg, "lblAsMsg", "", 316, 166, 298, 60)
    c.ForeColor = RGB(160, 0, 0)

    Set c = MkLbl(pg, "lbAq", "", 6, 204, 300, 12)
    c.Visible = False
    Set txtAsCauta = MkTxt(pg, "txtAsCauta", 6, 217, 300, 18)
    txtAsCauta.Visible = False
    Set c = MkLbl(pg, "lbAsLista", "Asociatia din acest fisier", 6, 230, 300, 12)
    c.Font.Bold = True
    ColHead pg, "hS", 246, 8, "Numar", 30
    ColHead pg, "hS", 246, 38, "Denumire", 200
    ColHead pg, "hS", 246, 238, "Cod unic de inregistrare", 150
    ColHead pg, "hS", 246, 388, "Localitate", 150
    ColHead pg, "hS", 246, 538, "Proprietari", 60
    Set lstAsoc = pg.Controls.Add("Forms.ListBox.1", "lstAsoc", True)
    lstAsoc.Left = 6
    lstAsoc.Top = 260
    lstAsoc.Width = 604
    lstAsoc.Height = 52
    lstAsoc.ColumnCount = 5
    lstAsoc.ColumnWidths = "30;200;150;150;60"
    reg.Add lstAsoc, "lstAsoc"

    BuildPageSt mp.Pages(1)
    Set btnInchide = Me.Controls.Add("Forms.CommandButton.1", "btnInchide", True)
    btnInchide.Caption = "Inchide"
    btnInchide.Left = 754
    btnInchide.Top = 520
    btnInchide.Width = 94
    btnInchide.Height = 24
    reg.Add btnInchide, "btnInchide_"
    StyleBtns
End Sub

' ------------------------------------------------------------
'  Asociatii: lista, combo, cautare
' ------------------------------------------------------------

Private Sub ReloadAsCombo(ByVal filt As String, ByVal keepId As Long)
    Dim ws As Worksheet, r As Long, n As Long, hay As String, f As String, sel As Long
    Set ws = WsA()
    f = Norm(filt)
    n = LastRow(ws)
    ReDim asId(0 To 0)
    asN = 0
    sel = -1
    cboAs.Clear
    For r = 2 To n
        If CellS(ws, r, 1) <> "" Then
            hay = Norm(CellS(ws, r, 2) & " " & CellS(ws, r, 3) & " " & CellS(ws, r, 5))
            If f = "" Or InStr(hay, f) > 0 Then
                ReDim Preserve asId(0 To asN)
                asId(asN) = CLng(ws.Cells(r, 1).Value)
                cboAs.AddItem CellS(ws, r, 2) & "  (CUI " & CellS(ws, r, 3) & ")"
                If asId(asN) = keepId Then sel = asN
                asN = asN + 1
            End If
        End If
    Next r
    If sel >= 0 Then
        cboAs.ListIndex = sel
    ElseIf asN = 1 Then
        cboAs.ListIndex = 0
    End If
End Sub

Private Function SelAsId() As Long
    SelAsId = 0
    If cboAs.ListIndex >= 0 And cboAs.ListIndex < asN Then SelAsId = asId(cboAs.ListIndex)
End Function

Private Function AsRowOf(ByVal id As Long) As Long
    Dim ws As Worksheet, r As Long, n As Long
    Set ws = WsA()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(id) Then
            AsRowOf = r
            Exit Function
        End If
    Next r
    AsRowOf = 0
End Function

Private Sub txtAsF_Change()
    If busy Then Exit Sub
    busy = True
    ReloadAsCombo txtAsF.Text, SelAsId()
    busy = False
    OnAsChanged
End Sub

Private Sub cboAs_Change()
    If busy Then Exit Sub
    OnAsChanged
End Sub

Private Sub OnAsChanged()
    Dim old As Boolean
    old = busy
    busy = True
    FillBlocScara
    busy = old
    NewAp
    ListAp
    UpdateTot
    RefreshSt
    RefreshSteps
    PsOnAs
End Sub

Private Sub FillBlocScara()
    Dim ws As Worksheet, r As Long, n As Long, aid As Long, k As Long, dup As Boolean
    Dim v As String
    Ctl("cboBloc").Clear
    Ctl("cboScara").Clear
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            v = CellS(ws, r, 3)
            If v <> "" Then
                dup = False
                For k = 0 To Ctl("cboBloc").ListCount - 1
                    If Ctl("cboBloc").List(k) = v Then dup = True
                Next k
                If Not dup Then Ctl("cboBloc").AddItem v
            End If
            v = CellS(ws, r, 4)
            If v <> "" Then
                dup = False
                For k = 0 To Ctl("cboScara").ListCount - 1
                    If Ctl("cboScara").List(k) = v Then dup = True
                Next k
                If Not dup Then Ctl("cboScara").AddItem v
            End If
        End If
    Next r
End Sub

Private Sub UpdateTot()
    Dim ws As Worksheet, r As Long, n As Long, aid As Long, cnt As Long, v As Variant, sid As String
    Dim s As Double, q As Double, inc As Long, st As Double
    Dim nA As Long, nE As Long, nW As Long, nD As Long, t As String
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblTot").Caption = "Selecteaza sau adauga o asociatie."
        Exit Sub
    End If
    Set ws = WsP()
    n = LastRow(ws)
    sid = CStr(aid)
    If n >= 2 Then
        v = Blk(ws, n)
        For r = 2 To n
            If VS(v, r, 1) = sid Then
                cnt = cnt + 1
                If VS(v, r, 6) = "" Or VD(v, r, 11) <= 0 Then inc = inc + 1
                s = s + VD(v, r, 11)
                st = st + VD(v, r, 25)
                q = q + VD(v, r, 14)
            End If
        Next r
    End If
    AoStats aid, False, "", "", "", nA, nE, nW, nD
    t = "Apartamente: " & cnt & "  |  Suprafata utila: " & Format$(s, "0.00") & " mp  |  Suprafata termica: " & Format$(st, "0.00") & _
        " mp  |  Cote-parti: " & Format$(q, "0.0000") & " %  |  Necompletate: " & inc
    t = t & vbCr & "Apometre: " & nA
    If nE > 0 Then t = t & "  |  verificare EXPIRATA: " & nE
    If nW > 0 Then t = t & "  |  scadente in " & AoAv(aid) & " zile: " & nW
    If nD > 0 Then t = t & "  |  fara data verificare: " & nD
    Ctl("lblTot").Caption = t
    If nE > 0 Then
        Ctl("lblTot").ForeColor = RGB(190, 0, 0)
    ElseIf nW > 0 Then
        Ctl("lblTot").ForeColor = RGB(200, 110, 0)
    Else
        Ctl("lblTot").ForeColor = RGB(0, 0, 0)
    End If
End Sub

' ------------------------------------------------------------
'  Apartamente: lista si cautare
' ------------------------------------------------------------

Private Sub ListAp()
    Dim ws As Worksheet, r As Long, n As Long, aid As Long, f As String, hay As String, ok As Boolean
    Dim i As Long, j As Long, tk As String, tr As Long, keys() As String, rws() As Long, m As Long
    Dim v As Variant, arr() As String, sid As String
    Set ws = WsP()
    aid = SelAsId()
    lstAp.Clear
    apN = 0
    ReDim apRow(0 To 0)
    If aid = 0 Then Exit Sub
    f = Norm(Ctl("txtCauta").Text)
    n = LastRow(ws)
    If n < 2 Then Exit Sub
    v = Blk(ws, n)
    sid = CStr(aid)
    ReDim keys(0 To n)
    ReDim rws(0 To n)
    For r = 2 To n
        If VS(v, r, 1) = sid Then
            ok = True
            If f <> "" Then
                hay = Norm(VS(v, r, 3) & " " & VS(v, r, 4) & " " & VS(v, r, 5) & " " & VS(v, r, 6) & " " & _
                      VS(v, r, 7) & " " & VS(v, r, 8) & " " & VS(v, r, 9) & " " & VS(v, r, 10))
                ok = (InStr(hay, f) > 0)
            End If
            If ok Then
                keys(m) = SortKeyV(v, r)
                rws(m) = r
                m = m + 1
            End If
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    ReDim apRow(0 To IIf(m > 0, m - 1, 0))
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 5)
        For i = 0 To m - 1
            apRow(i) = rws(i)
            arr(i, 0) = VS(v, rws(i), 3)
            arr(i, 1) = VS(v, rws(i), 4)
            arr(i, 2) = VS(v, rws(i), 5)
            arr(i, 3) = Trim$(VS(v, rws(i), 6) & " " & VS(v, rws(i), 7))
            arr(i, 4) = Format$(VD(v, rws(i), 11), "0.00")
            arr(i, 5) = Format$(VD(v, rws(i), 14), "0.0000")
        Next i
        lstAp.List = arr
    End If
    apN = m
End Sub

Private Sub txtCauta_Change()
    If busy Then Exit Sub
    ListAp
End Sub

Private Sub lstAp_Click()
    Dim i As Long
    If busy Then Exit Sub
    i = lstAp.ListIndex
    If i < 0 Or i >= apN Then Exit Sub
    ShowAp apRow(i)
End Sub

Private Sub ShowAp(ByVal r As Long)
    Dim ws As Worksheet, man As String
    Set ws = WsP()
    busy = True
    curAp = r
    Ctl("cboBloc").Text = CellS(ws, r, 3)
    Ctl("cboScara").Text = CellS(ws, r, 4)
    SetT "txtAp", CellS(ws, r, 5)
    SetT "txtNume", CellS(ws, r, 6)
    SetT "txtPren", CellS(ws, r, 7)
    SetT "txtCnp", CellS(ws, r, 8)
    SetT "txtTel", CellS(ws, r, 9)
    SetT "txtMail", CellS(ws, r, 10)
    SetT "txtSup", Format$(CellD(ws, r, 11), "0.00")
    SetT "txtObs", CellS(ws, r, 15)
    SetTip CellS(ws, r, 16)
    SetT "txtCam", CellS(ws, r, 17)
    SetT "txtPers", CellS(ws, r, 26)
    SetInc CellS(ws, r, 18)
    SetN "txtRest", ws, r, 19
    SetN "txtPenR", ws, r, 20
    SetN "txtFr", ws, r, 21
    SetN "txtFrep", ws, r, 22
    SetN "txtAlt", ws, r, 23
    SetT "txtAltD", CellS(ws, r, 24)
    SetN "txtSet", ws, r, 25
    man = CellS(ws, r, 13)
    If man <> "" Then
        chkMan.Value = True
        txtCotaM.Enabled = True
        SetT "txtCotaM", Format$(CellD(ws, r, 13), "0.0000")
    Else
        chkMan.Value = False
        txtCotaM.Enabled = False
        SetT "txtCotaM", ""
    End If
    busy = False
    ShowCnp
    ShowCota
    Msg ""
    ShowApInfo
    SoldVis
End Sub

Private Sub NewAp()
    Dim old As Boolean
    old = busy
    busy = True
    curAp = 0
    Ctl("cboBloc").Text = ""
    Ctl("cboScara").Text = ""
    SetT "txtAp", ""
    SetT "txtNume", ""
    SetT "txtPren", ""
    SetT "txtCnp", ""
    SetT "txtTel", ""
    SetT "txtMail", ""
    SetT "txtSup", ""
    SetT "txtObs", ""
    SetTip "Apartament"
    SetT "txtCam", ""
    SetT "txtPers", ""
    SetInc "Bransat"
    SetT "txtRest", ""
    SetT "txtPenR", ""
    SetT "txtFr", ""
    SetT "txtFrep", ""
    SetT "txtAlt", ""
    SetT "txtAltD", ""
    SetT "txtSet", ""
    SetT "txtCotaM", ""
    chkMan.Value = False
    txtCotaM.Enabled = False
    busy = old
    ShowCnp
    ShowCota
    Msg ""
    ShowApInfo
    SoldVis
End Sub

' ------------------------------------------------------------
'  Cota parte si CNP in timp real
' ------------------------------------------------------------

Private Sub ShowCota()
    Dim aid As Long, ws As Worksheet, r As Long, n As Long, tot As Double, ar As Double
    Dim oldA As Double, newA As Double, q As Double
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblCotaC").Caption = "-"
        Exit Sub
    End If
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then tot = tot + CellD(ws, r, 11)
    Next r
    If curAp > 0 Then oldA = CellD(ws, curAp, 11)
    If IsNum(Gt("txtSup")) Then newA = ToD(Gt("txtSup"))
    tot = tot - oldA + newA
    If tot > 0 And newA > 0 Then
        q = newA / tot * 100
        Ctl("lblCotaC").Caption = Format$(q, "0.0000") & " %   (" & Format$(newA, "0.00") & " / " & _
            Format$(tot, "0.00") & " mp)"
    Else
        Ctl("lblCotaC").Caption = "-"
    End If
End Sub

Private Sub txtSup_Change()
    If busy Then Exit Sub
    ShowCota
End Sub

Private Sub ShowCnp()
    Dim s As String
    s = Gt("txtCnp")
    If s = "" Then
        Ctl("lblCnp").Caption = ""
    ElseIf CnpOk(s) Then
        Ctl("lblCnp").Caption = "CNP valid"
        Ctl("lblCnp").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblCnp").Caption = "CNP invalid (" & Len(s) & "/13)"
        Ctl("lblCnp").ForeColor = RGB(160, 0, 0)
    End If
End Sub

Private Sub txtCnp_Change()
    If busy Then Exit Sub
    ShowCnp
End Sub

Private Sub chkMan_Click()
    If busy Then Exit Sub
    txtCotaM.Enabled = chkMan.Value
    If chkMan.Value Then
        If Gt("txtCotaM") = "" Then
            Dim s As String
            s = Ctl("lblCotaC").Caption
            If InStr(s, "%") > 0 Then SetT "txtCotaM", Trim$(Left$(s, InStr(s, "%") - 1))
        End If
    Else
        SetT "txtCotaM", ""
    End If
End Sub

' ------------------------------------------------------------
'  Salvare / stergere apartament
' ------------------------------------------------------------

Private Sub btnSalv_Click()
    Dim ws As Worksheet, aid As Long, r As Long, n As Long, bl As String, sc As String, ap As String
    Dim nm As String, cnp As String, mail As String, sup As Double, rr As Long, isNew As Boolean, lockOp As Boolean
    Dim man As Double, oB As String, oS As String, oA As String

    aid = SelAsId()
    If aid = 0 Then
        Msg "Selecteaza mai intai o asociatie."
        Exit Sub
    End If
    bl = Trim$(Ctl("cboBloc").Text)
    sc = Trim$(Ctl("cboScara").Text)
    ap = Gt("txtAp")
    nm = Gt("txtNume")
    cnp = Gt("txtCnp")
    mail = Gt("txtMail")
    If ap = "" Then
        Msg "Completeaza numarul apartamentului."
        Exit Sub
    End If
    If nm = "" Then
        Msg "Completeaza numele proprietarului."
        Exit Sub
    End If
    If Not IsNum(Gt("txtSup")) Then
        Msg "Suprafata utila trebuie sa fie un numar (ex. 52.40)."
        Exit Sub
    End If
    sup = ToD(Gt("txtSup"))
    If sup <= 0 Then
        Msg "Suprafata utila trebuie sa fie mai mare ca zero."
        Exit Sub
    End If
    If cnp <> "" Then
        If Not CnpOk(cnp) Then
            If MsgBox("CNP-ul pare invalid. Salvezi oricum?", vbYesNo + vbQuestion, "CNP") = vbNo Then Exit Sub
        End If
    End If
    If mail <> "" Then
        If Not MailOk(mail) Then
            Msg "Adresa de email nu este valida."
            Exit Sub
        End If
    End If
    If chkMan.Value Then
        If Not IsNum(Gt("txtCotaM")) Then
            Msg "Cota manuala trebuie sa fie un numar."
            Exit Sub
        End If
        man = ToD(Gt("txtCotaM"))
        If man <= 0 Or man > 100 Then
            Msg "Cota manuala trebuie sa fie intre 0 si 100 (%)."
            Exit Sub
        End If
    End If

    If Gt("txtCam") <> "" Then
        If Not IsInt(Gt("txtCam")) Then
            Msg "Numarul de camere trebuie sa fie un numar intreg."
            Exit Sub
        End If
    End If
    If Gt("txtPers") <> "" Then
        If Not IsInt(Gt("txtPers")) Then
            Msg "Numarul de persoane trebuie sa fie un numar intreg."
            Exit Sub
        End If
    End If
    If Not FinOk("txtRest", "Restanta - datorie") Then Exit Sub
    If Not FinOk("txtPenR", "Restanta - penalitati") Then Exit Sub
    If Not FinOk("txtFr", "Fond rulment achitat") Then Exit Sub
    If Not FinOk("txtFrep", "Fond reparatii achitat") Then Exit Sub
    If Not FinOk("txtAlt", "Alte fonduri achitate") Then Exit Sub
    If Not FinOk("txtSet", "SET (suprafata energo-termica)") Then Exit Sub

    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If r <> curAp Then
            If CellS(ws, r, 1) = CStr(aid) Then
                If Norm(CellS(ws, r, 3)) = Norm(bl) And Norm(CellS(ws, r, 4)) = Norm(sc) And _
                   Norm(CellS(ws, r, 5)) = Norm(ap) Then
                    Msg "Exista deja acest apartament (bloc/scara/ap) in aceasta asociatie."
                    Exit Sub
                End If
            End If
        End If
    Next r

    isNew = (curAp = 0)
    lockOp = OpLocked(aid)
    If lockOp Then
        If isNew Then
            If ToD(Gt("txtRest")) <> 0 Or ToD(Gt("txtPenR")) <> 0 Or ToD(Gt("txtFr")) <> 0 Or ToD(Gt("txtFrep")) <> 0 Or ToD(Gt("txtAlt")) <> 0 Then
                Msg "Deschiderea este validata: un apartament nou nu poate avea restante sau fonduri preluate."
                Exit Sub
            End If
        Else
            If Abs(ToD(Gt("txtRest")) - CellD(ws, curAp, 19)) > 0.005 Or Abs(ToD(Gt("txtPenR")) - CellD(ws, curAp, 20)) > 0.005 Or _
               Abs(ToD(Gt("txtFr")) - CellD(ws, curAp, 21)) > 0.005 Or Abs(ToD(Gt("txtFrep")) - CellD(ws, curAp, 22)) > 0.005 Or _
               Abs(ToD(Gt("txtAlt")) - CellD(ws, curAp, 23)) > 0.005 Then
                Msg "Deschiderea este validata: restantele si fondurile preluate nu mai pot fi modificate."
                Exit Sub
            End If
        End If
    End If
    oB = ""
    oS = ""
    oA = ""
    If Not isNew Then
        oB = CellS(ws, curAp, 3)
        oS = CellS(ws, curAp, 4)
        oA = CellS(ws, curAp, 5)
    End If
    If isNew Then
        rr = n + 1
    Else
        rr = curAp
    End If
    ws.Range(ws.Cells(rr, 3), ws.Cells(rr, 5)).NumberFormat = "@"
    ws.Range(ws.Cells(rr, 8), ws.Cells(rr, 9)).NumberFormat = "@"
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Formula = "=IFERROR(INDEX(" & SH_A & "!$B$2:$B$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0)),"""")"
    ws.Cells(rr, 3).Value = bl
    ws.Cells(rr, 4).Value = sc
    ws.Cells(rr, 5).Value = ap
    ws.Cells(rr, 6).Value = nm
    ws.Cells(rr, 7).Value = Gt("txtPren")
    ws.Cells(rr, 8).Value = cnp
    ws.Cells(rr, 9).Value = Gt("txtTel")
    ws.Cells(rr, 10).Value = mail
    ws.Cells(rr, 11).Value = sup
    ws.Cells(rr, 12).Formula = "=IF(K" & rr & ">0,IFERROR(K" & rr & "/INDEX(" & SH_A & "!$M$2:$M$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0))*100,0),0)"
    If chkMan.Value Then
        ws.Cells(rr, 13).Value = man
    Else
        ws.Cells(rr, 13).ClearContents
    End If
    ws.Cells(rr, 14).Formula = "=IF(M" & rr & "<>"""",M" & rr & ",L" & rr & ")"
    ws.Cells(rr, 15).Value = Gt("txtObs")
    ws.Cells(rr, 16).Value = Ctl("cboTip").Text
    PutNum ws, rr, 17, "txtCam"
    PutNum ws, rr, 26, "txtPers"
    ws.Cells(rr, 18).Value = Ctl("cboInc").Text
    If Not lockOp Then
        PutNum ws, rr, 19, "txtRest"
        PutNum ws, rr, 20, "txtPenR"
        PutNum ws, rr, 21, "txtFr"
        PutNum ws, rr, 22, "txtFrep"
        PutNum ws, rr, 23, "txtAlt"
    End If
    ws.Cells(rr, 24).Value = Gt("txtAltD")
    PutNum ws, rr, 25, "txtSet"
    ws.Cells(rr, 25).NumberFormat = "0.00"
    If Not isNew Then
        If Norm(oB) <> Norm(bl) Or Norm(oS) <> Norm(sc) Or Norm(oA) <> Norm(ap) Then
            RenameApo aid, oB, oS, oA, bl, sc, ap
        End If
    End If
    ws.Range(ws.Cells(rr, 19), ws.Cells(rr, 23)).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 11), ws.Cells(rr, 11)).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 12), ws.Cells(rr, 14)).NumberFormat = "0.0000"

    busy = True
    FillBlocScara
    busy = False
    ListAp
    UpdateTot
    ReloadAsList
    RebuildIfAny aid
    If isNew Then
        NewAp
        Msg "Apartament adaugat."
    Else
        curAp = rr
        ShowCota
        Msg "Modificari salvate."
    End If
    Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    If Not isNew Then GoNext rr
End Sub

Private Sub btnSterge_Click()
    If curAp = 0 Then
        Msg "Selecteaza un apartament din lista."
        Exit Sub
    End If
    If MsgBox("Stergi apartamentul " & Gt("txtAp") & " (" & Gt("txtNume") & ")?", _
              vbYesNo + vbExclamation, "Stergere") = vbNo Then Exit Sub
    DelApoOf SelAsId(), CellS(WsP(), curAp, 3), CellS(WsP(), curAp, 4), CellS(WsP(), curAp, 5)
    WsP().Rows(curAp).Delete
    RebuildIfAny SelAsId()
    busy = True
    FillBlocScara
    busy = False
    NewAp
    ListAp
    UpdateTot
    ReloadAsList
    Msg "Apartament sters."
    Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
End Sub

' ------------------------------------------------------------
'  Asociatii: lista, salvare, stergere
' ------------------------------------------------------------

Private Sub ReloadAsList()
    Dim ws As Worksheet, wp As Worksheet, r As Long, n As Long, i As Long, f As String, hay As String
    Dim cnt As Long, rp As Long, np As Long
    Set ws = WsA()
    Set wp = WsP()
    f = Norm(Ctl("txtAsCauta").Text)
    n = LastRow(ws)
    np = LastRow(wp)
    lstAsoc.Clear
    ReDim lstAsRow(0 To 0)
    i = 0
    For r = 2 To n
        If CellS(ws, r, 1) <> "" Then
            hay = Norm(CellS(ws, r, 2) & " " & CellS(ws, r, 3) & " " & CellS(ws, r, 5) & " " & CellS(ws, r, 4))
            If f = "" Or InStr(hay, f) > 0 Then
                cnt = 0
                For rp = 2 To np
                    If CellS(wp, rp, 1) = CellS(ws, r, 1) Then cnt = cnt + 1
                Next rp
                ReDim Preserve lstAsRow(0 To i)
                lstAsRow(i) = r
                lstAsoc.AddItem CellS(ws, r, 1)
                lstAsoc.List(i, 1) = CellS(ws, r, 2)
                lstAsoc.List(i, 2) = CellS(ws, r, 3)
                lstAsoc.List(i, 3) = CellS(ws, r, 5)
                lstAsoc.List(i, 4) = CStr(cnt)
                i = i + 1
            End If
        End If
    Next r
End Sub

Private Sub txtAsCauta_Change()
    If busy Then Exit Sub
    ReloadAsList
End Sub

Private Sub lstAsoc_Click()
    Dim i As Long, r As Long, ws As Worksheet
    If busy Then Exit Sub
    i = lstAsoc.ListIndex
    If i < 0 Then Exit Sub
    r = lstAsRow(i)
    Set ws = WsA()
    curAs = r
    busy = True
    SetT "txtAsCui", CellS(ws, r, 3)
    SetT "txtAsDen", CellS(ws, r, 2)
    SetT "txtAsAdr", CellS(ws, r, 4)
    SetT "txtAsLoc", CellS(ws, r, 5)
    SetT "txtAsJud", CellS(ws, r, 6)
    SetT "txtAsPres", CellS(ws, r, 7)
    RolLoad CLng(CellD(ws, r, 1))
    SetT "txtAsTel", CellS(ws, r, 8)
    SetT "txtAsMail", CellS(ws, r, 9)
    SetT "txtAsStare", CellS(ws, r, 18)
    SetT "txtAsStareD", CellS(ws, r, 19)
    SetT "txtAsObs", CellS(ws, r, 11)
    anafDate = 0
    busy = False
    ShowCui
    busy = True
    txtAsF.Text = ""
    ReloadAsCombo "", CLng(CellS(ws, r, 1))
    busy = False
    SetAsMode 1
    OnAsChanged
    Ctl("lblAsMsg").Caption = ""
End Sub

Private Sub SetAsMode(ByVal m As Long)
    Dim nms As Variant, i As Long, lk As Boolean
    asMode = m
    lk = (m = 1)
    nms = Array("txtAsCui", "txtAsDen", "txtAsAdr", "txtAsLoc", "txtAsJud", "txtAsTel", "txtAsMail", "txtAsStare", "txtAsStareD", "txtAsObs")
    For i = 0 To UBound(nms)
        Ctl(CStr(nms(i))).Locked = lk
        If lk Then
            Ctl(CStr(nms(i))).BackColor = RGB(236, 236, 236)
        Else
            Ctl(CStr(nms(i))).BackColor = RGB(255, 255, 255)
        End If
    Next i
    Ctl("btnAsCui").Enabled = Not lk
    ApplyAsUi
End Sub

Private Sub ApplyAsUi()
    Dim on0 As Boolean
    If btnAsMod Is Nothing Then Exit Sub
    If mp Is Nothing Then Exit Sub
    on0 = (mp.Value = 0)
    btnAsNou.Visible = on0
    btnAsSalv.Visible = (on0 And asMode <> 1)
    btnAsSalv.Enabled = True
    btnAsSterge.Visible = (on0 And asMode = 2 And curAs > 0)
    btnAsMod.Visible = (on0 And asMode = 1 And curAs > 0)
    btnStSalv.Visible = (mp.Value = 1)
    btnRgSalv.Visible = (mp.Value = 4 And docTab And frRg.Visible And rgSub < 4)
    ApplyTabs
End Sub

Private Sub ApplyTabs()
    Dim vis(0 To 6) As Boolean, i As Long, k As Long, p As Long, c As Object, cur As Long, nm As String, ord As Variant, oi As Long
    If inTabs Then Exit Sub
    If btnTab6 Is Nothing Then Exit Sub
    If mp Is Nothing Then Exit Sub
    inTabs = True
    On Error Resume Next
    vis(0) = True
    If curAs > 0 And asMode <> 0 Then
        vis(1) = True
        vis(2) = tabSt(1)
        vis(3) = tabSt(2)
        vis(4) = tabSt(2)
        vis(5) = tabSt(2)
        vis(6) = tabSt(2)
        If tabSt(1) And tabSt(2) And asMode <> 2 Then
            vis(1) = False
            vis(2) = False
        End If
    End If
    p = 0
    ord = Array(0, 1, 2, 3, 6, 4, 5)
    For oi = 0 To 6
        i = CLng(ord(oi))
        Set c = Ctl("btnTab" & CStr(i + 1))
        c.Visible = vis(i)
        If vis(i) Then
            c.Left = 6 + p * 94
            nm = c.Name
            For k = 1 To cxN
                If cxNm(k) = nm Then cxL(k) = 6 + p * 94
            Next k
            p = p + 1
        End If
    Next oi
    If wndSet Then
        inRs = False
        UserForm_Resize
    End If
    Select Case mp.Value
        Case 0, 1, 2, 3: cur = mp.Value
        Case 6: cur = 6
        Case 4
            If docTab Then cur = 5 Else cur = 3
        Case Else: cur = 4
    End Select
    If Not vis(cur) Then
        If vis(3) Then
            AcctNav 2
        Else
            GoTab 0
        End If
    End If
    On Error GoTo 0
    inTabs = False
End Sub

Private Sub btnAsMod_Click()
    If curAs = 0 Then Exit Sub
    SetAsMode 2
    Ctl("lblAsMsg").ForeColor = RGB(0, 120, 0)
    Ctl("lblAsMsg").Caption = "Datele pot fi modificate acum. Apasa Salveaza ca sa le actualizezi sau Sterge ca sa elimini asociatia."
End Sub

Private Sub NewAsociatie()
    Dim old As Boolean
    old = busy
    busy = True
    curAs = 0
    SetT "txtAsCui", ""
    SetT "txtAsDen", ""
    SetT "txtAsAdr", ""
    SetT "txtAsLoc", ""
    SetT "txtAsJud", ""
    SetT "txtAsPres", ""
    RolClear
    SetT "txtAsTel", ""
    SetT "txtAsMail", ""
    SetT "txtAsStare", ""
    SetT "txtAsStareD", ""
    SetT "txtAsObs", ""
    anafDate = 0
    ShowCui
    busy = old
    Ctl("lblAsMsg").Caption = ""
    SetAsMode 0
End Sub

Private Sub btnAsNou_Click()
    If asN > 0 Then
        NewAsocFile
        Exit Sub
    End If
    NewAsociatie
    lstAsoc.ListIndex = -1
End Sub

Private Sub NewAsocFile()
    Dim tpl As String, nm As String, fp As String, nwb As Workbook
    tpl = CentralDir() & "Sablon_Asociatie.xlsm"
    If Dir(tpl) = "" Then
        MsgBox "Nu gasesc sablonul: " & tpl, vbExclamation
        Exit Sub
    End If
    nm = "Asociatie_noua_" & Format$(Now, "yyyymmdd_hhnnss")
    fp = DbWb.Path & "\" & nm & ".xlsm"
    If Dir(fp) <> "" Then
        MsgBox "Exista deja fisierul " & fp, vbExclamation
        Exit Sub
    End If
    FileCopy tpl, fp
    Set nwb = Workbooks.Open(fp)
    Unload Me
End Sub

Private Sub btnAsSalv_Click()
    Dim ws As Worksheet, r As Long, n As Long, rr As Long, newId As Long, cui As String, mx As Long
    Dim mail As String, wasNewAs As Boolean
    cui = CuiClean(Gt("txtAsCui"))
    mail = Gt("txtAsMail")
    If Gt("txtAsDen") = "" Then
        Ctl("lblAsMsg").Caption = "Completeaza denumirea asociatiei."
        Exit Sub
    End If
    If mail <> "" Then
        If Not MailOk(mail) Then
            Ctl("lblAsMsg").Caption = "Adresa de email nu este valida."
            Exit Sub
        End If
    End If
    If cui <> "" Then
        If Not CuiOk(cui) Then
            If MsgBox("ATENTIE: CUI-ul " & cui & " pare introdus gresit (cifra de control nu corespunde)." & vbCr & _
                      "Salvezi oricum?", vbYesNo + vbExclamation, "CUI invalid") = vbNo Then Exit Sub
        End If
    End If
    Set ws = WsA()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) <> "" Then
            If CLng(ws.Cells(r, 1).Value) > mx Then mx = CLng(ws.Cells(r, 1).Value)
            If cui <> "" And r <> curAs Then
                If CuiClean(CellS(ws, r, 3)) = cui Then
                    Ctl("lblAsMsg").Caption = "Exista deja o asociatie cu acest cod unic de inregistrare."
                    Exit Sub
                End If
            End If
        End If
    Next r
    wasNewAs = (curAs = 0)
    If curAs = 0 Then
        rr = n + 1
        newId = mx + 1
        ws.Cells(rr, 1).Value = newId
    Else
        rr = curAs
        newId = CLng(ws.Cells(rr, 1).Value)
    End If
    ws.Range(ws.Cells(rr, 3), ws.Cells(rr, 3)).NumberFormat = "@"
    ws.Range(ws.Cells(rr, 8), ws.Cells(rr, 8)).NumberFormat = "@"
    ws.Cells(rr, 2).Value = Gt("txtAsDen")
    ws.Cells(rr, 3).Value = cui
    ws.Cells(rr, 4).Value = Gt("txtAsAdr")
    ws.Cells(rr, 5).Value = Gt("txtAsLoc")
    ws.Cells(rr, 6).Value = Gt("txtAsJud")
    ws.Cells(rr, 7).Value = Gt("txtAsPres")
    ws.Cells(rr, 8).Value = Gt("txtAsTel")
    ws.Cells(rr, 9).Value = mail
    ws.Cells(rr, 10).Value = FirstIban(CLng(ws.Cells(rr, 1).Value))
    ws.Cells(rr, 11).Value = Gt("txtAsObs")
    ws.Cells(rr, 18).Value = Gt("txtAsStare")
    ws.Cells(rr, 19).Value = Gt("txtAsStareD")
    If anafDate <> 0 Then
        ws.Cells(rr, 20).Value = anafDate
        ws.Cells(rr, 20).NumberFormat = "dd.mm.yyyy"
    End If
    ws.Cells(rr, 12).Formula = "=COUNTIF(" & SH_P & "!$A$2:$A$50000,A" & rr & ")"
    ws.Cells(rr, 13).Formula = "=SUMIFS(" & SH_P & "!$K$2:$K$50000," & SH_P & "!$A$2:$A$50000,A" & rr & ")"
    ws.Cells(rr, 13).NumberFormat = "0.00"
    curAs = rr
    RolSave CLng(ws.Cells(rr, 1).Value)
    busy = True
    If wasNewAs Then txtAsF.Text = ""
    ReloadAsCombo txtAsF.Text, newId
    busy = False
    ReloadAsList
    OnAsChanged
    Ctl("lblAsMsg").ForeColor = RGB(0, 120, 0)
    Ctl("lblAsMsg").Caption = "Asociatie salvata."
    SetAsMode 1
    If wasNewAs Then RenameDbFile Gt("txtAsDen")
    If wasNewAs Then
        mp.Value = 1
        StMsg "Asociatie salvata. Continua cu pasii de mai jos.", True
    End If
End Sub

Private Sub RenameDbFile(ByVal den As String)
    Dim nm As String, i As Long, ch As String, op As String, np As String, k As Long
    If Left$(DbWb.Name, 14) <> "Asociatie_noua" Then Exit Sub
    nm = Trim$(den)
    For i = 1 To Len("\/:*?""<>|")
        ch = Mid$("\/:*?""<>|", i, 1)
        nm = Replace(nm, ch, "_")
    Next i
    If nm = "" Then Exit Sub
    op = DbWb.FullName
    np = DbWb.Path & "\" & nm & ".xlsm"
    k = 1
    Do While Dir(np) <> ""
        k = k + 1
        np = DbWb.Path & "\" & nm & " (" & CStr(k) & ").xlsm"
    Loop
    On Error GoTo er
    Application.DisplayAlerts = False
    DbWb.SaveAs np, 52
    Application.DisplayAlerts = True
    Kill op
    MkDesktopLink np, nm
    Exit Sub
er:
    Application.DisplayAlerts = True
End Sub

Private Sub MkDesktopLink(ByVal target As String, ByVal nm As String)
    Dim sh As Object, lk As Object
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    Set lk = sh.CreateShortcut(sh.SpecialFolders("Desktop") & "\" & nm & ".lnk")
    lk.TargetPath = target
    lk.WorkingDirectory = Left$(target, InStrRev(target, "\") - 1)
    lk.Description = "Registru proprietari - " & nm
    lk.Save
End Sub

Private Sub btnAsSterge_Click()
    Dim id As String, den As String, t As String, wholeFile As Boolean
    If curAs = 0 Then
        Ctl("lblAsMsg").Caption = "Selecteaza o asociatie din lista."
        Exit Sub
    End If
    id = CellS(WsA(), curAs, 1)
    den = Gt("txtAsDen")
    wholeFile = (asN <= 1)
    If wholeFile Then
        t = "Se vor sterge definitiv asociatia " & den & ", TOATE datele ei (apartamente, proprietari, facturi, incasari, documente) si fisierul Excel " & DbWb.Name & "." & vbCr & vbCr & "Stergerea nu se poate anula. Continui?"
    Else
        t = "Se vor sterge definitiv asociatia " & den & " si TOATE datele ei din acest fisier (apartamente, proprietari, facturi, incasari)." & vbCr & vbCr & "Stergerea nu se poate anula. Continui?"
    End If
    If MsgBox(t, vbYesNo + vbCritical + vbDefaultButton2, "Stergere asociatie (1 din 2)") = vbNo Then Exit Sub
    t = InputBox("Confirmare finala. Scrie exact denumirea asociatiei ca sa o stergi:" & vbCr & vbCr & den, "Stergere asociatie (2 din 2)")
    If Trim$(UCase$(t)) <> Trim$(UCase$(den)) Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "Denumirea nu corespunde. Asociatia nu a fost stearsa."
        Exit Sub
    End If
    If wholeFile Then
        DelPath = DbWb.FullName
        Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!DoDeleteDb"
        Unload Me
        Exit Sub
    End If
    DelRowsOf SH_P, id
    DelRowsOf SH_I, id
    DelRowsOf SH_B, id
    DelRowsOf SH_S, id
    DelRowsOf SH_M, id
    DelRowsOf SH_O, id
    FaDelAssoc CLng(id)
    WsA().Rows(curAs).Delete
    NewAsociatie
    busy = True
    ReloadAsCombo txtAsF.Text, 0
    busy = False
    ReloadAsList
    OnAsChanged
    SaveData
    Ctl("lblAsMsg").ForeColor = RGB(0, 120, 0)
    Ctl("lblAsMsg").Caption = "Asociatie stearsa."
End Sub

' ------------------------------------------------------------
'  Completare date dupa CUI (serviciul public ANAF)
' ------------------------------------------------------------

Private Function JsonStr(ByVal t As String, ByVal key As String, ByVal fromPos As Long) As String
    Dim p As Long, q As Long, ch As String, o As String, e As String
    p = InStr(fromPos, t, """" & key & """:""")
    If p = 0 Then Exit Function
    p = p + Len(key) + 4
    q = p
    Do While q <= Len(t)
        ch = Mid$(t, q, 1)
        If ch = "\" Then
            e = Mid$(t, q + 1, 1)
            If e = "u" Then
                o = o & ChrW(CLng("&H" & Mid$(t, q + 2, 4)))
                q = q + 6
            ElseIf e = "n" Then
                o = o & " "
                q = q + 2
            Else
                o = o & e
                q = q + 2
            End If
        ElseIf ch = """" Then
            Exit Do
        Else
            o = o & ch
            q = q + 1
        End If
    Loop
    JsonStr = Trim$(o)
End Function

Private Function AnafGet(ByVal cui As String, ByRef resp As String) As Boolean
    Dim http As Object, st As Object, urls As Variant, i As Long, body As String
    On Error GoTo fail
    urls = Array("https://webservicesp.anaf.ro/api/PlatitorTvaRest/v9/tva", _
                 "https://webservicesp.anaf.ro/PlatitorTvaRest/api/v8/ws/tva")
    body = "[{""cui"":" & cui & ",""data"":""" & Format$(Date, "yyyy-mm-dd") & """}]"
    For i = 0 To UBound(urls)
        Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        http.setTimeouts 5000, 5000, 15000, 20000
        http.Open "POST", urls(i), False
        http.setRequestHeader "Content-Type", "application/json"
        http.setRequestHeader "Accept", "application/json"
        http.send body
        If http.Status = 200 Then
            Set st = CreateObject("ADODB.Stream")
            st.Type = 1
            st.Open
            st.Write http.responseBody
            st.Position = 0
            st.Type = 2
            st.Charset = "utf-8"
            resp = st.ReadText
            st.Close
            AnafGet = True
            Exit Function
        End If
    Next i
    resp = ""
    Exit Function
fail:
    resp = ""
    AnafGet = False
End Function

Private Sub btnAsCui_Click()
    Dim cui As String, resp As String, p As Long, den As String, adr As String, loc As String
    Dim jud As String, tel As String, p2 As Long, ws As Worksheet, r As Long, n As Long
    Dim stz As String, cls As String, det As String, pin As Long, nz As String
    Dim dIna As String, dRea As String, dRad As String, dPub As String, inactiv As Boolean
    cui = CuiClean(Gt("txtAsCui"))
    If cui = "" Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "Introdu mai intai codul unic de inregistrare."
        Exit Sub
    End If
    If Not CuiOk(cui) Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "ATENTIE: codul unic de inregistrare este invalid (cifra de control nu corespunde). Verifica numarul; nu am interogat Agentia Nationala de Administrare Fiscala."
        Exit Sub
    End If
    Set ws = WsA()
    n = LastRow(ws)
    For r = 2 To n
        If CuiClean(CellS(ws, r, 3)) = cui And curAs = 0 Then
            Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
            Ctl("lblAsMsg").Caption = "Codul unic de inregistrare exista deja in registru: " & CellS(ws, r, 2) & "."
            Exit Sub
        End If
    Next r
    Ctl("lblAsMsg").ForeColor = RGB(0, 0, 160)
    Ctl("lblAsMsg").Caption = "Se interogheaza Agentia Nationala de Administrare Fiscala..."
    DoEvents
    If Not AnafGet(cui, resp) Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "Nu am putut contacta Agentia Nationala de Administrare Fiscala (internet sau serviciu indisponibil). Completeaza manual."
        Exit Sub
    End If
    p = InStr(resp, """date_generale""")
    If p = 0 Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "Codul unic de inregistrare nu a fost gasit la Agentia Nationala de Administrare Fiscala. Verifica numarul (poate fi gresit) sau completeaza manual."
        Exit Sub
    End If
    den = JsonStr(resp, "denumire", p)
    adr = JsonStr(resp, "adresa", p)
    tel = JsonStr(resp, "telefon", p)
    stz = JsonStr(resp, "stare_inregistrare", p)
    p2 = InStr(resp, """adresa_sediu_social""")
    If p2 > 0 Then
        loc = JsonStr(resp, "sdenumire_Localitate", p2)
        jud = JsonStr(resp, "sdenumire_Judet", p2)
    End If
    pin = InStr(resp, """stare_inactiv""")
    If pin > 0 Then
        dIna = JsonStr(resp, "dataInactivare", pin)
        dRea = JsonStr(resp, "dataReactivare", pin)
        dPub = JsonStr(resp, "dataPublicare", pin)
        dRad = JsonStr(resp, "dataRadiere", pin)
        inactiv = (InStr(pin, resp, """statusInactivi"":true") > 0)
    End If
    If den = "" Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "Agentia Nationala de Administrare Fiscala nu a returnat date pentru acest cod unic de inregistrare."
        Exit Sub
    End If
    nz = Norm(stz)
    det = stz
    If dRad <> "" Then
        cls = "RADIATA"
        det = "Radiata din " & dRad
        If stz <> "" Then det = det & " - " & stz
    ElseIf InStr(nz, "radiat") > 0 Then
        cls = "RADIATA"
    ElseIf InStr(nz, "suspend") > 0 Then
        cls = "SUSPENDATA"
    ElseIf inactiv Then
        cls = "INACTIVA"
        det = "Inactiv fiscal"
        If dIna <> "" Then det = det & " din " & dIna
        If dPub <> "" Then det = det & " (publicat " & dPub & ")"
        If stz <> "" Then det = det & " - " & stz
    ElseIf InStr(nz, "inregistrat") > 0 Then
        cls = "ACTIVA"
        If dRea <> "" Then det = det & " (reactivat " & dRea & ")"
    Else
        cls = "DE VERIFICAT"
        If det = "" Then det = "starea nu a fost precizata de Agentia Nationala de Administrare Fiscala"
    End If
    busy = True
    SetT "txtAsDen", den
    If adr <> "" Then SetT "txtAsAdr", adr
    If loc <> "" Then SetT "txtAsLoc", loc
    If jud <> "" Then SetT "txtAsJud", jud
    If tel <> "" And Gt("txtAsTel") = "" Then SetT "txtAsTel", tel
    SetT "txtAsStare", cls
    SetT "txtAsStareD", det
    busy = False
    anafDate = Date
    If cls = "ACTIVA" Then
        Ctl("lblAsMsg").ForeColor = RGB(0, 120, 0)
        Ctl("lblAsMsg").Caption = "Datele au fost completate de la Agentia Nationala de Administrare Fiscala. Stare: ACTIVA. Verifica si apasa Salveaza."
    Else
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "ATENTIE - starea la Agentia Nationala de Administrare Fiscala: " & cls & ". " & det
    End If
End Sub

' ------------------------------------------------------------
'  Pagina 2: structura asociatiei (blocuri, scari, proprietati)
' ------------------------------------------------------------

Private Sub BuildPageSt(ByVal pg As Object)
    Dim c As Object, i As Long, mn As Variant
    mn = Array("Ianuarie", "Februarie", "Martie", "Aprilie", "Mai", "Iunie", "Iulie", "August", _
               "Septembrie", "Octombrie", "Noiembrie", "Decembrie")
    Set c = MkLbl(pg, "lblStAs", "", 6, 4, 604, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(pg, "lblStHint", "", 6, 22, 604, 14)
    c.ForeColor = RGB(0, 0, 160)
    SnapNames pg, ncBase

    Set c = MkLbl(pg, "lbSt2", "1. Blocurile", 6, 44, 264, 14)
    c.Font.Bold = True
    Set c = MkLbl(pg, "lbSt2h", "Scrie numele blocurilor ca pe adresa (A1, A2, A3). Poti scrie mai multe deodata, separate prin virgula.", 6, 60, 264, 26)
    c.Font.Size = 7
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    MkLbl pg, "lbSt2b", "Numele blocului", 6, 90, 264, 12
    MkTxt pg, "txtBloc", 6, 103, 104, 18
    Set btnBlAdd = MkBtn(pg, "btnBlAdd", "Adauga bloc", 114, 102, 80, 20)
    Set btnBlDel = MkBtn(pg, "btnBlDel", "Sterge bloc", 198, 102, 72, 20)
    Set lstBlk = pg.Controls.Add("Forms.ListBox.1", "lstBl", True)
    lstBlk.Left = 6
    lstBlk.Top = 130
    lstBlk.Width = 264
    lstBlk.Height = 100
    reg.Add lstBlk, "lstBl"
    Set c = MkLbl(pg, "lblStTot", "", 6, 238, 264, 44)
    c.WordWrap = True

    Set c = MkLbl(pg, "lbSt3", "2. Scarile si proprietatile", 282, 44, 340, 14)
    c.Font.Bold = True
    Set c = MkLbl(pg, "lbSt3h", "Adauga cate o scara pe rand: blocul, numele scarii, cate apartamente, spatii comerciale si garaje / boxe are si de la ce numar incep apartamentele (ex. scara 2 incepe la 41).", 282, 60, 340, 26)
    c.Font.Size = 7
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    MkLbl pg, "lbS1", "Blocul", 282, 90, 90, 12
    Set cboStBloc = MkCbo(pg, "cboStBloc", 282, 103, 90, 18, False)
    MkLbl pg, "lbS2", "Numele scarii (ex. 1)", 378, 90, 90, 12
    MkTxt pg, "txtScara", 378, 103, 90, 18
    MkLbl pg, "lbS3", "Primul apartament are nr.", 474, 90, 148, 12
    MkTxt pg, "txtPrima", 474, 103, 90, 18
    MkLbl pg, "lbS4", "Nr. apartamente", 282, 128, 90, 12
    MkTxt pg, "txtNrAp", 282, 141, 90, 18
    MkLbl pg, "lbS5", "Nr. spatii comerciale", 378, 128, 96, 12
    MkTxt pg, "txtNrSc", 378, 141, 90, 18
    MkLbl pg, "lbS6", "Nr. garaje / boxe", 474, 128, 90, 12
    MkTxt pg, "txtNrGar", 474, 141, 90, 18
    Set btnScAdd = MkBtn(pg, "btnScAdd", "Adauga scara", 282, 168, 110, 20)
    Set lstSt = pg.Controls.Add("Forms.ListBox.1", "lstSc", True)
    lstSt.Left = 282
    lstSt.Top = 218
    lstSt.Width = 340
    lstSt.Height = 146
    lstSt.ColumnCount = 6
    lstSt.ColumnWidths = "36;40;66;68;54;62"
    reg.Add lstSt, "lstSc"
    ColHead pg, "hT", 204, 284, "Bloc", 38
    ColHead pg, "hT", 204, 320, "Scara", 40
    ColHead pg, "hT", 204, 360, "Apartamente", 66
    ColHead pg, "hT", 204, 426, "Spatii comerciale", 68
    ColHead pg, "hT", 204, 494, "Garaje / boxe", 54
    ColHead pg, "hT", 204, 548, "Numere apartamente", 62
    Set btnScDel = MkBtn(pg, "btnScDel", "Sterge scara selectata", 396, 168, 150, 20)
    SnapDiff pg, ncBase, ncSt
    For i = 1 To ncSt.Count
        Ctl(ncSt(i)).Top = Ctl(ncSt(i)).Top + 26
    Next i
    Set btnStA = MkBtn(pg, "btnStA", "Blocuri si scari", 6, 40, 200, 22)
    Set btnStB = MkBtn(pg, "btnStB", "Contoare generale", 210, 40, 200, 22)
    stView = 1
    StViewBtns

    Set c = MkLbl(pg, "lbRolT", "3. Conducerea asociatiei", 630, 44, 206, 14)
    c.Font.Bold = True
    Set c = MkLbl(pg, "lbRolH", "Persoanele care semneaza documentele. Se pot modifica si din Documente.", 630, 60, 206, 26)
    c.Font.Size = 7
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    MkLbl pg, "lbAp", "Presedinte", 630, 90, 206, 12
    MkTxt pg, "txtAsPres", 630, 103, 206, 18
    MkLbl pg, "lbRol2", "Administrator", 630, 128, 206, 12
    MkTxt pg, "txtRolAdm", 630, 141, 206, 18
    MkLbl pg, "lbRol3", "Cenzor", 630, 166, 206, 12
    MkTxt pg, "txtRolCen", 630, 179, 206, 18
    Set c = MkLbl(pg, "lbRol4", "Membrii comitetului executiv", 630, 204, 206, 12)
    c.Font.Bold = True
    MkLbl pg, "lbRc1", "Nume si prenume", 630, 220, 206, 12
    MkTxt pg, "txtRcN", 630, 232, 206, 18
    MkLbl pg, "lbRc2", "Functia", 630, 254, 206, 12
    MkTxt pg, "txtRcF", 630, 266, 206, 18
    Set btnRcAdd = MkBtn(pg, "btnRcAdd", "Adauga membru", 630, 290, 100, 20)
    Set btnRcDel = MkBtn(pg, "btnRcDel", "Sterge membrul", 736, 290, 100, 20)
    ColHead pg, "hR", 326, 632, "Nume si prenume", 110
    ColHead pg, "hR", 326, 742, "Functia", 92
    Set c = pg.Controls.Add("Forms.ListBox.1", "lstRolCom", True)
    c.Left = 630
    c.Top = 340
    c.Width = 206
    c.Height = 46
    c.ColumnCount = 2
    c.ColumnWidths = "110;80"
    reg.Add c, "lstRolCom"
    Set c = MkLbl(pg, "lbRolN", "Pe documente apar doar cei care semneaza actul respectiv.", 630, 390, 206, 22)
    c.Font.Size = 7
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True

    Set c = MkLbl(frCs, "lbIb0", "1. Conturi bancare (IBAN)", 10, 44, 206, 12)
    c.Font.Bold = True
    Set lstIb = frCs.Controls.Add("Forms.ListBox.1", "lstIb", True)
    lstIb.Left = 10
    lstIb.Top = 58
    lstIb.Width = 206
    lstIb.Height = 70
    lstIb.ColumnCount = 3
    lstIb.ColumnWidths = "62;74;60"
    reg.Add lstIb, "lstIb"
    MkLbl frCs, "lbIb1", "IBAN", 10, 132, 206, 12
    Set txtIban = MkTxt(frCs, "txtIban", 10, 144, 206, 18)
    txtIban.MaxLength = 40
    MkLbl frCs, "lbIb2", "Banca (completata automat, modificabila)", 10, 165, 206, 12
    MkTxt frCs, "txtIbBanca", 10, 177, 206, 18
    MkLbl frCs, "lbIb3", "Descriere cont (optional)", 10, 198, 206, 12
    MkTxt frCs, "txtIbDesc", 10, 210, 206, 18
    MkLbl frCs, "lblIbSt", "", 10, 231, 206, 24
    Set btnIbAdd = MkBtn(frCs, "btnIbAdd", "Adauga", 10, 257, 66, 20)
    Set btnIbUpd = MkBtn(frCs, "btnIbUpd", "Salveaza", 80, 257, 66, 20)
    Set btnIbDel = MkBtn(frCs, "btnIbDel", "Sterge", 150, 257, 66, 20)
    Set c = MkLbl(frCs, "lbSt5m", "2. Mijloace banesti la luna de inceput", 10, 284, 206, 12)
    c.Font.Bold = True
    MkLbl frCs, "lbCt1", "Suma in contul selectat (lei)", 10, 298, 206, 12
    MkTxt frCs, "txtCtSum", 10, 310, 108, 18
    Set btnCtSum = MkBtn(frCs, "btnCtSum", "Salveaza suma", 124, 309, 92, 20)
    MkLbl frCs, "lbCs1", "Bani in casa (lei)", 10, 334, 206, 12
    MkTxt frCs, "txtCasa", 10, 346, 108, 18
    Set btnCasa = MkBtn(frCs, "btnCasa", "Salveaza casa", 124, 345, 92, 20)
    Set c = MkLbl(frCs, "lblMb", "", 10, 370, 206, 28)
    c.Font.Bold = True
    Set c = MkLbl(frCs, "lbOp0", "4. Bilant de deschidere (Activ = Pasiv)", 560, 44, 260, 12)
    c.Font.Bold = True
    Set c = MkLbl(frCs, "lblOpVal", "", 560, 60, 262, 96)
    c.WordWrap = True
    Set btnOpChk = MkBtn(frCs, "btnOpChk", "Verifica", 560, 160, 70, 22)
    Set btnOpLock = MkBtn(frCs, "btnOpLock", "Valideaza si blocheaza", 636, 160, 150, 22)
    Set c = MkLbl(frCs, "lblOpMsg", "", 560, 188, 262, 60)
    c.WordWrap = True
    Set c = MkLbl(frCs, "lbOp1", "Activ = casa + banca + restante preluate. Pasiv = fond rulment + fond reparatii + alte fonduri preluate. Dupa validare, deschiderea nu mai poate fi modificata.", 560, 250, 262, 52)
    c.WordWrap = True
    c.Font.Size = 7
    c.ForeColor = RGB(89, 89, 89)
    Set c = MkLbl(frCs, "lbSt4b", "3. Scadenta, penalitati si verificari apometre", 240, 44, 294, 12)
    c.Font.Bold = True
    MkLbl frCs, "lbT1", "Zile pana la scadenta", 240, 60, 96, 12
    MkTxt frCs, "txtStZile", 240, 73, 90, 18
    MkLbl frCs, "lbT2", "Zile de gratie", 340, 60, 86, 12
    MkTxt frCs, "txtStGr", 340, 73, 80, 18
    MkLbl frCs, "lbT3", "Penalitate % / zi", 430, 60, 104, 12
    MkTxt frCs, "txtStPct", 430, 73, 104, 18
    MkLbl frCs, "lbT5", "Verif. apa rece (ani)", 240, 96, 96, 12
    MkTxt frCs, "txtStVr", 240, 109, 90, 18
    MkLbl frCs, "lbT6", "Verif. apa calda (ani)", 340, 96, 86, 12
    MkTxt frCs, "txtStVc", 340, 109, 80, 18
    MkLbl frCs, "lbT7", "Avertizare (zile inainte)", 430, 96, 104, 12
    MkTxt frCs, "txtStAv", 430, 109, 104, 18
    MkLbl frCs, "lbT12", "Plafon (% din datorie)", 240, 132, 96, 12
    MkTxt frCs, "txtStCap", 240, 145, 90, 18
    MkLbl frCs, "lbT13", "Oprire (zile, 0 = fara)", 340, 132, 194, 12
    MkTxt frCs, "txtStStop", 340, 145, 80, 18
    MkChk frCs, "chkPenFr", "Fondul de rulment din cota lunara intra in baza de calcul a penalizarilor", 240, 168, 294, 28
    Ctl("chkPenFr").WordWrap = True
    Set btnSet = MkBtn(frCs, "btnSet", "Salveaza setarile", 240, 200, 150, 22)
    Set c = MkLbl(frCs, "lbT4", "Scadenta = zile de la emiterea listei; penalitatea se aplica dupa scadenta + gratie, maximum plafonul, maximum zilele de oprire. Plafon 100 si oprire 0 = regula legala.", 396, 196, 138, 44)
    c.Font.Size = 7
    c.WordWrap = True
    c.ForeColor = RGB(89, 89, 89)
    Set c = MkLbl(frCs, "lbT8", "5. Termene legale (zile)", 240, 244, 294, 12)
    c.Font.Bold = True
    Set c = MkLbl(frCs, "lbT9", "Afisare lista dupa ultima factura", 240, 258, 100, 24)
    c.WordWrap = True
    MkTxt frCs, "txtStAf", 240, 284, 90, 18
    Set c = MkLbl(frCs, "lbT10", "Contestare dupa afisare", 340, 258, 100, 24)
    c.WordWrap = True
    MkTxt frCs, "txtStCo", 340, 284, 80, 18
    Set c = MkLbl(frCs, "lbT11", "Legea 196/2018: afisare in 5 zile de la ultima factura (art. 66 alin. 1 lit. m), contestare in 10 zile de la afisare (art. 28 alin. 3). Se tiparesc pe centralizator.", 240, 306, 294, 30)
    c.WordWrap = True
    c.Font.Size = 7
    c.ForeColor = RGB(89, 89, 89)
    Set c = MkLbl(frCs, "lbFmt", "6. Format tiparire chitante / dispozitii", 240, 344, 294, 12)
    c.Font.Bold = True
    Set cboFmt = MkCbo(frCs, "cboFmt", 240, 360, 196, 18, False)
    FmtItems cboFmt
    MkTxt frCs, "txtFmtMm", 442, 360, 92, 18
    Set c = MkLbl(pg, "lblStMsg", "", 6, 392, 616, 26)
    c.ForeColor = RGB(160, 0, 0)
    BuildMeters pg
End Sub

Private Sub ColHead(ByVal pg As Object, ByVal pfx As String, ByVal t As Single, ByVal l As Single, _
                    ByVal cap As String, ByVal w As Single)
    Dim c As Object
    hdN = hdN + 1
    If Len(cap) * 5.6 > w - 2 And InStr(cap, " ") > 0 Then
        Set c = MkLbl(pg, pfx & CStr(hdN), cap, l, t - 12, w, 24)
        c.WordWrap = True
    Else
        Set c = MkLbl(pg, pfx & CStr(hdN), cap, l, t, w, 12)
    End If
    c.Font.Bold = True
End Sub

Private Sub StMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblStMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblStMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblStMsg").Caption = t
    Ctl("lblCsMsg").ForeColor = Ctl("lblStMsg").ForeColor
    Ctl("lblCsMsg").Caption = t
End Sub

Private Sub FocusC(ByVal nm As String)
    On Error Resume Next
    Ctl(nm).SetFocus
    On Error GoTo 0
End Sub

Private Function IsInt(ByVal s As String) As Boolean
    Dim i As Long
    s = Trim$(s)
    If Len(s) = 0 Or Len(s) > 5 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    IsInt = True
End Function

Private Function MonthNameRo(ByVal m As Long) As String
    Dim mn As Variant
    mn = Array("Ianuarie", "Februarie", "Martie", "Aprilie", "Mai", "Iunie", "Iulie", "August", _
               "Septembrie", "Octombrie", "Noiembrie", "Decembrie")
    MonthNameRo = CStr(mn(m - 1))
End Function

Private Function LunaOf(ByVal aid As Long, ByRef d As Date) As Boolean
    Dim ar As Long, v As Variant
    ar = AsRowOf(aid)
    If ar = 0 Then Exit Function
    v = WsA().Cells(ar, 14).Value
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = v
        LunaOf = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 30000 Then
            d = CDate(CDbl(v))
            LunaOf = True
        End If
    End If
End Function

Private Function NrSt(ByVal aid As Long) As Long
    Dim ws As Worksheet, r As Long, n As Long, m As Long
    Set ws = DbWb.Worksheets(SH_S)
    n = LastRow(ws)
    ReDim stRw(0 To 0)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            ReDim Preserve stRw(0 To m)
            stRw(m) = r
            m = m + 1
        End If
    Next r
    NrSt = m
End Function

Private Function NrBl(ByVal aid As Long) As Long
    Dim ws As Worksheet, r As Long, n As Long, m As Long
    Set ws = DbWb.Worksheets(SH_B)
    n = LastRow(ws)
    ReDim blRw(0 To 0)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            ReDim Preserve blRw(0 To m)
            blRw(m) = r
            m = m + 1
        End If
    Next r
    NrBl = m
End Function

Private Function DefPrima(ByVal aid As Long, ByVal bl As String) As Long
    Dim ws As Worksheet, r As Long, n As Long, mx As Long, e As Long
    Set ws = DbWb.Worksheets(SH_S)
    n = LastRow(ws)
    mx = 0
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(bl) Then
                e = CLng(CellD(ws, r, 6)) + CLng(CellD(ws, r, 4)) - 1
                If e > mx Then mx = e
            End If
        End If
    Next r
    DefPrima = mx + 1
End Function

Private Sub SetPrimaDef()
    Dim aid As Long, bl As String
    aid = SelAsId()
    bl = Trim$(Ctl("cboStBloc").Text)
    If aid = 0 Or bl = "" Then
        SetT "txtPrima", "1"
    Else
        SetT "txtPrima", CStr(DefPrima(aid, bl))
    End If
End Sub

Private Sub RefreshSt()
    Dim aid As Long, ar As Long, i As Long, nb As Long, ns As Long, ws As Worksheet
    Dim tAp As Long, tSc As Long, tGar As Long, d As Date, old As Boolean, keep As String, hint As String
    Dim hasLuna As Boolean, hasSet As Boolean, hasCasa As Boolean, nbIb As Long
    old = busy
    busy = True
    keep = Trim$(Ctl("cboStBloc").Text)
    Ctl("lstBl").Clear
    Ctl("lstSc").Clear
    Ctl("cboStBloc").Clear
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblStAs").Caption = "Nicio asociatie selectata. Salveaza sau alege o asociatie in tabul 1 (Asociatie)."
        Ctl("lblStHint").Caption = ""
        Ctl("lblStTot").Caption = ""
        RefreshIban
        Ctl("lblMb").Caption = ""
        busy = old
        Exit Sub
    End If
    ar = AsRowOf(aid)
    Ctl("lblStAs").Caption = "Asociatia: " & CellS(WsA(), ar, 2)
    hasLuna = LunaOf(aid, d)
    If hasLuna Then
        Ctl("cboLuna").ListIndex = Month(d) - 1
        SetT "txtAn", CStr(Year(d))
    Else
        If Ctl("cboLuna").ListIndex < 0 Then Ctl("cboLuna").ListIndex = Month(Date) - 1
        If Gt("txtAn") = "" Then SetT "txtAn", CStr(Year(Date))
    End If
    hasSet = (CellS(WsA(), ar, 15) <> "")
    If hasSet Then
        SetT "txtStZile", CellS(WsA(), ar, 15)
        SetT "txtStGr", CellS(WsA(), ar, 16)
        SetT "txtStPct", CellS(WsA(), ar, 17)
        Ctl("chkPenFr").Value = PenFrIn(aid)
        SetT "txtStCap", CStr(PenCapPct(aid))
        SetT "txtStStop", CStr(PenStopD(aid))
    Else
        If Gt("txtStZile") = "" Then SetT "txtStZile", "15"
        If Gt("txtStGr") = "" Then SetT "txtStGr", "0"
        If Gt("txtStPct") = "" Then SetT "txtStPct", "0.02"
        Ctl("chkPenFr").Value = True
        SetT "txtStCap", "100"
        SetT "txtStStop", "0"
    End If
    If CellS(WsA(), ar, 22) <> "" Then
        SetT "txtStVr", CellS(WsA(), ar, 22)
    Else
        SetT "txtStVr", "5"
    End If
    If CellS(WsA(), ar, 23) <> "" Then
        SetT "txtStVc", CellS(WsA(), ar, 23)
    Else
        SetT "txtStVc", "4"
    End If
    If CellS(WsA(), ar, 24) <> "" Then
        SetT "txtStAv", CellS(WsA(), ar, 24)
    Else
        SetT "txtStAv", "90"
    End If
    SetT "txtStAf", SetFrom(SetAll(aid), "term_afis", "5")
    SetT "txtStCo", SetFrom(SetAll(aid), "term_contest", "10")
    nb = NrBl(aid)
    Set ws = DbWb.Worksheets(SH_B)
    For i = 0 To nb - 1
        Ctl("lstBl").AddItem CellS(ws, blRw(i), 2)
        Ctl("cboStBloc").AddItem CellS(ws, blRw(i), 2)
    Next i
    If nb > 0 Then
        Ctl("cboStBloc").ListIndex = 0
        For i = 0 To nb - 1
            If Norm(Ctl("cboStBloc").List(i)) = Norm(keep) Then Ctl("cboStBloc").ListIndex = i
        Next i
    End If
    ns = NrSt(aid)
    Set ws = DbWb.Worksheets(SH_S)
    For i = 0 To ns - 1
        Ctl("lstSc").AddItem CellS(ws, stRw(i), 2)
        Ctl("lstSc").List(i, 1) = CellS(ws, stRw(i), 3)
        Ctl("lstSc").List(i, 2) = CStr(CLng(CellD(ws, stRw(i), 4)))
        Ctl("lstSc").List(i, 3) = CStr(CLng(CellD(ws, stRw(i), 5)))
        Ctl("lstSc").List(i, 4) = CStr(CLng(CellD(ws, stRw(i), 7)))
        If CellD(ws, stRw(i), 4) > 0 Then
            Ctl("lstSc").List(i, 5) = CStr(CLng(CellD(ws, stRw(i), 6))) & " - " & _
                CStr(CLng(CellD(ws, stRw(i), 6)) + CLng(CellD(ws, stRw(i), 4)) - 1)
        End If
        tAp = tAp + CLng(CellD(ws, stRw(i), 4))
        tSc = tSc + CLng(CellD(ws, stRw(i), 5))
        tGar = tGar + CLng(CellD(ws, stRw(i), 7))
    Next i
    Ctl("lblStTot").Caption = "Blocuri: " & nb & "  |  Scari: " & ns & "  |  Contoare generale: " & NrContoare(aid) & vbCr & _
        "Apartamente: " & tAp & "  |  Spatii comerciale: " & tSc & vbCr & _
        "Garaje / boxe: " & tGar & "  |  Total proprietati: " & (tAp + tSc + tGar)
    RefreshIban
    nbIb = Ctl("lstIb").ListCount
    hasCasa = (CellS(WsA(), ar, 21) <> "")
    If hasCasa Then
        SetT "txtCasa", Format$(CellD(WsA(), ar, 21), "0.00")
    Else
        SetT "txtCasa", ""
    End If
    ShowMb
    If nb = 0 Then
        hint = "Pasul 1: scrie blocurile asociatiei (ex. A1, A2, A3) si apasa Adauga bloc."
    ElseIf ns = 0 Then
        hint = "Pasul 2: pentru fiecare scara scrie cate apartamente, spatii comerciale si garaje / boxe are, apoi apasa Adauga scara."
    Else
        hint = "Structura completa. Conducerea se completeaza la pasul 3. Urmeaza tabul 3 Proprietari: lista de plata se creeaza singura, tu completezi proprietarii."
    End If
    Ctl("lblStHint").Caption = hint
    SetPrimaDef
    busy = old
    If frMc.Visible Then RefreshMc
End Sub

Private Sub mp_Change()
    If busy Then Exit Sub
    If mp.Value = 1 Then RefreshSt
    If mp.Value = 2 Then LpSync
    If mp.Value = 4 Then RefreshIn
    If mp.Value = 6 Then AvGo avSub
    RefreshSteps
End Sub

Private Function SaveMonth(ByVal quiet As Boolean) As Boolean
    Dim aid As Long, ar As Long, y As Long, m As Long
    aid = SelAsId()
    If aid = 0 Then
        LpMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Function
    End If
    If Ctl("cboLuna").ListIndex < 0 Then
        LpMsg "Alege luna cu care incepe lista de plata.", False
        Exit Function
    End If
    If Not IsInt(Gt("txtAn")) Then
        LpMsg "Anul trebuie sa fie un numar (ex. 2027).", False
        Exit Function
    End If
    y = CLng(Gt("txtAn"))
    If y < 2000 Or y > 2100 Then
        LpMsg "Anul trebuie sa fie intre 2000 si 2100.", False
        Exit Function
    End If
    m = Ctl("cboLuna").ListIndex + 1
    ar = AsRowOf(aid)
    WsA().Cells(ar, 14).Value = DateSerial(y, m, 1)
    WsA().Cells(ar, 14).NumberFormat = "mm.yyyy"
    RebuildIfAny aid
    RefreshSt
    If Not quiet Then LpMsg "Luna de inceput salvata: " & MonthNameRo(m) & " " & y & ".", True
    SaveMonth = True
End Function

Private Sub btnStSalv_Click()
    Dim ws As Worksheet, ok As Boolean
    If curAs = 0 Or SelAsId() = 0 Then
        StMsg "Salveaza mai intai asociatia in tabul 1 (Asociatie).", False
        Exit Sub
    End If
    ok = True
    If Gt("txtBloc") <> "" Then
        btnBlAdd_Click
        If Ctl("lblStMsg").ForeColor <> RGB(0, 120, 0) Then ok = False
    End If
    If ok And (Gt("txtScara") <> "" Or Gt("txtNrAp") <> "" Or Gt("txtNrSc") <> "" Or Gt("txtNrGar") <> "") Then
        btnScAdd_Click
        If Ctl("lblStMsg").ForeColor <> RGB(0, 120, 0) Then ok = False
    End If
    If Not ok Then Exit Sub
    Set ws = WsA()
    ws.Cells(curAs, 7).Value = Gt("txtAsPres")
    RolSave CLng(ws.Cells(curAs, 1).Value)
    SaveData
    RefreshSteps
    StMsg "Datele au fost salvate.", True
End Sub

Private Sub btnBlAdd_Click()
    Dim aid As Long, parts() As String, i As Long, nm As String, wsb As Worksheet
    Dim nb As Long, k As Long, dup As Boolean, added As Long
    aid = SelAsId()
    If aid = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Gt("txtBloc") = "" Then
        StMsg "Scrie numele blocului (sau mai multe, separate prin virgula: A1, A2, A3).", False
        Exit Sub
    End If
    parts = Split(Gt("txtBloc"), ",")
    Set wsb = DbWb.Worksheets(SH_B)
    For i = 0 To UBound(parts)
        nm = Trim$(parts(i))
        If nm <> "" Then
            dup = False
            nb = LastRow(wsb)
            For k = 2 To nb
                If CellS(wsb, k, 1) = CStr(aid) Then
                    If Norm(CellS(wsb, k, 2)) = Norm(nm) Then dup = True
                End If
            Next k
            If Not dup Then
                wsb.Cells(nb + 1, 2).NumberFormat = "@"
                wsb.Cells(nb + 1, 1).Value = aid
                wsb.Cells(nb + 1, 2).Value = nm
                added = added + 1
            End If
        End If
    Next i
    SetT "txtBloc", ""
    RefreshSt
    If added > 0 Then
        StMsg added & " bloc(uri) adaugat(e).", True
    Else
        StMsg "Blocurile exista deja.", False
    End If
    FocusC "txtBloc"
End Sub

Private Sub btnBlDel_Click()
    Dim aid As Long, i As Long, ws As Worksheet, r As Long, n As Long, nm As String
    i = Ctl("lstBl").ListIndex
    If i < 0 Then
        StMsg "Selecteaza un bloc din lista.", False
        Exit Sub
    End If
    aid = SelAsId()
    nm = Ctl("lstBl").List(i)
    Set ws = DbWb.Worksheets(SH_S)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(nm) Then
                StMsg "Blocul are scari. Sterge mai intai scarile lui.", False
                Exit Sub
            End If
        End If
    Next r
    If NrBl(aid) = 0 Then Exit Sub
    DbWb.Worksheets(SH_B).Rows(blRw(i)).Delete
    RefreshSt
    StMsg "Bloc sters.", True
End Sub

Private Sub cboStBloc_Change()
    If busy Then Exit Sub
    SetPrimaDef
End Sub

Private Sub btnScAdd_Click()
    Dim aid As Long, bl As String, sc As String, na As Long, nsc As Long, pr As Long, ng As Long
    Dim ws As Worksheet, r As Long, n As Long, rr As Long
    aid = SelAsId()
    If aid = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Ctl("cboStBloc").ListCount = 0 Then
        StMsg "Adauga mai intai blocurile (pasul 1 de mai sus).", False
        Exit Sub
    End If
    bl = Trim$(Ctl("cboStBloc").Text)
    If bl = "" Then
        StMsg "Alege blocul.", False
        Exit Sub
    End If
    sc = Gt("txtScara")
    If sc = "" Then
        StMsg "Scrie numele scarii (ex. A, B sau 1). Daca blocul nu are scari, scrie U.", False
        Exit Sub
    End If
    If Gt("txtNrAp") = "" Then
        na = 0
    ElseIf IsInt(Gt("txtNrAp")) Then
        na = CLng(Gt("txtNrAp"))
    Else
        StMsg "Numarul de apartamente trebuie sa fie un numar intreg.", False
        Exit Sub
    End If
    If Gt("txtNrSc") = "" Then
        nsc = 0
    ElseIf IsInt(Gt("txtNrSc")) Then
        nsc = CLng(Gt("txtNrSc"))
    Else
        StMsg "Numarul de spatii comerciale trebuie sa fie un numar intreg.", False
        Exit Sub
    End If
    If Gt("txtNrGar") = "" Then
        ng = 0
    ElseIf IsInt(Gt("txtNrGar")) Then
        ng = CLng(Gt("txtNrGar"))
    Else
        StMsg "Numarul de garaje / boxe trebuie sa fie un numar intreg.", False
        Exit Sub
    End If
    If na + nsc + ng = 0 Then
        StMsg "Scara trebuie sa aiba cel putin o proprietate.", False
        Exit Sub
    End If
    If Gt("txtPrima") = "" Then
        pr = 1
    ElseIf IsInt(Gt("txtPrima")) Then
        pr = CLng(Gt("txtPrima"))
    Else
        StMsg "Primul numar de apartament trebuie sa fie un numar intreg.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_S)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(bl) And Norm(CellS(ws, r, 3)) = Norm(sc) Then
                StMsg "Scara " & sc & " exista deja la blocul " & bl & ".", False
                Exit Sub
            End If
        End If
    Next r
    rr = n + 1
    ws.Range(ws.Cells(rr, 2), ws.Cells(rr, 3)).NumberFormat = "@"
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Value = bl
    ws.Cells(rr, 3).Value = sc
    ws.Cells(rr, 4).Value = na
    ws.Cells(rr, 5).Value = nsc
    ws.Cells(rr, 6).Value = pr
    ws.Cells(rr, 7).Value = ng
    SetT "txtScara", ""
    SetT "txtNrAp", ""
    SetT "txtNrSc", ""
    SetT "txtNrGar", ""
    RefreshSt
    RefreshSteps
    StMsg "Scara " & sc & " adaugata la blocul " & bl & ": " & na & " apartamente, " & nsc & " spatii comerciale, " & ng & " garaje/boxe.", True
    FocusC "txtScara"
End Sub

Private Sub btnScDel_Click()
    Dim aid As Long, i As Long
    i = Ctl("lstSc").ListIndex
    If i < 0 Then
        StMsg "Selecteaza o scara din lista.", False
        Exit Sub
    End If
    aid = SelAsId()
    If NrSt(aid) = 0 Then Exit Sub
    If MsgBox("Stergi scara " & Ctl("lstSc").List(i, 1) & " de la blocul " & Ctl("lstSc").List(i, 0) & _
              "?" & vbCr & "Apartamentele deja generate raman in foaia APARTAMENTE.", _
              vbYesNo + vbQuestion, "Stergere scara") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_S).Rows(stRw(i)).Delete
    RefreshSt
    RefreshSteps
    StMsg "Scara stearsa din structura.", True
End Sub

' ------------------------------------------------------------
'  Generarea proprietatilor si a listei de plata
' ------------------------------------------------------------

Private Function KeyAp(ByVal aid As Long, ByVal bl As String, ByVal sc As String, ByVal ap As String) As String
    KeyAp = CStr(aid) & "|" & Norm(bl) & "|" & Norm(sc) & "|" & Norm(ap)
End Function

Private Function InKeys(ByVal keys As Collection, ByVal k As String) As Boolean
    Dim x As Variant
    On Error Resume Next
    x = keys(k)
    InKeys = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Private Sub InitAptRow(ByVal ws As Worksheet, ByVal rr As Long, ByVal aid As Long, _
                       ByVal bl As String, ByVal sc As String, ByVal ap As String, ByVal tip As String)
    ws.Range(ws.Cells(rr, 3), ws.Cells(rr, 5)).NumberFormat = "@"
    ws.Range(ws.Cells(rr, 8), ws.Cells(rr, 9)).NumberFormat = "@"
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Formula = "=IFERROR(INDEX(" & SH_A & "!$B$2:$B$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0)),"""")"
    ws.Cells(rr, 3).Value = bl
    ws.Cells(rr, 4).Value = sc
    ws.Cells(rr, 5).Value = ap
    ws.Cells(rr, 12).Formula = "=IF(K" & rr & ">0,IFERROR(K" & rr & "/INDEX(" & SH_A & "!$M$2:$M$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0))*100,0),0)"
    ws.Cells(rr, 14).Formula = "=IF(M" & rr & "<>"""",M" & rr & ",L" & rr & ")"
    ws.Cells(rr, 16).Value = tip
    ws.Cells(rr, 18).Value = "Bransat"
    ws.Cells(rr, 11).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 12), ws.Cells(rr, 14)).NumberFormat = "0.0000"
End Sub

Private Sub btnGen_Click()
    Dim aid As Long, ns As Long, i As Long, k As Long, wsS As Worksheet, wp As Worksheet
    Dim bl As String, sc As String, ap As String, tip As String, na As Long, nsc As Long, pr As Long, ng As Long
    Dim r As Long, n As Long, added As Long, keys As Collection, d As Date, ky As String, pv As Variant
    aid = SelAsId()
    If aid = 0 Then
        LpMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Not LunaOf(aid, d) Then
        If Not SaveMonth(True) Then
            LpMsg "Alege luna cu care incepe lista de plata ().", False
            Exit Sub
        End If
    End If
    ns = NrSt(aid)
    If ns = 0 Then
        LpMsg "Adauga mai intai cel putin o scara (tabul 2 Structura).", False
        Exit Sub
    End If
    Set wsS = DbWb.Worksheets(SH_S)
    Set wp = WsP()
    FastOn
    On Error GoTo eh
    Set keys = New Collection
    n = LastRow(wp)
    If n >= 2 Then
        pv = Blk(wp, n)
        For r = 2 To n
            If VS(pv, r, 1) = CStr(aid) Then
                ky = KeyAp(aid, VS(pv, r, 3), VS(pv, r, 4), VS(pv, r, 5))
                If Not InKeys(keys, ky) Then keys.Add 1, ky
            End If
        Next r
    End If
    For i = 0 To ns - 1
        bl = CellS(wsS, stRw(i), 2)
        sc = CellS(wsS, stRw(i), 3)
        na = CLng(CellD(wsS, stRw(i), 4))
        nsc = CLng(CellD(wsS, stRw(i), 5))
        pr = CLng(CellD(wsS, stRw(i), 6))
        ng = CLng(CellD(wsS, stRw(i), 7))
        For k = 1 To na + nsc + ng
            If k <= na Then
                ap = CStr(pr + k - 1)
                tip = "Apartament"
            ElseIf k <= na + nsc Then
                ap = "SC" & CStr(k - na)
                tip = "Spatiu comercial"
            Else
                ap = "G" & CStr(k - na - nsc)
                tip = "Garaj / boxa"
            End If
            ky = KeyAp(aid, bl, sc, ap)
            If Not InKeys(keys, ky) Then
                keys.Add 1, ky
                n = n + 1
                InitAptRow wp, n, aid, bl, sc, ap, tip
                added = added + 1
            End If
        Next k
    Next i
    RebuildLista aid
    On Error GoTo 0
    FastOff
    ListAp
    UpdateTot
    ReloadAsList
    busy = True
    FillBlocScara
    busy = False
    NewAp
    If added > 0 Then
        Msg added & " proprietati generate. Completeaza numele si suprafetele."
    Else
        Msg "Nicio proprietate noua. Lista de plata a fost actualizata."
    End If
    Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    frLp.Visible = False
    mp.Value = 2
    If apN > 0 Then
        i = NextIncomplete(-1)
        If i >= 0 Then ShowIdx i
    End If
    Exit Sub
eh:
    FastReset
    LpMsg "Eroare la generare: " & Err.Description, False
End Sub

Private Function SheetExists(ByVal nm As String) As Boolean
    Dim s As Object
    For Each s In DbWb.Worksheets
        If s.Name = nm Then
            SheetExists = True
            Exit Function
        End If
    Next s
End Function

Private Sub RebuildIfAny(ByVal aid As Long)
    If aid = 0 Then Exit Sub
    If SheetExists("LP_" & aid) Then RebuildLista aid
End Sub

Private Sub RebuildLista(ByVal aid As Long)
    Dim wl As Worksheet, wp As Worksheet, nm As String, i As Long, j As Long, m As Long, n As Long, r As Long
    Dim keys() As String, rws() As Long, tk As String, tr As Long
    Dim pv As Variant, arr() As Variant, d As Date, lunaTxt As String, prev As Object, ar As Long, last As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    nm = "LP_" & aid
    If Not SheetExists(nm) Then
        Set wl = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wl.Name = nm
    Else
        Set wl = DbWb.Worksheets(nm)
    End If
    wl.Cells.Clear
    Set wp = WsP()
    n = LastRow(wp)
    ReDim keys(0 To n)
    ReDim rws(0 To n)
    If n >= 2 Then pv = Blk(wp, n)
    For r = 2 To n
        If VS(pv, r, 1) = CStr(aid) Then
            keys(m) = SortKeyV(pv, r)
            rws(m) = r
            m = m + 1
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    ar = AsRowOf(aid)
    lunaTxt = ""
    If LunaOf(aid, d) Then lunaTxt = MonthNameRo(Month(d)) & " " & Year(d)
    wl.Cells(1, 1).Value = "LISTA DE PLATA - " & CellS(WsA(), ar, 2)
    wl.Cells(2, 1).Value = "Luna: " & lunaTxt
    wl.Cells(2, 4).Value = MbText(aid)
    wl.Cells(1, 1).Font.Bold = True
    wl.Cells(1, 1).Font.Size = 14
    wl.Cells(2, 1).Font.Bold = True
    If CellS(WsA(), ar, 15) <> "" Then
        wl.Cells(3, 1).Value = "Scadenta: " & CellS(WsA(), ar, 15) & " zile de la emitere   |   Perioada de gratie: " & _
            CellS(WsA(), ar, 16) & " zile   |   Penalitate restantieri: " & CellS(WsA(), ar, 17) & " % / zi"
    End If
    wl.Range("A4:P4").Value = Array("Nr.", "Bloc", "Scara", "Ap.", "Tip", "Proprietar", "Suprafata (mp)", _
        "Cota parte (%)", "Camere", "Incalzire", "Restanta preluata (lei)", "Penalitati preluate (lei)", _
        "Fond rulment achitat (lei)", "Fond reparatii achitat (lei)", "Alte fonduri achitate (lei)", "SET (mp)")
    wl.Range("A4:P4").Font.Bold = True
    wl.Range("A4:P4").Interior.Color = RGB(31, 78, 121)
    wl.Range("A4:P4").Font.Color = RGB(255, 255, 255)
    wl.Range("A4:P4").WrapText = True
    wl.Range("B5:E" & (m + 5)).NumberFormat = "@"
    If m > 0 Then
        ReDim arr(1 To m, 1 To 16)
        For i = 1 To m
            r = rws(i - 1)
            arr(i, 1) = i
            arr(i, 2) = VS(pv, r, 3)
            arr(i, 3) = VS(pv, r, 4)
            arr(i, 4) = VS(pv, r, 5)
            arr(i, 5) = VS(pv, r, 16)
            arr(i, 6) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
            arr(i, 7) = VD(pv, r, 11)
            arr(i, 8) = VD(pv, r, 14)
            arr(i, 9) = VS(pv, r, 17)
            arr(i, 10) = VS(pv, r, 18)
            arr(i, 11) = VD(pv, r, 19)
            arr(i, 12) = VD(pv, r, 20)
            arr(i, 13) = VD(pv, r, 21)
            arr(i, 14) = VD(pv, r, 22)
            arr(i, 15) = VD(pv, r, 23)
            arr(i, 16) = VD(pv, r, 25)
        Next i
        wl.Range("A5").Resize(m, 16).Value = arr
        last = m + 4
        wl.Cells(last + 1, 6).Value = "TOTAL"
        wl.Cells(last + 1, 7).Formula = "=SUM(G5:G" & last & ")"
        wl.Cells(last + 1, 8).Formula = "=SUM(H5:H" & last & ")"
        For i = 11 To 15
            wl.Cells(last + 1, i).Formula = "=SUM(" & wl.Cells(5, i).Address(False, False) & ":" & _
                wl.Cells(last, i).Address(False, False) & ")"
        Next i
        wl.Cells(last + 1, 16).Formula = "=SUM(P5:P" & last & ")"
        wl.Range(wl.Cells(last + 1, 1), wl.Cells(last + 1, 16)).Font.Bold = True
        wl.Range("G5:G" & (last + 1)).NumberFormat = "0.00"
        wl.Range("H5:H" & (last + 1)).NumberFormat = "0.0000"
        wl.Range("K5:P" & (last + 1)).NumberFormat = "0.00"
        wl.Range("A4:P" & (last + 1)).Borders.LineStyle = 1
    End If
    wl.Columns(1).ColumnWidth = 6
    wl.Columns(2).ColumnWidth = 8
    wl.Columns(3).ColumnWidth = 8
    wl.Columns(4).ColumnWidth = 8
    wl.Columns(5).ColumnWidth = 17
    wl.Columns(6).ColumnWidth = 34
    wl.Columns(7).ColumnWidth = 14
    wl.Columns(8).ColumnWidth = 14
    wl.Columns(9).ColumnWidth = 9
    wl.Columns(10).ColumnWidth = 18
    wl.Range("K:O").ColumnWidth = 16
    wl.Columns(16).ColumnWidth = 12
    DbWb.Activate: prev.Activate
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la refacerea listei de plata: " & Err.Description, vbExclamation
End Sub

' ------------------------------------------------------------
'  Completare rapida: urmatoarea proprietate necompletata
' ------------------------------------------------------------

Private Sub SetTip(ByVal v As String)
    Dim i As Long, old As Boolean
    old = busy
    busy = True
    Ctl("cboTip").ListIndex = 0
    For i = 0 To Ctl("cboTip").ListCount - 1
        If Norm(Ctl("cboTip").List(i)) = Norm(v) Then Ctl("cboTip").ListIndex = i
    Next i
    busy = old
End Sub

Private Function NextIncomplete(ByVal fromPos As Long) As Long
    Dim ws As Worksheet, i As Long, k As Long
    NextIncomplete = -1
    If apN = 0 Then Exit Function
    Set ws = WsP()
    For k = 1 To apN
        i = (fromPos + k) Mod apN
        If CellS(ws, apRow(i), 6) = "" Or CellD(ws, apRow(i), 11) <= 0 Then
            NextIncomplete = i
            Exit Function
        End If
    Next k
End Function

Private Sub ShowIdx(ByVal i As Long)
    busy = True
    lstAp.ListIndex = i
    busy = False
    ShowAp apRow(i)
    FocusC "txtNume"
End Sub

Private Sub GoNext(ByVal rr As Long)
    Dim p As Long, i As Long, nx As Long
    p = -1
    For i = 0 To apN - 1
        If apRow(i) = rr Then p = i
    Next i
    nx = NextIncomplete(p)
    If nx >= 0 Then
        ShowIdx nx
        Msg "Salvat. Urmatorul: bl. " & CellS(WsP(), apRow(nx), 3) & ", sc. " & CellS(WsP(), apRow(nx), 4) & _
            ", ap. " & CellS(WsP(), apRow(nx), 5)
        Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    Else
        Msg "Salvat. Toate proprietatile sunt completate."
        Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    End If
End Sub

Private Sub btnUrm_Click()
    Dim i As Long
    i = NextIncomplete(lstAp.ListIndex)
    If i < 0 Then
        Msg "Nu exista proprietati necompletate (in lista afisata)."
        Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    Else
        ShowIdx i
    End If
End Sub

' ------------------------------------------------------------
'  Date suplimentare: ajutatoare si setari de scadenta
' ------------------------------------------------------------

Private Sub SetInc(ByVal v As String)
    Dim i As Long, old As Boolean
    old = busy
    busy = True
    Ctl("cboInc").ListIndex = 0
    For i = 0 To Ctl("cboInc").ListCount - 1
        If Norm(Ctl("cboInc").List(i)) = Norm(v) Then Ctl("cboInc").ListIndex = i
    Next i
    busy = old
End Sub

Private Sub SetN(ByVal nm As String, ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    If CellS(ws, r, c) = "" Then
        SetT nm, ""
    Else
        SetT nm, Format$(CellD(ws, r, c), "0.00")
    End If
End Sub

Private Function FinOk(ByVal nm As String, ByVal lbl As String) As Boolean
    If Gt(nm) = "" Then
        FinOk = True
    ElseIf IsNum(Gt(nm)) Then
        FinOk = True
    Else
        Msg lbl & ": introdu o suma (numar pozitiv, ex. 125.50)."
    End If
End Function

Private Sub PutNum(ByVal ws As Worksheet, ByVal rr As Long, ByVal c As Long, ByVal nm As String)
    If Gt(nm) = "" Then
        ws.Cells(rr, c).ClearContents
    Else
        ws.Cells(rr, c).Value = ToD(Gt(nm))
    End If
End Sub

Private Sub btnSet_Click()
    Dim aid As Long, ar As Long, z As Long, g As Long, p As Double
    aid = SelAsId()
    If aid = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStZile")) Then
        StMsg "Zilele pana la scadenta: introdu un numar intreg (ex. 15).", False
        Exit Sub
    End If
    z = CLng(Gt("txtStZile"))
    If z < 1 Or z > 120 Then
        StMsg "Zilele pana la scadenta trebuie sa fie intre 1 si 120.", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStGr")) Then
        StMsg "Perioada de gratie: introdu un numar intreg de zile (0 daca nu exista).", False
        Exit Sub
    End If
    g = CLng(Gt("txtStGr"))
    If g > 365 Then
        StMsg "Perioada de gratie este prea mare (maxim 365 zile).", False
        Exit Sub
    End If
    If Not IsNum(Gt("txtStPct")) Then
        StMsg "Penalitatea: introdu un procent pe zi (ex. 0.02).", False
        Exit Sub
    End If
    p = ToD(Gt("txtStPct"))
    If p > 0.2 Then
        StMsg "Penalitatea pe zi poate fi cel mult 0.2 % (limita legala).", False
        Exit Sub
    End If
    If Not IsNum(Gt("txtStCap")) Then
        StMsg "Plafonul penalizarii: introdu un procent intre 1 si 100 (100 = suma datoriei, regula legala).", False
        Exit Sub
    End If
    If ToD(Gt("txtStCap")) < 1 Or ToD(Gt("txtStCap")) > 100 Then
        StMsg "Plafonul penalizarii trebuie sa fie intre 1 si 100 % din datorie.", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStStop")) Then
        StMsg "Oprirea penalizarii: introdu un numar intreg de zile (0 = fara oprire).", False
        Exit Sub
    End If
    If CLng(Gt("txtStStop")) < 0 Or CLng(Gt("txtStStop")) > 3650 Then
        StMsg "Oprirea penalizarii trebuie sa fie intre 0 si 3650 de zile.", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStVr")) Or Not IsInt(Gt("txtStVc")) Or Not IsInt(Gt("txtStAv")) Then
        StMsg "Verificari apometre: introdu numere intregi (ani pentru apa rece / apa calda, zile pentru avertizare).", False
        Exit Sub
    End If
    If CLng(Gt("txtStVr")) < 1 Or CLng(Gt("txtStVr")) > 20 Or CLng(Gt("txtStVc")) < 1 Or CLng(Gt("txtStVc")) > 20 Then
        StMsg "Valabilitatea verificarii trebuie sa fie intre 1 si 20 ani.", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStAf")) Or Not IsInt(Gt("txtStCo")) Then
        StMsg "Termenele legale: introdu numere intregi de zile (conform legii: afisare 5, contestare 10).", False
        Exit Sub
    End If
    If CLng(Gt("txtStAf")) < 1 Or CLng(Gt("txtStAf")) > 60 Or CLng(Gt("txtStCo")) < 1 Or CLng(Gt("txtStCo")) > 60 Then
        StMsg "Termenele legale trebuie sa fie intre 1 si 60 de zile.", False
        Exit Sub
    End If
    SetPut aid, "term_afis", CStr(CLng(Gt("txtStAf")))
    SetPut aid, "term_contest", CStr(CLng(Gt("txtStCo")))
    ar = AsRowOf(aid)
    WsA().Cells(ar, 22).Value = CLng(Gt("txtStVr"))
    WsA().Cells(ar, 23).Value = CLng(Gt("txtStVc"))
    WsA().Cells(ar, 24).Value = CLng(Gt("txtStAv"))
    WsA().Cells(ar, 15).Value = z
    WsA().Cells(ar, 16).Value = g
    WsA().Cells(ar, 17).Value = p
    WsA().Cells(ar, 17).NumberFormat = "0.0000"
    SetPut aid, "pen_fr", IIf(Ctl("chkPenFr").Value, "1", "0")
    SetPut aid, "pen_cap", Replace(CStr(ToD(Gt("txtStCap"))), ",", ".")
    SetPut aid, "pen_stop", CStr(CLng(Gt("txtStStop")))
    RebuildIfAny aid
    RefreshSt
    RefreshIn
    StMsg "Setari salvate: scadenta " & z & " zile, gratie " & g & " zile, penalitate " & p & " % / zi" & PenRuleTxt(aid) & "; verificare apometre " & Gt("txtStVr") & " / " & Gt("txtStVc") & " ani; termene legale: afisare " & Gt("txtStAf") & " zile, contestare " & Gt("txtStCo") & " zile.", True
End Sub

' ------------------------------------------------------------
'  CUI, IBAN, banci
' ------------------------------------------------------------

Private Function CuiOk(ByVal cui As String) As Boolean
    Dim body As String, i As Long, tot As Long, k As Variant, c As Long
    cui = CuiClean(cui)
    If Len(cui) < 2 Or Len(cui) > 10 Then Exit Function
    c = CLng(Right$(cui, 1))
    body = Right$("000000000" & Left$(cui, Len(cui) - 1), 9)
    k = Array(7, 5, 3, 2, 1, 7, 5, 3, 2)
    For i = 1 To 9
        tot = tot + CLng(Mid$(body, i, 1)) * CLng(k(i - 1))
    Next i
    tot = (tot * 10) Mod 11
    If tot = 10 Then tot = 0
    CuiOk = (tot = c)
End Function

Private Sub ShowCui()
    Dim s As String
    s = CuiClean(Gt("txtAsCui"))
    If Len(s) < 2 Then
        Ctl("lblCuiSt").Caption = ""
    ElseIf CuiOk(s) Then
        Ctl("lblCuiSt").ForeColor = RGB(0, 120, 0)
        Ctl("lblCuiSt").Caption = "Codul unic de inregistrare este valid (cifra de control corecta)"
    Else
        Ctl("lblCuiSt").ForeColor = RGB(190, 0, 0)
        Ctl("lblCuiSt").Caption = "ATENTIE: codul unic este invalid (cifra de control gresita)"
    End If
End Sub

Private Sub txtAsCui_Change()
    If busy Then Exit Sub
    ShowCui
End Sub

Private Function IbClean(ByVal s As String) As String
    s = UCase$(Trim$(s))
    s = Replace(s, " ", "")
    s = Replace(s, "-", "")
    s = Replace(s, ".", "")
    IbClean = s
End Function

Private Function IbanOk(ByVal s As String) As Boolean
    Dim t As String, i As Long, ch As String, r As Long, v As String
    s = IbClean(s)
    If Len(s) < 15 Or Len(s) > 34 Then Exit Function
    If Left$(s, 2) = "RO" And Len(s) <> 24 Then Exit Function
    t = Mid$(s, 5) & Left$(s, 4)
    r = 0
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch >= "0" And ch <= "9" Then
            r = (r * 10 + CLng(ch)) Mod 97
        ElseIf ch >= "A" And ch <= "Z" Then
            v = CStr(Asc(ch) - 55)
            r = (r * 10 + CLng(Left$(v, 1))) Mod 97
            r = (r * 10 + CLng(Right$(v, 1))) Mod 97
        Else
            Exit Function
        End If
    Next i
    IbanOk = (r = 1)
End Function

Private Function BancaOf(ByVal iban As String) As String
    Dim cod As String
    iban = IbClean(iban)
    If Len(iban) < 8 Then Exit Function
    cod = Mid$(iban, 5, 4)
    Select Case cod
        Case "BTRL": BancaOf = "Banca Transilvania"
        Case "BRDE": BancaOf = "BRD - Groupe Societe Generale"
        Case "RNCB": BancaOf = "Banca Comerciala Romana (BCR)"
        Case "INGB": BancaOf = "ING Bank"
        Case "RZBR": BancaOf = "Raiffeisen Bank"
        Case "BACX": BancaOf = "UniCredit Bank"
        Case "CECE": BancaOf = "CEC Bank"
        Case "TREZ": BancaOf = "Trezoreria Statului"
        Case "PIRB": BancaOf = "First Bank"
        Case "BREL": BancaOf = "Libra Internet Bank"
        Case "OTPV": BancaOf = "OTP Bank Romania"
        Case "CARP": BancaOf = "Patria Bank"
        Case "BUCU": BancaOf = "Alpha Bank Romania"
        Case "UGBI": BancaOf = "Garanti BBVA"
        Case "BPOR": BancaOf = "Banca Romaneasca"
        Case "CITI": BancaOf = "Citibank Europe"
        Case Else: BancaOf = ""
    End Select
End Function

Private Sub IbMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblIbSt").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblIbSt").ForeColor = RGB(190, 0, 0)
    End If
    Ctl("lblIbSt").Caption = t
End Sub

Private Function AsIdCur() As String
    Dim a As Long
    a = SelAsId()
    If a = 0 Then
        AsIdCur = ""
    Else
        AsIdCur = CStr(a)
    End If
End Function

Private Function FirstIban(ByVal aid As Long) As String
    Dim ws As Worksheet, r As Long, n As Long
    Set ws = DbWb.Worksheets(SH_I)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            FirstIban = CellS(ws, r, 2)
            Exit Function
        End If
    Next r
End Function

Private Sub SyncFirstIban()
    Dim a As Long, ar As Long
    a = SelAsId()
    If a = 0 Then Exit Sub
    ar = AsRowOf(a)
    If ar = 0 Then Exit Sub
    WsA().Cells(ar, 10).Value = FirstIban(a)
End Sub

Private Sub DelRowsOf(ByVal shName As String, ByVal id As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(shName)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 1) = id Then ws.Rows(r).Delete
    Next r
End Sub

Private Function IbShort(ByVal s As String) As String
    If Len(s) > 12 Then
        IbShort = Left$(s, 4) & ".." & Right$(s, 6)
    Else
        IbShort = s
    End If
End Function

Private Sub RefreshIban()
    Dim old As Boolean, ws As Worksheet, r As Long, n As Long, m As Long, aid As String
    old = busy
    busy = True
    Ctl("lstIb").Clear
    ReDim ibRw(0 To 0)
    curIb = 0
    SetT "txtIban", ""
    SetT "txtIbBanca", ""
    SetT "txtIbDesc", ""
    SetT "txtCtSum", ""
    ibAuto = ""
    Ctl("lblIbSt").Caption = ""
    aid = AsIdCur()
    If aid <> "" Then
        Set ws = DbWb.Worksheets(SH_I)
        n = LastRow(ws)
        For r = 2 To n
            If CellS(ws, r, 1) = aid Then
                ReDim Preserve ibRw(0 To m)
                ibRw(m) = r
                Ctl("lstIb").AddItem CellS(ws, r, 3)
                Ctl("lstIb").List(m, 1) = IbShort(CellS(ws, r, 2))
                If CellS(ws, r, 5) <> "" Then Ctl("lstIb").List(m, 2) = Format$(CellD(ws, r, 5), "0.00")
                m = m + 1
            End If
        Next r
    End If
    ShowMb
    busy = old
End Sub

Private Sub ShowMb()
    Dim aid As String, ws As Worksheet, r As Long, n As Long, b As Double, c As Double, ar As Long
    aid = AsIdCur()
    If aid = "" Then
        Ctl("lblMb").Caption = ""
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_I)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = aid Then b = b + CellD(ws, r, 5)
    Next r
    ar = AsRowOf(SelAsId())
    If ar > 0 Then c = CellD(WsA(), ar, 21)
    Ctl("lblMb").Caption = "Banca: " & Format$(b, "0.00") & " | Casa: " & Format$(c, "0.00") & vbCr & _
        "TOTAL: " & Format$(b + c, "0.00") & " lei"
    OpRefresh
End Sub

Private Function MbText(ByVal aid As Long) As String
    Dim ws As Worksheet, r As Long, n As Long, b As Double, c As Double, ar As Long
    Set ws = DbWb.Worksheets(SH_I)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then b = b + CellD(ws, r, 5)
    Next r
    ar = AsRowOf(aid)
    If ar > 0 Then c = CellD(WsA(), ar, 21)
    MbText = "Mijloace banesti la inceput: banca " & Format$(b, "0.00") & " lei | casa " & _
        Format$(c, "0.00") & " lei | total " & Format$(b + c, "0.00") & " lei"
End Function

Private Sub SelIbRow(ByVal r As Long)
    Dim i As Long, old As Boolean
    For i = 0 To UBound(ibRw)
        If ibRw(i) = r Then
            old = busy
            busy = True
            lstIb.ListIndex = i
            busy = False
            lstIb_Click
            busy = old
            Exit For
        End If
    Next i
End Sub

Private Sub ShowIbSt()
    Dim s As String, b As String
    s = IbClean(Gt("txtIban"))
    If s = "" Then
        Ctl("lblIbSt").Caption = ""
    ElseIf Left$(s, 2) = "RO" And Len(s) < 24 Then
        IbMsg Len(s) & " / 24 caractere", True
        Ctl("lblIbSt").ForeColor = RGB(89, 89, 89)
    ElseIf IbanOk(s) Then
        b = BancaOf(s)
        If b <> "" Then
            IbMsg "IBAN valid - " & b, True
        Else
            IbMsg "IBAN valid - banca necunoscuta, completeaz-o manual", True
        End If
    Else
        IbMsg "ATENTIE: IBAN invalid (format sau cifra de control gresita)", False
    End If
End Sub

Private Sub txtIban_Change()
    Dim s As String, b As String
    If busy Then Exit Sub
    ShowIbSt
    s = IbClean(Gt("txtIban"))
    If Len(s) >= 8 Then
        b = BancaOf(s)
        If Gt("txtIbBanca") = "" Or Gt("txtIbBanca") = ibAuto Then
            busy = True
            SetT "txtIbBanca", b
            busy = False
            ibAuto = b
        End If
    End If
End Sub

Private Sub lstIb_Click()
    Dim i As Long, r As Long, ws As Worksheet
    If busy Then Exit Sub
    i = lstIb.ListIndex
    If i < 0 Then Exit Sub
    r = ibRw(i)
    Set ws = DbWb.Worksheets(SH_I)
    curIb = r
    busy = True
    SetT "txtIban", CellS(ws, r, 2)
    SetT "txtIbBanca", CellS(ws, r, 3)
    SetT "txtIbDesc", CellS(ws, r, 4)
    If CellS(ws, r, 5) <> "" Then
        SetT "txtCtSum", Format$(CellD(ws, r, 5), "0.00")
    Else
        SetT "txtCtSum", ""
    End If
    ibAuto = BancaOf(CellS(ws, r, 2))
    busy = False
    ShowIbSt
End Sub

Private Function IbCheck(ByVal exceptRow As Long) As Boolean
    Dim s As String, ws As Worksheet, r As Long, n As Long, aid As String
    aid = AsIdCur()
    If aid = "" Then
        IbMsg "Selecteaza mai intai asociatia (pasul 1).", False
        Exit Function
    End If
    s = IbClean(Gt("txtIban"))
    If s = "" Then
        IbMsg "Introdu IBAN-ul.", False
        Exit Function
    End If
    If Not IbanOk(s) Then
        If MsgBox("ATENTIE: IBAN-ul " & s & " pare invalid (format sau cifra de control)." & vbCr & _
                  "Il salvezi oricum?", vbYesNo + vbExclamation, "IBAN invalid") = vbNo Then Exit Function
    End If
    Set ws = DbWb.Worksheets(SH_I)
    n = LastRow(ws)
    For r = 2 To n
        If r <> exceptRow And CellS(ws, r, 1) = aid Then
            If IbClean(CellS(ws, r, 2)) = s Then
                IbMsg "Acest IBAN exista deja la aceasta asociatie.", False
                Exit Function
            End If
        End If
    Next r
    IbCheck = True
End Function

Private Sub btnIbAdd_Click()
    Dim ws As Worksheet, rr As Long
    If Not IbCheck(0) Then Exit Sub
    Set ws = DbWb.Worksheets(SH_I)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 2).NumberFormat = "@"
    ws.Cells(rr, 1).Value = CLng(AsIdCur())
    ws.Cells(rr, 2).Value = IbClean(Gt("txtIban"))
    ws.Cells(rr, 3).Value = Gt("txtIbBanca")
    ws.Cells(rr, 4).Value = Gt("txtIbDesc")
    SyncFirstIban
    RefreshIban
    IbMsg "IBAN adaugat. Poti adauga alt cont.", True
    FocusC "txtIban"
End Sub

Private Sub btnIbUpd_Click()
    Dim ws As Worksheet
    If curIb = 0 Then
        IbMsg "Selecteaza mai intai un cont din lista.", False
        Exit Sub
    End If
    If Not IbCheck(curIb) Then Exit Sub
    Set ws = DbWb.Worksheets(SH_I)
    ws.Cells(curIb, 2).NumberFormat = "@"
    ws.Cells(curIb, 2).Value = IbClean(Gt("txtIban"))
    ws.Cells(curIb, 3).Value = Gt("txtIbBanca")
    ws.Cells(curIb, 4).Value = Gt("txtIbDesc")
    SyncFirstIban
    RefreshIban
    IbMsg "Cont modificat.", True
End Sub

Private Sub btnIbDel_Click()
    If curIb = 0 Then
        IbMsg "Selecteaza mai intai un cont din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi contul " & Gt("txtIban") & "?", vbYesNo + vbQuestion, "Stergere cont") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_I).Rows(curIb).Delete
    SyncFirstIban
    RefreshIban
    IbMsg "Cont sters.", True
End Sub

Private Sub btnCtSum_Click()
    Dim ws As Worksheet, r As Long
    If curIb = 0 Then
        IbMsg "Selecteaza mai intai un cont din lista.", False
        Exit Sub
    End If
    If Gt("txtCtSum") <> "" Then
        If Not IsNum(Gt("txtCtSum")) Then
            IbMsg "Introdu o suma (numar pozitiv, ex. 1250.50).", False
            Exit Sub
        End If
    End If
    If OpLocked(SelAsId()) Then
        IbMsg "Deschiderea este validata: sumele din conturi nu mai pot fi modificate.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_I)
    If Gt("txtCtSum") = "" Then
        ws.Cells(curIb, 5).ClearContents
    Else
        ws.Cells(curIb, 5).Value = ToD(Gt("txtCtSum"))
        ws.Cells(curIb, 5).NumberFormat = "0.00"
    End If
    r = curIb
    RefreshIban
    SelIbRow r
    IbMsg "Suma salvata pentru contul selectat.", True
    RebuildIfAny SelAsId()
End Sub

Private Sub btnCasa_Click()
    Dim aid As Long, ar As Long
    aid = SelAsId()
    If aid = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Gt("txtCasa") <> "" Then
        If Not IsNum(Gt("txtCasa")) Then
            StMsg "Banii din casa: introdu o suma (numar pozitiv, 0 daca nu exista).", False
            Exit Sub
        End If
    End If
    If OpLocked(aid) Then
        StMsg "Deschiderea este validata: banii din casa nu mai pot fi modificati.", False
        Exit Sub
    End If
    ar = AsRowOf(aid)
    WsA().Cells(ar, 21).Value = ToD(Gt("txtCasa"))
    WsA().Cells(ar, 21).NumberFormat = "0.00"
    RebuildIfAny aid
    RefreshSt
    StMsg "Mijloace banesti salvate. Banii din casa: " & Format$(ToD(Gt("txtCasa")), "0.00") & " lei.", True
End Sub

' ------------------------------------------------------------
'  Contoare generale (panou in pagina Structura)
' ------------------------------------------------------------

Private Sub SnapNames(ByVal pg As Object, ByRef col As Collection)
    Dim c As Object
    Set col = New Collection
    For Each c In pg.Controls
        col.Add c.Name
    Next c
End Sub

Private Sub PageVis(ByVal col As Collection, ByVal vis As Boolean)
    Dim i As Long
    If col Is Nothing Then Exit Sub
    For i = 1 To col.Count
        Ctl(col(i)).Visible = vis
    Next i
End Sub

Private Sub BuildMeters(ByVal pg As Object)
    Dim c As Object
    Set frMc = pg.Controls.Add("Forms.Frame.1", "frMc", True)
    frMc.Left = 6
    frMc.Top = 66
    frMc.Width = 618
    frMc.Height = 346
    frMc.Caption = ""
    frMc.BackColor = &H8000000F
    frMc.SpecialEffect = 0
    frMc.BorderStyle = 0
    reg.Add frMc, "frMc"
    Set c = MkLbl(frMc, "lblMcTitle", "", 0, 0, 610, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    MkLbl frMc, "lbMc1", "Tip contor (alege din lista sau scrie un tip nou)", 0, 22, 250, 12
    Set cboMcTip = MkCbo(frMc, "cboMcTip", 0, 35, 250, 18, True)
    cboMcTip.AddItem "Apa rece"
    cboMcTip.AddItem "Apa calda"
    cboMcTip.AddItem "Caldura"
    cboMcTip.AddItem "Gaz"
    cboMcTip.AddItem "Energie electrica"
    cboMcTip.ListIndex = 0
    MkLbl frMc, "lbMc2", "Deserveste (bifeaza scarile deservite sau Toata asociatia)", 0, 58, 250, 12
    Set lstMcZ = frMc.Controls.Add("Forms.ListBox.1", "lstMcZ", True)
    lstMcZ.Left = 0
    lstMcZ.Top = 71
    lstMcZ.Width = 250
    lstMcZ.Height = 70
    lstMcZ.MultiSelect = 1
    lstMcZ.ListStyle = 1
    reg.Add lstMcZ, "lstMcZ"
    MkLbl frMc, "lbMc2b", "Alta zona (optional, ex. Subsol, Centrala)", 0, 144, 250, 12
    MkTxt frMc, "txtMcZ2", 0, 157, 250, 18
    MkLbl frMc, "lbMc3", "Serie / denumire contor", 0, 180, 250, 12
    MkTxt frMc, "txtMcSerie", 0, 193, 250, 18
    MkLbl frMc, "lbMc4", "Unitate de masura", 0, 216, 100, 12
    Set c = MkCbo(frMc, "cboMcUm", 0, 229, 100, 18, True)
    c.AddItem "mc"
    c.AddItem "Gcal"
    c.AddItem "MWh"
    c.AddItem "kWh"
    c.AddItem "GJ"
    c.ListIndex = 0
    MkLbl frMc, "lbMc5", "Index initial (de la furnizor)", 108, 216, 142, 12
    MkTxt frMc, "txtMcIdx", 108, 229, 142, 18
    Set c = MkLbl(frMc, "lblMcMsg", "", 0, 252, 250, 30)
    c.ForeColor = RGB(160, 0, 0)
    c.WordWrap = True
    Set btnMcAdd = MkBtn(frMc, "btnMcAdd", "Adauga", 0, 286, 80, 22)
    Set btnMcUpd = MkBtn(frMc, "btnMcUpd", "Salveaza modif.", 84, 286, 94, 22)
    Set btnMcDel = MkBtn(frMc, "btnMcDel", "Sterge", 182, 286, 68, 22)
    ColHead frMc, "hM", 28, 264, "Tip", 62
    ColHead frMc, "hM", 28, 330, "Zona", 114
    ColHead frMc, "hM", 28, 448, "Serie / denumire", 78
    ColHead frMc, "hM", 28, 530, "UM", 30
    ColHead frMc, "hM", 28, 564, "Index initial", 52
    Set lstMc = frMc.Controls.Add("Forms.ListBox.1", "lstMc", True)
    lstMc.Left = 262
    lstMc.Top = 42
    lstMc.Width = 356
    lstMc.Height = 266
    lstMc.ColumnCount = 5
    lstMc.ColumnWidths = "60;112;78;30;50"
    reg.Add lstMc, "lstMc"
    Set c = MkLbl(frMc, "lbMc6", "Contorul general este cel al furnizorului si inregistreaza consumul total al asociatiei sau al scarilor bifate. Aici introduci doar indexul initial; indexul nou se scrie lunar in Avizier > Citire index lunar si devine index anterior luna urmatoare.", 262, 312, 356, 34)
    c.Font.Size = 7
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    frMc.Visible = False
End Sub


Private Function NrContoare(ByVal aid As Long) As Long
    Dim ws As Worksheet, r As Long, n As Long, m As Long
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then m = m + 1
    Next r
    NrContoare = m
End Function

Private Sub McMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblMcMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblMcMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblMcMsg").Caption = t
End Sub

Private Sub SetUm(ByVal tip As String)
    Dim u As String, i As Long, old As Boolean
    Select Case tip
        Case "Caldura": u = "Gcal"
        Case "Energie electrica": u = "kWh"
        Case "Apa rece", "Apa calda", "Gaz": u = "mc"
        Case Else: Exit Sub
    End Select
    old = busy
    busy = True
    For i = 0 To Ctl("cboMcUm").ListCount - 1
        If Ctl("cboMcUm").List(i) = u Then Ctl("cboMcUm").ListIndex = i
    Next i
    busy = old
End Sub

Private Sub SelCombo(ByVal nm As String, ByVal v As String, ByVal addIfMissing As Boolean)
    Dim i As Long, found As Boolean, old As Boolean
    old = busy
    busy = True
    For i = 0 To Ctl(nm).ListCount - 1
        If Norm(Ctl(nm).List(i)) = Norm(v) Then
            Ctl(nm).ListIndex = i
            found = True
        End If
    Next i
    If Not found And addIfMissing And v <> "" Then
        Ctl(nm).AddItem v
        Ctl(nm).ListIndex = Ctl(nm).ListCount - 1
    End If
    busy = old
End Sub

Private Sub AddUniq(ByVal nm As String, ByVal v As String)
    Dim i As Long
    If Trim$(v) = "" Then Exit Sub
    For i = 0 To Ctl(nm).ListCount - 1
        If Norm(Ctl(nm).List(i)) = Norm(v) Then Exit Sub
    Next i
    Ctl(nm).AddItem v
End Sub

Private Sub RefreshMc()
    Dim old As Boolean, aid As Long, ws As Worksheet, r As Long, n As Long, m As Long, i As Long
    Dim ns As Long, keepZ As String
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lstMcZ").Clear
    Ctl("lstMc").Clear
    ReDim mcRw(0 To 0)
    curMc = 0
    SetT "txtMcSerie", ""
    SetT "txtMcIdx", ""
    SetT "txtMcZ2", ""
    Ctl("lblMcMsg").Caption = ""
    If aid = 0 Then
        Ctl("lblMcTitle").Caption = "Contoare generale - selecteaza mai intai asociatia"
        busy = old
        Exit Sub
    End If
    Ctl("lblMcTitle").Caption = "Contoare generale - " & CellS(WsA(), AsRowOf(aid), 2)
    ns = NrSt(aid)
    Set ws = DbWb.Worksheets(SH_S)
    Ctl("lstMcZ").AddItem "Toata asociatia"
    For i = 0 To ns - 1
        Ctl("lstMcZ").AddItem "Bloc " & CellS(ws, stRw(i), 2) & " / Scara " & CellS(ws, stRw(i), 3)
    Next i
    Ctl("lstMcZ").AddItem "Spatii comune"
    Ctl("lstMcZ").AddItem "Garaje / boxe"
    Ctl("lstMcZ").Selected(0) = True
    zPrevAll = True
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            ReDim Preserve mcRw(0 To m)
            mcRw(m) = r
            Ctl("lstMc").AddItem CellS(ws, r, 2)
            Ctl("lstMc").List(m, 1) = CellS(ws, r, 3)
            Ctl("lstMc").List(m, 2) = CellS(ws, r, 4)
            Ctl("lstMc").List(m, 3) = CellS(ws, r, 5)
            Ctl("lstMc").List(m, 4) = CellS(ws, r, 6)
            AddUniq "cboMcTip", CellS(ws, r, 2)
            AddUniq "cboMcUm", CellS(ws, r, 5)
            m = m + 1
        End If
    Next r
    busy = old
End Sub

Private Sub SnapDiff(ByVal pg As Object, ByVal base As Collection, ByRef out As Collection)
    Dim c As Object, i As Long, f As Boolean
    Set out = New Collection
    For Each c In pg.Controls
        f = False
        For i = 1 To base.Count
            If base(i) = c.Name Then
                f = True
                Exit For
            End If
        Next i
        If Not f Then out.Add c.Name
    Next c
End Sub

Private Sub StViewBtns()
    If stView = 2 Then
        btnStB.BackColor = RGB(31, 78, 121)
        btnStB.ForeColor = RGB(255, 255, 255)
        btnStA.BackColor = RGB(217, 217, 217)
        btnStA.ForeColor = RGB(0, 0, 0)
    Else
        btnStA.BackColor = RGB(31, 78, 121)
        btnStA.ForeColor = RGB(255, 255, 255)
        btnStB.BackColor = RGB(217, 217, 217)
        btnStB.ForeColor = RGB(0, 0, 0)
    End If
End Sub

Private Sub SetStView(ByVal k As Long)
    If k = 2 And SelAsId() = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    stView = k
    StViewBtns
    If k = 2 Then
        RefreshMc
        PageVis ncSt, False
        frMc.Visible = True
        frMc.ZOrder 0
    Else
        frMc.Visible = False
        PageVis ncSt, True
        RefreshSt
    End If
End Sub

Private Sub btnStA_Click()
    SetStView 1
End Sub

Private Sub btnStB_Click()
    SetStView 2
End Sub


Private Function ZonaGet() As String
    Dim i As Long, t As String, lb As Object
    Set lb = Ctl("lstMcZ")
    If lb.ListCount = 0 Then Exit Function
    For i = 1 To lb.ListCount - 1
        If lb.Selected(i) Then
            If t <> "" Then t = t & "; "
            t = t & lb.List(i)
        End If
    Next i
    If Trim$(Gt("txtMcZ2")) <> "" Then
        If t <> "" Then t = t & "; "
        t = t & Trim$(Gt("txtMcZ2"))
    End If
    If t = "" And lb.Selected(0) Then t = "Toata asociatia"
    ZonaGet = t
End Function

Private Sub ZonaSet(ByVal z As String)
    Dim p() As String, i As Long, j As Long, found As Boolean, lb As Object, extra As String, old As Boolean
    old = busy
    busy = True
    Set lb = Ctl("lstMcZ")
    For i = 0 To lb.ListCount - 1
        lb.Selected(i) = False
    Next i
    p = Split(z, ";")
    For i = 0 To UBound(p)
        If Trim$(p(i)) <> "" Then
            found = False
            For j = 0 To lb.ListCount - 1
                If Norm(lb.List(j)) = Norm(Trim$(p(i))) Then
                    lb.Selected(j) = True
                    found = True
                End If
            Next j
            If Not found Then
                If extra <> "" Then extra = extra & "; "
                extra = extra & Trim$(p(i))
            End If
        End If
    Next i
    SetT "txtMcZ2", extra
    zPrevAll = lb.Selected(0)
    busy = old
End Sub

Private Sub ZonaFix()
    Dim i As Long, lb As Object, others As Boolean
    If busy Then Exit Sub
    Set lb = Ctl("lstMcZ")
    If lb.ListCount = 0 Then Exit Sub
    For i = 1 To lb.ListCount - 1
        If lb.Selected(i) Then others = True
    Next i
    If lb.Selected(0) And others Then
        busy = True
        If zPrevAll Then
            lb.Selected(0) = False
        Else
            For i = 1 To lb.ListCount - 1
                lb.Selected(i) = False
            Next i
        End If
        busy = False
    End If
    zPrevAll = lb.Selected(0)
End Sub

Private Sub lstMcZ_Click()
    ZonaFix
End Sub

Private Sub lstMcZ_Change()
    ZonaFix
End Sub

Private Sub cboMcTip_Change()
    If busy Then Exit Sub
    SetUm Ctl("cboMcTip").Text
End Sub

Private Sub lstMc_Click()
    Dim i As Long, r As Long, ws As Worksheet
    If busy Then Exit Sub
    i = lstMc.ListIndex
    If i < 0 Then Exit Sub
    r = mcRw(i)
    Set ws = DbWb.Worksheets(SH_M)
    curMc = r
    SelCombo "cboMcTip", CellS(ws, r, 2), True
    ZonaSet CellS(ws, r, 3)
    SelCombo "cboMcUm", CellS(ws, r, 5), True
    busy = True
    SetT "txtMcSerie", CellS(ws, r, 4)
    SetT "txtMcIdx", CellS(ws, r, 6)
    busy = False
    McMsg "", True
End Sub

Private Function McCheck(ByVal exceptRow As Long) As Boolean
    Dim ws As Worksheet, r As Long, n As Long, aid As Long
    aid = SelAsId()
    If aid = 0 Then
        McMsg "Selecteaza mai intai asociatia.", False
        Exit Function
    End If
    If Trim$(Ctl("cboMcTip").Text) = "" Or ZonaGet() = "" Or Trim$(Ctl("cboMcUm").Text) = "" Then
        McMsg "Completeaza tipul contorului, zona deservita (bifeaza cel putin o scara) si unitatea de masura.", False
        Exit Function
    End If
    If Gt("txtMcIdx") <> "" Then
        If Not IsNum(Gt("txtMcIdx")) Then
            McMsg "Indexul initial trebuie sa fie un numar (ex. 1234.567).", False
            Exit Function
        End If
    End If
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    For r = 2 To n
        If r <> exceptRow And CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(Ctl("cboMcTip").Text) And _
               Norm(CellS(ws, r, 3)) = Norm(ZonaGet()) And _
               Norm(CellS(ws, r, 4)) = Norm(Gt("txtMcSerie")) Then
                McMsg "Exista deja un contor cu acelasi tip, zona si serie.", False
                Exit Function
            End If
        End If
    Next r
    McCheck = True
End Function

Private Sub McWrite(ByVal rr As Long)
    Dim ws As Worksheet
    Set ws = DbWb.Worksheets(SH_M)
    ws.Cells(rr, 4).NumberFormat = "@"
    ws.Cells(rr, 1).Value = SelAsId()
    ws.Cells(rr, 2).Value = Ctl("cboMcTip").Text
    ws.Cells(rr, 3).Value = ZonaGet()
    ws.Cells(rr, 4).Value = Gt("txtMcSerie")
    ws.Cells(rr, 5).Value = Ctl("cboMcUm").Text
    If Gt("txtMcIdx") = "" Then
        ws.Cells(rr, 6).ClearContents
    Else
        ws.Cells(rr, 6).Value = ToD(Gt("txtMcIdx"))
    End If
End Sub

Private Sub btnMcAdd_Click()
    Dim ws As Worksheet
    If Not McCheck(0) Then Exit Sub
    Set ws = DbWb.Worksheets(SH_M)
    McWrite LastRow(ws) + 1
    RefreshMc
    McMsg "Contor adaugat. Poti adauga altul.", True
    FocusC "txtMcSerie"
End Sub

Private Sub btnMcUpd_Click()
    If curMc = 0 Then
        McMsg "Selecteaza mai intai un contor din lista.", False
        Exit Sub
    End If
    If Not McCheck(curMc) Then Exit Sub
    McWrite curMc
    RefreshMc
    McMsg "Contor modificat.", True
End Sub

Private Sub btnMcDel_Click()
    If curMc = 0 Then
        McMsg "Selecteaza mai intai un contor din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi contorul selectat?", vbYesNo + vbQuestion, "Stergere contor") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_M).Rows(curMc).Delete
    RefreshMc
    McMsg "Contor sters.", True
End Sub

' ------------------------------------------------------------
'  Apometre (panou in pagina Proprietari)
' ------------------------------------------------------------

Private Sub BuildApo(ByVal pg As Object)
    Dim c As Object
    SnapNames pg, ncPr
    Set frAo = pg.Controls.Add("Forms.Frame.1", "frAo", True)
    frAo.Left = 2
    frAo.Top = 2
    frAo.Width = 834
    frAo.Height = 414
    frAo.Caption = ""
    frAo.BackColor = &H8000000F
    frAo.SpecialEffect = 0
    frAo.BorderStyle = 0
    reg.Add frAo, "frAo"
    Set c = MkLbl(frAo, "lblAoTitle", "", 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    MkLbl frAo, "lbAo1", "Denumire apometru (de exemplu Baie, Bucatarie)", 10, 30, 300, 12
    MkTxt frAo, "txtAoNume", 10, 43, 300, 18
    MkLbl frAo, "lbAo2", "Tip", 10, 68, 140, 12
    Set cboAoTip = MkCbo(frAo, "cboAoTip", 10, 81, 140, 18, False)
    cboAoTip.AddItem "Apa rece"
    cboAoTip.AddItem "Apa calda"
    cboAoTip.ListIndex = 0
    MkLbl frAo, "lbAo3", "Serie apometru", 160, 68, 150, 12
    MkTxt frAo, "txtAoSerie", 160, 81, 150, 18
    MkLbl frAo, "lbAo4", "Ultima verificare (zi.luna.an)", 10, 106, 148, 12
    Set txtAoData = MkTxt(frAo, "txtAoData", 10, 119, 140, 18)
    MkLbl frAo, "lbAo5", "Index initial (de pe apometru)", 160, 106, 150, 12
    MkTxt frAo, "txtAoIdx", 160, 119, 150, 18
    Set c = MkLbl(frAo, "lblAoUrm", "", 10, 144, 300, 32)
    c.Font.Bold = True
    Set c = MkLbl(frAo, "lblAoMsg", "", 10, 178, 300, 30)
    c.ForeColor = RGB(160, 0, 0)
    Set btnAoAdd = MkBtn(frAo, "btnAoAdd", "Adauga", 10, 212, 96, 24)
    Set btnAoUpd = MkBtn(frAo, "btnAoUpd", "Actualizeaza", 110, 212, 96, 24)
    Set btnAoDel = MkBtn(frAo, "btnAoDel", "Sterge", 210, 212, 100, 24)
    Set c = MkLbl(frAo, "lbAo6", "Creeaza rapid apometrele acestui apartament", 10, 244, 300, 12)
    c.Font.Bold = True
    MkLbl frAo, "lbAo6a", "Apometre de apa rece", 10, 258, 148, 12
    MkTxt frAo, "txtAoNR", 10, 271, 60, 18
    MkLbl frAo, "lbAo6b", "Apometre de apa calda", 160, 258, 150, 12
    MkTxt frAo, "txtAoNC", 160, 271, 60, 18
    Set btnAoCreate = MkBtn(frAo, "btnAoCreate", "Creeaza", 226, 270, 84, 20)
    Set c = MkLbl(frAo, "lbAo7", "Se creeaza cu numele Baie, Bucatarie, Apometru 3 ... Seria si indexul le completezi apoi.", 10, 292, 300, 24)
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    Set btnAoCopy = MkBtn(frAo, "btnAoCopy", "Copiaza apometrele la toate apartamentele", 10, 320, 300, 22)
    Set btnAoRap = MkBtn(frAo, "btnAoRap", "Raport verificari - toata asociatia", 10, 346, 300, 22)
    Set btnAoClose = MkBtn(frAo, "btnAoClose", "<< Inapoi la proprietari", 10, 372, 300, 22)
    ColHead frAo, "hA", 30, 332, "Denumire", 90
    ColHead frAo, "hA", 30, 422, "Tip", 52
    ColHead frAo, "hA", 30, 474, "Serie", 90
    ColHead frAo, "hA", 30, 564, "Verificat la", 70
    ColHead frAo, "hA", 30, 634, "Scadenta", 70
    ColHead frAo, "hA", 30, 704, "Index", 56
    ColHead frAo, "hA", 30, 760, "Stare", 66
    Set lstAo = frAo.Controls.Add("Forms.ListBox.1", "lstAo", True)
    lstAo.Left = 330
    lstAo.Top = 44
    lstAo.Width = 496
    lstAo.Height = 300
    lstAo.ColumnCount = 7
    lstAo.ColumnWidths = "86;50;86;70;70;50;62"
    reg.Add lstAo, "lstAo"
    Set c = MkLbl(frAo, "lbAo8", "Aici introduci doar datele fixe ale fiecarui apometru: denumirea, tipul, seria, data ultimei verificari si indexul initial. Indexul de la fiecare luna il introduci in Avizier > Citire index lunar; indexul initial de aici devine primul index anterior. Seria si data verificarii se pot completa si mai tarziu.", 330, 352, 496, 44)
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    frAo.Visible = False
End Sub

Private Function ParseDt(ByVal t As String, ByRef d As Date) As Boolean
    Dim p() As String, dd As Long, mm As Long, yy As Long
    t = Replace(Replace(Trim$(t), "/", "."), "-", ".")
    p = Split(t, ".")
    If UBound(p) <> 2 Then Exit Function
    If Not IsInt(p(0)) Then Exit Function
    If Not IsInt(p(1)) Then Exit Function
    If Not IsInt(p(2)) Then Exit Function
    dd = CLng(p(0))
    mm = CLng(p(1))
    yy = CLng(p(2))
    If yy < 100 Then yy = yy + 2000
    If yy < 1990 Or yy > 2100 Or mm < 1 Or mm > 12 Or dd < 1 Or dd > 31 Then Exit Function
    d = DateSerial(yy, mm, dd)
    If Day(d) <> dd Then Exit Function
    ParseDt = True
End Function

Private Function CellDt(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByRef d As Date) As Boolean
    Dim v As Variant
    v = ws.Cells(r, c).Value
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = v
        CellDt = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 30000 Then
            d = CDate(CDbl(v))
            CellDt = True
        End If
    Else
        CellDt = ParseDt(CStr(v), d)
    End If
End Function

Private Function AoAni(ByVal aid As Long, ByVal tip As String) As Long
    Dim ar As Long, v As Long
    ar = AsRowOf(aid)
    If Norm(tip) = "apa calda" Then
        v = 4
        If ar > 0 Then
            If CellD(WsA(), ar, 23) > 0 Then v = CLng(CellD(WsA(), ar, 23))
        End If
    Else
        v = 5
        If ar > 0 Then
            If CellD(WsA(), ar, 22) > 0 Then v = CLng(CellD(WsA(), ar, 22))
        End If
    End If
    AoAni = v
End Function

Private Function AoAv(ByVal aid As Long) As Long
    Dim ar As Long
    AoAv = 90
    ar = AsRowOf(aid)
    If ar > 0 Then
        If CellS(WsA(), ar, 24) <> "" Then AoAv = CLng(CellD(WsA(), ar, 24))
    End If
End Function

Private Sub AoClass(ByVal aid As Long, ByVal nxt As Date, ByRef cls As Long, ByRef txt As String)
    Dim dz As Long
    dz = CLng(nxt - Date)
    If dz < 0 Then
        cls = 2
        txt = "EXPIRAT de " & (-dz) & " zile"
    ElseIf dz <= AoAv(aid) Then
        cls = 1
        txt = "scadent in " & dz & " zile"
    Else
        cls = 0
        txt = "OK (" & dz & " zile)"
    End If
End Sub

Private Sub AoRowInfo(ByVal aid As Long, ByVal ws As Worksheet, ByVal r As Long, ByRef lastD As Date, _
                      ByRef nxt As Date, ByRef cls As Long, ByRef txt As String)
    If Not CellDt(ws, r, 8, lastD) Then
        cls = 3
        txt = "fara data"
        nxt = 0
        Exit Sub
    End If
    nxt = DateAdd("yyyy", AoAni(aid, CellS(ws, r, 6)), lastD)
    AoClass aid, nxt, cls, txt
End Sub

Private Function KeyHit(ByVal ws As Worksheet, ByVal r As Long, ByVal aid As Long, _
                        ByVal b As String, ByVal sc As String, ByVal a As String) As Boolean
    If CellS(ws, r, 1) <> CStr(aid) Then Exit Function
    If Norm(CellS(ws, r, 2)) <> Norm(b) Then Exit Function
    If Norm(CellS(ws, r, 3)) <> Norm(sc) Then Exit Function
    If Norm(CellS(ws, r, 4)) <> Norm(a) Then Exit Function
    KeyHit = True
End Function

Private Sub AoStats(ByVal aid As Long, ByVal filt As Boolean, ByVal b As String, ByVal sc As String, ByVal a As String, _
                    ByRef n As Long, ByRef e As Long, ByRef w As Long, ByRef nd As Long)
    Dim ws As Worksheet, r As Long, m As Long, lastD As Date, nxt As Date, cls As Long, txt As String
    n = 0
    e = 0
    w = 0
    nd = 0
    Set ws = DbWb.Worksheets(SH_O)
    m = LastRow(ws)
    For r = 2 To m
        If CellS(ws, r, 1) = CStr(aid) Then
            If Not filt Or KeyHit(ws, r, aid, b, sc, a) Then
                n = n + 1
                AoRowInfo aid, ws, r, lastD, nxt, cls, txt
                If cls = 2 Then e = e + 1
                If cls = 1 Then w = w + 1
                If cls = 3 Then nd = nd + 1
            End If
        End If
    Next r
End Sub

Private Sub ShowApInfo()
    Dim n As Long, e As Long, w As Long, nd As Long, t As String, aid As Long, wp As Worksheet
    If curAp = 0 Then
        Ctl("lblApInfo").Caption = ""
        Exit Sub
    End If
    aid = SelAsId()
    Set wp = WsP()
    AoStats aid, True, CellS(wp, curAp, 3), CellS(wp, curAp, 4), CellS(wp, curAp, 5), n, e, w, nd
    If n = 0 Then
        Ctl("lblApInfo").ForeColor = RGB(89, 89, 89)
        Ctl("lblApInfo").Caption = "Fara apometre introduse"
        Exit Sub
    End If
    t = n & " apometre"
    If e > 0 Then t = t & " - " & e & " EXPIRAT(E)"
    If w > 0 Then t = t & " - " & w & " scadent(e) curand"
    If nd > 0 Then t = t & " - " & nd & " fara data"
    If e > 0 Then
        Ctl("lblApInfo").ForeColor = RGB(190, 0, 0)
    ElseIf w > 0 Then
        Ctl("lblApInfo").ForeColor = RGB(200, 110, 0)
    Else
        Ctl("lblApInfo").ForeColor = RGB(0, 120, 0)
        If nd = 0 Then t = t & " - verificari OK"
    End If
    Ctl("lblApInfo").Caption = t
End Sub

Private Sub AoMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblAoMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblAoMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblAoMsg").Caption = t
End Sub

Private Sub ShowAoUrm()
    Dim d As Date, nxt As Date, cls As Long, txt As String, aid As Long, ani As Long
    aid = SelAsId()
    If Gt("txtAoData") = "" Then
        Ctl("lblAoUrm").ForeColor = RGB(89, 89, 89)
        Ctl("lblAoUrm").Caption = "Introdu data ultimei verificari metrologice pentru a vedea scadenta urmatoarei."
        Exit Sub
    End If
    If Not ParseDt(Gt("txtAoData"), d) Then
        Ctl("lblAoUrm").ForeColor = RGB(190, 0, 0)
        Ctl("lblAoUrm").Caption = "Data invalida (foloseste formatul zz.ll.aaaa, ex. 15.03.2024)."
        Exit Sub
    End If
    ani = AoAni(aid, Ctl("cboAoTip").Text)
    nxt = DateAdd("yyyy", ani, d)
    AoClass aid, nxt, cls, txt
    Ctl("lblAoUrm").Caption = "Urmatoarea verificare: " & Format$(nxt, "dd.mm.yyyy") & " (valabilitate " & ani & " ani)" & vbCr & txt
    If cls = 2 Then
        Ctl("lblAoUrm").ForeColor = RGB(190, 0, 0)
    ElseIf cls = 1 Then
        Ctl("lblAoUrm").ForeColor = RGB(200, 110, 0)
    Else
        Ctl("lblAoUrm").ForeColor = RGB(0, 120, 0)
    End If
End Sub

Private Sub txtAoData_Change()
    If busy Then Exit Sub
    ShowAoUrm
End Sub

Private Sub cboAoTip_Change()
    If busy Then Exit Sub
    ShowAoUrm
End Sub

Private Sub RefreshAo()
    Dim old As Boolean, aid As Long, ws As Worksheet, r As Long, n As Long, m As Long
    Dim lastD As Date, nxt As Date, cls As Long, txt As String, wp As Worksheet
    old = busy
    busy = True
    aid = SelAsId()
    Set wp = WsP()
    aoB = CellS(wp, curAp, 3)
    aoS = CellS(wp, curAp, 4)
    aoA = CellS(wp, curAp, 5)
    Ctl("lblAoTitle").Caption = "Apometre - Bloc " & aoB & " / Scara " & aoS & " / Apartament " & aoA & " - " & _
        Trim$(CellS(wp, curAp, 6) & " " & CellS(wp, curAp, 7))
    Ctl("lstAo").Clear
    ReDim aoRw(0 To 0)
    curAo = 0
    SetT "txtAoNume", ""
    SetT "txtAoSerie", ""
    SetT "txtAoData", ""
    SetT "txtAoIdx", ""
    Ctl("lblAoMsg").Caption = ""
    Set ws = DbWb.Worksheets(SH_O)
    n = LastRow(ws)
    For r = 2 To n
        If KeyHit(ws, r, aid, aoB, aoS, aoA) Then
            ReDim Preserve aoRw(0 To m)
            aoRw(m) = r
            AoRowInfo aid, ws, r, lastD, nxt, cls, txt
            Ctl("lstAo").AddItem CellS(ws, r, 5)
            Ctl("lstAo").List(m, 1) = CellS(ws, r, 6)
            Ctl("lstAo").List(m, 2) = CellS(ws, r, 7)
            If cls <> 3 Then
                Ctl("lstAo").List(m, 3) = Format$(lastD, "dd.mm.yyyy")
                Ctl("lstAo").List(m, 4) = Format$(nxt, "dd.mm.yyyy")
            End If
            Ctl("lstAo").List(m, 5) = CellS(ws, r, 9)
            Ctl("lstAo").List(m, 6) = txt
            m = m + 1
        End If
    Next r
    ShowAoUrm
    busy = old
End Sub

Private Sub btnApo_Click()
    If curAp = 0 Then
        Msg "Selecteaza sau salveaza mai intai apartamentul, apoi adauga apometrele."
        Exit Sub
    End If
    RefreshAo
    PageVis ncPr, False
    frAo.Visible = True
    frAo.ZOrder 0
End Sub

Private Sub btnAoClose_Click()
    frAo.Visible = False
    PageVis ncPr, True
    ShowApInfo
    UpdateTot
End Sub

Private Sub lstAo_Click()
    Dim i As Long, r As Long, ws As Worksheet, d As Date
    If busy Then Exit Sub
    i = lstAo.ListIndex
    If i < 0 Then Exit Sub
    r = aoRw(i)
    Set ws = DbWb.Worksheets(SH_O)
    curAo = r
    SelCombo "cboAoTip", CellS(ws, r, 6), False
    busy = True
    SetT "txtAoNume", CellS(ws, r, 5)
    SetT "txtAoSerie", CellS(ws, r, 7)
    If CellDt(ws, r, 8, d) Then
        SetT "txtAoData", Format$(d, "dd.mm.yyyy")
    Else
        SetT "txtAoData", ""
    End If
    SetT "txtAoIdx", CellS(ws, r, 9)
    busy = False
    ShowAoUrm
    AoMsg "", True
End Sub

Private Function AoCheck(ByVal exceptRow As Long) As Boolean
    Dim ws As Worksheet, r As Long, n As Long, aid As Long, d As Date
    aid = SelAsId()
    If Gt("txtAoNume") = "" Then
        AoMsg "Scrie o denumire pentru apometru (ex. Baie).", False
        Exit Function
    End If
    If Gt("txtAoData") <> "" Then
        If Not ParseDt(Gt("txtAoData"), d) Then
            AoMsg "Data ultimei verificari este invalida (zz.ll.aaaa).", False
            Exit Function
        End If
        If d > Date Then
            AoMsg "Data ultimei verificari nu poate fi in viitor.", False
            Exit Function
        End If
    End If
    If Gt("txtAoIdx") <> "" Then
        If Not IsNum(Gt("txtAoIdx")) Then
            AoMsg "Indexul initial trebuie sa fie un numar (ex. 125.340).", False
            Exit Function
        End If
    End If
    If Gt("txtAoSerie") <> "" Then
        Set ws = DbWb.Worksheets(SH_O)
        n = LastRow(ws)
        For r = 2 To n
            If r <> exceptRow And CellS(ws, r, 1) = CStr(aid) Then
                If Norm(CellS(ws, r, 7)) = Norm(Gt("txtAoSerie")) Then
                    AoMsg "Seria exista deja la un apometru (Bl. " & CellS(ws, r, 2) & ", ap. " & CellS(ws, r, 4) & ").", False
                    Exit Function
                End If
            End If
        Next r
    End If
    AoCheck = True
End Function

Private Sub AoWrite(ByVal rr As Long)
    Dim ws As Worksheet, d As Date
    Set ws = DbWb.Worksheets(SH_O)
    ws.Range(ws.Cells(rr, 2), ws.Cells(rr, 4)).NumberFormat = "@"
    ws.Cells(rr, 7).NumberFormat = "@"
    ws.Cells(rr, 1).Value = SelAsId()
    ws.Cells(rr, 2).Value = aoB
    ws.Cells(rr, 3).Value = aoS
    ws.Cells(rr, 4).Value = aoA
    ws.Cells(rr, 5).Value = Gt("txtAoNume")
    ws.Cells(rr, 6).Value = Ctl("cboAoTip").Text
    ws.Cells(rr, 7).Value = Gt("txtAoSerie")
    If ParseDt(Gt("txtAoData"), d) Then
        ws.Cells(rr, 8).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rr, 8).Value = d
    Else
        ws.Cells(rr, 8).ClearContents
    End If
    If Gt("txtAoIdx") = "" Then
        ws.Cells(rr, 9).ClearContents
    Else
        ws.Cells(rr, 9).Value = ToD(Gt("txtAoIdx"))
    End If
End Sub

Private Sub btnAoAdd_Click()
    If Not AoCheck(0) Then Exit Sub
    AoWrite LastRow(DbWb.Worksheets(SH_O)) + 1
    RefreshAo
    AoMsg "Apometru adaugat. Poti adauga altul.", True
    FocusC "txtAoNume"
End Sub

Private Sub btnAoUpd_Click()
    If curAo = 0 Then
        AoMsg "Selecteaza mai intai un apometru din lista.", False
        Exit Sub
    End If
    If Not AoCheck(curAo) Then Exit Sub
    AoWrite curAo
    RefreshAo
    AoMsg "Apometru modificat.", True
End Sub

Private Sub btnAoDel_Click()
    If curAo = 0 Then
        AoMsg "Selecteaza mai intai un apometru din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi apometrul selectat?", vbYesNo + vbQuestion, "Stergere apometru") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_O).Rows(curAo).Delete
    RefreshAo
    AoMsg "Apometru sters.", True
End Sub

Private Sub AoAddRow(ByVal ws As Worksheet, ByVal aid As Long, ByVal b As String, ByVal sc As String, ByVal a As String, ByVal nm As String, ByVal tip As String)
    Dim rr As Long
    rr = LastRow(ws) + 1
    ws.Range(ws.Cells(rr, 2), ws.Cells(rr, 4)).NumberFormat = "@"
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Value = b
    ws.Cells(rr, 3).Value = sc
    ws.Cells(rr, 4).Value = a
    ws.Cells(rr, 5).Value = nm
    ws.Cells(rr, 6).Value = tip
End Sub

Private Function AoDefName(ByVal k As Long, ByVal tot As Long) As String
    Select Case k
        Case 1
            AoDefName = "Baie"
        Case 2
            AoDefName = "Bucatarie"
        Case Else
            AoDefName = "Apometru " & k
    End Select
End Function

Private Sub btnAoCreate_Click()
    Dim nr As Long, nc As Long, i As Long, ws As Worksheet, aid As Long
    If Gt("txtAoNR") <> "" Then
        If Not IsInt(Gt("txtAoNR")) Then
            AoMsg "Numarul de apometre de apa rece trebuie sa fie un numar intreg (0-10).", False
            Exit Sub
        End If
        nr = CLng(Gt("txtAoNR"))
    End If
    If Gt("txtAoNC") <> "" Then
        If Not IsInt(Gt("txtAoNC")) Then
            AoMsg "Numarul de apometre de apa calda trebuie sa fie un numar intreg (0-10).", False
            Exit Sub
        End If
        nc = CLng(Gt("txtAoNC"))
    End If
    If nr < 0 Or nr > 10 Or nc < 0 Or nc > 10 Then
        AoMsg "Numerele de apometre trebuie sa fie intre 0 si 10.", False
        Exit Sub
    End If
    If nr + nc = 0 Then
        AoMsg "Scrie cate apometre de apa rece si cate de apa calda are apartamentul (de exemplu 2 si 2).", False
        Exit Sub
    End If
    If Ctl("lstAo").ListCount > 0 Then
        If MsgBox("Apartamentul are deja " & Ctl("lstAo").ListCount & " apometre. Creez inca " & (nr + nc) & "?", vbYesNo + vbQuestion, "Creeaza apometre") = vbNo Then Exit Sub
    End If
    aid = SelAsId()
    Set ws = DbWb.Worksheets(SH_O)
    For i = 1 To nr
        AoAddRow ws, aid, aoB, aoS, aoA, AoDefName(i, nr), "Apa rece"
    Next i
    For i = 1 To nc
        AoAddRow ws, aid, aoB, aoS, aoA, AoDefName(i, nc), "Apa calda"
    Next i
    RefreshAo
    SetT "txtAoNR", ""
    SetT "txtAoNC", ""
    AoMsg (nr + nc) & " apometre create. Selecteaza-le pe rand ca sa completezi seria, data verificarii si indexul initial.", True
End Sub

Private Sub btnAoCopy_Click()
    Dim n As Long, i As Long, aid As Long, ws As Worksheet, wp As Worksheet, v As Variant, np As Long, r As Long
    Dim nm() As String, tp() As String, has As Collection, ky As String, copied As Long, wo As Worksheet, mo As Long
    n = Ctl("lstAo").ListCount
    If n = 0 Then
        AoMsg "Apartamentul acesta nu are apometre de copiat. Creeaza-le mai intai.", False
        Exit Sub
    End If
    aid = SelAsId()
    Set wo = DbWb.Worksheets(SH_O)
    ReDim nm(0 To n - 1)
    ReDim tp(0 To n - 1)
    For i = 0 To n - 1
        nm(i) = CellS(wo, aoRw(i), 5)
        tp(i) = CellS(wo, aoRw(i), 6)
    Next i
    If MsgBox("Copiez cele " & n & " apometre (denumire si tip) la toate celelalte apartamente care nu au apometre? Seria, data verificarii si indexul raman necompletate.", vbYesNo + vbQuestion, "Copiaza apometre") = vbNo Then Exit Sub
    Set has = New Collection
    mo = LastRow(wo)
    On Error Resume Next
    For r = 2 To mo
        If CellS(wo, r, 1) = CStr(aid) Then
            ky = Norm(CellS(wo, r, 2)) & "|" & Norm(CellS(wo, r, 3)) & "|" & Norm(CellS(wo, r, 4))
            has.Add 1, ky
        End If
    Next r
    On Error GoTo 0
    Set wp = WsP()
    np = LastRow(wp)
    FastOn
    For r = 2 To np
        If CellS(wp, r, 1) = CStr(aid) Then
            ky = Norm(CellS(wp, r, 3)) & "|" & Norm(CellS(wp, r, 4)) & "|" & Norm(CellS(wp, r, 5))
            If ky <> Norm(aoB) & "|" & Norm(aoS) & "|" & Norm(aoA) Then
                If Not InKeys(has, ky) Then
                    For i = 0 To n - 1
                        AoAddRow wo, aid, CellS(wp, r, 3), CellS(wp, r, 4), CellS(wp, r, 5), nm(i), tp(i)
                    Next i
                    copied = copied + 1
                End If
            End If
        End If
    Next r
    FastOff
    RefreshAo
    If copied = 0 Then
        AoMsg "Toate celelalte apartamente au deja apometre; nu am copiat nimic.", True
    Else
        AoMsg "Apometrele au fost copiate la " & copied & " apartamente. Completeaza apoi seria si indexul initial pentru fiecare.", True
    End If
End Sub

Private Sub RenameApo(ByVal aid As Long, ByVal ob As String, ByVal os As String, ByVal oa As String, _
                      ByVal nb As String, ByVal ns As String, ByVal na As String)
    Dim ws As Worksheet, r As Long, n As Long
    Set ws = DbWb.Worksheets(SH_O)
    n = LastRow(ws)
    For r = 2 To n
        If KeyHit(ws, r, aid, ob, os, oa) Then
            ws.Range(ws.Cells(r, 2), ws.Cells(r, 4)).NumberFormat = "@"
            ws.Cells(r, 2).Value = nb
            ws.Cells(r, 3).Value = ns
            ws.Cells(r, 4).Value = na
        End If
    Next r
End Sub

Private Sub DelApoOf(ByVal aid As Long, ByVal b As String, ByVal sc As String, ByVal a As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_O)
    For r = LastRow(ws) To 2 Step -1
        If KeyHit(ws, r, aid, b, sc, a) Then ws.Rows(r).Delete
    Next r
End Sub

Private Sub btnAoRap_Click()
    Dim aid As Long, ws As Worksheet, wp As Worksheet, wr As Worksheet, r As Long, n As Long, m As Long, i As Long, j As Long
    Dim keys() As Double, rws() As Long, tk As Double, tr As Long, lastD As Date, nxt As Date, cls As Long, txt As String
    Dim arr() As Variant, rp As Long, np As Long, own As String, nE As Long, nW As Long, ar As Long, prev As Object
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    Application.ScreenUpdating = False
    DbWb.Activate
    Set prev = ActiveSheet
    Set ws = DbWb.Worksheets(SH_O)
    Set wp = WsP()
    n = LastRow(ws)
    np = LastRow(wp)
    ReDim keys(0 To 0)
    ReDim rws(0 To 0)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            ReDim Preserve keys(0 To m)
            ReDim Preserve rws(0 To m)
            AoRowInfo aid, ws, r, lastD, nxt, cls, txt
            If cls = 3 Then
                keys(m) = 1000000#
            Else
                keys(m) = CDbl(nxt)
            End If
            rws(m) = r
            m = m + 1
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    If Not SheetExists("RAPORT_APOMETRE") Then
        Set wr = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wr.Name = "RAPORT_APOMETRE"
    Else
        Set wr = DbWb.Worksheets("RAPORT_APOMETRE")
    End If
    wr.Cells.Clear
    ar = AsRowOf(aid)
    wr.Cells(1, 1).Value = "RAPORT VERIFICARI METROLOGICE APOMETRE - " & CellS(WsA(), ar, 2)
    wr.Cells(1, 1).Font.Bold = True
    wr.Cells(1, 1).Font.Size = 14
    wr.Range("A4:K4").Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Apometru", "Tip", "Serie", _
        "Ultima verificare", "Urmatoarea verificare", "Zile ramase", "Status")
    wr.Range("A4:K4").Font.Bold = True
    wr.Range("A4:K4").Interior.Color = RGB(31, 78, 121)
    wr.Range("A4:K4").Font.Color = RGB(255, 255, 255)
    wr.Range("A5:C" & (m + 5)).NumberFormat = "@"
    wr.Range("G5:G" & (m + 5)).NumberFormat = "@"
    If m > 0 Then
        ReDim arr(1 To m, 1 To 11)
        For i = 1 To m
            r = rws(i - 1)
            AoRowInfo aid, ws, r, lastD, nxt, cls, txt
            own = ""
            For rp = 2 To np
                If KeyHit(wp, rp, aid, CellS(ws, r, 2), CellS(ws, r, 3), CellS(ws, r, 4)) Then
                    own = Trim$(CellS(wp, rp, 6) & " " & CellS(wp, rp, 7))
                    Exit For
                End If
            Next rp
            arr(i, 1) = CellS(ws, r, 2)
            arr(i, 2) = CellS(ws, r, 3)
            arr(i, 3) = CellS(ws, r, 4)
            arr(i, 4) = own
            arr(i, 5) = CellS(ws, r, 5)
            arr(i, 6) = CellS(ws, r, 6)
            arr(i, 7) = CellS(ws, r, 7)
            If cls <> 3 Then
                arr(i, 8) = Format$(lastD, "dd.mm.yyyy")
                arr(i, 9) = Format$(nxt, "dd.mm.yyyy")
                arr(i, 10) = CLng(nxt - Date)
            End If
            arr(i, 11) = txt
            If cls = 2 Then
                nE = nE + 1
                wr.Range(wr.Cells(i + 4, 1), wr.Cells(i + 4, 11)).Interior.Color = RGB(255, 199, 206)
            ElseIf cls = 1 Then
                nW = nW + 1
                wr.Range(wr.Cells(i + 4, 1), wr.Cells(i + 4, 11)).Interior.Color = RGB(255, 235, 156)
            End If
        Next i
        wr.Range("A5").Resize(m, 11).Value = arr
        wr.Range("A4:K" & (m + 4)).Borders.LineStyle = 1
    End If
    wr.Cells(2, 1).Value = "Generat la " & Format$(Date, "dd.mm.yyyy") & "   |   Apometre: " & m & "   |   Expirate: " & nE & _
        "   |   Scadente in " & AoAv(aid) & " zile: " & nW
    wr.Cells(2, 1).Font.Bold = True
    wr.Columns(1).ColumnWidth = 8
    wr.Columns(2).ColumnWidth = 8
    wr.Columns(3).ColumnWidth = 8
    wr.Columns(4).ColumnWidth = 30
    wr.Columns(5).ColumnWidth = 20
    wr.Columns(6).ColumnWidth = 12
    wr.Columns(7).ColumnWidth = 18
    wr.Columns(8).ColumnWidth = 16
    wr.Columns(9).ColumnWidth = 20
    wr.Columns(10).ColumnWidth = 12
    wr.Columns(11).ColumnWidth = 22
    DbWb.Activate: prev.Activate
    Application.ScreenUpdating = True
    AoMsg "Raport generat in foaia RAPORT_APOMETRE (" & nE & " expirate, " & nW & " scadente curand)" & PrTail(PrintDirect(wr)) & ".", (nE = 0)
End Sub

' ------------------------------------------------------------
'  Facturi lunare, furnizori, plati, repartizare
' ------------------------------------------------------------

Private Function CatList() As Variant
    CatList = Array("Administrare / contabilitate", "Curatenie", "Energie electrica spatii comune", _
        "Lift", "Apa rece", "Apa calda", "Agent termic apa calda", "Caldura", "Gaz", "Salubrizare", "Deratizare / dezinsectie", _
        "Reparatii", "Fond rulment", "Fond reparatii", "Servicii (interfon, antena, alte)", "Altele")
End Function

Private Function ModList() As Variant
    ModList = Array("Cota parte indiviza", "Suprafata utila", "SET (energo-termica)", "Pe persoana", _
        "Pe apartament", "Nr. camere", "Consum apa rece", "Consum apa calda", "Consum agent termic", "Incalzire (pe tip)", _
        "Din fond de reparatii", "Din fond de rulment")
End Function

Private Function CatDefMode(ByVal cat As String) As String
    Select Case Norm(cat)
        Case "administrare / contabilitate", "curatenie", "gaz", "servicii (interfon, antena, alte)"
            CatDefMode = "Pe apartament"
        Case "energie electrica spatii comune", "lift", "salubrizare"
            CatDefMode = "Pe persoana"
        Case "apa rece"
            CatDefMode = "Consum apa rece"
        Case "apa calda"
            CatDefMode = "Consum apa calda"
        Case "agent termic apa calda"
            CatDefMode = "Consum agent termic"
        Case "caldura"
            CatDefMode = "Incalzire (pe tip)"
        Case Else
            CatDefMode = "Cota parte indiviza"
    End Select
End Function

Private Function BlkC(ByVal ws As Worksheet, ByVal n As Long, ByVal nc As Long) As Variant
    BlkC = ws.Range(ws.Cells(1, 1), ws.Cells(n, nc)).Value
End Function

Private Function LoadBlk(ByVal ws As Worksheet, ByRef v As Variant, ByVal nc As Long) As Long
    Dim n As Long
    n = LastRow(ws)
    If n >= 2 Then v = BlkC(ws, n, nc)
    LoadBlk = n
End Function

Private Function VDt(ByRef v As Variant, ByVal r As Long, ByVal c As Long, ByRef d As Date) As Boolean
    Dim x As Variant
    x = v(r, c)
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    If VarType(x) = vbDate Then
        d = x
        VDt = True
    ElseIf IsNumeric(x) Then
        If CDbl(x) > 30000 Then
            d = CDate(CDbl(x))
            VDt = True
        End If
    End If
End Function

Private Function ParseMon(ByVal t As String, ByRef d As Date) As Boolean
    Dim p() As String, mm As Long, yy As Long
    t = Replace(Replace(Trim$(t), "/", "."), "-", ".")
    p = Split(t, ".")
    If UBound(p) <> 1 Then Exit Function
    If Not IsInt(p(0)) Then Exit Function
    If Not IsInt(p(1)) Then Exit Function
    mm = CLng(p(0))
    yy = CLng(p(1))
    If yy < 100 Then yy = yy + 2000
    If mm < 1 Or mm > 12 Or yy < 2000 Or yy > 2100 Then Exit Function
    d = DateSerial(yy, mm, 1)
    ParseMon = True
End Function

Private Function NewId(ByVal ws As Worksheet) As Long
    Dim n As Long
    n = LastRow(ws)
    If n < 2 Then
        NewId = 1
    Else
        NewId = CLng(Application.WorksheetFunction.Max(ws.Range(ws.Cells(2, 1), ws.Cells(n, 1)))) + 1
    End If
End Function

Private Sub EnsureSheet(ByVal nm As String, ByVal hdr As Variant, ByVal wid As Variant)
    Dim ws As Worksheet, i As Long
    If SheetExists(nm) Then Exit Sub
    Set ws = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
    ws.Name = nm
    For i = 0 To UBound(hdr)
        ws.Cells(1, i + 1).Value = hdr(i)
        ws.Columns(i + 1).ColumnWidth = wid(i)
    Next i
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = RGB(31, 78, 121)
    ws.Rows(1).Font.Color = RGB(255, 255, 255)
End Sub

Private Sub EnsureFa()
    Dim prev As Object
    DbWb.Activate
    Set prev = ActiveSheet
    Application.ScreenUpdating = False
    EnsureSheet SH_FZ, Array("Id", "Denumire furnizor", "CUI", "IBAN", "Banca", "Telefon", "Email", "Categorie implicita", "Observatii", "Adresa", "Stare ANAF", "Detalii stare", "Verificat la"), _
        Array(7, 36, 14, 28, 18, 14, 26, 28, 30, 36, 14, 40, 12)
    EnsureSheet SH_FA, Array("Id", "Id asoc.", "Luna", "Id furnizor", "Nr. factura", "Data factura", "Scadenta", "Categorie", _
        "Suma (lei)", "Mod repartizare", "Observatii", "Repartizata in lista (luna)"), Array(7, 9, 10, 10, 16, 14, 14, 30, 14, 24, 30, 16)
    EnsureSheet SH_PL, Array("Id", "Id factura", "Data platii", "Suma (lei)", "Sursa", "Document", "Observatii"), _
        Array(7, 10, 14, 14, 36, 20, 30)
    EnsureSheet SH_RP, Array("Id asoc.", "Categorie", "Mod repartizare"), Array(9, 36, 26)
    EnsureSheet SH_MJ, Array("Id", "Id asoc.", "Fond", "Denumire", "Hotarare AG", "Prima luna", "Nr. rate", "Suma rata fixa (lei)", "Domeniu", "Lista domeniu", "Tarife (camere=lei)", "Anulata", "Creat la"), Array(7, 9, 16, 30, 24, 12, 9, 14, 14, 40, 30, 10, 16)
    EnsureSheet SH_CT, Array("Id asoc.", "Luna", "Id ap. (-1=procente, -2=contor general, -3=setari)", "Apa rece mc / consum gen. / % debransat", "Apa calda mc / % coloane", "Cheie contor general / setari", "Nelocuit"), Array(9, 12, 22, 22, 22, 36, 10)
    EnsureSheet SH_SE, Array("Id asoc.", "Cheie", "Valoare"), Array(9, 40, 40)
    EnsureSheet SH_MD, Array("Data si ora", "Id asoc.", "Luna", "Motiv", "Lista anterioara din", "Apartamente modificate", "Total inainte (lei)", "Total dupa (lei)", "Diferenta (lei)"), Array(17, 9, 10, 44, 18, 14, 16, 16, 14)
    EnsureSheet SH_LG, Array("Id asoc.", "Luna", "Cheie ap. (bloc|scara|ap)", "Suma luna (lei)", "Din care fond rulment (lei)"), Array(9, 12, 26, 16, 16)
    EnsureSheet SH_IN, Array("Id", "Id asoc.", "Cheie ap. (bloc|scara|ap)", "Data", "Suma (lei)", "Se plateste", "Document", "Modalitate", "Observatii"), Array(7, 9, 26, 12, 14, 14, 18, 12, 30)
    EnsureSheet SH_CH, Array("Id", "Id asoc.", "Tip", "Nr.", "An", "Data", "Cheie ap.", "Platitor", "Total (lei)", "Suma in litere", "Intretinere", "Fond rulment", "Fond reparatii", "Penalizari", "Modalitate", "Anulata", "Observatii", "Nr. chitanta", "Reprezentand (detaliu)"), _
        Array(7, 9, 6, 6, 6, 12, 18, 28, 12, 40, 12, 12, 12, 12, 12, 9, 24, 14, 60)
    EnsureSheet SH_DP, Array("Id", "Id asoc.", "Tip", "Serie", "Nr.", "An", "Data", "Beneficiar / platitor", "CUI / CNP", "Suma (lei)", "Suma in litere", "Explicatie", "Id factura", "Modalitate", "Din fond", "Destinatie fond", "Intocmit", "Presedinte", "Anulata", "Nr. dispozitie", "Functia / calitatea", "Act identitate"), _
        Array(7, 9, 9, 6, 6, 6, 12, 30, 14, 12, 40, 36, 10, 12, 16, 28, 14, 20, 9, 14, 24, 18)
    EnsurePers
    If CellS(WsP(), 1, 26) = "" Then WsP().Cells(1, 26).Value = "Nr. persoane"
    If CellS(DbWb.Worksheets(SH_CH), 1, 19) = "" Then DbWb.Worksheets(SH_CH).Cells(1, 19).Value = "Reprezentand (detaliu)"
    If CellS(DbWb.Worksheets(SH_LG), 1, 5) = "" Then DbWb.Worksheets(SH_LG).Cells(1, 5).Value = "Din care fond rulment (lei)"
    If CellS(DbWb.Worksheets(SH_FZ), 1, 13) = "" Then
        DbWb.Worksheets(SH_FZ).Range("J1:M1").Value = Array("Adresa", "Stare ANAF", "Detalii stare", "Verificat la")
    End If
    DbWb.Activate: prev.Activate
    Application.ScreenUpdating = True
End Sub

Private Function ModeW(ByRef v As Variant, ByVal r As Long, ByVal md As String) As Double
    Select Case Norm(md)
        Case "suprafata utila"
            ModeW = VD(v, r, 11)
        Case "set (energo-termica)"
            ModeW = VD(v, r, 25)
        Case "pe persoana"
            ModeW = VD(v, r, 26)
        Case "nr. camere"
            ModeW = VD(v, r, 17)
        Case "pe apartament"
            If Norm(VS(v, r, 16)) <> "garaj / boxa" Then ModeW = 1
        Case Else
            ModeW = VD(v, r, 14)
    End Select
End Function

Private Function ModeOf(ByVal aid As Long, ByVal cat As String, ByRef src As String) As String
    Dim ws As Worksheet, v As Variant, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_RP)
    n = LoadBlk(ws, v, 3)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) And Norm(VS(v, r, 2)) = Norm(cat) Then
            ModeOf = VS(v, r, 3)
            src = "setat pentru asociatie"
            Exit Function
        End If
    Next r
    ModeOf = CatDefMode(cat)
    src = "implicit"
End Function

Private Function EffMode(ByVal aid As Long, ByVal cat As String, ByVal invMode As String) As String
    Dim src As String
    If Trim$(invMode) <> "" Then
        EffMode = invMode
    Else
        EffMode = ModeOf(aid, cat, src)
    End If
End Function

Private Function PaidArr(ByRef fv As Variant, ByVal nf As Long, ByRef pv As Variant, ByVal np As Long) As Double()
    Dim a() As Double, idx As Collection, r As Long, k As Long
    ReDim a(0 To nf)
    Set idx = New Collection
    For r = 2 To nf
        idx.Add r, "k" & VS(fv, r, 1)
    Next r
    On Error Resume Next
    For r = 2 To np
        k = 0
        k = idx("k" & VS(pv, r, 2))
        If k > 0 Then a(k) = a(k) + VD(pv, r, 4)
    Next r
    On Error GoTo 0
    PaidArr = a
End Function

Private Function FzNames() As Collection
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, c As Collection
    Set c = New Collection
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 9)
    For r = 2 To n
        c.Add VS(v, r, 2), "k" & VS(v, r, 1)
    Next r
    Set FzNames = c
End Function

Private Function FzNm(ByVal c As Collection, ByVal id As String) As String
    On Error Resume Next
    FzNm = ""
    FzNm = c("k" & id)
    On Error GoTo 0
End Function

Private Function FzIdOf(ByVal nm As String, ByVal create As Boolean) As Long
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, rr As Long
    nm = Trim$(nm)
    If nm = "" Then Exit Function
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 9)
    For r = 2 To n
        If Norm(VS(v, r, 2)) = Norm(nm) Then
            FzIdOf = CLng(VD(v, r, 1))
            Exit Function
        End If
    Next r
    If Not create Then Exit Function
    rr = n + 1
    FzIdOf = NewId(ws)
    ws.Cells(rr, 1).Value = FzIdOf
    ws.Cells(rr, 2).Value = nm
End Function

' ---------------- pagina "4. Facturi lunare" ----------------

Private Sub BuildFa(ByVal pg As Object)
    Dim c As Object, i As Long
    Set c = MkLbl(pg, "lblFaAs", "", 6, 4, 400, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    MkLbl pg, "lbFaL", "Luna cheltuielilor (ll.aaaa)", 6, 24, 130, 12
    Set cboFaLuna = MkCbo(pg, "cboFaLuna", 6, 37, 100, 18, True)
    Set chkFaAll = MkChk(pg, "chkFaAll", "Arata si facturile deja repartizate in lista", 140, 22, 276, 14)
    Set c = MkLbl(pg, "lblFaTot", "", 112, 36, 304, 26)
    c.Font.Bold = True
    Set btnFaCl = MkBtn(pg, "btnFaCl", "Coloane lista >>", 426, 34, 130, 22)
    Set btnFaRp = MkBtn(pg, "btnFaRp", "Mod repartizare >>", 562, 34, 130, 22)
    Set btnFaCh = MkBtn(pg, "btnFaCh", "Repartizeaza luna >>", 698, 34, 130, 22)
    MkLbl pg, "lbFa1", "Furnizor (cauta dupa nume / CUI)", 6, 64, 160, 12
    Set cboFaFz = MkCbo(pg, "cboFaFz", 6, 77, 160, 18, True)
    MkLbl pg, "lbFaC", "CUI furnizor", 170, 64, 70, 12
    MkTxt pg, "txtFaFzCui", 170, 77, 70, 18
    Set btnFaCui = MkBtn(pg, "btnFaCui", "Cauta ANAF", 244, 76, 58, 20)
    MkLbl pg, "lbFa2", "Nr. factura", 6, 102, 140, 12
    MkTxt pg, "txtFaNr", 6, 115, 140, 18
    MkLbl pg, "lbFa3", "Data factura (zz.ll.aaaa)", 156, 102, 146, 12
    MkTxt pg, "txtFaData", 156, 115, 146, 18
    MkLbl pg, "lbFa4", "Scadenta (zz.ll.aaaa)", 6, 140, 140, 12
    MkTxt pg, "txtFaScad", 6, 153, 140, 18
    MkLbl pg, "lbFa5", "Suma (lei)", 156, 140, 146, 12
    MkTxt pg, "txtFaSuma", 156, 153, 146, 18
    MkLbl pg, "lbFa6", "Categorie cheltuiala (alege sau scrie)", 6, 178, 296, 12
    Set cboFaCat = MkCbo(pg, "cboFaCat", 6, 191, 296, 18, True)
    MkLbl pg, "lbFa7", "Mod repartizare", 6, 216, 296, 12
    MkCbo pg, "cboFaMod", 6, 229, 296, 18, False
    MkLbl pg, "lbFa8", "Observatii", 6, 254, 296, 12
    MkTxt pg, "txtFaObs", 6, 267, 296, 18
    Set c = MkLbl(pg, "lblFaMsg", "", 6, 290, 296, 32)
    c.ForeColor = RGB(160, 0, 0)
    Set btnFaAdd = MkBtn(pg, "btnFaAdd", "Adauga factura", 6, 326, 96, 24)
    Set btnFaUpd = MkBtn(pg, "btnFaUpd", "Salveaza modif.", 106, 326, 96, 24)
    Set btnFaDel = MkBtn(pg, "btnFaDel", "Sterge", 206, 326, 96, 24)
    ColHead pg, "hF", 64, 312, "Furnizor", 120
    ColHead pg, "hF", 64, 432, "Nr. factura", 66
    ColHead pg, "hF", 64, 500, "Data", 56
    ColHead pg, "hF", 64, 560, "Categorie", 104
    ColHead pg, "hF", 64, 668, "Suma", 52
    ColHead pg, "hF", 64, 724, "Achitat", 50
    ColHead pg, "hF", 64, 778, "Sold", 50
    Set lstFa = pg.Controls.Add("Forms.ListBox.1", "lstFa", True)
    lstFa.Left = 306
    lstFa.Top = 78
    lstFa.Width = 522
    lstFa.Height = 300
    lstFa.ColumnCount = 7
    lstFa.ColumnWidths = "124;64;60;104;52;50;50"
    reg.Add lstFa, "lstFa"
    Set c = MkLbl(pg, "lblFaNote", "", 306, 382, 522, 30)
    c.ForeColor = RGB(89, 89, 89)
    c.Font.Size = 8
    SnapNames pg, ncFa
    BuildRp pg
    BuildCl pg
End Sub

Private Function FrameOver(ByVal pg As Object, ByVal nm As String) As Object
    Dim f As Object
    Set f = pg.Controls.Add("Forms.Frame.1", nm, True)
    f.Left = 2
    f.Top = 2
    f.Width = 834
    f.Height = 414
    f.Caption = ""
    f.BackColor = &H8000000F
    f.SpecialEffect = 0
    f.BorderStyle = 0
    reg.Add f, nm
    Set FrameOver = f
End Function

Private Sub BuildFz(ByVal pg As Object)
    Dim c As Object
    Set frFz = FrameOver(pg, "frFz")
    Set c = MkLbl(frFz, "lblFzTitle", "Registru furnizori", 10, 6, 800, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    MkLbl frFz, "lbFz1", "Denumire furnizor", 10, 26, 300, 12
    MkTxt frFz, "txtFzNume", 10, 38, 300, 18
    MkLbl frFz, "lbFz2", "CUI", 10, 60, 140, 12
    MkTxt frFz, "txtFzCui", 10, 72, 140, 18
    Set btnFzAnaf = MkBtn(frFz, "btnFzAnaf", "Completeaza dupa CUI (ANAF)", 156, 71, 154, 20)
    MkLbl frFz, "lbFz9", "Adresa", 10, 94, 300, 12
    MkTxt frFz, "txtFzAdr", 10, 106, 300, 18
    MkLbl frFz, "lbFz10", "Stare ANAF / ONRC (se poate modifica)", 10, 128, 300, 12
    MkTxt frFz, "txtFzStare", 10, 140, 90, 18
    MkTxt frFz, "txtFzStareD", 106, 140, 204, 18
    MkLbl frFz, "lbFz3", "Telefon", 10, 162, 140, 12
    MkTxt frFz, "txtFzTel", 10, 174, 140, 18
    MkLbl frFz, "lbFz6", "Email", 156, 162, 154, 12
    MkTxt frFz, "txtFzEmail", 156, 174, 154, 18
    MkLbl frFz, "lbFz4", "IBAN", 10, 196, 300, 12
    MkTxt frFz, "txtFzIban", 10, 208, 300, 18
    MkLbl frFz, "lbFz5", "Banca", 10, 230, 300, 12
    MkTxt frFz, "txtFzBanca", 10, 242, 300, 18
    MkLbl frFz, "lbFz7", "Categorie implicita (pentru completare rapida)", 10, 264, 300, 12
    MkCbo frFz, "cboFzCat", 10, 276, 300, 18, True
    MkLbl frFz, "lbFz8", "Observatii", 10, 298, 300, 12
    MkTxt frFz, "txtFzObs", 10, 310, 300, 18
    Set c = MkLbl(frFz, "lblFzMsg", "", 10, 332, 300, 28)
    c.ForeColor = RGB(160, 0, 0)
    Set btnFzAdd = MkBtn(frFz, "btnFzAdd", "Adauga", 10, 364, 96, 24)
    Set btnFzUpd = MkBtn(frFz, "btnFzUpd", "Salveaza modif.", 110, 364, 96, 24)
    Set btnFzDel = MkBtn(frFz, "btnFzDel", "Sterge", 210, 364, 100, 24)
    Set btnFzRap = MkBtn(frFz, "btnFzRap", "Raport: facturi si plati pe furnizori", 330, 386, 250, 24)
    Set btnFzClose = MkBtn(frFz, "btnFzClose", "<< Inapoi la incasari", 586, 386, 240, 24)
    ColHead frFz, "hZ", 28, 332, "Furnizor", 150
    ColHead frFz, "hZ", 28, 486, "CUI", 76
    ColHead frFz, "hZ", 28, 566, "Stare ANAF", 86
    ColHead frFz, "hZ", 28, 710, "Facturi", 44
    ColHead frFz, "hZ", 28, 760, "Sold (lei)", 64
    Set lstFz = frFz.Controls.Add("Forms.ListBox.1", "lstFz", True)
    lstFz.Left = 330
    lstFz.Top = 42
    lstFz.Width = 496
    lstFz.Height = 322
    lstFz.ColumnCount = 5
    lstFz.ColumnWidths = "154;80;144;44;64"
    reg.Add lstFz, "lstFz"
    Set c = MkLbl(frFz, "lblFzNote", "Facturi si sold = pentru asociatia selectata. Furnizorii se pot adauga si direct din Facturi, dupa CUI.", 330, 366, 496, 14)
    c.ForeColor = RGB(89, 89, 89)
    c.Font.Size = 8
    frFz.Visible = False
End Sub

Private Sub BuildPl(ByVal pg As Object)
    Dim c As Object
    Set frPl = FrameOver(pg, "frPl")
    Set c = MkLbl(frPl, "lblPlTitle", "Corectarea platilor facturii", 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(frPl, "lblPlSold", "", 10, 24, 810, 14)
    c.Font.Bold = True
    MkLbl frPl, "lbPl0", "Factura (furnizor | nr. factura | luna | suma | sold)", 10, 46, 500, 12
    Set cboPlFact = MkCbo(frPl, "cboPlFact", 10, 59, 600, 18, False)
    Set chkPlAll = MkChk(frPl, "chkPlAll", "Doar facturile cu sold de platit", 624, 60, 200, 14)
    chkPlAll.Value = True
    MkLbl frPl, "lbPl1", "Data platii (zz.ll.aaaa)", 10, 92, 140, 12
    MkTxt frPl, "txtPlData", 10, 105, 140, 18
    MkLbl frPl, "lbPl2", "Suma (lei)", 160, 92, 150, 12
    MkTxt frPl, "txtPlSuma", 160, 105, 150, 18
    MkLbl frPl, "lbPl3", "Sursa (Casa sau cont bancar)", 10, 130, 300, 12
    MkCbo frPl, "cboPlSursa", 10, 143, 300, 18, True
    MkLbl frPl, "lbPl4", "Document (OP / chitanta nr.)", 10, 168, 300, 12
    MkTxt frPl, "txtPlDoc", 10, 181, 300, 18
    MkLbl frPl, "lbPl5", "Observatii", 10, 206, 300, 12
    MkTxt frPl, "txtPlObs", 10, 219, 300, 18
    Set c = MkLbl(frPl, "lblPlMsg", "", 10, 244, 300, 30)
    c.ForeColor = RGB(160, 0, 0)
    Set btnPlAdd = MkBtn(frPl, "btnPlAdd", "Adauga plata", 10, 278, 96, 24)
    Set btnPlUpd = MkBtn(frPl, "btnPlUpd", "Salveaza modif.", 110, 278, 96, 24)
    Set btnPlDel = MkBtn(frPl, "btnPlDel", "Sterge", 210, 278, 100, 24)
    Set btnPlTot = MkBtn(frPl, "btnPlTot", "Completeaza cu tot soldul", 10, 308, 300, 24)
    Set btnPlClose = MkBtn(frPl, "btnPlClose", "<< Inapoi la facturi", 10, 338, 300, 24)
    ColHead frPl, "hP", 92, 332, "Data", 76
    ColHead frPl, "hP", 92, 412, "Suma (lei)", 76
    ColHead frPl, "hP", 92, 492, "Sursa", 186
    ColHead frPl, "hP", 92, 682, "Document", 140
    Set lstPl = frPl.Controls.Add("Forms.ListBox.1", "lstPl", True)
    lstPl.Left = 330
    lstPl.Top = 106
    lstPl.Width = 496
    lstPl.Height = 256
    lstPl.ColumnCount = 4
    lstPl.ColumnWidths = "80;80;190;140"
    reg.Add lstPl, "lstPl"
    frPl.Visible = False
End Sub

' lista facturilor din sub-tabul de plata; ramane selectata factura curenta
Private Sub PlFactFill()
    Dim old As Boolean, aid As Long, ws As Worksheet, v As Variant, n As Long, r As Long, pv As Variant, np As Long
    Dim dic As Object, fid As String, paid As Double, sold As Double, fn As Collection, d As Date, only As Boolean, k As Long, sel As Long, c As Object, lt As String
    old = busy
    busy = True
    aid = SelAsId()
    Set c = Ctl("cboPlFact")
    c.Clear
    ReDim plFaRw(0 To 0)
    sel = -1
    If aid > 0 Then
        only = Ctl("chkPlAll").Value
        Set dic = CreateObject("Scripting.Dictionary")
        np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
        For r = 2 To np
            fid = VS(pv, r, 2)
            dic(fid) = dic(fid) + VD(pv, r, 4)
        Next r
        Set fn = FzNames()
        Set ws = DbWb.Worksheets(SH_FA)
        n = LoadBlk(ws, v, 12)
        ReDim plFaRw(0 To IIf(n > 1, n, 1))
        For r = 2 To n
            If VS(v, r, 2) = CStr(aid) Then
                fid = VS(v, r, 1)
                paid = 0
                If dic.Exists(fid) Then paid = dic(fid)
                sold = VD(v, r, 9) - paid
                If Not only Or sold > 0.005 Or r = curFa Then
                    lt = ""
                    If VDt(v, r, 3, d) Then lt = Format$(d, "mm.yyyy")
                    c.AddItem FzNm(fn, VS(v, r, 4)) & "  |  " & VS(v, r, 5) & "  |  " & lt & "  |  " & Format$(VD(v, r, 9), "0.00") & " lei  |  sold " & Format$(sold, "0.00")
                    plFaRw(k) = r
                    If r = curFa Then sel = k
                    k = k + 1
                End If
            End If
        Next r
    End If
    If sel >= 0 Then c.ListIndex = sel
    busy = old
End Sub

' corectarea platilor unei facturi (ecranul se deschide din Facturi / Bon fiscal)
Private Sub btnFpFix_Click()
    Dim l As Object, i As Long, n As Long, ix As Long
    Set l = Ctl("lstFp")
    For i = 0 To l.ListCount - 1
        If l.Selected(i) Then
            n = n + 1
            ix = i
        End If
    Next i
    If n <> 1 Then
        FpMsg "Bifeaza o singura factura, apoi apasa Corecteaza platile facturii.", False
        Exit Sub
    End If
    curFa = fpRw(ix)
    frFp.Visible = False
    frPl.Visible = True
    frPl.ZOrder 0
    PlFactFill
    RefreshPl
End Sub

Private Sub cboPlFact_Change()
    Dim i As Long
    If busy Then Exit Sub
    i = Ctl("cboPlFact").ListIndex
    If i < 0 Then Exit Sub
    curFa = plFaRw(i)
    RefreshPl
End Sub

Private Sub chkPlAll_Click()
    If busy Then Exit Sub
    PlFactFill
End Sub

Private Sub BuildRp(ByVal pg As Object)
    Dim c As Object
    Set frRp = FrameOver(pg, "frRp")
    Set c = MkLbl(frRp, "lblRpTitle", "Mod de repartizare a cheltuielilor", 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    MkLbl frRp, "lbRp1", "Categorie selectata", 10, 34, 300, 12
    Set c = MkLbl(frRp, "lblRpCat", "(alege din lista)", 10, 47, 300, 16)
    c.Font.Bold = True
    MkLbl frRp, "lbRp2", "Mod de repartizare pentru aceasta asociatie", 10, 72, 300, 12
    MkCbo frRp, "cboRpMod", 10, 85, 300, 18, False
    Set btnRpSet = MkBtn(frRp, "btnRpSet", "Seteaza modul pentru categorie", 10, 112, 300, 24)
    Set btnRpReset = MkBtn(frRp, "btnRpReset", "Revino la modul implicit", 10, 142, 300, 24)
    Set c = MkLbl(frRp, "lblRpMsg", "", 10, 172, 300, 28)
    c.ForeColor = RGB(160, 0, 0)
    Set c = MkLbl(frRp, "lblRpNote", "Modul de repartizare se stabileste prin statutul asociatiei si hotararea adunarii generale, in cadrul Legii 196/2018. Valorile implicite sunt orientative: verifica-le cu statutul. Pe o factura se poate alege alt mod din fisa facturii. Repartizarea pe consum (apometre / contoare) va veni cu citirile lunare.", 10, 210, 300, 110)
    c.ForeColor = RGB(89, 89, 89)
    MkLbl frRp, "lbRpOr", "Program de incasare (tiparit pe lista de plata si centralizator)", 10, 322, 300, 12
    MkTxt frRp, "txtRpOrar", 10, 335, 300, 18
    Set btnRpOrar = MkBtn(frRp, "btnRpOrar", "Salveaza programul de incasare", 10, 358, 300, 22)
    Set btnRpClose = MkBtn(frRp, "btnRpClose", "<< Inapoi la facturi", 10, 386, 300, 24)
    ColHead frRp, "hR", 28, 332, "Categorie", 196
    ColHead frRp, "hR", 28, 532, "Mod aplicat", 150
    ColHead frRp, "hR", 28, 686, "Provenienta", 130
    Set lstRp = frRp.Controls.Add("Forms.ListBox.1", "lstRp", True)
    lstRp.Left = 330
    lstRp.Top = 42
    lstRp.Width = 496
    lstRp.Height = 340
    lstRp.ColumnCount = 3
    lstRp.ColumnWidths = "200;154;130"
    reg.Add lstRp, "lstRp"
    frRp.Visible = False
End Sub

Private Sub FaMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblFaMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblFaMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblFaMsg").Caption = t
    Ctl("lblCtMsg").ForeColor = Ctl("lblFaMsg").ForeColor
    Ctl("lblCtMsg").Caption = t
End Sub

Private Sub FaLoadCombos(ByVal aid As Long)
    Dim old As Boolean, ws As Worksheet, v As Variant, n As Long, r As Long, i As Long, d As Date, b As Date
    Dim keep As String, cats As Variant, md As Variant, fv As Variant, nf As Long
    old = busy
    busy = True
    Ctl("cboFaFz").Clear
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 9)
    For r = 2 To n
        Ctl("cboFaFz").AddItem VS(v, r, 2)
    Next r
    Ctl("cboFaCat").Clear
    cats = CatList()
    For i = 0 To UBound(cats)
        Ctl("cboFaCat").AddItem cats(i)
    Next i
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then AddUniq "cboFaCat", VS(fv, r, 8)
    Next r
    Ctl("cboFaMod").Clear
    Ctl("cboFaMod").AddItem "(implicit asociatie)"
    md = ModList()
    For i = 0 To UBound(md)
        Ctl("cboFaMod").AddItem md(i)
    Next i
    Ctl("cboFaMod").ListIndex = 0
    If faAid <> aid Then
        faAid = aid
        keep = ""
        Ctl("cboFaLuna").Clear
        If Not LunaOf(aid, b) Then b = DateSerial(Year(Date), Month(Date), 1)
        b = DateSerial(Year(b), Month(b), 1)
        If DateAdd("m", 35, b) < DateSerial(Year(Date), Month(Date), 1) Then b = DateAdd("m", -11, DateSerial(Year(Date), Month(Date), 1))
        For i = 0 To 35
            Ctl("cboFaLuna").AddItem Format$(DateAdd("m", i, b), "mm.yyyy")
        Next i
        d = DateSerial(Year(Date), Month(Date), 1)
        Ctl("cboFaLuna").ListIndex = 0
        SelCombo "cboFaLuna", Format$(d, "mm.yyyy"), False
    End If
    busy = old
End Sub

Private Sub FaClearForm()
    Dim old As Boolean
    old = busy
    busy = True
    SetT "txtFaNr", ""
    SetT "txtFaData", ""
    SetT "txtFaScad", ""
    SetT "txtFaSuma", ""
    SetT "txtFaObs", ""
    Ctl("cboFaFz").Text = ""
    SetT "txtFaFzCui", ""
    Ctl("cboFaCat").Text = ""
    Ctl("cboFaMod").ListIndex = 0
    curFa = 0
    busy = old
    ShowFaMode
End Sub

Private Sub ShowFaMode()
    Dim src As String, m As String
    If Trim$(Ctl("cboFaCat").Text) = "" Then
        Ctl("lbFa7").Caption = "Mod repartizare"
        Exit Sub
    End If
    m = ModeOf(SelAsId(), Ctl("cboFaCat").Text, src)
    Ctl("lbFa7").Caption = "Mod repartizare (pentru categorie: " & m & " - " & src & ")"
End Sub

Private Sub RefreshFa()
    Dim aid As Long, old As Boolean, d As Date, fv As Variant, pv As Variant, nf As Long, np As Long, r As Long, m As Long
    Dim paid() As Double, arr() As String, rws() As Long, fn As Collection, dd As Date
    Dim tot As Double, pd As Double, sd As Double, nh As Long, showAll As Boolean
    old = busy
    busy = True
    aid = SelAsId()
    lstFa.Clear
    ReDim faRw(0 To 0)
    curFa = 0
    If aid = 0 Then
        Ctl("lblFaAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia din bara de sus)."
        Ctl("lblFaTot").Caption = ""
        busy = old
        Exit Sub
    End If
    Ctl("lblFaAs").Caption = "Asociatia: " & CellS(WsA(), AsRowOf(aid), 2)
    FaLoadCombos aid
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        Ctl("lblFaTot").Caption = "Luna invalida (foloseste ll.aaaa, ex. 03.2026)."
        busy = old
        Exit Sub
    End If
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    ReDim rws(0 To IIf(nf > 1, nf, 1))
    nh = 0
    showAll = CBool(Ctl("chkFaAll").Value)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    If VS(fv, r, 12) <> "" And Not showAll Then
                        nh = nh + 1
                    Else
                        rws(m) = r
                        m = m + 1
                    End If
                End If
            End If
        End If
    Next r
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 6)
        ReDim faRw(0 To m - 1)
        For r = 0 To m - 1
            faRw(r) = rws(r)
            arr(r, 0) = FzNm(fn, VS(fv, rws(r), 4))
            If VS(fv, rws(r), 12) <> "" Then arr(r, 0) = arr(r, 0) & " [in lista]"
            arr(r, 1) = VS(fv, rws(r), 5)
            If VDt(fv, rws(r), 6, dd) Then arr(r, 2) = Format$(dd, "dd.mm.yy")
            arr(r, 3) = VS(fv, rws(r), 8)
            arr(r, 4) = Format$(VD(fv, rws(r), 9), "0.00")
            arr(r, 5) = Format$(paid(rws(r)), "0.00")
            arr(r, 6) = Format$(VD(fv, rws(r), 9) - paid(rws(r)), "0.00")
            tot = tot + VD(fv, rws(r), 9)
            pd = pd + paid(rws(r))
        Next r
        lstFa.List = arr
    End If
    Ctl("lblFaTot").Caption = "Facturi nerepartizate: " & m & "   |   Total: " & Format$(tot, "0.00") & " lei   |   Achitat: " & _
        Format$(pd, "0.00") & "   |   Sold: " & Format$(tot - pd, "0.00")
    If nh > 0 Then Ctl("lblFaTot").Caption = Ctl("lblFaTot").Caption & "   |   " & nh & " repartizate in lista (ascunse)"
    Ctl("lblFaNote").Caption = "Selecteaza o factura din lista ca sa o modifici (platile se inregistreaza in Contabilitate > Facturi / Bon fiscal). 'Repartizeaza luna' creeaza foaia CH_" & aid & " cu cheltuielile pe fiecare apartament."
    busy = old
    ShowFaMode
End Sub

Private Sub chkFaAll_Click()
    If busy Then Exit Sub
    RefreshFa
End Sub

Private Sub cboFaLuna_Change()
    If busy Then Exit Sub
    Dim d As Date
    If ParseMon(Ctl("cboFaLuna").Text, d) Then
        RefreshFa
        FaClearForm
    End If
End Sub

Private Sub cboFaCat_Change()
    If busy Then Exit Sub
    ShowFaMode
End Sub

Private Sub cboFaFz_Change()
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, t As String, c As String, hit As Long
    If busy Then Exit Sub
    t = Trim$(Ctl("cboFaFz").Text)
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 13)
    c = CuiClean(t)
    If Len(c) >= 6 And c = Replace(Replace(UCase$(t), "RO", ""), " ", "") Then
        For r = 2 To n
            If CuiClean(VS(v, r, 3)) = c Then
                hit = r
                Exit For
            End If
        Next r
        If hit > 0 Then
            busy = True
            Ctl("cboFaFz").Text = VS(v, hit, 2)
            SetT "txtFaFzCui", c
            busy = False
            t = VS(v, hit, 2)
        End If
    End If
    hit = 0
    For r = 2 To n
        If Norm(VS(v, r, 2)) = Norm(t) Then
            hit = r
            Exit For
        End If
    Next r
    If hit = 0 Then
        FaFzFilter t, v, n
        Exit Sub
    End If
    If Norm(VS(v, hit, 2)) <> Norm(t) Then
        FaFzFilter t, v, n
        Exit Sub
    End If
    busy = True
    SetT "txtFaFzCui", VS(v, hit, 3)
    busy = False
    If Trim$(Ctl("cboFaCat").Text) = "" And VS(v, hit, 8) <> "" Then
        busy = True
        Ctl("cboFaCat").Text = VS(v, hit, 8)
        busy = False
        ShowFaMode
    End If
    If VS(v, hit, 11) <> "" Then
        FaMsg "Furnizor: stare ANAF " & VS(v, hit, 11) & IIf(VS(v, hit, 12) <> "", " - " & VS(v, hit, 12), ""), (VS(v, hit, 11) = "ACTIVA")
    End If
End Sub

Private Sub FaFzFilter(ByVal t As String, ByRef v As Variant, ByVal n As Long)
    Dim old As Boolean, r As Long, c As String, cb As Object, k As Long
    old = busy
    busy = True
    Set cb = Ctl("cboFaFz")
    cb.Clear
    c = CuiClean(t)
    For r = 2 To n
        If t = "" Then
            cb.AddItem VS(v, r, 2)
        ElseIf InStr(1, Norm(VS(v, r, 2)), Norm(t), vbTextCompare) > 0 Then
            cb.AddItem VS(v, r, 2)
        ElseIf c <> "" Then
            If InStr(CuiClean(VS(v, r, 3)), c) > 0 Then cb.AddItem VS(v, r, 2)
        End If
    Next r
    cb.Text = t
    cb.SelStart = Len(t)
    If t <> "" And cb.ListCount > 0 Then cb.DropDown
    busy = old
End Sub

Private Sub btnFaCui_Click()
    Dim cui As String, ws As Worksheet, v As Variant, n As Long, r As Long, hit As Long
    Dim den As String, adr As String, loc As String, jud As String, tel As String, cls As String, det As String, er As String, rr As Long
    cui = CuiClean(Gt("txtFaFzCui"))
    If cui = "" Then cui = CuiClean(Ctl("cboFaFz").Text)
    If cui = "" Then
        FaMsg "Scrie CUI-ul furnizorului (in campul CUI).", False
        Exit Sub
    End If
    If Not CuiOk(cui) Then
        FaMsg "CUI invalid (cifra de control nu corespunde). Verifica numarul.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 13)
    For r = 2 To n
        If CuiClean(VS(v, r, 3)) = cui Then
            hit = r
            Exit For
        End If
    Next r
    If hit > 0 Then
        busy = True
        Ctl("cboFaFz").Text = VS(v, hit, 2)
        SetT "txtFaFzCui", cui
        busy = False
        FaMsg "Furnizor existent in registru: " & VS(v, hit, 2) & IIf(VS(v, hit, 11) <> "", " (stare ANAF: " & VS(v, hit, 11) & ")", ""), True
        Exit Sub
    End If
    FaMsg "Se interogheaza ANAF...", True
    DoEvents
    If Not AnafLookup(cui, den, adr, loc, jud, tel, cls, det, er) Then
        FaMsg er, False
        Exit Sub
    End If
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = NewId(ws)
    ws.Cells(rr, 2).Value = den
    ws.Cells(rr, 3).NumberFormat = "@"
    ws.Cells(rr, 3).Value = cui
    ws.Cells(rr, 6).NumberFormat = "@"
    ws.Cells(rr, 6).Value = tel
    ws.Cells(rr, 10).Value = Trim$(adr & IIf(loc <> "", ", " & loc, ""))
    ws.Cells(rr, 11).Value = cls
    ws.Cells(rr, 12).Value = det
    ws.Cells(rr, 13).Value = Date
    ws.Cells(rr, 13).NumberFormat = "dd.mm.yyyy"
    busy = True
    Ctl("cboFaFz").AddItem den
    Ctl("cboFaFz").Text = den
    SetT "txtFaFzCui", cui
    busy = False
    If cls = "ACTIVA" Then
        FaMsg "Furnizor adaugat din ANAF: " & den & " (stare ACTIVA).", True
    Else
        FaMsg "ATENTIE - " & den & ": stare ANAF " & cls & ". " & det, False
    End If
End Sub

Private Sub btnFzAnaf_Click()
    Dim cui As String, den As String, adr As String, loc As String, jud As String, tel As String
    Dim cls As String, det As String, er As String
    cui = CuiClean(Gt("txtFzCui"))
    If cui = "" Then
        FzMsg "Introdu mai intai CUI-ul.", False
        Exit Sub
    End If
    If Not CuiOk(cui) Then
        FzMsg "CUI invalid (cifra de control nu corespunde); nu am interogat ANAF.", False
        Exit Sub
    End If
    FzMsg "Se interogheaza ANAF...", True
    DoEvents
    If Not AnafLookup(cui, den, adr, loc, jud, tel, cls, det, er) Then
        FzMsg er, False
        Exit Sub
    End If
    busy = True
    SetT "txtFzNume", den
    SetT "txtFzAdr", Trim$(adr & IIf(loc <> "", ", " & loc, ""))
    If tel <> "" And Gt("txtFzTel") = "" Then SetT "txtFzTel", tel
    SetT "txtFzStare", cls
    SetT "txtFzStareD", det
    busy = False
    fzAnafD = Date
    If cls = "ACTIVA" Then
        FzMsg "Date completate din ANAF. Stare: ACTIVA. Apasa Adauga / Salveaza.", True
    Else
        FzMsg "ATENTIE - stare ANAF: " & cls & ". " & det, False
    End If
End Sub

Private Function AnafLookup(ByVal cui As String, ByRef den As String, ByRef adr As String, ByRef loc As String, ByRef jud As String, _
                            ByRef tel As String, ByRef cls As String, ByRef det As String, ByRef er As String) As Boolean
    Dim resp As String, p As Long, p2 As Long, pin As Long, stz As String, nz As String
    Dim dIna As String, dRea As String, dRad As String, dPub As String, inactiv As Boolean
    If Not AnafGet(cui, resp) Then
        er = "Nu am putut contacta ANAF (internet / serviciu indisponibil). Completeaza manual."
        Exit Function
    End If
    p = InStr(resp, """date_generale""")
    If p = 0 Then
        er = "CUI negasit la ANAF. Verifica numarul sau completeaza manual."
        Exit Function
    End If
    den = JsonStr(resp, "denumire", p)
    adr = JsonStr(resp, "adresa", p)
    tel = JsonStr(resp, "telefon", p)
    stz = JsonStr(resp, "stare_inregistrare", p)
    p2 = InStr(resp, """adresa_sediu_social""")
    If p2 > 0 Then
        loc = JsonStr(resp, "sdenumire_Localitate", p2)
        jud = JsonStr(resp, "sdenumire_Judet", p2)
    End If
    pin = InStr(resp, """stare_inactiv""")
    If pin > 0 Then
        dIna = JsonStr(resp, "dataInactivare", pin)
        dRea = JsonStr(resp, "dataReactivare", pin)
        dPub = JsonStr(resp, "dataPublicare", pin)
        dRad = JsonStr(resp, "dataRadiere", pin)
        inactiv = (InStr(pin, resp, """statusInactivi"":true") > 0)
    End If
    If den = "" Then
        er = "ANAF nu a returnat date pentru acest CUI."
        Exit Function
    End If
    nz = Norm(stz)
    det = stz
    If dRad <> "" Then
        cls = "RADIATA"
        det = "Radiata din " & dRad
        If stz <> "" Then det = det & " - " & stz
    ElseIf InStr(nz, "radiat") > 0 Then
        cls = "RADIATA"
    ElseIf InStr(nz, "suspend") > 0 Then
        cls = "SUSPENDATA"
    ElseIf inactiv Then
        cls = "INACTIVA"
        det = "Inactiv fiscal"
        If dIna <> "" Then det = det & " din " & dIna
        If stz <> "" Then det = det & " - " & stz
    ElseIf InStr(nz, "inregistrat") > 0 Then
        cls = "ACTIVA"
        If dRea <> "" Then det = det & " (reactivat " & dRea & ")"
    Else
        cls = "DE VERIFICAT"
        If det = "" Then det = "ANAF nu a precizat starea"
    End If
    AnafLookup = True
End Function

Private Sub lstFa_Click()
    Dim i As Long, r As Long, ws As Worksheet, d As Date, fv As Variant, n As Long, fn As Collection
    If busy Then Exit Sub
    i = lstFa.ListIndex
    If i < 0 Then Exit Sub
    r = faRw(i)
    Set ws = DbWb.Worksheets(SH_FA)
    curFa = r
    Set fn = FzNames()
    busy = True
    Ctl("cboFaFz").Text = FzNm(fn, CellS(ws, r, 4))
    SetT "txtFaNr", CellS(ws, r, 5)
    If CellDt(ws, r, 6, d) Then SetT "txtFaData", Format$(d, "dd.mm.yyyy") Else SetT "txtFaData", ""
    If CellDt(ws, r, 7, d) Then SetT "txtFaScad", Format$(d, "dd.mm.yyyy") Else SetT "txtFaScad", ""
    SetT "txtFaSuma", CellS(ws, r, 9)
    SetT "txtFaObs", CellS(ws, r, 11)
    Ctl("cboFaCat").Text = CellS(ws, r, 8)
    If CellS(ws, r, 10) = "" Then
        Ctl("cboFaMod").ListIndex = 0
    Else
        SelCombo "cboFaMod", CellS(ws, r, 10), False
    End If
    busy = False
    ShowFaMode
    FaMsg "", True
End Sub

Private Function FaCheck(ByVal exceptRow As Long) As Boolean
    Dim d As Date, ws As Worksheet, v As Variant, n As Long, r As Long, fid As Long, aid As Long
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Function
    End If
    Dim fm As String, cn As String
    If Ctl("cboFaMod").ListIndex > 0 Then
        fm = FondOfMode(Ctl("cboFaMod").Text)
    Else
        fm = FondOfMode(EffMode(aid, Trim$(Ctl("cboFaCat").Text), ""))
    End If
    If fm <> "" Then
        cn = Norm(Trim$(Ctl("cboFaCat").Text))
        If cn = "fond rulment" Or cn = "fond reparatii" Then
            FaMsg "Pentru categoriile 'Fond rulment' / 'Fond reparatii' (constituirea fondului) nu se poate alege 'Din fond'. Foloseste Majorari de fonduri sau repartizare normala.", False
            Exit Function
        End If
        If fm = "Fond reparatii" And cn <> "reparatii" Then
            FaMsg "Fondul de reparatii se foloseste numai pentru consolidare, reabilitare si repararea proprietatii comune (art. 71 din Legea 196/2018). Alege categoria 'Reparatii' sau alt mod de repartizare.", False
            Exit Function
        End If
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna cheltuielilor (ll.aaaa).", False
        Exit Function
    End If
    If Trim$(Ctl("cboFaCat").Text) = "" Then
        FaMsg "Alege sau scrie categoria cheltuielii.", False
        Exit Function
    End If
    If Gt("txtFaSuma") = "" Then
        FaMsg "Introdu suma facturii.", False
        Exit Function
    End If
    If Not IsNum(Gt("txtFaSuma")) Or ToD(Gt("txtFaSuma")) <= 0 Then
        FaMsg "Suma trebuie sa fie un numar pozitiv (ex. 1250.50).", False
        Exit Function
    End If
    If Gt("txtFaData") <> "" Then
        If Not ParseDt(Gt("txtFaData"), d) Then
            FaMsg "Data facturii este invalida (zz.ll.aaaa).", False
            Exit Function
        End If
    End If
    If Gt("txtFaScad") <> "" Then
        If Not ParseDt(Gt("txtFaScad"), d) Then
            FaMsg "Scadenta este invalida (zz.ll.aaaa).", False
            Exit Function
        End If
    End If
    If Gt("txtFaNr") <> "" And Trim$(Ctl("cboFaFz").Text) <> "" Then
        fid = FzIdOf(Ctl("cboFaFz").Text, False)
        If fid > 0 Then
            Set ws = DbWb.Worksheets(SH_FA)
            n = LoadBlk(ws, v, 11)
            For r = 2 To n
                If r <> exceptRow And VS(v, r, 2) = CStr(aid) And VS(v, r, 4) = CStr(fid) Then
                    If Norm(VS(v, r, 5)) = Norm(Gt("txtFaNr")) Then
                        FaMsg "Exista deja factura " & Gt("txtFaNr") & " la acest furnizor.", False
                        Exit Function
                    End If
                End If
            Next r
        End If
    End If
    If fm <> "" And exceptRow = 0 Then
        AutoReg
        If fm = "Fond rulment" And ToD(Gt("txtFaSuma")) > gFr + 0.005 Then
            FaMsg "Sold insuficient in fondul de rulment: " & Format$(gFr, "0.00") & " lei disponibili; factura de " & Format$(ToD(Gt("txtFaSuma")), "0.00") & " lei ar duce fondul pe minus.", False
            Exit Function
        End If
        If fm = "Fond reparatii" And ToD(Gt("txtFaSuma")) > gFrep + 0.005 Then
            FaMsg "Sold insuficient in fondul de reparatii: " & Format$(gFrep, "0.00") & " lei disponibili; factura de " & Format$(ToD(Gt("txtFaSuma")), "0.00") & " lei ar duce fondul pe minus.", False
            Exit Function
        End If
    End If
    FaCheck = True
End Function

Private Sub FaWrite(ByVal rr As Long)
    Dim ws As Worksheet, d As Date, mo As Date, fid As Long
    Set ws = DbWb.Worksheets(SH_FA)
    ParseMon Ctl("cboFaLuna").Text, mo
    fid = FzIdOf(Ctl("cboFaFz").Text, True)
    If rr = 0 Then
        rr = LastRow(ws) + 1
        ws.Cells(rr, 1).Value = NewId(ws)
    End If
    ws.Cells(rr, 2).Value = SelAsId()
    ws.Cells(rr, 3).NumberFormat = "mm.yyyy"
    ws.Cells(rr, 3).Value = mo
    If fid > 0 Then ws.Cells(rr, 4).Value = fid Else ws.Cells(rr, 4).ClearContents
    ws.Cells(rr, 5).NumberFormat = "@"
    ws.Cells(rr, 5).Value = Gt("txtFaNr")
    If ParseDt(Gt("txtFaData"), d) Then
        ws.Cells(rr, 6).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rr, 6).Value = d
    Else
        ws.Cells(rr, 6).ClearContents
    End If
    If ParseDt(Gt("txtFaScad"), d) Then
        ws.Cells(rr, 7).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rr, 7).Value = d
    Else
        ws.Cells(rr, 7).ClearContents
    End If
    ws.Cells(rr, 8).Value = Trim$(Ctl("cboFaCat").Text)
    ws.Cells(rr, 9).NumberFormat = "0.00"
    ws.Cells(rr, 9).Value = ToD(Gt("txtFaSuma"))
    If Ctl("cboFaMod").ListIndex <= 0 Then
        ws.Cells(rr, 10).ClearContents
    Else
        ws.Cells(rr, 10).Value = Ctl("cboFaMod").Text
    End If
    ws.Cells(rr, 11).Value = Gt("txtFaObs")
End Sub

Private Sub btnFaAdd_Click()
    If Not FaCheck(0) Then Exit Sub
    FaWrite 0
    RefreshFa
    FaClearForm
    FaMsg "Factura adaugata. Poti introduce urmatoarea.", True
    FocusC "txtFaNr"
End Sub

Private Sub btnFaUpd_Click()
    If curFa = 0 Then
        FaMsg "Selecteaza mai intai o factura din lista.", False
        Exit Sub
    End If
    If Not FaCheck(curFa) Then Exit Sub
    FaWrite curFa
    If CellS(DbWb.Worksheets(SH_FA), curFa, 12) <> "" Then
        DbWb.Worksheets(SH_FA).Cells(curFa, 12).ClearContents
        RefreshFa
        FaClearForm
        FaMsg "Factura modificata si readusa in centralizator: regenereaza lista cu '4. Repartizeaza luna'.", True
        Exit Sub
    End If
    RefreshFa
    FaClearForm
    FaMsg "Factura modificata.", True
End Sub

Private Sub DelPaymentsOf(ByVal fid As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_PL)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 2) = fid Then ws.Rows(r).Delete
    Next r
End Sub

Private Sub btnFaDel_Click()
    Dim ws As Worksheet, fid As String
    If curFa = 0 Then
        FaMsg "Selecteaza mai intai o factura din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi factura selectata (si platile ei)?", vbYesNo + vbQuestion, "Stergere factura") = vbNo Then Exit Sub
    Set ws = DbWb.Worksheets(SH_FA)
    fid = CellS(ws, curFa, 1)
    DelPaymentsOf fid
    ws.Rows(curFa).Delete
    RefreshFa
    FaClearForm
    FaMsg "Factura stearsa.", True
End Sub

Private Sub FaDelAssoc(ByVal aid As Long)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_FA)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 2) = CStr(aid) Then
            DelPaymentsOf CellS(ws, r, 1)
            ws.Rows(r).Delete
        End If
    Next r
    DelRowsOf SH_RP, aid
End Sub

' ---------------- plati ----------------

Private Sub PlMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblPlMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblPlMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblPlMsg").Caption = t
End Sub

Private Function PlSold(ByRef paidOut As Double) As Double
    Dim ws As Worksheet, pv As Variant, np As Long, r As Long, s As Double, fid As String
    fid = CellS(DbWb.Worksheets(SH_FA), curFa, 1)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    For r = 2 To np
        If VS(pv, r, 2) = fid Then s = s + VD(pv, r, 4)
    Next r
    paidOut = s
    PlSold = CellD(DbWb.Worksheets(SH_FA), curFa, 9) - s
End Function

Private Sub RefreshPl()
    Dim old As Boolean, ws As Worksheet, pv As Variant, np As Long, r As Long, m As Long, fid As String, d As Date
    Dim arr() As String, aid As Long, wi As Worksheet, i As Long, fn As Collection, paid As Double, sold As Double
    old = busy
    busy = True
    aid = SelAsId()
    If curFa = 0 Then
        Ctl("lblPlTitle").Caption = "Corectarea platilor facturii"
        Ctl("lblPlSold").Caption = "Alege factura din lista de mai jos."
        Ctl("lblPlSold").ForeColor = RGB(0, 0, 160)
        Ctl("lstPl").Clear
        ReDim plRw(0 To 0)
        curPl = 0
        SetT "txtPlSuma", ""
        SetT "txtPlDoc", ""
        SetT "txtPlObs", ""
        PlMsg "", True
        busy = old
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FA)
    fid = CellS(ws, curFa, 1)
    Set fn = FzNames()
    Ctl("lblPlTitle").Caption = "Plati - " & FzNm(fn, CellS(ws, curFa, 4)) & " - factura " & CellS(ws, curFa, 5) & " - " & CellS(ws, curFa, 8)
    sold = PlSold(paid)
    Ctl("lblPlSold").Caption = "Suma facturii: " & Format$(CellD(ws, curFa, 9), "0.00") & " lei   |   Achitat: " & _
        Format$(paid, "0.00") & "   |   Sold de plata: " & Format$(sold, "0.00")
    Ctl("lblPlSold").ForeColor = IIf(sold > 0.005, RGB(190, 0, 0), RGB(0, 120, 0))
    Ctl("cboPlSursa").Clear
    Ctl("cboPlSursa").AddItem "Casa"
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) Then Ctl("cboPlSursa").AddItem "Banca " & CellS(wi, r, 3) & " " & CellS(wi, r, 2)
    Next r
    Ctl("cboPlSursa").ListIndex = 0
    Ctl("lstPl").Clear
    ReDim plRw(0 To 0)
    curPl = 0
    SetT "txtPlData", Format$(Date, "dd.mm.yyyy")
    SetT "txtPlSuma", ""
    SetT "txtPlDoc", ""
    SetT "txtPlObs", ""
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    For r = 2 To np
        If VS(pv, r, 2) = fid Then m = m + 1
    Next r
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 3)
        ReDim plRw(0 To m - 1)
        i = 0
        For r = 2 To np
            If VS(pv, r, 2) = fid Then
                plRw(i) = r
                If VDt(pv, r, 3, d) Then arr(i, 0) = Format$(d, "dd.mm.yyyy")
                arr(i, 1) = Format$(VD(pv, r, 4), "0.00")
                arr(i, 2) = VS(pv, r, 5)
                arr(i, 3) = VS(pv, r, 6)
                i = i + 1
            End If
        Next r
        Ctl("lstPl").List = arr
    End If
    PlMsg "", True
    busy = old
End Sub

Private Sub btnPlClose_Click()
    AcctNav 7
End Sub

Private Sub lstPl_Click()
    Dim i As Long, r As Long, ws As Worksheet, d As Date
    If busy Then Exit Sub
    i = Ctl("lstPl").ListIndex
    If i < 0 Then Exit Sub
    r = plRw(i)
    Set ws = DbWb.Worksheets(SH_PL)
    curPl = r
    busy = True
    If CellDt(ws, r, 3, d) Then SetT "txtPlData", Format$(d, "dd.mm.yyyy") Else SetT "txtPlData", ""
    SetT "txtPlSuma", CellS(ws, r, 4)
    Ctl("cboPlSursa").Text = CellS(ws, r, 5)
    SetT "txtPlDoc", CellS(ws, r, 6)
    SetT "txtPlObs", CellS(ws, r, 7)
    busy = False
    PlMsg "", True
End Sub

Private Function PlCheck(ByVal exceptRow As Long) As Boolean
    Dim d As Date, sold As Double, paid As Double, cur As Double, ws As Worksheet, plCash As Boolean, plAv As Double
    If Not ParseDt(Gt("txtPlData"), d) Then
        PlMsg "Data platii este invalida (zz.ll.aaaa).", False
        Exit Function
    End If
    If Gt("txtPlSuma") = "" Or Not IsNum(Gt("txtPlSuma")) Then
        PlMsg "Introdu suma platii (numar pozitiv).", False
        Exit Function
    End If
    If ToD(Gt("txtPlSuma")) <= 0 Then
        PlMsg "Suma platii trebuie sa fie pozitiva.", False
        Exit Function
    End If
    sold = PlSold(paid)
    If exceptRow > 0 Then
        Set ws = DbWb.Worksheets(SH_PL)
        cur = CellD(ws, exceptRow, 4)
        sold = sold + cur
    End If
    If ToD(Gt("txtPlSuma")) > sold + 0.005 Then
        PlMsg "Suma depaseste soldul facturii (" & Format$(sold, "0.00") & " lei).", False
        Exit Function
    End If
    plCash = (Norm(Trim$(Ctl("cboPlSursa").Text)) = "casa")
    plAv = FpAvail(SelAsId(), d, plCash)
    If exceptRow > 0 Then
        If (Norm(CellS(DbWb.Worksheets(SH_PL), exceptRow, 5)) = "casa") = plCash Then plAv = plAv + CellD(DbWb.Worksheets(SH_PL), exceptRow, 4)
    End If
    If ToD(Gt("txtPlSuma")) > plAv + 0.005 Then
        PlMsg "Fonduri insuficiente in " & IIf(plCash, "casa", "banca") & ": disponibil " & Format$(plAv, "0.00") & " lei.", False
        Exit Function
    End If
    PlCheck = True
End Function

Private Sub PlWrite(ByVal rr As Long)
    Dim ws As Worksheet, d As Date
    Set ws = DbWb.Worksheets(SH_PL)
    If rr = 0 Then
        rr = LastRow(ws) + 1
        ws.Cells(rr, 1).Value = NewId(ws)
    End If
    ParseDt Gt("txtPlData"), d
    ws.Cells(rr, 2).Value = CLng(CellD(DbWb.Worksheets(SH_FA), curFa, 1))
    ws.Cells(rr, 3).NumberFormat = "dd.mm.yyyy"
    ws.Cells(rr, 3).Value = d
    ws.Cells(rr, 4).NumberFormat = "0.00"
    ws.Cells(rr, 4).Value = ToD(Gt("txtPlSuma"))
    ws.Cells(rr, 5).Value = Trim$(Ctl("cboPlSursa").Text)
    ws.Cells(rr, 6).NumberFormat = "@"
    ws.Cells(rr, 6).Value = Gt("txtPlDoc")
    ws.Cells(rr, 7).Value = Gt("txtPlObs")
End Sub

Private Sub btnPlAdd_Click()
    If curFa = 0 Then
        PlMsg "Alege mai intai factura din lista.", False
        Exit Sub
    End If
    If Not PlCheck(0) Then Exit Sub
    PlWrite 0
    RefreshPl
    PlFactFill
    AutoReg
    PlMsg "Plata inregistrata.", True
End Sub

Private Sub btnPlUpd_Click()
    If curPl = 0 Then
        PlMsg "Selecteaza mai intai o plata din lista.", False
        Exit Sub
    End If
    If Not PlCheck(curPl) Then Exit Sub
    PlWrite curPl
    RefreshPl
    PlFactFill
    AutoReg
    PlMsg "Plata modificata.", True
End Sub

Private Sub btnPlDel_Click()
    If curPl = 0 Then
        PlMsg "Selecteaza mai intai o plata din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi plata selectata?", vbYesNo + vbQuestion, "Stergere plata") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_PL).Rows(curPl).Delete
    RefreshPl
    PlFactFill
    AutoReg
    PlMsg "Plata stearsa.", True
End Sub

Private Sub btnPlTot_Click()
    Dim paid As Double, sold As Double
    If curFa = 0 Then
        PlMsg "Alege mai intai factura din lista.", False
        Exit Sub
    End If
    sold = PlSold(paid)
    If sold <= 0.005 Then
        PlMsg "Factura este deja achitata integral.", True
        Exit Sub
    End If
    SetT "txtPlSuma", Format$(sold, "0.00")
End Sub

' ---------------- furnizori ----------------

Private Sub FzMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblFzMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblFzMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblFzMsg").Caption = t
End Sub

Private Sub RefreshFz()
    Dim old As Boolean, zv As Variant, nz As Long, fv As Variant, nf As Long, pv As Variant, np As Long
    Dim r As Long, k As Long, aid As Long, paid() As Double, cnt() As Long, sd() As Double, idx As Collection
    Dim arr() As String, m As Long
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lstFz").Clear
    curFz = 0
    ReDim fzRw(0 To 0)
    SetT "txtFzNume", ""
    SetT "txtFzCui", ""
    SetT "txtFzTel", ""
    SetT "txtFzIban", ""
    SetT "txtFzBanca", ""
    SetT "txtFzEmail", ""
    SetT "txtFzObs", ""
    SetT "txtFzAdr", ""
    SetT "txtFzStare", ""
    SetT "txtFzStareD", ""
    fzAnafD = 0
    Ctl("cboFzCat").Clear
    Dim cats As Variant, i As Long
    cats = CatList()
    For i = 0 To UBound(cats)
        Ctl("cboFzCat").AddItem cats(i)
    Next i
    Ctl("cboFzCat").Text = ""
    nz = LoadBlk(DbWb.Worksheets(SH_FZ), zv, 13)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    ReDim cnt(0 To nz)
    ReDim sd(0 To nz)
    Set idx = New Collection
    For r = 2 To nz
        idx.Add r, "k" & VS(zv, r, 1)
    Next r
    On Error Resume Next
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            k = 0
            k = idx("k" & VS(fv, r, 4))
            If k > 0 Then
                cnt(k) = cnt(k) + 1
                sd(k) = sd(k) + VD(fv, r, 9) - paid(r)
            End If
        End If
    Next r
    On Error GoTo 0
    If nz >= 2 Then
        ReDim arr(0 To nz - 2, 0 To 4)
        ReDim fzRw(0 To nz - 2)
        For r = 2 To nz
            fzRw(r - 2) = r
            arr(r - 2, 0) = VS(zv, r, 2)
            arr(r - 2, 1) = VS(zv, r, 3)
            arr(r - 2, 2) = VS(zv, r, 11)
            arr(r - 2, 3) = CStr(cnt(r))
            arr(r - 2, 4) = Format$(sd(r), "0.00")
        Next r
        Ctl("lstFz").List = arr
    End If
    FzMsg "", True
    busy = old
End Sub

Private Sub btnFzClose_Click()
    AcctNav 2
End Sub

Private Sub lstFz_Click()
    Dim i As Long, r As Long, ws As Worksheet
    If busy Then Exit Sub
    i = Ctl("lstFz").ListIndex
    If i < 0 Then Exit Sub
    r = fzRw(i)
    Set ws = DbWb.Worksheets(SH_FZ)
    curFz = r
    busy = True
    SetT "txtFzNume", CellS(ws, r, 2)
    SetT "txtFzCui", CellS(ws, r, 3)
    SetT "txtFzIban", CellS(ws, r, 4)
    SetT "txtFzBanca", CellS(ws, r, 5)
    SetT "txtFzTel", CellS(ws, r, 6)
    SetT "txtFzEmail", CellS(ws, r, 7)
    Ctl("cboFzCat").Text = CellS(ws, r, 8)
    SetT "txtFzObs", CellS(ws, r, 9)
    SetT "txtFzAdr", CellS(ws, r, 10)
    SetT "txtFzStare", CellS(ws, r, 11)
    SetT "txtFzStareD", CellS(ws, r, 12)
    fzAnafD = 0
    If IsDate(ws.Cells(r, 13).Value) Then fzAnafD = CDate(ws.Cells(r, 13).Value)
    busy = False
    FzMsg "", True
End Sub

Private Function FzCheck(ByVal exceptRow As Long) As Boolean
    Dim ws As Worksheet, v As Variant, n As Long, r As Long
    If Gt("txtFzNume") = "" Then
        FzMsg "Scrie denumirea furnizorului.", False
        Exit Function
    End If
    If Gt("txtFzCui") <> "" Then
        If Not CuiOk(Gt("txtFzCui")) Then
            FzMsg "Atentie: CUI-ul pare invalid (cifra de control). Verifica-l.", False
            If MsgBox("CUI-ul pare invalid. Il salvezi oricum?", vbYesNo + vbQuestion, "CUI") = vbNo Then Exit Function
        End If
    End If
    If Gt("txtFzIban") <> "" Then
        If Not IbanOk(Gt("txtFzIban")) Then
            If MsgBox("IBAN-ul pare invalid. Il salvezi oricum?", vbYesNo + vbQuestion, "IBAN") = vbNo Then Exit Function
        End If
    End If
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 9)
    For r = 2 To n
        If r <> exceptRow And Norm(VS(v, r, 2)) = Norm(Gt("txtFzNume")) Then
            FzMsg "Exista deja un furnizor cu aceasta denumire.", False
            Exit Function
        End If
    Next r
    FzCheck = True
End Function

Private Sub FzWrite(ByVal rr As Long)
    Dim ws As Worksheet, ib As String
    Set ws = DbWb.Worksheets(SH_FZ)
    If rr = 0 Then
        rr = LastRow(ws) + 1
        ws.Cells(rr, 1).Value = NewId(ws)
    End If
    ws.Cells(rr, 2).Value = Gt("txtFzNume")
    ws.Cells(rr, 3).NumberFormat = "@"
    ws.Cells(rr, 3).Value = Gt("txtFzCui")
    ib = UCase$(Replace(Gt("txtFzIban"), " ", ""))
    ws.Cells(rr, 4).Value = ib
    If Gt("txtFzBanca") <> "" Then
        ws.Cells(rr, 5).Value = Gt("txtFzBanca")
    ElseIf ib <> "" Then
        ws.Cells(rr, 5).Value = BancaOf(ib)
    End If
    ws.Cells(rr, 6).NumberFormat = "@"
    ws.Cells(rr, 6).Value = Gt("txtFzTel")
    ws.Cells(rr, 7).Value = Gt("txtFzEmail")
    ws.Cells(rr, 8).Value = Trim$(Ctl("cboFzCat").Text)
    ws.Cells(rr, 9).Value = Gt("txtFzObs")
    ws.Cells(rr, 10).Value = Gt("txtFzAdr")
    ws.Cells(rr, 11).Value = Gt("txtFzStare")
    ws.Cells(rr, 12).Value = Gt("txtFzStareD")
    If fzAnafD <> 0 Then
        ws.Cells(rr, 13).Value = fzAnafD
        ws.Cells(rr, 13).NumberFormat = "dd.mm.yyyy"
    End If
End Sub

Private Sub btnFzAdd_Click()
    If Not FzCheck(0) Then Exit Sub
    FzWrite 0
    RefreshFz
    FzMsg "Furnizor adaugat.", True
End Sub

Private Sub btnFzUpd_Click()
    If curFz = 0 Then
        FzMsg "Selecteaza mai intai un furnizor din lista.", False
        Exit Sub
    End If
    If Not FzCheck(curFz) Then Exit Sub
    FzWrite curFz
    RefreshFz
    FzMsg "Furnizor modificat.", True
End Sub

Private Sub btnFzDel_Click()
    Dim fid As String, fv As Variant, nf As Long, r As Long
    If curFz = 0 Then
        FzMsg "Selecteaza mai intai un furnizor din lista.", False
        Exit Sub
    End If
    fid = CellS(DbWb.Worksheets(SH_FZ), curFz, 1)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 4) = fid Then
            FzMsg "Furnizorul are facturi inregistrate si nu poate fi sters.", False
            Exit Sub
        End If
    Next r
    If MsgBox("Stergi furnizorul selectat?", vbYesNo + vbQuestion, "Stergere furnizor") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_FZ).Rows(curFz).Delete
    RefreshFz
    FzMsg "Furnizor sters.", True
End Sub

Private Sub btnFzRap_Click()
    Dim aid As Long, fv As Variant, nf As Long, pv As Variant, np As Long, fn As Collection, paid() As Double
    Dim r As Long, m As Long, i As Long, j As Long, keys() As String, rws() As Long, tk As String, tr As Long
    Dim wr As Worksheet, prev As Object, d As Date, rw As Long, cur As String, sT As Double, aT As Double
    Dim gT As Double, gA As Double, nm As String
    aid = SelAsId()
    If aid = 0 Then
        FzMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    ReDim keys(0 To IIf(nf > 1, nf, 1))
    ReDim rws(0 To IIf(nf > 1, nf, 1))
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            nm = FzNm(fn, VS(fv, r, 4))
            If nm = "" Then nm = "(fara furnizor)"
            keys(m) = Norm(nm) & "|"
            If VDt(fv, r, 6, d) Then keys(m) = keys(m) & Format$(d, "yyyymmdd") Else keys(m) = keys(m) & "00000000"
            keys(m) = keys(m) & "|" & Format$(r, "000000")
            rws(m) = r
            m = m + 1
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    If Not SheetExists("RAPORT_FURNIZORI") Then
        Set wr = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wr.Name = "RAPORT_FURNIZORI"
    Else
        Set wr = DbWb.Worksheets("RAPORT_FURNIZORI")
    End If
    wr.Cells.Clear
    wr.Cells(1, 1).Value = "REGISTRU FURNIZORI - FACTURI SI PLATI - " & CellS(WsA(), AsRowOf(aid), 2)
    wr.Cells(1, 1).Font.Bold = True
    wr.Cells(1, 1).Font.Size = 14
    wr.Cells(2, 1).Value = "Generat la " & Format$(Date, "dd.mm.yyyy")
    wr.Range("A4:I4").Value = Array("Furnizor", "Nr. factura", "Data factura", "Luna", "Categorie", "Suma (lei)", "Achitat (lei)", "Sold (lei)", "Status")
    wr.Range("A4:I4").Font.Bold = True
    wr.Range("A4:I4").Interior.Color = RGB(31, 78, 121)
    wr.Range("A4:I4").Font.Color = RGB(255, 255, 255)
    wr.Range("B5:B" & (m * 2 + 10)).NumberFormat = "@"
    rw = 5
    cur = ""
    For i = 0 To m - 1
        r = rws(i)
        nm = FzNm(fn, VS(fv, r, 4))
        If nm = "" Then nm = "(fara furnizor)"
        If cur <> "" And Norm(nm) <> cur Then
            wr.Cells(rw, 1).Value = "Total " & sNameShown(wr, rw)
            wr.Cells(rw, 6).Value = sT
            wr.Cells(rw, 7).Value = aT
            wr.Cells(rw, 8).Value = sT - aT
            wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Font.Bold = True
            wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Interior.Color = RGB(221, 235, 247)
            rw = rw + 1
            sT = 0
            aT = 0
        End If
        cur = Norm(nm)
        wr.Cells(rw, 1).Value = nm
        wr.Cells(rw, 2).Value = VS(fv, r, 5)
        If VDt(fv, r, 6, d) Then wr.Cells(rw, 3).Value = Format$(d, "dd.mm.yyyy")
        If VDt(fv, r, 3, d) Then wr.Cells(rw, 4).Value = Format$(d, "mm.yyyy")
        wr.Cells(rw, 5).Value = VS(fv, r, 8)
        wr.Cells(rw, 6).Value = VD(fv, r, 9)
        wr.Cells(rw, 7).Value = paid(r)
        wr.Cells(rw, 8).Value = VD(fv, r, 9) - paid(r)
        If VD(fv, r, 9) - paid(r) <= 0.005 Then
            wr.Cells(rw, 9).Value = "Achitata"
        ElseIf paid(r) > 0.005 Then
            wr.Cells(rw, 9).Value = "Achitata partial"
            wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Interior.Color = RGB(255, 235, 156)
        Else
            wr.Cells(rw, 9).Value = "Neachitata"
            wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Interior.Color = RGB(255, 199, 206)
        End If
        sT = sT + VD(fv, r, 9)
        aT = aT + paid(r)
        gT = gT + VD(fv, r, 9)
        gA = gA + paid(r)
        wr.Cells(rw, 10).Value = nm
        rw = rw + 1
    Next i
    If m > 0 Then
        wr.Cells(rw, 1).Value = "Total " & wr.Cells(rw - 1, 10).Value
        wr.Cells(rw, 6).Value = sT
        wr.Cells(rw, 7).Value = aT
        wr.Cells(rw, 8).Value = sT - aT
        wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Font.Bold = True
        wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Interior.Color = RGB(221, 235, 247)
        rw = rw + 1
        wr.Cells(rw, 1).Value = "TOTAL GENERAL"
        wr.Cells(rw, 6).Value = gT
        wr.Cells(rw, 7).Value = gA
        wr.Cells(rw, 8).Value = gT - gA
        wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Font.Bold = True
        wr.Range(wr.Cells(5, 10), wr.Cells(rw, 10)).ClearContents
        wr.Range("A4:I" & rw).Borders.LineStyle = 1
        wr.Range("F5:H" & rw).NumberFormat = "0.00"
    End If
    rw = rw + 3
    wr.Cells(rw - 1, 1).Value = "PLATI EFECTUATE"
    wr.Cells(rw - 1, 1).Font.Bold = True
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 6)).Value = Array("Data platii", "Furnizor", "Factura", "Suma (lei)", "Sursa", "Document")
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 6)).Font.Bold = True
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 6)).Interior.Color = RGB(31, 78, 121)
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 6)).Font.Color = RGB(255, 255, 255)
    Dim pr0 As Long, fk As Collection, fr As Long, pdt As Date
    pr0 = rw + 1
    Set fk = New Collection
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then fk.Add r, "k" & VS(fv, r, 1)
    Next r
    rw = pr0
    On Error Resume Next
    For r = 2 To np
        fr = 0
        fr = fk("k" & VS(pv, r, 2))
        If fr > 0 Then
            If VDt(pv, r, 3, pdt) Then wr.Cells(rw, 1).Value = Format$(pdt, "dd.mm.yyyy")
            wr.Cells(rw, 2).Value = FzNm(fn, VS(fv, fr, 4))
            wr.Cells(rw, 3).NumberFormat = "@"
            wr.Cells(rw, 3).Value = VS(fv, fr, 5)
            wr.Cells(rw, 4).Value = VD(pv, r, 4)
            wr.Cells(rw, 5).Value = VS(pv, r, 5)
            wr.Cells(rw, 6).NumberFormat = "@"
            wr.Cells(rw, 6).Value = VS(pv, r, 6)
            rw = rw + 1
        End If
    Next r
    On Error GoTo eh
    If rw > pr0 Then
        wr.Range(wr.Cells(pr0 - 1, 1), wr.Cells(rw - 1, 6)).Borders.LineStyle = 1
        wr.Range(wr.Cells(pr0, 4), wr.Cells(rw - 1, 4)).NumberFormat = "0.00"
    End If
    wr.Columns(1).ColumnWidth = 34
    wr.Columns(2).ColumnWidth = 24
    wr.Columns(3).ColumnWidth = 14
    wr.Columns(4).ColumnWidth = 12
    wr.Columns(5).ColumnWidth = 30
    wr.Columns(6).ColumnWidth = 18
    wr.Columns(7).ColumnWidth = 14
    wr.Columns(8).ColumnWidth = 14
    wr.Columns(9).ColumnWidth = 18
    wr.Columns(10).ColumnWidth = 2
    DbWb.Activate: prev.Activate
    FastOff
    FzMsg "Raport generat in foaia RAPORT_FURNIZORI" & PrTail(PrintDirect(wr)) & ".", True
    Exit Sub
eh:
    FastReset
    FzMsg "Eroare la raport: " & Err.Description, False
End Sub

Private Function sNameShown(ByVal wr As Worksheet, ByVal rw As Long) As String
    sNameShown = wr.Cells(rw - 1, 10).Value
End Function

' ============================================================
'  Contabilitate > Facturi neachitate: plata facturilor selectate + fisa furnizor
' ============================================================

Private Function SubFrame(ByVal host As Object, ByVal nm As String, ByVal t As Single, ByVal h As Single) As Object
    Dim f As Object
    Set f = host.Controls.Add("Forms.Frame.1", nm, True)
    f.Left = 2
    f.Top = t
    f.Width = 830
    f.Height = h
    f.Caption = ""
    f.BackColor = &H8000000F
    f.SpecialEffect = 0
    f.BorderStyle = 0
    reg.Add f, nm
    Set SubFrame = f
End Function

Private Sub BuildFp(ByVal pg As Object)
    Dim c As Object
    Set frFp = FrameOver(pg, "frFp")
    Set c = MkLbl(frFp, "lblFpTitle", "Facturi / Bon fiscal: neachitate, plati, fisa furnizor", 10, 6, 440, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(frFp, "lblFpBal", "", 456, 8, 370, 14)
    c.Font.Bold = True
    c.TextAlign = 3
    MkLbl frFp, "lbFp1", "Furnizor", 10, 26, 200, 12
    Set cboFpFz = MkCbo(frFp, "cboFpFz", 10, 38, 240, 18, False)
    Set chkFpAll = MkChk(frFp, "chkFpAll", "Arata si facturile achitate", 262, 40, 190, 14)
    Set btnFpMode = MkBtn(frFp, "btnFpMode", "Fisa furnizor (facturi, plati, sold) >>", 462, 34, 230, 24)
    Set btnFpClose = MkBtn(frFp, "btnFpClose", "<< Inapoi la incasari", 698, 34, 128, 24)
    Set c = MkLbl(frFp, "lblFpTot", "", 10, 62, 816, 14)
    c.Font.Bold = True
    Set fraFpA = SubFrame(frFp, "fraFpA", 80, 330)
    Set fraFpB = SubFrame(frFp, "fraFpB", 80, 330)
    ' --- panou A: facturi neachitate + plata ---
    ColHead fraFpA, "hFp", 0, 6, "Furnizor", 170
    ColHead fraFpA, "hFp", 0, 186, "Nr. factura", 84
    ColHead fraFpA, "hFp", 0, 276, "Data", 64
    ColHead fraFpA, "hFp", 0, 346, "Scadenta", 64
    ColHead fraFpA, "hFp", 0, 416, "Suma", 74
    ColHead fraFpA, "hFp", 0, 496, "Achitat", 74
    ColHead fraFpA, "hFp", 0, 576, "Sold", 74
    ColHead fraFpA, "hFp", 0, 656, "Stare", 150
    Set lstFp = fraFpA.Controls.Add("Forms.ListBox.1", "lstFp", True)
    lstFp.Left = 6
    lstFp.Top = 14
    lstFp.Width = 816
    lstFp.Height = 168
    lstFp.ColumnCount = 8
    lstFp.ColumnWidths = "180;90;70;70;80;80;80;166"
    lstFp.ListStyle = 1
    lstFp.MultiSelect = 1
    reg.Add lstFp, "lstFp"
    MkLbl fraFpA, "lbFp2", "Data platii (zz.ll.aaaa)", 6, 190, 100, 12
    MkTxt fraFpA, "txtFpData", 6, 202, 100, 18
    MkLbl fraFpA, "lbFp3", "Suma de achitat (gol = tot soldul)", 112, 190, 150, 12
    MkTxt fraFpA, "txtFpSuma", 112, 202, 150, 18
    MkLbl fraFpA, "lbFp4", "Sursa (Casa sau cont bancar)", 268, 190, 200, 12
    MkCbo fraFpA, "cboFpSursa", 268, 202, 200, 18, False
    MkLbl fraFpA, "lbFp5", "Document (OP / chitanta nr.)", 474, 190, 150, 12
    MkTxt fraFpA, "txtFpDoc", 474, 202, 150, 18
    MkLbl fraFpA, "lbFp6", "Observatii", 630, 190, 190, 12
    MkTxt fraFpA, "txtFpObs", 630, 202, 190, 18
    Set btnFpAll = MkBtn(fraFpA, "btnFpAll", "Selecteaza toate", 6, 228, 110, 26)
    Set btnFpNone = MkBtn(fraFpA, "btnFpNone", "Deselecteaza", 120, 228, 100, 26)
    Set btnFpDue = MkBtn(fraFpA, "btnFpDue", "Selecteaza scadentele", 224, 228, 140, 26)
    Set btnFpPay = MkBtn(fraFpA, "btnFpPay", "Pune plata pe facturile selectate", 372, 228, 250, 26)
    Set btnFpFix = MkBtn(fraFpA, "btnFpFix", "Corecteaza platile facturii >>", 628, 228, 194, 26)
    Set c = MkLbl(fraFpA, "lblFpSel", "", 6, 260, 816, 14)
    c.Font.Bold = True
    Set c = MkLbl(fraFpA, "lblFpMsg", "", 6, 278, 816, 40)
    c.ForeColor = RGB(160, 0, 0)
    ' --- panou B: fisa furnizor ---
    ColHead fraFpB, "hFq", 0, 6, "Data", 64
    ColHead fraFpB, "hFq", 0, 76, "Document", 104
    ColHead fraFpB, "hFq", 0, 186, "Explicatii", 244
    ColHead fraFpB, "hFq", 0, 436, "Facturat", 70
    ColHead fraFpB, "hFq", 0, 512, "Achitat", 70
    ColHead fraFpB, "hFq", 0, 588, "Sold curent", 70
    ColHead fraFpB, "hFq", 0, 664, "Stare factura", 150
    Set lstFpL = fraFpB.Controls.Add("Forms.ListBox.1", "lstFpL", True)
    lstFpL.Left = 6
    lstFpL.Top = 14
    lstFpL.Width = 816
    lstFpL.Height = 220
    lstFpL.ColumnCount = 7
    lstFpL.ColumnWidths = "70;110;250;76;76;76;156"
    reg.Add lstFpL, "lstFpL"
    Set c = MkLbl(fraFpB, "lblFpLSum", "", 6, 240, 816, 14)
    c.Font.Bold = True
    Set btnFpDelPl = MkBtn(fraFpB, "btnFpDelPl", "Sterge plata selectata", 6, 262, 190, 24)
    Set btnFpFisa = MkBtn(fraFpB, "btnFpFisa", "Fisa furnizorului (tiparire) >>", 202, 262, 220, 24)
    Set btnFpFisaAll = MkBtn(fraFpB, "btnFpFisaAll", "Fisele tuturor furnizorilor >>", 428, 262, 220, 24)
    Set c = MkLbl(fraFpB, "lblFpMsg2", "", 6, 292, 816, 36)
    c.ForeColor = RGB(160, 0, 0)
    fraFpB.Visible = False
    frFp.Visible = False
End Sub

Private Sub FpMsg(ByVal t As String, ByVal ok As Boolean)
    Dim col As Long
    If ok Then col = RGB(0, 120, 0) Else col = RGB(160, 0, 0)
    Ctl("lblFpMsg").ForeColor = col
    Ctl("lblFpMsg").Caption = t
    Ctl("lblFpMsg2").ForeColor = col
    Ctl("lblFpMsg2").Caption = t
End Sub

Private Function FpSupName(ByVal fn As Collection, ByVal id As String) As String
    FpSupName = FzNm(fn, id)
    If FpSupName = "" Then FpSupName = "(fara furnizor)"
End Function

Private Function FpSupList(ByVal aid As Long, ByRef fv As Variant, ByVal nf As Long, ByVal fn As Collection, ByRef ids() As String) As Long
    Dim seen As Collection, r As Long, m As Long, k() As String, i As Long, j As Long
    Dim tk As String, ti As String, id As String, dup As Boolean
    Set seen = New Collection
    ReDim ids(0 To nf + 1)
    ReDim k(0 To nf + 1)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            id = VS(fv, r, 4)
            dup = False
            On Error Resume Next
            seen.Add id, "k" & id
            If Err.Number <> 0 Then dup = True
            Err.Clear
            On Error GoTo 0
            If Not dup Then
                m = m + 1
                ids(m) = id
                k(m) = Norm(FpSupName(fn, id))
            End If
        End If
    Next r
    For i = 2 To m
        tk = k(i)
        ti = ids(i)
        j = i - 1
        Do While j >= 1
            If k(j) <= tk Then Exit Do
            k(j + 1) = k(j)
            ids(j + 1) = ids(j)
            j = j - 1
        Loop
        k(j + 1) = tk
        ids(j + 1) = ti
    Next i
    FpSupList = m
End Function

Private Function FpSelFid(ByRef isAll As Boolean) As String
    Dim t As String
    t = Ctl("cboFpFz").Text
    isAll = (Ctl("cboFpFz").ListIndex <= 0)
    If isAll Then Exit Function
    If t = "(fara furnizor)" Then Exit Function
    FpSelFid = CStr(FzIdOf(t, False))
End Function

Private Function FpStare(ByVal so As Double, ByVal pd As Double, ByVal sc As Date) As String
    If so <= 0.005 Then
        FpStare = "Achitata"
    ElseIf sc <> 0 And sc < Date Then
        FpStare = "Scadenta depasita " & CStr(CLng(Date - sc)) & " zile"
        If pd > 0.005 Then FpStare = FpStare & " (partial)"
    ElseIf pd > 0.005 Then
        FpStare = "Achitata partial"
    Else
        FpStare = "Neachitata"
    End If
End Function

Private Sub FpFillFz(ByVal aid As Long)
    Dim old As Boolean, fv As Variant, nf As Long, fn As Collection, ids() As String, n As Long, i As Long, keep As String
    old = busy
    busy = True
    keep = Ctl("cboFpFz").Text
    Ctl("cboFpFz").Clear
    Ctl("cboFpFz").AddItem "(Toti furnizorii)"
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set fn = FzNames()
    n = FpSupList(aid, fv, nf, fn, ids)
    For i = 1 To n
        Ctl("cboFpFz").AddItem FpSupName(fn, ids(i))
    Next i
    Ctl("cboFpFz").ListIndex = 0
    For i = 0 To Ctl("cboFpFz").ListCount - 1
        If Ctl("cboFpFz").List(i) = keep Then Ctl("cboFpFz").ListIndex = i
    Next i
    busy = old
End Sub

Private Sub FpFillSursa(ByVal aid As Long)
    Dim wi As Worksheet, r As Long, old As Boolean
    old = busy
    busy = True
    Ctl("cboFpSursa").Clear
    Ctl("cboFpSursa").AddItem "Casa"
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) Then Ctl("cboFpSursa").AddItem "Banca " & CellS(wi, r, 3) & " " & CellS(wi, r, 2)
    Next r
    Ctl("cboFpSursa").ListIndex = 0
    busy = old
End Sub

Private Sub FpBal(ByVal aid As Long, ByVal asOf As Date, ByRef casa As Double, ByRef banca As Double)
    Dim cv As Variant, nc As Long, dv As Variant, nd As Long, pv As Variant, np As Long, fv As Variant, nf As Long
    Dim r As Long, dd As Date, fa As Collection, fr As Long, wi As Worksheet, ar As Long, isC As Boolean
    ar = AsRowOf(aid)
    casa = CellD(WsA(), ar, 21)
    banca = 0
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) Then banca = banca + CellD(wi, r, 5)
    Next r
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 18)
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 16) = "" Then
            If VDt(cv, r, 6, dd) Then
                If dd <= asOf Then
                    If Norm(VS(cv, r, 15)) = "numerar" Then casa = casa + VD(cv, r, 9) Else banca = banca + VD(cv, r, 9)
                End If
            End If
        End If
    Next r
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For r = 2 To nd
        If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" Then
            If VDt(dv, r, 7, dd) Then
                If dd <= asOf Then
                    isC = (VS(dv, r, 14) = "Numerar")
                    If VS(dv, r, 23) = "Depunere" Then
                        casa = casa - VD(dv, r, 10)
                        banca = banca + VD(dv, r, 10)
                    ElseIf VS(dv, r, 23) = "Ridicare" Then
                        casa = casa + VD(dv, r, 10)
                        banca = banca - VD(dv, r, 10)
                    ElseIf VS(dv, r, 3) = "Incasare" Then
                        If isC Then casa = casa + VD(dv, r, 10) Else banca = banca + VD(dv, r, 10)
                    ElseIf VS(dv, r, 13) = "" Then
                        If isC Then casa = casa - VD(dv, r, 10) Else banca = banca - VD(dv, r, 10)
                    End If
                End If
            End If
        End If
    Next r
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 And np >= 2 Then
        Set fa = New Collection
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then fa.Add r, "k" & VS(fv, r, 1)
        Next r
        On Error Resume Next
        For r = 2 To np
            fr = 0
            fr = fa("k" & VS(pv, r, 2))
            If fr > 0 Then
                If VDt(pv, r, 3, dd) Then
                    If dd <= asOf Then
                        If Norm(VS(pv, r, 5)) = "casa" Then casa = casa - VD(pv, r, 4) Else banca = banca - VD(pv, r, 4)
                    End If
                End If
            End If
        Next r
        On Error GoTo 0
    End If
    casa = Round(casa, 2)
    banca = Round(banca, 2)
End Sub

' disponibil pentru o plata la data d: minimul dintre soldul la acea data si soldul final (dupa toate miscarile)
Private Function FpAvail(ByVal aid As Long, ByVal d As Date, ByVal cash As Boolean) As Double
    Dim c1 As Double, b1 As Double, c2 As Double, b2 As Double
    FpBal aid, d, c1, b1
    FpBal aid, DateSerial(2099, 12, 31), c2, b2
    If cash Then
        FpAvail = c1
        If c2 < FpAvail Then FpAvail = c2
    Else
        FpAvail = b1
        If b2 < FpAvail Then FpAvail = b2
    End If
End Function

Private Sub FpShowBal(ByVal aid As Long)
    Dim c As Double, b As Double
    FpBal aid, Date, c, b
    Ctl("lblFpBal").Caption = "Disponibil azi:  Casa " & Format$(c, "0.00") & " lei   |   Banca " & Format$(b, "0.00") & " lei"
    If c < -0.005 Or b < -0.005 Then
        Ctl("lblFpBal").ForeColor = RGB(190, 0, 0)
    Else
        Ctl("lblFpBal").ForeColor = RGB(0, 100, 0)
    End If
End Sub

Private Sub FpLoad()
    Dim aid As Long, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double, fn As Collection
    Dim r As Long, m As Long, i As Long, j As Long, keys() As String, rws() As Long, tk As String, tr As Long
    Dim fsel As String, fil As Boolean, d As Date, sd As Date, so As Double, sc As Date, nm As String
    Dim sT As Double, nT As Long, dT As Double, old As Boolean, arr() As String, isAll As Boolean, showAll As Boolean
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lblFpTitle").Caption = "Facturi / Bon fiscal - " & CellS(WsA(), AsRowOf(aid), 2)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    fsel = FpSelFid(isAll)
    fil = Not isAll
    showAll = CBool(Ctl("chkFpAll").Value)
    ReDim keys(0 To nf + 1)
    ReDim rws(0 To nf + 1)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If (Not fil) Or VS(fv, r, 4) = fsel Then
                so = Round(VD(fv, r, 9) - paid(r), 2)
                If so > 0.005 Or showAll Then
                    nm = FpSupName(fn, VS(fv, r, 4))
                    sd = 0
                    VDt fv, r, 6, sd
                    keys(m) = Norm(nm) & "|" & Format$(sd, "yyyymmdd") & "|" & Format$(r, "000000")
                    rws(m) = r
                    m = m + 1
                End If
            End If
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    fpN = m
    ReDim fpRw(0 To IIf(m > 0, m - 1, 0))
    ReDim fpSo(0 To IIf(m > 0, m - 1, 0))
    ReDim fpFz(0 To IIf(m > 0, m - 1, 0))
    ReDim fpSc(0 To IIf(m > 0, m - 1, 0))
    Ctl("lstFp").Clear
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 7)
        For i = 0 To m - 1
            r = rws(i)
            fpRw(i) = r
            fpFz(i) = VS(fv, r, 4)
            so = Round(VD(fv, r, 9) - paid(r), 2)
            fpSo(i) = so
            arr(i, 0) = FpSupName(fn, VS(fv, r, 4))
            arr(i, 1) = VS(fv, r, 5)
            d = 0
            If VDt(fv, r, 6, d) Then arr(i, 2) = Format$(d, "dd.mm.yyyy")
            sc = 0
            If VDt(fv, r, 7, sc) Then arr(i, 3) = Format$(sc, "dd.mm.yyyy")
            fpSc(i) = sc
            arr(i, 4) = Format$(VD(fv, r, 9), "0.00")
            arr(i, 5) = Format$(paid(r), "0.00")
            arr(i, 6) = Format$(so, "0.00")
            arr(i, 7) = FpStare(so, paid(r), sc)
            If so > 0.005 Then
                sT = sT + so
                nT = nT + 1
                If sc <> 0 And sc < Date Then dT = dT + so
            End If
        Next i
        Ctl("lstFp").List = arr
    End If
    If nT = 0 Then
        Ctl("lblFpTot").ForeColor = RGB(0, 120, 0)
        Ctl("lblFpTot").Caption = "Nu exista facturi neachitate" & IIf(fil, " la furnizorul ales.", ".")
    Else
        Ctl("lblFpTot").ForeColor = RGB(190, 0, 0)
        Ctl("lblFpTot").Caption = "De platit: " & Format$(sT, "0.00") & " lei in " & CStr(nT) & " facturi   |   din care cu scadenta depasita: " & Format$(dT, "0.00") & " lei"
    End If
    busy = old
    FpShowBal aid
    FpSel
End Sub

Private Sub FpSel()
    Dim i As Long, n As Long, s As Double
    If Not fraFpA.Visible Then Exit Sub
    For i = 0 To fpN - 1
        If Ctl("lstFp").Selected(i) Then
            n = n + 1
            s = s + fpSo(i)
        End If
    Next i
    If n = 0 Then
        Ctl("lblFpSel").Caption = "Bifeaza (click) facturile pe care le platesti, apoi alege data, sursa si apasa 'Pune plata'."
        Ctl("lblFpSel").ForeColor = RGB(89, 89, 89)
    Else
        Ctl("lblFpSel").Caption = "Selectate: " & CStr(n) & " facturi   |   sold de achitat: " & Format$(s, "0.00") & " lei"
        Ctl("lblFpSel").ForeColor = RGB(31, 78, 121)
    End If
End Sub

Private Sub lstFp_Click()
    If busy Then Exit Sub
    FpSel
End Sub

Private Sub lstFp_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If busy Then Exit Sub
    FpSel
End Sub

Private Sub lstFp_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If busy Then Exit Sub
    FpSel
End Sub

Private Sub btnFpAll_Click()
    Dim i As Long
    For i = 0 To fpN - 1
        Ctl("lstFp").Selected(i) = (fpSo(i) > 0.005)
    Next i
    FpSel
End Sub

Private Sub btnFpNone_Click()
    Dim i As Long
    For i = 0 To fpN - 1
        Ctl("lstFp").Selected(i) = False
    Next i
    FpSel
End Sub

Private Sub btnFpDue_Click()
    Dim i As Long
    For i = 0 To fpN - 1
        Ctl("lstFp").Selected(i) = (fpSo(i) > 0.005 And fpSc(i) <> 0 And fpSc(i) < Date)
    Next i
    FpSel
End Sub

Private Sub FpShow()
    Dim aid As Long
    aid = SelAsId()
    fpMode = 0
    fraFpA.Visible = True
    fraFpB.Visible = False
    Ctl("chkFpAll").Visible = True
    Ctl("btnFpMode").Caption = "Fisa furnizor (facturi, plati, sold) >>"
    FpFillFz aid
    FpFillSursa aid
    SetT "txtFpData", Format$(Date, "dd.mm.yyyy")
    SetT "txtFpSuma", ""
    SetT "txtFpDoc", ""
    SetT "txtFpObs", ""
    FpMsg "", True
    FpLoad
    PageVis ncIn, False
    frFp.Visible = True
    frFp.ZOrder 0
End Sub

Private Sub FpView()
    Dim isAll As Boolean, fid As String
    fid = FpSelFid(isAll)
    If fpMode = 1 Then
        If isAll Then
            fpMode = 0
            fraFpB.Visible = False
            fraFpA.Visible = True
            Ctl("chkFpAll").Visible = True
            Ctl("btnFpMode").Caption = "Fisa furnizor (facturi, plati, sold) >>"
            FpLoad
        Else
            FpLedger
        End If
    Else
        FpLoad
    End If
End Sub

Private Sub cboFpFz_Change()
    If busy Then Exit Sub
    FpView
End Sub

Private Sub chkFpAll_Click()
    If busy Then Exit Sub
    If fpMode = 0 Then FpLoad
End Sub

Private Sub btnFpMode_Click()
    Dim isAll As Boolean, fid As String
    If fpMode = 0 Then
        fid = FpSelFid(isAll)
        If isAll Then
            FpMsg "Alege mai intai un furnizor din lista de sus, ca sa-i vezi fisa.", False
            Exit Sub
        End If
        fpMode = 1
        fraFpA.Visible = False
        fraFpB.Visible = True
        Ctl("chkFpAll").Visible = False
        Ctl("btnFpMode").Caption = "<< Inapoi la facturi neachitate"
        FpMsg "", True
        FpLedger
    Else
        fpMode = 0
        fraFpB.Visible = False
        fraFpA.Visible = True
        Ctl("chkFpAll").Visible = True
        Ctl("btnFpMode").Caption = "Fisa furnizor (facturi, plati, sold) >>"
        FpMsg "", True
        FpLoad
    End If
End Sub

Private Sub btnFpClose_Click()
    AcctHide
    acSub = 2
    RefreshIn
    RefreshSteps
End Sub

Private Sub btnFpPay_Click()
    Dim aid As Long, i As Long, k As Long, n As Long, tot As Double, d As Date, amt As Double, full As Boolean
    Dim ws As Worksheet, rr As Long, pay As Double, rest As Double, sel() As Long, multi As Boolean, src As String
    Dim fn As Collection, wf As Worksheet, nPl As Long, txt As String, av As Double
    aid = SelAsId()
    If aid = 0 Then
        FpMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtFpData"), d) Then
        FpMsg "Data platii este invalida (zz.ll.aaaa).", False
        Exit Sub
    End If
    src = Trim$(Ctl("cboFpSursa").Text)
    If src = "" Then
        FpMsg "Alege sursa platii (Casa sau cont bancar).", False
        Exit Sub
    End If
    ReDim sel(0 To IIf(fpN > 0, fpN - 1, 0))
    For i = 0 To fpN - 1
        If Ctl("lstFp").Selected(i) And fpSo(i) > 0.005 Then
            sel(n) = i
            n = n + 1
            tot = tot + fpSo(i)
            If fpFz(i) <> fpFz(sel(0)) Then multi = True
        End If
    Next i
    If n = 0 Then
        FpMsg "Bifeaza cel putin o factura neachitata din lista.", False
        Exit Sub
    End If
    tot = Round(tot, 2)
    full = True
    If Gt("txtFpSuma") <> "" Then
        If Not IsNum(Gt("txtFpSuma")) Then
            FpMsg "Suma de achitat este invalida.", False
            Exit Sub
        End If
        amt = Round(ToD(Gt("txtFpSuma")), 2)
        If amt <= 0 Then
            FpMsg "Suma de achitat trebuie sa fie pozitiva.", False
            Exit Sub
        End If
        If amt > tot + 0.005 Then
            FpMsg "Suma depaseste soldul facturilor selectate (" & Format$(tot, "0.00") & " lei).", False
            Exit Sub
        End If
        If Abs(amt - tot) > 0.005 Then
            If multi Then
                FpMsg "O plata partiala se poate imparti doar facturilor aceluiasi furnizor. Selecteaza facturile unui singur furnizor sau lasa suma goala.", False
                Exit Sub
            End If
            full = False
        End If
    End If
    If full Then
        rest = tot
    Else
        rest = amt
    End If
    av = FpAvail(aid, d, (Norm(src) = "casa"))
    If rest > av + 0.005 Then
        FpMsg "Fonduri insuficiente in " & IIf(Norm(src) = "casa", "casa", "banca") & ": disponibil " & Format$(av, "0.00") & " lei, iar plata este de " & Format$(rest, "0.00") & " lei. Alege alta sursa, o suma mai mica sau inregistreaza intai incasarile.", False
        Exit Sub
    End If
    txt = "Inregistrez plata de " & Format$(rest, "0.00") & " lei pe " & CStr(n) & " factura(i)"
    If Not full Then txt = txt & " (partial, de la cea mai veche)"
    txt = txt & vbCrLf & "Sursa: " & src & ", data " & Format$(d, "dd.mm.yyyy") & ". Continui?"
    If MsgBox(txt, vbYesNo + vbQuestion, "Plata facturi") = vbNo Then Exit Sub
    Set ws = DbWb.Worksheets(SH_PL)
    Set wf = DbWb.Worksheets(SH_FA)
    For k = 0 To n - 1
        If full Then
            pay = fpSo(sel(k))
        Else
            pay = fpSo(sel(k))
            If rest < pay Then pay = rest
        End If
        pay = Round(pay, 2)
        If pay > 0.004 Then
            rr = LastRow(ws) + 1
            ws.Cells(rr, 1).Value = NewId(ws)
            ws.Cells(rr, 2).Value = CLng(CellD(wf, fpRw(sel(k)), 1))
            ws.Cells(rr, 3).NumberFormat = "dd.mm.yyyy"
            ws.Cells(rr, 3).Value = d
            ws.Cells(rr, 4).NumberFormat = "0.00"
            ws.Cells(rr, 4).Value = pay
            ws.Cells(rr, 5).Value = src
            ws.Cells(rr, 6).NumberFormat = "@"
            ws.Cells(rr, 6).Value = Gt("txtFpDoc")
            ws.Cells(rr, 7).Value = Gt("txtFpObs")
            rest = Round(rest - pay, 2)
            nPl = nPl + 1
        End If
    Next k
    AutoReg
    SetT "txtFpSuma", ""
    SetT "txtFpDoc", ""
    SetT "txtFpObs", ""
    FpLoad
    FpMsg "Plata inregistrata: " & CStr(nPl) & " inregistrari, total " & Format$(IIf(full, tot, amt), "0.00") & " lei din " & src & ". Registrul de " & IIf(Left$(src, 5) = "Banca", "banca", "casa") & " s-a actualizat.", True
End Sub

' --- fisa furnizor: miscari ordonate cronologic (facturi = datorie, plati = scadere) ---
Private Function FpLed(ByVal aid As Long, ByVal fid As String, ByRef fv As Variant, ByVal nf As Long, _
                       ByRef pv As Variant, ByVal np As Long, ByRef lt() As Long, ByRef lr() As Long) As Long
    Dim fk As Collection, r As Long, m As Long, d As Date, k() As String, i As Long, j As Long
    Dim tk As String, tt As Long, tr As Long, fr As Long
    ReDim k(0 To nf + np + 1)
    ReDim lt(0 To nf + np + 1)
    ReDim lr(0 To nf + np + 1)
    Set fk = New Collection
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And VS(fv, r, 4) = fid Then
            fk.Add r, "k" & VS(fv, r, 1)
            d = 0
            If Not VDt(fv, r, 6, d) Then
                d = 0
                VDt fv, r, 3, d
            End If
            lt(m) = 0
            lr(m) = r
            k(m) = Format$(d, "yyyymmdd") & "0" & Format$(r, "000000")
            m = m + 1
        End If
    Next r
    On Error Resume Next
    For r = 2 To np
        fr = 0
        fr = fk("k" & VS(pv, r, 2))
        If fr > 0 Then
            d = 0
            VDt pv, r, 3, d
            lt(m) = 1
            lr(m) = r
            k(m) = Format$(d, "yyyymmdd") & "1" & Format$(r, "000000")
            m = m + 1
        End If
    Next r
    On Error GoTo 0
    For i = 1 To m - 1
        tk = k(i)
        tt = lt(i)
        tr = lr(i)
        j = i - 1
        Do While j >= 0
            If k(j) <= tk Then Exit Do
            k(j + 1) = k(j)
            lt(j + 1) = lt(j)
            lr(j + 1) = lr(j)
            j = j - 1
        Loop
        k(j + 1) = tk
        lt(j + 1) = tt
        lr(j + 1) = tr
    Next i
    FpLed = m
End Function

Private Sub FpLedger()
    Dim aid As Long, fid As String, isAll As Boolean, fv As Variant, nf As Long, pv As Variant, np As Long
    Dim paid() As Double, fk As Collection, n As Long, i As Long, r As Long, fr As Long, arr() As String
    Dim cumF As Double, cumP As Double, d As Date, sc As Date, so As Double, scT As Double, fn As Collection
    Dim old As Boolean, s As String, ob As String
    old = busy
    busy = True
    aid = SelAsId()
    fid = FpSelFid(isAll)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    n = FpLed(aid, fid, fv, nf, pv, np, fpLt, fpLr)
    fpLn = n
    Set fk = New Collection
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And VS(fv, r, 4) = fid Then fk.Add r, "k" & VS(fv, r, 1)
    Next r
    Ctl("lstFpL").Clear
    If n > 0 Then
        ReDim arr(0 To n - 1, 0 To 6)
        For i = 0 To n - 1
            r = fpLr(i)
            If fpLt(i) = 0 Then
                cumF = cumF + VD(fv, r, 9)
                d = 0
                If Not VDt(fv, r, 6, d) Then
                    d = 0
                    VDt fv, r, 3, d
                End If
                If d <> 0 Then arr(i, 0) = Format$(d, "dd.mm.yyyy")
                arr(i, 1) = "Factura " & VS(fv, r, 5)
                s = VS(fv, r, 8)
                d = 0
                If VDt(fv, r, 3, d) Then s = s & " (luna " & Format$(d, "mm.yyyy") & ")"
                arr(i, 2) = s
                arr(i, 3) = Format$(VD(fv, r, 9), "0.00")
                sc = 0
                VDt fv, r, 7, sc
                so = Round(VD(fv, r, 9) - paid(r), 2)
                arr(i, 6) = FpStare(so, paid(r), sc)
                If so > 0.005 Then arr(i, 6) = arr(i, 6) & " - sold " & Format$(so, "0.00")
                If so > 0.005 And sc <> 0 And sc < Date Then scT = scT + so
            Else
                cumP = cumP + VD(pv, r, 4)
                d = 0
                If VDt(pv, r, 3, d) Then arr(i, 0) = Format$(d, "dd.mm.yyyy")
                ob = VS(pv, r, 6)
                If ob = "" Then ob = "Plata"
                arr(i, 1) = ob
                fr = 0
                On Error Resume Next
                fr = fk("k" & VS(pv, r, 2))
                On Error GoTo 0
                s = "Plata"
                If fr > 0 Then s = s & " factura " & VS(fv, fr, 5)
                s = s & " din " & VS(pv, r, 5)
                If VS(pv, r, 7) <> "" Then s = s & " - " & VS(pv, r, 7)
                arr(i, 2) = s
                arr(i, 4) = Format$(VD(pv, r, 4), "0.00")
            End If
            arr(i, 5) = Format$(cumF - cumP, "0.00")
        Next i
        Ctl("lstFpL").List = arr
    End If
    If Abs(cumF - cumP) <= 0.005 Then
        Ctl("lblFpLSum").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblFpLSum").ForeColor = RGB(190, 0, 0)
    End If
    Ctl("lblFpLSum").Caption = Ctl("cboFpFz").Text & ":  facturat " & Format$(cumF, "0.00") & "  |  achitat " & _
        Format$(cumP, "0.00") & "  |  SOLD DE PLATA " & Format$(cumF - cumP, "0.00") & " lei" & _
        IIf(scT > 0.005, "  (din care scadent: " & Format$(scT, "0.00") & ")", "")
    busy = old
End Sub

Private Sub btnFpDelPl_Click()
    Dim i As Long
    i = Ctl("lstFpL").ListIndex
    If i < 0 Or i >= fpLn Then
        FpMsg "Selecteaza mai intai o plata din lista (randurile cu 'Plata ...').", False
        Exit Sub
    End If
    If fpLt(i) <> 1 Then
        FpMsg "Randul ales este o factura. Selecteaza un rand de plata ca sa-l poti sterge.", False
        Exit Sub
    End If
    If MsgBox("Stergi plata selectata? Soldul facturii creste cu suma ei, iar registrul de casa/banca se reface.", vbYesNo + vbQuestion, "Stergere plata") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_PL).Rows(fpLr(i)).Delete
    AutoReg
    FpLedger
    FpMsg "Plata a fost stearsa.", True
End Sub

Private Sub btnFpFisa_Click()
    Dim aid As Long, fid As String, isAll As Boolean
    aid = SelAsId()
    fid = FpSelFid(isAll)
    If isAll Then
        FpMsg "Alege un furnizor.", False
        Exit Sub
    End If
    FpFisaSheet aid, fid, False
End Sub

Private Sub btnFpFisaAll_Click()
    FpFisaSheet SelAsId(), "", True
End Sub

Private Sub FpFisaSheet(ByVal aid As Long, ByVal onlyFid As String, ByVal doAll As Boolean)
    Dim wt As Worksheet, prev As Object, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double
    Dim fn As Collection, ids() As String, ns As Long, k As Long, i As Long, n As Long, rw As Long, r As Long
    Dim zv As Variant, nz As Long, z As Long, fr As Long, fk As Collection, lt() As Long, lr() As Long
    Dim cumF As Double, cumP As Double, d As Date, sc As Date, so As Double, scT As Double, fid As String
    Dim nmS As String, cui As String, ib As String, s As String, r0 As Long, ob As String, nsh As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    If SheetExists("FISA_FURNIZOR") Then
        Set wt = DbWb.Worksheets("FISA_FURNIZOR")
        wt.Cells.Clear
        wt.ResetAllPageBreaks
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = "FISA_FURNIZOR"
    End If
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    nz = LoadBlk(DbWb.Worksheets(SH_FZ), zv, 13)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    If doAll Then
        ns = FpSupList(aid, fv, nf, fn, ids)
    Else
        ns = 1
        ReDim ids(0 To 1)
        ids(1) = onlyFid
    End If
    wt.Columns(1).ColumnWidth = 11
    wt.Columns(2).ColumnWidth = 18
    wt.Columns(3).ColumnWidth = 46
    wt.Columns(4).ColumnWidth = 13
    wt.Columns(5).ColumnWidth = 13
    wt.Columns(6).ColumnWidth = 17
    wt.Columns(7).ColumnWidth = 30
    rw = 1
    For k = 1 To ns
        fid = ids(k)
        nmS = FpSupName(fn, fid)
        cui = ""
        ib = ""
        For z = 2 To nz
            If VS(zv, z, 1) = fid And fid <> "" Then
                cui = VS(zv, z, 3)
                ib = VS(zv, z, 4)
            End If
        Next z
        n = FpLed(aid, fid, fv, nf, pv, np, lt, lr)
        If n > 0 Then
            If nsh > 0 Then
                On Error Resume Next
                wt.HPageBreaks.Add Before:=wt.Cells(rw, 1)
                On Error GoTo eh
            End If
            nsh = nsh + 1
            wt.Cells(rw, 1).Value = "FISA FURNIZOR"
            wt.Cells(rw, 1).Font.Bold = True
            wt.Cells(rw, 1).Font.Size = 14
            rw = rw + 1
            wt.Cells(rw, 1).Value = "Asociatia: " & CellS(WsA(), AsRowOf(aid), 2)
            rw = rw + 1
            s = "Furnizor: " & nmS
            If cui <> "" Then s = s & "   CUI: " & cui
            If ib <> "" Then s = s & "   IBAN: " & ib
            wt.Cells(rw, 1).Value = s
            wt.Cells(rw, 1).Font.Bold = True
            rw = rw + 1
            wt.Cells(rw, 1).Value = "Situatia la data de " & Format$(Date, "dd.mm.yyyy")
            rw = rw + 2
            r0 = rw
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Value = Array("Data", "Document", "Explicatii", "Facturat (lei)", "Achitat (lei)", "Sold curent (lei)", "Stare factura")
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Font.Bold = True
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(31, 78, 121)
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Font.Color = RGB(255, 255, 255)
            rw = rw + 1
            Set fk = New Collection
            For r = 2 To nf
                If VS(fv, r, 2) = CStr(aid) And VS(fv, r, 4) = fid Then fk.Add r, "k" & VS(fv, r, 1)
            Next r
            cumF = 0
            cumP = 0
            scT = 0
            For i = 0 To n - 1
                r = lr(i)
                wt.Cells(rw, 2).NumberFormat = "@"
                If lt(i) = 0 Then
                    cumF = cumF + VD(fv, r, 9)
                    d = 0
                    If Not VDt(fv, r, 6, d) Then
                        d = 0
                        VDt fv, r, 3, d
                    End If
                    If d <> 0 Then
                        wt.Cells(rw, 1).NumberFormat = "dd.mm.yyyy"
                        wt.Cells(rw, 1).Value = d
                    End If
                    wt.Cells(rw, 2).Value = "Factura " & VS(fv, r, 5)
                    s = VS(fv, r, 8)
                    d = 0
                    If VDt(fv, r, 3, d) Then s = s & " (luna " & Format$(d, "mm.yyyy") & ")"
                    wt.Cells(rw, 3).Value = s
                    wt.Cells(rw, 4).Value = VD(fv, r, 9)
                    sc = 0
                    VDt fv, r, 7, sc
                    so = Round(VD(fv, r, 9) - paid(r), 2)
                    s = FpStare(so, paid(r), sc)
                    If so > 0.005 Then s = s & " - sold " & Format$(so, "0.00")
                    wt.Cells(rw, 7).Value = s
                    If so > 0.005 Then
                        wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(255, 235, 156)
                        If sc <> 0 And sc < Date Then
                            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(255, 199, 206)
                            scT = scT + so
                        End If
                    End If
                Else
                    cumP = cumP + VD(pv, r, 4)
                    d = 0
                    If VDt(pv, r, 3, d) Then
                        wt.Cells(rw, 1).NumberFormat = "dd.mm.yyyy"
                        wt.Cells(rw, 1).Value = d
                    End If
                    ob = VS(pv, r, 6)
                    If ob = "" Then ob = "Plata"
                    wt.Cells(rw, 2).Value = ob
                    fr = 0
                    On Error Resume Next
                    fr = fk("k" & VS(pv, r, 2))
                    On Error GoTo eh
                    s = "Plata"
                    If fr > 0 Then s = s & " factura " & VS(fv, fr, 5)
                    s = s & " din " & VS(pv, r, 5)
                    If VS(pv, r, 7) <> "" Then s = s & " - " & VS(pv, r, 7)
                    wt.Cells(rw, 3).Value = s
                    wt.Cells(rw, 5).Value = VD(pv, r, 4)
                End If
                wt.Cells(rw, 6).Value = Round(cumF - cumP, 2)
                rw = rw + 1
            Next i
            wt.Cells(rw, 1).Value = "TOTAL"
            wt.Cells(rw, 4).Value = cumF
            wt.Cells(rw, 5).Value = cumP
            wt.Cells(rw, 6).Value = Round(cumF - cumP, 2)
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Font.Bold = True
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(221, 235, 247)
            wt.Range(wt.Cells(r0, 1), wt.Cells(rw, 7)).Borders.LineStyle = 1
            wt.Range(wt.Cells(r0 + 1, 4), wt.Cells(rw, 6)).NumberFormat = "0.00"
            rw = rw + 2
            wt.Cells(rw, 1).Value = "SOLD DE PLATA: " & Format$(cumF - cumP, "0.00") & " lei"
            If scT > 0.005 Then wt.Cells(rw, 1).Value = wt.Cells(rw, 1).Value & "   (din care cu scadenta depasita: " & Format$(scT, "0.00") & " lei)"
            wt.Cells(rw, 1).Font.Bold = True
            rw = rw + 4
        End If
    Next k
    If nsh = 0 Then
        wt.Cells(1, 1).Value = "Nu exista facturi inregistrate pentru furnizorul / asociatia aleasa."
    End If
    PSetup wt, False, True
    FastOff
    PShow wt
    FpMsg "Fisa a fost generata in foaia FISA_FURNIZOR (" & CStr(nsh) & " furnizor/i) si previzualizata pentru tiparire (Shift = doar afisare).", True
    Exit Sub
eh:
    FastReset
    FpMsg "Eroare la fisa furnizor: " & Err.Description, False
End Sub

' ---------------- mod repartizare ----------------

Private Sub RpMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblRpMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblRpMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblRpMsg").Caption = t
End Sub

Private Sub RefreshRp()
    Dim old As Boolean, cats As Variant, i As Long, aid As Long, src As String, md As String, cnt As Long
    Dim fv As Variant, nf As Long, r As Long, arr() As String, md2 As Variant, keep As String
    old = busy
    busy = True
    aid = SelAsId()
    keep = Ctl("lblRpCat").Caption
    Ctl("lstRp").Clear
    Ctl("cboRpMod").Clear
    md2 = ModList()
    For i = 0 To UBound(md2)
        Ctl("cboRpMod").AddItem md2(i)
    Next i
    Ctl("cboRpMod").ListIndex = 0
    Ctl("lblRpTitle").Caption = "Mod de repartizare a cheltuielilor - " & CellS(WsA(), AsRowOf(aid), 2)
    cats = CatList()
    ReDim rpCat(0 To UBound(cats) + 40)
    cnt = UBound(cats) + 1
    For i = 0 To UBound(cats)
        rpCat(i) = cats(i)
    Next i
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            For i = 0 To cnt - 1
                If Norm(rpCat(i)) = Norm(VS(fv, r, 8)) Then Exit For
            Next i
            If i >= cnt And cnt <= UBound(rpCat) Then
                rpCat(cnt) = VS(fv, r, 8)
                cnt = cnt + 1
            End If
        End If
    Next r
    rpN = cnt
    ReDim arr(0 To cnt - 1, 0 To 2)
    For i = 0 To cnt - 1
        md = ModeOf(aid, rpCat(i), src)
        arr(i, 0) = rpCat(i)
        arr(i, 1) = md
        arr(i, 2) = src
    Next i
    Ctl("lstRp").List = arr
    RpMsg "", True
    busy = old
End Sub

Private Sub btnFaRp_Click()
    If SelAsId() = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    RefreshRp
    Ctl("lblRpCat").Caption = "(alege din lista)"
    SetT "txtRpOrar", SetFrom(SetAll(SelAsId()), "orar_inc", "")
    PageVis ncFa, False
    frRp.Visible = True
    frRp.ZOrder 0
End Sub

Private Sub btnRpOrar_Click()
    Dim aid As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    SetPut aid, "orar_inc", Trim$(Gt("txtRpOrar"))
    Ctl("lblRpMsg").ForeColor = RGB(0, 120, 0)
    If Trim$(Gt("txtRpOrar")) = "" Then
        Ctl("lblRpMsg").Caption = "Program de incasare sters; nu se mai tipareste."
    Else
        Ctl("lblRpMsg").Caption = "Program de incasare salvat; apare la urmatoarea repartizare a lunii (lista de plata si centralizator)."
    End If
End Sub

Private Sub btnRpClose_Click()
    frRp.Visible = False
    PageVis ncFa, True
    RefreshFa
End Sub

Private Sub lstRp_Click()
    Dim i As Long, src As String
    If busy Then Exit Sub
    i = Ctl("lstRp").ListIndex
    If i < 0 Then Exit Sub
    Ctl("lblRpCat").Caption = rpCat(i)
    SelCombo "cboRpMod", ModeOf(SelAsId(), rpCat(i), src), False
End Sub

Private Sub RpDelRow(ByVal aid As Long, ByVal cat As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_RP)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 1) = CStr(aid) And Norm(CellS(ws, r, 2)) = Norm(cat) Then ws.Rows(r).Delete
    Next r
End Sub

Private Sub btnRpSet_Click()
    Dim ws As Worksheet, aid As Long, cat As String, rr As Long
    cat = Ctl("lblRpCat").Caption
    If Ctl("lstRp").ListIndex < 0 Then
        RpMsg "Alege mai intai o categorie din lista.", False
        Exit Sub
    End If
    aid = SelAsId()
    RpDelRow aid, cat
    Set ws = DbWb.Worksheets(SH_RP)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Value = cat
    ws.Cells(rr, 3).Value = Ctl("cboRpMod").Text
    RefreshRp
    RpMsg "Salvat: " & cat & " -> " & Ctl("cboRpMod").Text, True
End Sub

Private Sub btnRpReset_Click()
    If Ctl("lstRp").ListIndex < 0 Then
        RpMsg "Alege mai intai o categorie din lista.", False
        Exit Sub
    End If
    RpDelRow SelAsId(), Ctl("lblRpCat").Caption
    RefreshRp
    RpMsg "Categoria foloseste din nou modul implicit.", True
End Sub

' ---------------- repartizarea lunii pe apartamente ----------------

' categoria dintr-un antet de coloana "cat - ..." sau "cat (lei)" ("" daca nu e coloana de categorie)
'  Programul de incasare (setat in Mod repartizare), tiparit sus in dreapta pe lista de plata si pe centralizator
Private Sub OrarPut(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal aid As Long)
    Dim t As String
    t = Trim$(SetFrom(SetAll(aid), "orar_inc", ""))
    If t = "" Then Exit Sub
    Do While c > 1
        If Not ws.Columns(c).Hidden Then Exit Do
        c = c - 1
    Loop
    ws.Cells(r, c).Value = "Program incasare: " & t
    ws.Cells(r, c).HorizontalAlignment = -4152
    ws.Cells(r, c).Font.Bold = True
    ws.Cells(r, c).Font.Size = 10
End Sub

'  Soldul fondului de rulment al fiecarui apartament inainte de data dLim (deschidere + incasari - plati din fond),
'  aceeasi regula ca in registrul fondului de rulment
Private Sub FondAptStart(ByVal aid As Long, ByRef pv As Variant, ByRef rws() As Long, ByVal m As Long, ByVal dLim As Date, ByRef sold() As Double)
    Dim iv As Variant, ni As Long, dv As Variant, nd As Long, i As Long, ii As Long, r As Long, k As String, dd As Date
    ReDim sold(1 To m)
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For i = 1 To m
        r = rws(i - 1)
        k = AptKey(pv, r)
        sold(i) = VD(pv, r, 21)
        For ii = 2 To ni
            If VS(iv, ii, 2) = CStr(aid) And VS(iv, ii, 3) = k Then
                If Norm(VS(iv, ii, 6)) = "fond rulment" And VDt(iv, ii, 4, dd) Then
                    If dd < dLim Then sold(i) = sold(i) + VD(iv, ii, 5)
                End If
            End If
        Next ii
        For ii = 2 To nd
            If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 3) = "Plata" And VS(dv, ii, 15) = "Fond rulment" And VS(dv, ii, 24) = k Then
                If VDt(dv, ii, 7, dd) Then
                    If dd < dLim Then sold(i) = sold(i) - VD(dv, ii, 10)
                End If
            End If
        Next ii
        sold(i) = Round(sold(i), 2)
    Next i
End Sub

Private Function HdrCat(ByVal h As String) As String
    Dim p As Long
    p = InStr(h, " - ")
    If p > 0 Then
        HdrCat = Left$(h, p - 1)
    ElseIf Right$(h, 6) = " (lei)" Then
        HdrCat = Left$(h, Len(h) - 6)
    End If
End Function

Private Sub btnFaCh_Click()
    Dim aid As Long, d As Date, wp As Worksheet, pv As Variant, np As Long, fv As Variant, nf As Long, fn As Collection
    Dim rws() As Long, keys() As String, m As Long, i As Long, j As Long, r As Long, tk As String, tr As Long
    Dim cats() As String, nc As Long, mat() As Double, ci As Long, md As String, w() As Double, sw As Double, sh As Double
    Dim sumSh As Double, bigI As Long, bigW As Double, amt As Double, warn As String, nInv As Long, totInv As Double
    Dim wl As Worksheet, prev As Object, nm As String, rw As Long, isStart As Boolean, ds As Date, c0 As Long, col As Long
    Dim invR() As Long, nm2 As String, totAlloc As Double, rr As Long, dd As Date
    Dim apTxt As String, apDif As Double, apOk As Boolean
    Dim zc As String, h As String, reMot As String, reOld As String, reTxt As String
    Dim ncInv As Long, nMj As Long, nShown As Long, mjRow() As Long, mjT() As Double, mjDue() As Double, mjPaid() As Double, mjWarn As String, mjCi(0 To 30) As Long, totFond As Double, mjSum As Double, anyM As Boolean, mq As Double, mmx As Double, mvv As Variant
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna cheltuielilor (ll.aaaa).", False
        Exit Sub
    End If
    If ListaExista(aid, d) Then
        reOld = SetFrom(SetAll(aid), "lista_" & Format$(d, "yyyymm"), "")
        If MsgBox("Luna " & Format$(d, "mm.yyyy") & " are deja lista de plata emisa" & IIf(reOld <> "", " la " & reOld, "") & "." & vbLf & vbLf & _
                  "Daca o refaci, totalurile apartamentelor se recalculeaza (restantele si penalizarile se actualizeaza), iar chitantele deja emise raman neschimbate." & vbLf & vbLf & "Refaci lista?", vbYesNo + vbQuestion, "Refacere lista de plata") <> vbYes Then Exit Sub
        reMot = Trim$(InputBox("Motivul refacerii (ex. factura uitata, index corectat). Se noteaza in foaia " & SH_MD & ".", "Motiv refacere"))
        If reMot = "" Then
            FaMsg "Refacerea listei a fost anulata: nu ai completat motivul.", False
            Exit Sub
        End If
    End If
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wp = WsP()
    np = LastRow(wp)
    If np >= 2 Then pv = Blk(wp, np)
    ReDim rws(0 To IIf(np > 1, np, 1))
    ReDim keys(0 To IIf(np > 1, np, 1))
    For r = 2 To np
        If VS(pv, r, 1) = CStr(aid) Then
            keys(m) = SortKeyV(pv, r)
            rws(m) = r
            m = m + 1
        End If
    Next r
    If m = 0 Then
        FastOff
        FaMsg "Asociatia nu are apartamente. Genereaza mai intai lista de plata (tabul 2 Structura).", False
        Exit Sub
    End If
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set fn = FzNames()
    ReDim invR(0 To IIf(nf > 1, nf, 1))
    ReDim cats(0 To 60)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    invR(nInv) = r
                    nInv = nInv + 1
                    totInv = totInv + VD(fv, r, 9)
                    For ci = 0 To nc - 1
                        If Norm(cats(ci)) = Norm(VS(fv, r, 8)) Then Exit For
                    Next ci
                    If ci >= nc And nc <= 60 Then
                        cats(nc) = VS(fv, r, 8)
                        nc = nc + 1
                    End If
                End If
            End If
        End If
    Next r
    ncInv = nc
    nMj = MjRun(aid, d, m, pv, rws, mjRow, mjT, mjDue, mjPaid, mjWarn)
    For j = 0 To nMj - 1
        anyM = False
        mmx = 0
        For i = 1 To m
            If Round(mjDue(i, j) - mjPaid(i, j), 2) > 0 Then anyM = True
            If mjT(i, j) > mmx Then mmx = mjT(i, j)
        Next i
        If anyM And nc <= 60 Then
            LoadBlk DbWb.Worksheets(SH_MJ), mvv, 13
            VDt mvv, mjRow(j), 6, ds
            cats(nc) = MjCatName(mvv, mjRow(j), (Year(d) - Year(ds)) * 12 + Month(d) - Month(ds) + 1, mmx)
            mjCi(nShown) = j
            nShown = nShown + 1
            nc = nc + 1
        End If
    Next j
    If nInv = 0 And nShown = 0 Then
        FastOff
        FaMsg "Nu exista facturi sau majorari de fonduri pe luna " & Format$(d, "mm.yyyy") & " pentru aceasta asociatie.", False
        Exit Sub
    End If
    CtPrepare aid, d, m, pv, rws
    ReDim mat(1 To m, 0 To nc - 1)
    For j = 0 To nShown - 1
        For i = 1 To m
            mq = Round(mjDue(i, mjCi(j)) - mjPaid(i, mjCi(j)), 2)
            If mq > 0 Then mat(i, ncInv + j) = mq
        Next i
    Next j
    ReDim w(1 To m)
    For j = 0 To nInv - 1
        r = invR(j)
        For ci = 0 To nc - 1
            If Norm(cats(ci)) = Norm(VS(fv, r, 8)) Then Exit For
        Next ci
        md = EffMode(aid, VS(fv, r, 8), VS(fv, r, 10))
        amt = VD(fv, r, 9)
        If FondOfMode(md) <> "" Then
            totFond = totFond + amt
            GoTo nxtInv
        End If
        If Norm(md) = "incalzire (pe tip)" Then
            totAlloc = totAlloc + HeatAlloc(amt, m, mat, ci, warn, VS(fv, r, 8))
            GoTo nxtInv
        End If
        sw = 0
        bigI = 1
        bigW = -1
        For i = 1 To m
            w(i) = WOf(i, pv, rws(i - 1), md)
            sw = sw + w(i)
            If w(i) > bigW Then
                bigW = w(i)
                bigI = i
            End If
        Next i
        If sw <= 0 Then
            warn = warn & vbLf & VS(fv, r, 8) & " (" & Format$(amt, "0.00") & " lei) - modul '" & md & "' nu are date completate"
        Else
            sumSh = 0
            For i = 1 To m
                sh = Round(amt * w(i) / sw, 2)
                mat(i, ci) = mat(i, ci) + sh
                sumSh = sumSh + sh
            Next i
            mat(bigI, ci) = mat(bigI, ci) + Round(amt - sumSh, 2)
            totAlloc = totAlloc + amt
        End If
nxtInv:
    Next j
    Call LunaOf(aid, ds)
    isStart = (Year(ds) = Year(d) And Month(ds) = Month(d))
    nm = "CH_" & aid
    If Not SheetExists(nm) Then
        Set wl = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wl.Name = nm
    Else
        Set wl = DbWb.Worksheets(nm)
    End If
    wl.Cells.Clear
    wl.Cells(1, 1).Value = "CHELTUIELI REPARTIZATE PE APARTAMENTE - " & CellS(WsA(), AsRowOf(aid), 2)
    wl.Cells(1, 1).Font.Bold = True
    wl.Cells(1, 1).Font.Size = 14
    wl.Cells(2, 1).Value = "Luna: " & MonthNameRo(Month(d)) & " " & Year(d)
    wl.Cells(2, 1).Font.Bold = True
    wl.Cells(3, 1).Value = "Total facturi: " & Format$(totInv, "0.00") & " lei   |   Repartizat: " & Format$(totAlloc, "0.00") & " lei" & IIf(totFond > 0, "   |   Achitat din fonduri (nerepartizat): " & Format$(totFond, "0.00") & " lei", "")
    c0 = 8
    Dim ck() As Long, cs() As Long, cwd() As Long, cf() As String, md2 As String, lastC As Long
    Dim arr() As Variant, tot As Double, rest As Double, xm As Double
    Dim kk() As String, lgK() As String, lgT() As Double, lgF() As Double, rRest() As Double, rPen() As Double, rTc() As Double, rTp() As Double, fsr() As Double
    ReDim ck(0 To nc)
    ReDim cs(0 To nc)
    ReDim cwd(0 To nc)
    ReDim cf(1 To c0 + nc * 4 + 12)
    ReDim kk(1 To c0 + nc * 4 + 12)
    wl.Range("A5:G5").Value = Array("Nr.", "Bloc", "Scara", "Ap.", "Proprietar", "Pers.", "Cota %")
    cf(6) = "0"
    cf(7) = "0.0000"
    kk(1) = "nr"
    kk(2) = "bloc"
    kk(3) = "scara"
    kk(4) = "ap"
    kk(5) = "prop"
    kk(6) = "pers"
    kk(7) = "cota"
    col = c0
    For ci = 0 To nc - 1
        md2 = ""
        For j = 0 To nInv - 1
            If Norm(VS(fv, invR(j), 8)) = Norm(cats(ci)) Then
                md2 = Norm(EffMode(aid, cats(ci), VS(fv, invR(j), 10)))
                Exit For
            End If
        Next j
        ck(ci) = 0
        Select Case md2
            Case "consum apa rece"
                ck(ci) = 1
            Case "consum apa calda"
                ck(ci) = 2
            Case "consum agent termic"
                ck(ci) = 3
            Case "incalzire (pe tip)"
                ck(ci) = 4
        End Select
        cs(ci) = col
        Select Case ck(ci)
            Case 1, 2
                cwd(ci) = 4
                wl.Cells(5, col).Value = cats(ci) & " - citit apometre (mc)"
                wl.Cells(5, col + 1).Value = cats(ci) & " - diferenta repartizata (mc)"
                wl.Cells(5, col + 2).Value = cats(ci) & " - total (mc)"
                wl.Cells(5, col + 3).Value = cats(ci) & " - valoare (lei)"
                cf(col) = "0.000"
                cf(col + 1) = "0.000"
                cf(col + 2) = "0.000"
                kk(col) = "c|" & Norm(cats(ci)) & "|citit"
                kk(col + 1) = "c|" & Norm(cats(ci)) & "|dif"
                kk(col + 2) = "c|" & Norm(cats(ci)) & "|tot"
                kk(col + 3) = "c|" & Norm(cats(ci)) & "|val"
            Case 3
                cwd(ci) = 2
                wl.Cells(5, col).Value = cats(ci) & " - total (mc)"
                wl.Cells(5, col + 1).Value = cats(ci) & " - valoare (lei)"
                cf(col) = "0.000"
                kk(col) = "c|" & Norm(cats(ci)) & "|tot"
                kk(col + 1) = "c|" & Norm(cats(ci)) & "|val"
            Case 4
                cwd(ci) = 3
                wl.Cells(5, col).Value = cats(ci) & " - SET / suprafata (mp)"
                wl.Cells(5, col + 1).Value = cats(ci) & " - tip incalzire"
                wl.Cells(5, col + 2).Value = cats(ci) & " - valoare (lei)"
                cf(col + 1) = "@"
                kk(col) = "c|" & Norm(cats(ci)) & "|set"
                kk(col + 1) = "c|" & Norm(cats(ci)) & "|tip"
                kk(col + 2) = "c|" & Norm(cats(ci)) & "|val"
            Case Else
                cwd(ci) = 1
                wl.Cells(5, col).Value = cats(ci) & " (lei)"
                kk(col) = "c|" & Norm(cats(ci)) & "|val"
        End Select
        col = col + cwd(ci)
    Next ci
    wl.Cells(5, col).Value = "Total cheltuieli luna"
    wl.Cells(5, col + 1).Value = "Restanta"
    wl.Cells(5, col + 2).Value = "Penalizari"
    wl.Cells(5, col + 3).Value = "TOTAL DE PLATA"
    wl.Cells(5, col + 4).Value = "Sold fond rulment la inceput de luna (informativ, lei)"
    kk(col) = "total"
    kk(col + 1) = "rest"
    kk(col + 2) = "pen"
    kk(col + 3) = "plata"
    kk(col + 4) = "sfr"
    lastC = col + 4
    wl.Range(wl.Cells(5, 1), wl.Cells(5, lastC)).Font.Bold = True
    wl.Range(wl.Cells(5, 1), wl.Cells(5, lastC)).Interior.Color = RGB(31, 78, 121)
    wl.Range(wl.Cells(5, 1), wl.Cells(5, lastC)).Font.Color = RGB(255, 255, 255)
    wl.Range(wl.Cells(5, 1), wl.Cells(5, lastC)).WrapText = True
    wl.Range("B6:D" & (m + 6)).NumberFormat = "@"
    ReDim arr(1 To m, 1 To lastC)
    ReDim lgK(1 To m)
    ReDim lgT(1 To m)
    ReDim lgF(1 To m)
    CalcRest aid, d, Date, pv, rws, m, rRest, rPen, rTc, rTp
    FondAptStart aid, pv, rws, m, DateSerial(Year(d), Month(d), 1), fsr
    For i = 1 To m
        r = rws(i - 1)
        arr(i, 1) = i
        arr(i, 2) = VS(pv, r, 3)
        arr(i, 3) = VS(pv, r, 4)
        arr(i, 4) = VS(pv, r, 5)
        arr(i, 5) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
        arr(i, 6) = VD(pv, r, 26)
        arr(i, 7) = VD(pv, r, 14)
        tot = 0
        mjSum = 0
        For ci = 0 To nc - 1
            arr(i, cs(ci) + cwd(ci) - 1) = mat(i, ci)
            If ci < ncInv Then
                tot = tot + mat(i, ci)
            Else
                mjSum = mjSum + mat(i, ci)
            End If
            If Norm(cats(ci)) = "fond rulment" Then lgF(i) = lgF(i) + mat(i, ci)
            Select Case ck(ci)
                Case 1
                    arr(i, cs(ci)) = Round(cRdR(i), 3)
                    arr(i, cs(ci) + 2) = Round(cwAR(i), 3)
                    arr(i, cs(ci) + 1) = Round(cwAR(i) - cRdR(i), 3)
                Case 2
                    arr(i, cs(ci)) = Round(cRdC(i), 3)
                    arr(i, cs(ci) + 2) = Round(cwAC(i), 3)
                    arr(i, cs(ci) + 1) = Round(cwAC(i) - cRdC(i), 3)
                Case 3
                    arr(i, cs(ci)) = Round(cwAG(i), 3)
                Case 4
                    arr(i, cs(ci)) = cSU(i)
                    arr(i, cs(ci) + 1) = VS(pv, r, 18)
            End Select
        Next ci
        arr(i, col) = tot
        arr(i, col + 1) = rRest(i)
        arr(i, col + 2) = rPen(i)
        arr(i, col + 3) = tot + rRest(i) + rPen(i) + mjSum
        arr(i, col + 4) = fsr(i)
        lgK(i) = AptKey(pv, r)
        lgT(i) = tot
    Next i
    wl.Range("A6").Resize(m, lastC).Value = arr
    rw = m + 6
    wl.Cells(rw, 5).Value = "TOTAL"
    For j = 6 To lastC
        If cf(j) <> "@" Then
            wl.Cells(rw, j).Formula = "=SUM(" & wl.Cells(6, j).Address(False, False) & ":" & wl.Cells(rw - 1, j).Address(False, False) & ")"
        End If
        If cf(j) = "" Then
            wl.Range(wl.Cells(6, j), wl.Cells(rw, j)).NumberFormat = "0.00"
        ElseIf cf(j) <> "@" Then
            wl.Range(wl.Cells(6, j), wl.Cells(rw, j)).NumberFormat = cf(j)
        End If
    Next j
    wl.Range(wl.Cells(rw, 1), wl.Cells(rw, lastC)).Font.Bold = True
    wl.Range(wl.Cells(5, 1), wl.Cells(rw, lastC)).Borders.LineStyle = 1
    wl.Columns(1).ColumnWidth = 5
    wl.Columns(2).ColumnWidth = 7
    wl.Columns(3).ColumnWidth = 7
    wl.Columns(4).ColumnWidth = 7
    wl.Columns(5).ColumnWidth = 30
    wl.Columns(6).ColumnWidth = 7
    wl.Columns(7).ColumnWidth = 9
    wl.Range(wl.Cells(1, c0), wl.Cells(1, lastC)).ColumnWidth = 15
    wl.Rows(5).RowHeight = 62
    rw = rw + 3
    wl.Cells(rw - 1, 1).Value = "FACTURILE LUNII"
    wl.Cells(rw - 1, 1).Font.Bold = True
    wl.Cells(rw, 1).Value = "Nr."
    wl.Cells(rw, 5).Value = "Categorie / furnizor / factura / suma / mod repartizare"
    wl.Range(wl.Cells(rw, 1), wl.Cells(rw, 5)).Font.Bold = True
    wl.Range(wl.Cells(rw, 1), wl.Cells(rw, 5)).Interior.Color = RGB(221, 235, 247)
    For j = 0 To nInv - 1
        r = invR(j)
        rw = rw + 1
        wl.Cells(rw, 1).Value = j + 1
        nm2 = FzNm(fn, VS(fv, r, 4))
        If VS(fv, r, 5) <> "" Then nm2 = nm2 & " / " & VS(fv, r, 5)
        wl.Cells(rw, 5).Value = VS(fv, r, 8) & "  |  " & nm2 & "  |  " & Format$(VD(fv, r, 9), "0.00") & " lei  |  " & EffMode(aid, VS(fv, r, 8), VS(fv, r, 10))
    Next j
    rw = rw + 2
    If warn <> "" Then
        wl.Cells(rw, 1).Value = "ATENTIE - cheltuieli nerepartizate:" & warn
        wl.Cells(rw, 1).Font.Bold = True
        wl.Cells(rw, 1).Font.Color = RGB(190, 0, 0)
        With wl.Range(wl.Cells(rw, 1), wl.Cells(rw, 12))
            .Merge
            .WrapText = True
            .VerticalAlignment = -4160
        End With
        wl.Rows(rw).RowHeight = 13 * (UBound(Split(wl.Cells(rw, 1).Value, vbLf)) + 1) + 2
    End If
    If cHeatGap > 0.005 Then
        wl.Cells(rw, 1).Value = "Nota: din costul incalzirii " & Format$(cHeatGap, "0.00") & " lei nu s-au repartizat (reducerea apartamentelor debransate / procent coloane)."
        rw = rw + 1
    End If
    If nShown > 0 Then
        wl.Cells(rw, 1).Value = "Majorarile de fonduri (rata lunii + restante) se platesc separat, pe chitanta, la Fond rulment / Fond reparatii; nu intra in Total cheltuieli luna, dar sunt incluse in TOTAL DE PLATA."
        wl.Cells(rw, 1).Font.Italic = True
        rw = rw + 1
    End If
    If mjWarn <> "" Then
        wl.Cells(rw, 1).Value = "ATENTIE - majorari de fonduri:" & Replace(mjWarn, vbLf, "  |  ")
        wl.Cells(rw, 1).Font.Bold = True
        wl.Cells(rw, 1).Font.Color = RGB(190, 0, 0)
        rw = rw + 1
    End If
    reTxt = ListaJurnal(aid, d, lgK, lgT, m, reMot, reOld)
    wl.Cells(4, 1).Value = "Data afisarii: " & Format$(Date, "dd.mm.yyyy") & "   |   Scadenta: " & Format$(Date + CLng(Val(CellS(WsA(), AsRowOf(aid), 15))), "dd.mm.yyyy") & "   |   IBAN: " & CellS(WsA(), AsRowOf(aid), 10)
    If reMot <> "" Then
        wl.Cells(2, 1).Value = wl.Cells(2, 1).Value & "   -   LISTA REEMISA la " & Format$(Date, "dd.mm.yyyy") & IIf(reOld <> "", " - inlocuieste lista din " & reOld, "") & " (motiv: " & reMot & ")"
        wl.Cells(2, 1).Font.Color = RGB(190, 0, 0)
    End If
    rw = rw + 2
    rw = SignBlock(wl, rw, aid)
    LedgerPut aid, d, lgK, lgT, lgF, m
    ApplyCfg wl, aid, lastC, kk, m + 6
    zc = "|"
    For j = c0 To lastC
        h = CStr(wl.Cells(5, j).Value)
        If Right$(h, 6) = " (lei)" Then
            If Application.WorksheetFunction.Sum(wl.Range(wl.Cells(6, j), wl.Cells(m + 5, j))) = 0 Then zc = zc & HdrCat(h) & "|"
        End If
    Next j
    For j = c0 To lastC
        h = HdrCat(CStr(wl.Cells(5, j).Value))
        If h <> "" Then
            If InStr(zc, "|" & h & "|") > 0 Then wl.Columns(j).Hidden = True
        End If
    Next j
    OrarPut wl, 1, lastC, aid
    On Error Resume Next
    With wl.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$5:$5"
    End With
    wl.ResetAllPageBreaks
    If SetFrom(SetAll(aid), "lista_scara", "0") = "1" Then
        For i = 2 To m
            If CStr(wl.Cells(i + 5, 2).Value) <> CStr(wl.Cells(i + 4, 2).Value) Or CStr(wl.Cells(i + 5, 3).Value) <> CStr(wl.Cells(i + 4, 3).Value) Then
                wl.HPageBreaks.Add Before:=wl.Cells(i + 5, 1)
            End If
        Next i
    End If
    DbWb.Activate: wl.Activate
    ActiveWindow.FreezePanes = False
    wl.Range("F6").Select
    ActiveWindow.FreezePanes = True
    wl.Range("A1").Select
    On Error GoTo eh
    For j = 0 To nInv - 1
        DbWb.Worksheets(SH_FA).Cells(invR(j), 12).NumberFormat = "@"
        DbWb.Worksheets(SH_FA).Cells(invR(j), 12).Value = Format$(d, "mm.yyyy")
    Next j
    DbWb.Activate: prev.Activate
    FastOff
    RefreshSteps
    RefreshFa
    apTxt = ""
    If OpLocked(aid) Then
        apDif = MakeActivPasiv(aid, d, False, apOk)
        If apOk Then
            If Abs(apDif) < 0.005 Then
                apTxt = " Activ-Pasiv la sfarsit de luna: echilibrat (foaia ACTIVPASIV_" & aid & ")."
            Else
                apTxt = " ATENTIE Activ-Pasiv: diferenta " & Format$(apDif, "0.00") & " lei (foaia ACTIVPASIV_" & aid & ")."
            End If
        End If
    Else
        apTxt = " Activ-Pasiv nu s-a generat: valideaza deschiderea (Setari contabile)."
    End If
    If warn <> "" Then
        FaMsg "Foaia " & nm & " actualizata, dar unele cheltuieli nu au putut fi repartizate (vezi nota din foaie)." & apTxt, False
    Else
        FaMsg "Foaia " & nm & " actualizata (" & nInv & " facturi, " & m & " apartamente)." & reTxt & apTxt, (apTxt = "" Or InStr(apTxt, "ATENTIE") = 0)
    End If
    Exit Sub
eh:
    FastReset
    FaMsg "Eroare la repartizare: " & Err.Description, False
End Sub

' ------------------------------------------------------------
'  Citiri lunare (apa rece / calda), incalzire pe tip
' ------------------------------------------------------------

Private Function WOf(ByVal i As Long, ByRef pv As Variant, ByVal r As Long, ByVal md As String) As Double
    Select Case Norm(md)
        Case "consum apa rece"
            WOf = cwAR(i)
        Case "consum apa calda"
            WOf = cwAC(i)
        Case "consum agent termic"
            WOf = cwAG(i)
        Case Else
            WOf = ModeW(pv, r, md)
    End Select
End Function

Private Function HTip(ByVal s As String) As Long
    Select Case Norm(s)
        Case "debransat"
            HTip = 2
        Case "partial debransat"
            HTip = 3
        Case "centrala proprie", "contract furnizor"
            HTip = 0
        Case Else
            HTip = 1
    End Select
End Function

Private Function SortedApts(ByVal aid As Long, ByRef pv As Variant, ByRef rws() As Long) As Long
    Dim wp As Worksheet, np As Long, r As Long, m As Long, i As Long, j As Long
    Dim keys() As String, tk As String, tr As Long
    Set wp = WsP()
    np = LastRow(wp)
    If np < 2 Then Exit Function
    pv = Blk(wp, np)
    ReDim rws(0 To np)
    ReDim keys(0 To np)
    For r = 2 To np
        If VS(pv, r, 1) = CStr(aid) Then
            keys(m) = SortKeyV(pv, r)
            rws(m) = r
            m = m + 1
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    SortedApts = m
End Function

Private Function AptKey(ByRef pv As Variant, ByVal r As Long) As String
    AptKey = VS(pv, r, 3) & "|" & VS(pv, r, 4) & "|" & VS(pv, r, 5)
End Function

Private Function ZoneHas(ByVal zone As String, ByVal bloc As String, ByVal sc As String) As Boolean
    Dim p() As String, i As Long, t As String
    p = Split(zone, ";")
    For i = 0 To UBound(p)
        t = Norm(Trim$(p(i)))
        If t = "toata asociatia" Or t = Norm("Bloc " & bloc & " / Scara " & sc) Then
            ZoneHas = True
            Exit Function
        End If
    Next i
End Function

Private Function GenList(ByVal aid As Long, ByRef gTip() As Long, ByRef gZone() As String, ByRef gKey() As String, ByRef gLbl() As String) As Long
    Dim ws As Worksheet, n As Long, r As Long, k As Long, t As Long
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    ReDim gTip(0 To n + 1)
    ReDim gZone(0 To n + 1)
    ReDim gKey(0 To n + 1)
    ReDim gLbl(0 To n + 1)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            t = 0
            Select Case Norm(CellS(ws, r, 2))
                Case "apa rece"
                    t = 1
                Case "apa calda"
                    t = 2
            End Select
            If t > 0 Then
                k = k + 1
                gTip(k) = t
                gZone(k) = CellS(ws, r, 3)
                gKey(k) = CellS(ws, r, 2) & "|" & CellS(ws, r, 3) & "|" & CellS(ws, r, 4)
                gLbl(k) = CellS(ws, r, 2) & " - " & CellS(ws, r, 3)
                If CellS(ws, r, 4) <> "" Then gLbl(k) = gLbl(k) & " (" & CellS(ws, r, 4) & ")"
            End If
        End If
    Next r
    GenList = k
End Function

Private Sub CtImport(ByVal aid As Long, ByVal d As Date)
    Dim nm As String, wg As Worksheet, wc As Worksheet, cv As Variant, nc As Long, gv As Variant, n As Long
    Dim out() As Variant, no As Long, r As Long, dd As Date, c As Long, hr As Long
    nm = "CT_" & aid
    If Not SheetExists(nm) Then Exit Sub
    Set wg = DbWb.Worksheets(nm)
    If Not ParseMon(CStr(wg.Cells(2, 2).Value), d) Then Exit Sub
    n = wg.Cells(wg.Rows.Count, 10).End(-4162).Row
    If n < 14 Then n = 14
    gv = wg.Range(wg.Cells(1, 1), wg.Cells(n, 12)).Value
    For r = 6 To n
        If CStr(gv(r, 1)) = "Nr." Then
            hr = r
            Exit For
        End If
    Next r
    If hr = 0 Then Exit Sub
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    ReDim out(1 To nc + n + 4, 1 To 7)
    For r = 2 To nc
        If VDt(cv, r, 2, dd) And VS(cv, r, 1) = CStr(aid) And Year(dd) = Year(d) And Month(dd) = Month(d) Then
            ' inlocuit
        Else
            no = no + 1
            For c = 1 To 7
                out(no, c) = cv(r, c)
            Next c
        End If
    Next r
    no = no + 1
    out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -1
    out(no, 4) = Val(CStr(gv(3, 5)))
    out(no, 5) = Val(CStr(gv(4, 5)))
    no = no + 1
    out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -3
    out(no, 4) = CStr(gv(5, 5))
    out(no, 5) = CStr(gv(6, 5))
    out(no, 6) = IIf(Norm(CStr(gv(7, 5))) = "da", "1", "0") & "|" & IIf(Norm(CStr(gv(8, 5))) = "da", "1", "0") & "|" & IIf(Norm(CStr(gv(9, 5))) = "da", "1", "0")
    For r = 12 To hr - 1
        If CStr(gv(r, 10)) = "G" Then
            If IsNumeric(gv(r, 5)) And Not IsEmpty(gv(r, 5)) Then
                no = no + 1
                out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -2
                out(no, 4) = gv(r, 5)
                If IsNumeric(gv(r, 3)) And Not IsEmpty(gv(r, 3)) Then out(no, 5) = gv(r, 3)
                If IsNumeric(gv(r, 2)) And Not IsEmpty(gv(r, 2)) Then out(no, 7) = gv(r, 2)
                out(no, 6) = gv(r, 11)
            End If
        End If
    Next r
    For r = hr + 1 To n
        If CStr(gv(r, 10)) <> "" Then
            If Not IsEmpty(gv(r, 8)) Or Not IsEmpty(gv(r, 9)) Or Norm(CStr(gv(r, 12))) = "da" Then
                no = no + 1
                out(no, 1) = aid: out(no, 2) = d: out(no, 3) = 1
                out(no, 6) = gv(r, 10)
                If Not IsEmpty(gv(r, 8)) Then out(no, 4) = gv(r, 8)
                If Not IsEmpty(gv(r, 9)) Then out(no, 5) = gv(r, 9)
                If Norm(CStr(gv(r, 12))) = "da" Then out(no, 7) = "Da"
            End If
        End If
    Next r
    If nc >= 2 Then wc.Range(wc.Cells(2, 1), wc.Cells(nc, 7)).ClearContents
    If no > 0 Then wc.Range("A2").Resize(no, 7).Value = out
    wc.Range(wc.Cells(2, 2), wc.Cells(no + 1, 2)).NumberFormat = "mm.yyyy"
End Sub

Private Function DiffW(ByRef pv As Variant, ByVal r As Long, ByVal md As String, ByVal c As Double, _
    ByVal fC As Boolean, ByVal fP As Boolean, ByVal fN As Boolean, ByVal nel As Boolean) As Double
    Dim pers As Double
    pers = VD(pv, r, 26)
    If c <= 0 And Not fC Then Exit Function
    If pers <= 0 And Not fP Then Exit Function
    If nel And Not fN Then Exit Function
    Select Case Norm(md)
        Case "pe apartament (egal)"
            DiffW = 1
        Case "proportional cu consumul"
            DiffW = c
        Case "cota parte indiviza"
            DiffW = VD(pv, r, 14)
        Case "suprafata utila"
            DiffW = VD(pv, r, 11)
        Case "set (energo-termica)"
            DiffW = VD(pv, r, 25)
        Case "nr. camere"
            DiffW = VD(pv, r, 17)
        Case Else
            If pers > 0 Then
                DiffW = pers
            Else
                DiffW = 1
            End If
    End Select
End Function

Private Sub ParseFlags(ByVal t As String, ByRef fC As Boolean, ByRef fP As Boolean, ByRef fN As Boolean)
    Dim p() As String
    fC = False
    fP = True
    fN = True
    p = Split(t, "|")
    If UBound(p) = 2 Then
        fC = (p(0) = "1")
        fP = (p(1) = "1")
        fN = (p(2) = "1")
    End If
End Sub

Private Sub CtPrepare(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long)
    Dim wc As Worksheet, cv As Variant, nc As Long, r As Long, i As Long, k As Long, g As Long, dd As Date, bestD As Date, hasP As Boolean
    Dim idx As Collection, rdR() As Double, rdC() As Double, sumR As Double, sw As Double, w As Double, wa() As Double
    Dim df As Double, id As Long, ng As Long, kk As String, bestS As Date, hasS As Boolean
    Dim gTip() As Long, gZone() As String, gKey() As String, gLbl() As String, gVal() As Double
    Dim claimR() As Boolean, claimC() As Boolean, nelA() As Boolean, nelD() As Date
    Dim mdR As String, mdC As String, fC As Boolean, fP As Boolean, fN As Boolean, md As String, c As Double
    CtImport aid, d
    ReDim cwAR(1 To m)
    ReDim cwAC(1 To m)
    ReDim cwAG(1 To m)
    ReDim cTip(1 To m)
    ReDim cSU(1 To m)
    ReDim rdR(1 To m)
    ReDim rdC(1 To m)
    ReDim claimR(1 To m)
    ReDim claimC(1 To m)
    ReDim cRdR(1 To m)
    ReDim cRdC(1 To m)
    ReDim nelA(1 To m)
    ReDim nelD(1 To m)
    ReDim wa(1 To m)
    cPDeb = 0
    cPCol = 0
    cHeatGap = 0
    mdR = "Pe persoana"
    mdC = "Pe persoana"
    ParseFlags "", fC, fP, fN
    ng = GenList(aid, gTip, gZone, gKey, gLbl)
    ReDim gVal(0 To ng + 1)
    Set idx = New Collection
    For i = 1 To m
        idx.Add i, "k" & Norm(AptKey(pv, rws(i - 1)))
    Next i
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VDt(cv, r, 2, dd) Then
            id = CLng(VD(cv, r, 3))
            If id = -1 Then
                If dd <= d And (Not hasP Or dd >= bestD) Then
                    bestD = dd
                    hasP = True
                    cPDeb = VD(cv, r, 4)
                    cPCol = VD(cv, r, 5)
                End If
            ElseIf id = -3 Then
                If dd <= d And (Not hasS Or dd >= bestS) Then
                    bestS = dd
                    hasS = True
                    If VS(cv, r, 4) <> "" Then mdR = VS(cv, r, 4)
                    If VS(cv, r, 5) <> "" Then mdC = VS(cv, r, 5)
                    ParseFlags VS(cv, r, 6), fC, fP, fN
                End If
            ElseIf id = -2 Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    kk = VS(cv, r, 6)
                    For g = 1 To ng
                        If gKey(g) = kk Then gVal(g) = VD(cv, r, 4)
                    Next g
                End If
            ElseIf id > 0 Then
                k = 0
                On Error Resume Next
                k = idx("k" & Norm(VS(cv, r, 6)))
                On Error GoTo 0
                If k > 0 Then
                    If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                        rdR(k) = VD(cv, r, 4)
                        rdC(k) = VD(cv, r, 5)
                    End If
                    If dd <= d And dd >= nelD(k) Then
                        nelD(k) = dd
                        nelA(k) = (Norm(VS(cv, r, 7)) = "da")
                    End If
                End If
            End If
        End If
    Next r
    For i = 1 To m
        cTip(i) = HTip(VS(pv, rws(i - 1), 18))
        cSU(i) = VD(pv, rws(i - 1), 25)
        If cSU(i) <= 0 Then cSU(i) = VD(pv, rws(i - 1), 11)
        cwAR(i) = rdR(i)
        cwAC(i) = rdC(i)
        cRdR(i) = rdR(i)
        cRdC(i) = rdC(i)
    Next i
    For g = 1 To ng
        If gVal(g) > 0 Then
            sumR = 0
            sw = 0
            If gTip(g) = 1 Then
                md = mdR
            Else
                md = mdC
            End If
            For i = 1 To m
                wa(i) = 0
                If ZoneHas(gZone(g), VS(pv, rws(i - 1), 3), VS(pv, rws(i - 1), 4)) Then
                    If gTip(g) = 1 Then
                        c = rdR(i)
                        If Not claimR(i) Then sumR = sumR + c
                        If Not claimR(i) Then wa(i) = DiffW(pv, rws(i - 1), md, c, fC, fP, fN, nelA(i))
                    Else
                        c = rdC(i)
                        If Not claimC(i) Then sumR = sumR + c
                        If Not claimC(i) And (cTip(i) = 1 Or cTip(i) = 2) Then wa(i) = DiffW(pv, rws(i - 1), md, c, fC, fP, fN, nelA(i))
                    End If
                    sw = sw + wa(i)
                End If
            Next i
            df = gVal(g) - sumR
            If df > 0 And sw > 0 Then
                For i = 1 To m
                    If wa(i) > 0 Then
                        If gTip(g) = 1 Then
                            cwAR(i) = cwAR(i) + df * wa(i) / sw
                        Else
                            cwAC(i) = cwAC(i) + df * wa(i) / sw
                        End If
                    End If
                Next i
            End If
            For i = 1 To m
                If ZoneHas(gZone(g), VS(pv, rws(i - 1), 3), VS(pv, rws(i - 1), 4)) Then
                    If gTip(g) = 1 Then
                        claimR(i) = True
                    Else
                        claimC(i) = True
                    End If
                End If
            Next i
        End If
    Next g
    For i = 1 To m
        If cTip(i) = 1 Or cTip(i) = 2 Then cwAG(i) = cwAC(i)
    Next i
End Sub

Private Function HeatAlloc(ByVal amt As Double, ByVal m As Long, ByRef mat() As Double, ByVal ci As Long, ByRef warn As String, ByVal cat As String) As Double
    Dim i As Long, sb As Double, sd As Double, sc As Double, d10 As Double, f9 As Double, f10 As Double
    Dim x As Double, tot As Double, sumB As Double, bigI As Long, bigS As Double
    For i = 1 To m
        Select Case cTip(i)
            Case 1
                sb = sb + cSU(i)
            Case 2
                sd = sd + cSU(i)
            Case 3
                sc = sc + cSU(i)
        End Select
    Next i
    If sb <= 0 Then
        warn = warn & vbLf & cat & " (" & Format$(amt, "0.00") & " lei) - nu exista apartamente 'Bransat' cu suprafata/SET completata"
        cHeatGap = cHeatGap + amt
        Exit Function
    End If
    If sd + sc > 0 Then d10 = Round(amt * cPCol / 100, 2)
    f9 = (amt - d10) / sb
    If sd + sc > 0 Then f10 = d10 / (sd + sc)
    For i = 1 To m
        x = 0
        Select Case cTip(i)
            Case 1
                x = Round(cSU(i) * f9, 2)
                sumB = sumB + x
                If cSU(i) > bigS Then
                    bigS = cSU(i)
                    bigI = i
                End If
            Case 2
                x = Round(cSU(i) * f10 * cPDeb / 100, 2)
            Case 3
                x = Round(cSU(i) * f10, 2)
        End Select
        mat(i, ci) = mat(i, ci) + x
        tot = tot + x
    Next i
    x = Round((amt - d10) - sumB, 2)
    If bigI > 0 And x <> 0 Then
        mat(bigI, ci) = mat(bigI, ci) + x
        tot = tot + x
    End If
    If amt - tot > 0.005 Then cHeatGap = cHeatGap + (amt - tot)
    HeatAlloc = tot
End Function

Private Function SumFormula(ByVal zone As String, ByVal colL As String, ByVal r1 As Long, ByVal r2 As Long) As String
    Dim p() As String, i As Long, f As String, t As String, bl As String, sc As String, q As Long, a As String
    p = Split(zone, ";")
    For i = 0 To UBound(p)
        t = Trim$(p(i))
        If Norm(t) = "toata asociatia" Then
            SumFormula = "=SUM($" & colL & "$" & r1 & ":$" & colL & "$" & r2 & ")"
            Exit Function
        End If
        If Left$(Norm(t), 5) = "bloc " Then
            q = InStr(1, t, " / Scara ", vbTextCompare)
            If q > 0 Then
                bl = Trim$(Mid$(t, 6, q - 6))
                sc = Trim$(Mid$(t, q + 9))
                a = "SUMIFS($" & colL & "$" & r1 & ":$" & colL & "$" & r2 & ",$B$" & r1 & ":$B$" & r2 & ",""" & bl & """,$C$" & r1 & ":$C$" & r2 & ",""" & sc & """)"
                If f <> "" Then f = f & "+"
                f = f & a
            End If
        End If
    Next i
    If f = "" Then Exit Function
    SumFormula = "=" & f
End Function

Private Sub btnFaCt_Click()
    Dim aid As Long, d As Date, pv As Variant, rws() As Long, m As Long, i As Long, r As Long
    Dim wc As Worksheet, cv As Variant, nc As Long, nm As String, ws As Worksheet, prev As Object
    Dim arr() As Variant, dd As Date, k As Long, id As Long, idx As Collection, bestD As Date, hasP As Boolean
    Dim pD As Variant, pC As Variant, ng As Long, g As Long, hr As Long, r1 As Long, r2 As Long, kk As String, fm As String
    Dim gTip() As Long, gZone() As String, gKey() As String, gLbl() As String, gv() As Variant
    Dim nelD() As Date, nelV() As String, mdR As String, mdC As String, fl As String, bestS As Date, hasS As Boolean, q As Long
    Dim gPrev() As Double, gPrevOk() As Boolean, gPd() As Date, gIdx() As Variant, gPa() As Variant, ini As Double, mStart As Date
    CtLunaSync
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna cheltuielilor (ll.aaaa).", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        FastOff
        FaMsg "Asociatia nu are apartamente.", False
        Exit Sub
    End If
    CtImport aid, d
    nm = "CT_" & aid
    If Not SheetExists(nm) Then
        Set ws = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        ws.Name = nm
    Else
        Set ws = DbWb.Worksheets(nm)
    End If
    ws.Cells.Clear
    ng = GenList(aid, gTip, gZone, gKey, gLbl)
    ReDim gv(0 To ng + 1)
    ReDim gIdx(0 To ng + 1)
    ReDim gPa(0 To ng + 1)
    ReDim gPrev(0 To ng + 1)
    ReDim gPrevOk(0 To ng + 1)
    ReDim gPd(0 To ng + 1)
    mStart = DateSerial(Year(d), Month(d), 1)
    Set idx = New Collection
    For i = 1 To m
        idx.Add i, "k" & Norm(AptKey(pv, rws(i - 1)))
    Next i
    ReDim arr(1 To m, 1 To 12)
    ReDim nelD(1 To m)
    ReDim nelV(1 To m)
    mdR = "Pe persoana"
    mdC = "Pe persoana"
    fl = "0|1|1"
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VDt(cv, r, 2, dd) Then
            id = CLng(VD(cv, r, 3))
            If id = -1 Then
                If dd <= d And (Not hasP Or dd >= bestD) Then
                    bestD = dd
                    hasP = True
                    pD = cv(r, 4)
                    pC = cv(r, 5)
                End If
            ElseIf id = -3 Then
                If dd <= d And (Not hasS Or dd >= bestS) Then
                    bestS = dd
                    hasS = True
                    If VS(cv, r, 4) <> "" Then mdR = VS(cv, r, 4)
                    If VS(cv, r, 5) <> "" Then mdC = VS(cv, r, 5)
                    If VS(cv, r, 6) <> "" Then fl = VS(cv, r, 6)
                End If
            ElseIf id = -2 Then
                kk = VS(cv, r, 6)
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    For g = 1 To ng
                        If gKey(g) = kk Then
                            gv(g) = cv(r, 4)
                            gIdx(g) = cv(r, 5)
                            gPa(g) = cv(r, 7)
                        End If
                    Next g
                ElseIf dd < mStart Then
                    If Not IsEmpty(cv(r, 5)) Then
                        If IsNumeric(cv(r, 5)) Then
                            For g = 1 To ng
                                If gKey(g) = kk Then
                                    If Not gPrevOk(g) Or dd >= gPd(g) Then
                                        gPrev(g) = CDbl(cv(r, 5))
                                        gPd(g) = dd
                                        gPrevOk(g) = True
                                    End If
                                End If
                            Next g
                        End If
                    End If
                End If
            ElseIf id > 0 Then
                k = 0
                On Error Resume Next
                k = idx("k" & Norm(VS(cv, r, 6)))
                On Error GoTo eh
                If k > 0 Then
                    If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                        arr(k, 8) = cv(r, 4)
                        arr(k, 9) = cv(r, 5)
                    End If
                    If dd <= d And dd >= nelD(k) Then
                        nelD(k) = dd
                        nelV(k) = VS(cv, r, 7)
                    End If
                End If
            End If
        End If
    Next r
    For i = 1 To m
        r = rws(i - 1)
        arr(i, 1) = i
        arr(i, 2) = VS(pv, r, 3)
        arr(i, 3) = VS(pv, r, 4)
        arr(i, 4) = VS(pv, r, 5)
        arr(i, 5) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
        arr(i, 6) = VD(pv, r, 26)
        arr(i, 7) = VS(pv, r, 18)
        arr(i, 10) = AptKey(pv, r)
        arr(i, 12) = IIf(Norm(nelV(i)) = "da", "Da", "Nu")
    Next i
    hr = 13 + ng
    r1 = hr + 1
    r2 = hr + m
    ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 4)).NumberFormat = "@"
    ws.Cells(1, 1).Value = "CITIRE INDEX LUNAR - " & CellS(WsA(), AsRowOf(aid), 2)
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(2, 1).Value = "Luna:"
    ws.Cells(2, 2).NumberFormat = "@"
    ws.Cells(2, 2).Value = Format$(d, "mm.yyyy")
    ws.Cells(3, 1).Value = "% din costul incalzirii platit de debransati (din costul /mp al celor bransati)"
    ws.Cells(4, 1).Value = "% din cost pentru debransati+coloane (la partial debransat = coloane)"
    If hasP Then
        ws.Cells(3, 5).Value = pD
        ws.Cells(4, 5).Value = pC
    Else
        ws.Cells(3, 5).Value = 0
        ws.Cells(4, 5).Value = 0
    End If
    ws.Range("E3:E4").Interior.Color = RGB(255, 242, 204)
    ws.Cells(5, 1).Value = "Mod impartire diferenta APA RECE"
    ws.Cells(6, 1).Value = "Mod impartire diferenta APA CALDA"
    ws.Cells(7, 1).Value = "Apartamentul cu consum ZERO primeste diferenta? (Da/Nu)"
    ws.Cells(8, 1).Value = "Apartamentul cu ZERO persoane primeste diferenta? (Da/Nu)"
    ws.Cells(9, 1).Value = "Apartamentul NELOCUIT primeste diferenta? (Da/Nu)"
    ws.Cells(5, 5).Value = mdR
    ws.Cells(6, 5).Value = mdC
    q = InStr(fl, "|")
    ws.Cells(7, 5).Value = IIf(Left$(fl, 1) = "1", "Da", "Nu")
    ws.Cells(8, 5).Value = IIf(Mid$(fl, 3, 1) = "1", "Da", "Nu")
    ws.Cells(9, 5).Value = IIf(Right$(fl, 1) = "1", "Da", "Nu")
    ws.Range("E5:E9").Interior.Color = RGB(255, 242, 204)
    With ws.Range("E5:E6").Validation
        .Delete
        .Add 3, 1, 1, "Pe persoana,Pe apartament (egal),Proportional cu consumul,Cota parte indiviza,Suprafata utila,SET (energo-termica),Nr. camere"
    End With
    With ws.Range("E7:E9").Validation
        .Delete
        .Add 3, 1, 1, "Da,Nu"
    End With
    ws.Cells(11, 1).Value = "CONTOARE GENERALE (indexul de la furnizor): consum = index nou - index anterior; diferenta = consum contor general - suma apometrelor din zona deservita"
    ws.Cells(11, 1).Font.Bold = True
    If ng = 0 Then
        ws.Cells(12, 1).Value = "Nu exista contoare generale de apa rece / calda in Structura - diferentele nu se calculeaza."
    End If
    For g = 1 To ng
        r = 11 + g
        ws.Cells(r, 1).Value = gLbl(g)
        If gPrevOk(g) Then
            ws.Cells(r, 2).Value = gPrev(g)
        ElseIf McInit(aid, gKey(g), ini) Then
            ws.Cells(r, 2).Value = ini
        ElseIf Not IsEmpty(gPa(g)) Then
            ws.Cells(r, 2).Value = gPa(g)
            ws.Cells(r, 2).Interior.Color = RGB(255, 242, 204)
        Else
            ws.Cells(r, 2).Interior.Color = RGB(255, 242, 204)
        End If
        If Not IsEmpty(gIdx(g)) Then ws.Cells(r, 3).Value = gIdx(g)
        ws.Cells(r, 3).Interior.Color = RGB(255, 242, 204)
        If IsEmpty(gIdx(g)) And Not IsEmpty(gv(g)) Then
            ws.Cells(r, 5).Value = gv(g)
            ws.Cells(r, 5).Interior.Color = RGB(255, 242, 204)
        Else
            ws.Cells(r, 5).Formula = "=IF(OR(C" & r & "="""",B" & r & "=""""),"""",C" & r & "-B" & r & ")"
        End If
        ws.Cells(r, 10).Value = "G"
        ws.Cells(r, 11).Value = gKey(g)
        fm = SumFormula(gZone(g), IIf(gTip(g) = 1, "H", "I"), r1, r2)
        If fm <> "" Then
            ws.Cells(r, 6).Formula = fm
            ws.Cells(r, 7).Formula = "=IF(E" & r & "="""","""",E" & r & "-F" & r & ")"
        End If
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 3)).NumberFormat = "0.000"
        ws.Range(ws.Cells(r, 5), ws.Cells(r, 7)).NumberFormat = "0.000"
    Next g
    If ng > 0 Then
        ws.Cells(11, 2).Value = "Index anterior"
        ws.Cells(11, 3).Value = "Index nou"
        ws.Cells(11, 5).Value = "Consum (mc)"
        ws.Cells(11, 6).Value = "Suma apometre"
        ws.Cells(11, 7).Value = "Diferenta"
        ws.Range("B11:G11").Font.Bold = True
    End If
    ws.Range(ws.Cells(hr, 1), ws.Cells(hr, 10)).Value = Array("Nr.", "Bloc", "Scara", "Ap.", "Proprietar", "Pers.", "Tip incalzire", "Apa rece (mc)", "Apa calda (mc)", "Id")
    ws.Cells(hr, 12).Value = "Nelocuit (Da/Nu)"
    ws.Range(ws.Cells(hr, 1), ws.Cells(hr, 12)).Font.Bold = True
    ws.Range(ws.Cells(hr, 1), ws.Cells(hr, 12)).Interior.Color = RGB(31, 78, 121)
    ws.Range(ws.Cells(hr, 1), ws.Cells(hr, 12)).Font.Color = RGB(255, 255, 255)
    ws.Cells(r1, 1).Resize(m, 12).Value = arr
    ws.Cells(r1, 11).Resize(m, 1).ClearContents
    ws.Range(ws.Cells(r1, 12), ws.Cells(r2, 12)).Interior.Color = RGB(255, 242, 204)
    With ws.Range(ws.Cells(r1, 12), ws.Cells(r2, 12)).Validation
        .Delete
        .Add 3, 1, 1, "Da,Nu"
    End With
    ws.Range(ws.Cells(r1, 8), ws.Cells(r2, 9)).Interior.Color = RGB(255, 242, 204)
    ws.Range(ws.Cells(r1, 8), ws.Cells(r2, 9)).NumberFormat = "0.000"
    ws.Range(ws.Cells(hr, 1), ws.Cells(r2, 12)).Borders.LineStyle = 1
    ws.Columns(1).ColumnWidth = 60
    ws.Columns(2).ColumnWidth = 14
    ws.Columns(3).ColumnWidth = 14
    ws.Columns(4).ColumnWidth = 7
    ws.Columns(5).ColumnWidth = 28
    ws.Columns(6).ColumnWidth = 14
    ws.Columns(7).ColumnWidth = 18
    ws.Columns(8).ColumnWidth = 14
    ws.Columns(9).ColumnWidth = 14
    ws.Columns(10).ColumnWidth = 6
    ws.Columns(11).ColumnWidth = 10
    ws.Columns(11).Hidden = True
    ws.Columns(12).ColumnWidth = 16
    DbWb.Activate: ws.Activate
    ws.Cells(r1, 8).Select
    FastOff
    FaMsg "Completeaza indexurile in foaia " & nm & " (celulele galbene), apoi apasa 'Repartizeaza luna'.", True
    Exit Sub
eh:
    FastReset
    FaMsg "Eroare la pregatirea citirilor: " & Err.Description, False
End Sub

' ------------------------------------------------------------
'  Import consumuri furnizate de un tert (fisier Excel / CSV)
' ------------------------------------------------------------

Private Function ImpNum(ByVal x As Variant, ByRef ok As Boolean) As Double
    Dim t As String
    ok = False
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    If VarType(x) = vbString Then
        t = Trim$(Replace(CStr(x), ",", "."))
        If t = "" Then Exit Function
        If Not IsNumeric(t) Then Exit Function
        ImpNum = Val(t)
        ok = True
    ElseIf IsNumeric(x) Then
        ImpNum = CDbl(x)
        ok = True
    End If
End Function

Private Function ImpTxt(ByVal x As Variant) As String
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    ImpTxt = Trim$(CStr(x))
    If InStr(ImpTxt, ".") > 0 And IsNumeric(ImpTxt) Then
        If CDbl(ImpTxt) = Int(CDbl(ImpTxt)) Then ImpTxt = CStr(CLng(CDbl(ImpTxt)))
    End If
End Function

Private Function ImpS(ByVal x As Variant) As String
    Dim t As String
    t = Norm(ImpTxt(x))
    t = Replace(Replace(Replace(t, ".", ""), " ", ""), "_", "")
    ImpS = t
End Function

Private Sub btnFaIm_Click()
    Dim aid As Long, d As Date, fn As Variant, wb As Workbook, ws As Worksheet, v As Variant, nr As Long, nc As Long
    Dim hr As Long, r As Long, c As Long, cAp As Long, cSc As Long, cBl As Long, cAR As Long, cAC As Long, sRa As Long, sCa As Long
    Dim t As String, tp As String, pv As Variant, rws() As Long, m As Long, i As Long, k As Long, bl As String, sc As String, ap As String
    Dim mF As Collection, mS As Collection, mA As Collection, qS As Collection, qA As Collection
    Dim resR() As Double, resC() As Double, hasR() As Boolean, hasC() As Boolean, x As Double, ok As Boolean, okc As Boolean
    Dim nOk As Long, nBad As Long, nMiss As Long, bad As String, found As Boolean, idxOnly As Boolean
    Dim wc As Worksheet, cv As Variant, nq As Long, dd As Date, idr As Collection, ext() As Variant, ne As Long, key As String, wr As Worksheet, rr As Long
    Dim sh As Worksheet
    CtLunaSync
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna cheltuielilor (ll.aaaa), apoi importa citirile.", False
        Exit Sub
    End If
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        FaMsg "Asociatia nu are apartamente.", False
        Exit Sub
    End If
    fn = Application.GetOpenFilename("Fisiere Excel / CSV (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", , "Alege fisierul cu consumurile (mc) pe apartament")
    If VarType(fn) = vbBoolean Then Exit Sub
    FastOn
    On Error GoTo eh
    Set wb = Workbooks.Open(CStr(fn), 0, True)
    For Each sh In wb.Worksheets
        If sh.Visible = -1 Then
            If Application.WorksheetFunction.CountA(sh.UsedRange) > 3 Then
                v = sh.UsedRange.Value
                If IsArray(v) Then
                    nr = UBound(v, 1)
                    nc = UBound(v, 2)
                    If nc > 60 Then nc = 60
                    hr = 0
                    For r = 1 To IIf(nr > 30, 30, nr)
                        cAp = 0: cSc = 0: cBl = 0: cAR = 0: cAC = 0: sRa = -1: sCa = -1: idxOnly = False
                        For c = 1 To nc
                            t = ImpS(v(r, c))
                            tp = ""
                            If r > 1 Then tp = Norm(ImpTxt(v(r - 1, c)))
                            Select Case t
                                Case "ap", "nrap", "apartament", "nrapartament", "apart", "nrapart", "numarapartament"
                                    If cAp = 0 Then cAp = c
                                Case "sc", "scara", "nrscara"
                                    If cSc = 0 Then cSc = c
                                Case "bl", "bloc", "nrbloc"
                                    If cBl = 0 Then cBl = c
                            End Select
                            t = Norm(ImpTxt(v(r, c)) & " " & tp)
                            If InStr(t, "rece") > 0 And InStr(t, "total") = 0 Then
                                k = 0
                                If InStr(t, "consum") > 0 Then k = k + 3
                                If InStr(t, "mc") > 0 Or InStr(t, "m3") > 0 Then k = k + 1
                                If InStr(t, "index") > 0 Or InStr(t, "vechi") > 0 Or InStr(t, "nou") > 0 Then k = k - 2
                                If k > sRa Then
                                    sRa = k
                                    cAR = c
                                End If
                            End If
                            If InStr(t, "calda") > 0 And InStr(t, "total") = 0 Then
                                k = 0
                                If InStr(t, "consum") > 0 Then k = k + 3
                                If InStr(t, "mc") > 0 Or InStr(t, "m3") > 0 Then k = k + 1
                                If InStr(t, "index") > 0 Or InStr(t, "vechi") > 0 Or InStr(t, "nou") > 0 Then k = k - 2
                                If k > sCa Then
                                    sCa = k
                                    cAC = c
                                End If
                            End If
                        Next c
                        If cAp > 0 And (cAR > 0 Or cAC > 0) Then
                            hr = r
                            Exit For
                        End If
                    Next r
                    If hr > 0 Then Exit For
                End If
            End If
        End If
    Next sh
    If hr = 0 Then
        wb.Close False
        FastOff
        FaMsg "Nu am gasit antetul: fisierul trebuie sa aiba coloanele 'Ap.' (si optional 'Bloc', 'Scara') plus 'Apa rece' si/sau 'Apa calda' (consum mc).", False
        Exit Sub
    End If
    If (cAR > 0 And sRa < 0) Or (cAC > 0 And sCa < 0) Then
        wb.Close False
        FastOff
        FaMsg "Coloanele de apa par a contine indexuri, nu consum (mc). Cere consumul pe apartament sau pune in fisier coloane 'Consum apa rece / calda (mc)'.", False
        Exit Sub
    End If
    Set mF = New Collection
    Set mS = New Collection
    Set mA = New Collection
    Set qS = New Collection
    Set qA = New Collection
    For i = 1 To m
        r = rws(i - 1)
        On Error Resume Next
        Err.Clear
        mF.Add i, "k" & Norm(VS(pv, r, 3)) & "|" & Norm(VS(pv, r, 4)) & "|" & Norm(VS(pv, r, 5))
        Err.Clear
        mS.Add i, "k" & Norm(VS(pv, r, 4)) & "|" & Norm(VS(pv, r, 5))
        If Err.Number <> 0 Then
            Err.Clear
            qS.Add 1, "k" & Norm(VS(pv, r, 4)) & "|" & Norm(VS(pv, r, 5))
            Err.Clear
        End If
        Err.Clear
        mA.Add i, "k" & Norm(VS(pv, r, 5))
        If Err.Number <> 0 Then
            Err.Clear
            qA.Add 1, "k" & Norm(VS(pv, r, 5))
            Err.Clear
        End If
        On Error GoTo eh
    Next i
    ReDim resR(1 To m)
    ReDim resC(1 To m)
    ReDim hasR(1 To m)
    ReDim hasC(1 To m)
    Set wr = Nothing
    For r = hr + 1 To nr
        ap = ImpTxt(v(r, cAp))
        If ap <> "" And Norm(ap) <> "total" Then
            sc = ""
            bl = ""
            If cSc > 0 Then sc = ImpTxt(v(r, cSc))
            If cBl > 0 Then bl = ImpTxt(v(r, cBl))
            k = 0
            On Error Resume Next
            If cBl > 0 And cSc > 0 Then
                k = mF("k" & Norm(bl) & "|" & Norm(sc) & "|" & Norm(ap))
            ElseIf cSc > 0 Then
                k = mS("k" & Norm(sc) & "|" & Norm(ap))
            Else
                k = mA("k" & Norm(ap))
            End If
            On Error GoTo eh
            If k > 0 And cBl = 0 Or k > 0 And cSc = 0 Then
                found = False
                On Error Resume Next
                If cSc > 0 Then
                    found = (qS("k" & Norm(sc) & "|" & Norm(ap)) = 1)
                Else
                    found = (qA("k" & Norm(ap)) = 1)
                End If
                On Error GoTo eh
                If found Then k = 0
            End If
            If k = 0 Then
                nBad = nBad + 1
                If nBad <= 6 Then bad = bad & " " & ap & IIf(sc <> "", "/sc." & sc, "") & ";"
            Else
                nOk = nOk + 1
                If cAR > 0 Then
                    x = ImpNum(v(r, cAR), ok)
                    If ok Then
                        resR(k) = resR(k) + x
                        hasR(k) = True
                    End If
                End If
                If cAC > 0 Then
                    x = ImpNum(v(r, cAC), ok)
                    If ok Then
                        resC(k) = resC(k) + x
                        hasC(k) = True
                    End If
                End If
            End If
        End If
    Next r
    wb.Close False
    Set wb = Nothing
    DbWb.Activate
    If nOk = 0 Then
        FastOff
        FaMsg "Niciun rand din fisier nu s-a potrivit cu apartamentele asociatiei (" & nBad & " negasite:" & bad & ").", False
        Exit Sub
    End If
    CtImport aid, d
    Set wc = DbWb.Worksheets(SH_CT)
    nq = LoadBlk(wc, cv, 7)
    Set idr = New Collection
    For r = 2 To nq
        If VS(cv, r, 1) = CStr(aid) And VDt(cv, r, 2, dd) Then
            If Year(dd) = Year(d) And Month(dd) = Month(d) And VD(cv, r, 3) > 0 Then
                On Error Resume Next
                idr.Add r, "k" & Norm(VS(cv, r, 6))
                On Error GoTo eh
            End If
        End If
    Next r
    ReDim ext(1 To m + 1, 1 To 7)
    For i = 1 To m
        If hasR(i) Or hasC(i) Then
            key = AptKey(pv, rws(i - 1))
            k = 0
            On Error Resume Next
            k = idr("k" & Norm(key))
            On Error GoTo eh
            If k > 0 Then
                If hasR(i) Then cv(k, 4) = resR(i)
                If hasC(i) Then cv(k, 5) = resC(i)
            Else
                ne = ne + 1
                ext(ne, 1) = aid
                ext(ne, 2) = d
                ext(ne, 3) = 1
                If hasR(i) Then ext(ne, 4) = resR(i)
                If hasC(i) Then ext(ne, 5) = resC(i)
                ext(ne, 6) = key
            End If
        Else
            nMiss = nMiss + 1
        End If
    Next i
    If nq >= 2 Then wc.Range(wc.Cells(2, 1), wc.Cells(nq, 7)).Value = cv
    If ne > 0 Then
        wc.Range(wc.Cells(nq + 1, 1), wc.Cells(nq + ne, 7)).Value = ext
        wc.Range(wc.Cells(nq + 1, 2), wc.Cells(nq + ne, 2)).NumberFormat = "mm.yyyy"
    End If
    If nBad > 0 Or nMiss > 0 Then
        If SheetExists("RAPORT_IMPORT") Then
            Set wr = DbWb.Worksheets("RAPORT_IMPORT")
            wr.Cells.Clear
        Else
            Set wr = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
            wr.Name = "RAPORT_IMPORT"
        End If
        wr.Cells(1, 1).Value = "RAPORT IMPORT CITIRI - " & CellS(WsA(), AsRowOf(aid), 2) & " - " & Format$(d, "mm.yyyy")
        wr.Cells(1, 1).Font.Bold = True
        wr.Cells(2, 1).Value = "Importate: " & nOk & " randuri | negasite in asociatie: " & nBad & " | apartamente fara citire in fisier: " & nMiss
        rr = 4
        wr.Cells(rr, 1).Value = "Apartamente din asociatie FARA citire in fisier:"
        wr.Cells(rr, 1).Font.Bold = True
        For i = 1 To m
            If Not (hasR(i) Or hasC(i)) Then
                rr = rr + 1
                wr.Cells(rr, 1).Value = "Bloc " & VS(pv, rws(i - 1), 3) & " / Scara " & VS(pv, rws(i - 1), 4) & " / Ap. " & VS(pv, rws(i - 1), 5) & " - " & Trim$(VS(pv, rws(i - 1), 6) & " " & VS(pv, rws(i - 1), 7))
            End If
        Next i
        wr.Columns(1).ColumnWidth = 70
    End If
    Application.DisplayAlerts = False
    If SheetExists("CT_" & aid) Then DbWb.Worksheets("CT_" & aid).Delete
    Application.DisplayAlerts = True
    FastOff
    btnFaCt_Click
    FaMsg "Import: " & nOk & " randuri potrivite" & IIf(nBad > 0, ", " & nBad & " negasite (" & Trim$(bad) & ")", "") & IIf(nMiss > 0, ", " & nMiss & " apartamente fara citire", "") & IIf(nBad + nMiss > 0, " - vezi foaia RAPORT_IMPORT.", "."), (nBad + nMiss = 0)
    Exit Sub
eh:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    Application.DisplayAlerts = True
    FastReset
    FaMsg "Eroare la import: " & Err.Description, False
End Sub


' ------------------------------------------------------------
'  Inchidere
' ------------------------------------------------------------

' ============================================================
'  Faza 5: setari, jurnal intretinere, incasari, restante, penalizari
' ============================================================

Private Function SetAll(ByVal aid As Long) As Collection
    Dim c As Collection, v As Variant, n As Long, r As Long
    Set c = New Collection
    n = LoadBlk(DbWb.Worksheets(SH_SE), v, 3)
    On Error Resume Next
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then c.Add VS(v, r, 3), "k" & VS(v, r, 2)
    Next r
    On Error GoTo 0
    Set SetAll = c
End Function

Private Function SetFrom(ByVal c As Collection, ByVal k As String, ByVal def As String) As String
    SetFrom = def
    On Error Resume Next
    SetFrom = c("k" & k)
    On Error GoTo 0
End Function

Private Sub SetPut(ByVal aid As Long, ByVal k As String, ByVal sv As String)
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_SE)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) And CellS(ws, r, 2) = k Then
            ws.Cells(r, 3).NumberFormat = "@"
            ws.Cells(r, 3).Value = sv
            Exit Sub
        End If
    Next r
    r = n + 1
    ws.Cells(r, 1).Value = aid
    ws.Cells(r, 2).NumberFormat = "@"
    ws.Cells(r, 2).Value = k
    ws.Cells(r, 3).NumberFormat = "@"
    ws.Cells(r, 3).Value = sv
End Sub

Private Function ListaExista(ByVal aid As Long, ByVal d As Date) As Boolean
    Dim v As Variant, n As Long, r As Long, dd As Date
    n = LoadBlk(DbWb.Worksheets(SH_LG), v, 5)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    ListaExista = True
                    Exit Function
                End If
            End If
        End If
    Next r
End Function

' noteaza in jurnal refacerea listei (totaluri inainte / dupa) si memoreaza data emiterii; apelat inainte de LedgerPut
Private Function ListaJurnal(ByVal aid As Long, ByVal d As Date, ByRef lk() As String, ByRef lt() As Double, ByVal m As Long, ByVal motiv As String, ByVal oldDt As String) As String
    Dim v As Variant, n As Long, r As Long, i As Long, dd As Date, dic As Object, oldT As Double, newT As Double, nCh As Long, w As Worksheet, o As Double
    If motiv <> "" Then
        Set dic = CreateObject("Scripting.Dictionary")
        n = LoadBlk(DbWb.Worksheets(SH_LG), v, 5)
        For r = 2 To n
            If VS(v, r, 1) = CStr(aid) Then
                If VDt(v, r, 2, dd) Then
                    If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                        dic(VS(v, r, 3)) = VD(v, r, 4)
                        oldT = oldT + VD(v, r, 4)
                    End If
                End If
            End If
        Next r
        For i = 1 To m
            newT = newT + lt(i)
            o = 0
            If dic.Exists(lk(i)) Then o = dic(lk(i))
            If Abs(o - lt(i)) > 0.005 Then nCh = nCh + 1
        Next i
        Set w = DbWb.Worksheets(SH_MD)
        r = LastRow(w) + 1
        w.Cells(r, 1).Value = Format$(Now, "dd.mm.yyyy hh:nn")
        w.Cells(r, 2).Value = aid
        w.Cells(r, 3).NumberFormat = "@"
        w.Cells(r, 3).Value = Format$(d, "mm.yyyy")
        w.Cells(r, 4).Value = motiv
        w.Cells(r, 5).NumberFormat = "@"
        w.Cells(r, 5).Value = oldDt
        w.Cells(r, 6).Value = nCh
        w.Cells(r, 7).Value = oldT
        w.Cells(r, 8).Value = newT
        w.Cells(r, 9).Value = newT - oldT
        w.Range(w.Cells(r, 7), w.Cells(r, 9)).NumberFormat = "0.00"
        ListaJurnal = " Lista reemisa: " & nCh & " apartamente cu total schimbat, diferenta " & Format$(newT - oldT, "0.00") & " lei (jurnal: foaia " & SH_MD & ")."
    End If
    SetPut aid, "lista_" & Format$(d, "yyyymm"), Format$(Date, "dd.mm.yyyy")
End Function

Private Sub LedgerPut(ByVal aid As Long, ByVal d As Date, ByRef lk() As String, ByRef lt() As Double, ByRef lf() As Double, ByVal m As Long)
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, k As Long, o() As Variant, dd As Date, i As Long
    Dim skip As Boolean, keep As Long
    Set ws = DbWb.Worksheets(SH_LG)
    n = LastRow(ws)
    If n >= 2 Then v = BlkC(ws, n, 5)
    For r = 2 To n
        skip = False
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then skip = True
            End If
        End If
        If Not skip Then keep = keep + 1
    Next r
    ReDim o(1 To keep + m, 1 To 5)
    k = 0
    For r = 2 To n
        skip = False
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then skip = True
            End If
        End If
        If Not skip Then
            k = k + 1
            o(k, 1) = v(r, 1)
            o(k, 2) = v(r, 2)
            o(k, 3) = v(r, 3)
            o(k, 4) = v(r, 4)
            o(k, 5) = v(r, 5)
        End If
    Next r
    For i = 1 To m
        k = k + 1
        o(k, 1) = aid
        o(k, 2) = DateSerial(Year(d), Month(d), 1)
        o(k, 3) = lk(i)
        o(k, 4) = lt(i)
        o(k, 5) = lf(i)
    Next i
    If n >= 2 Then ws.Range(ws.Cells(2, 1), ws.Cells(n, 5)).ClearContents
    If k > 0 Then
        ws.Range(ws.Cells(2, 3), ws.Cells(k + 1, 3)).NumberFormat = "@"
        ws.Range(ws.Cells(2, 2), ws.Cells(k + 1, 2)).NumberFormat = "mm.yyyy"
        ws.Range(ws.Cells(2, 4), ws.Cells(k + 1, 5)).NumberFormat = "0.00"
        ws.Cells(2, 1).Resize(k, 5).Value = o
    End If
End Sub

Private Sub CalcRest(ByVal aid As Long, ByVal dLim As Date, ByVal asOf As Date, ByRef pv As Variant, ByRef rws() As Long, _
                     ByVal m As Long, ByRef rest() As Double, ByRef pen() As Double, ByRef tChg() As Double, ByRef tPay() As Double)
    Dim rate As Double, grace As Long, zs As Long, ds As Date, hasDs As Boolean, ar As Long
    Dim lv As Variant, nl As Long, iv As Variant, ni As Long, dl As Object, dp As Object, dq As Object
    Dim i As Long, r As Long, q As Long, j As Long, t As Long, k As String, dd As Date, parts() As String
    Dim cD() As Date, cA() As Double, cP() As Double, cN() As Double, nC As Long, cF() As Double, fct As Double, frIn As Boolean
    Dim pD() As Date, pA() As Double, nP As Long, rmn As Double, take As Double, late As Long, ptr As Long
    Dim credit As Double, payTot As Double, sumU As Double, sumPen As Double, sumC As Double, u As Double, capP As Double, stopD As Long
    ReDim rest(1 To m)
    ReDim pen(1 To m)
    ReDim tChg(1 To m)
    ReDim tPay(1 To m)
    ar = AsRowOf(aid)
    rate = ToD(CellS(WsA(), ar, 17)) / 100
    grace = CLng(ToD(CellS(WsA(), ar, 16)))
    zs = CLng(ToD(CellS(WsA(), ar, 15)))
    hasDs = LunaOf(aid, ds)
    frIn = PenFrIn(aid)
    capP = PenCapPct(aid) / 100
    stopD = PenStopD(aid)
    Set dl = CreateObject("Scripting.Dictionary")
    Set dp = CreateObject("Scripting.Dictionary")
    Set dq = CreateObject("Scripting.Dictionary")
    dl.CompareMode = 1
    dp.CompareMode = 1
    dq.CompareMode = 1
    nl = LoadBlk(DbWb.Worksheets(SH_LG), lv, 5)
    For r = 2 To nl
        If VS(lv, r, 1) = CStr(aid) Then
            If VDt(lv, r, 2, dd) Then
                If dd < dLim Then
                    k = VS(lv, r, 3)
                    If dl.Exists(k) Then
                        dl(k) = dl(k) & "," & CStr(r)
                    Else
                        dl.Add k, CStr(r)
                    End If
                End If
            End If
        End If
    Next r
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For r = 2 To ni
        If VS(iv, r, 2) = CStr(aid) Then
            If VDt(iv, r, 4, dd) Then
                If dd <= asOf Then
                    k = VS(iv, r, 3)
                    If Norm(VS(iv, r, 6)) = "penalizari" Then
                        If dq.Exists(k) Then
                            dq(k) = dq(k) + VD(iv, r, 5)
                        Else
                            dq.Add k, VD(iv, r, 5)
                        End If
                    ElseIf Norm(VS(iv, r, 6)) = "intretinere" Then
                        If dp.Exists(k) Then
                            dp(k) = dp(k) & "," & CStr(r)
                        Else
                            dp.Add k, CStr(r)
                        End If
                    End If
                End If
            End If
        End If
    Next r
    For i = 1 To m
        r = rws(i - 1)
        k = AptKey(pv, r)
        nC = 0
        nP = 0
        ReDim cD(0 To 300)
        ReDim cA(0 To 300)
        ReDim cP(0 To 300)
        ReDim cN(0 To 300)
        ReDim cF(0 To 300)
        ReDim pD(0 To 300)
        ReDim pA(0 To 300)
        If hasDs Then
            If dLim >= ds And VD(pv, r, 19) > 0 Then
                cD(0) = ds
                cA(0) = VD(pv, r, 19)
                nC = 1
            End If
        End If
        If dl.Exists(k) Then
            parts = Split(CStr(dl(k)), ",")
            For q = 0 To UBound(parts)
                j = CLng(parts(q))
                If VDt(lv, j, 2, dd) And nC < 300 Then
                    dd = DateSerial(Year(dd), Month(dd) + 1, 1) + zs
                    t = nC
                    Do While t > 0
                        If cD(t - 1) <= dd Then Exit Do
                        cD(t) = cD(t - 1)
                        cA(t) = cA(t - 1)
                        cF(t) = cF(t - 1)
                        t = t - 1
                    Loop
                    cD(t) = dd
                    cA(t) = VD(lv, j, 4)
                    cF(t) = IIf(frIn, 0, VD(lv, j, 5))
                    nC = nC + 1
                End If
            Next q
        End If
        If dp.Exists(k) Then
            parts = Split(CStr(dp(k)), ",")
            For q = 0 To UBound(parts)
                j = CLng(parts(q))
                If VDt(iv, j, 4, dd) And nP < 300 Then
                    t = nP
                    Do While t > 0
                        If pD(t - 1) <= dd Then Exit Do
                        pD(t) = pD(t - 1)
                        pA(t) = pA(t - 1)
                        t = t - 1
                    Loop
                    pD(t) = dd
                    pA(t) = VD(iv, j, 5)
                    nP = nP + 1
                End If
            Next q
        End If
        ptr = 0
        credit = 0
        payTot = 0
        For q = 0 To nP - 1
            rmn = pA(q)
            payTot = payTot + rmn
            Do While rmn > 0.005 And ptr < nC
                take = cA(ptr) - cP(ptr)
                If take > rmn Then take = rmn
                late = CLng(pD(q) - cD(ptr)) - grace
                fct = 1
                If cA(ptr) > 0.005 Then fct = (cA(ptr) - cF(ptr)) / cA(ptr)
                If late > 0 Then cN(ptr) = cN(ptr) + take * fct * rate * PenDays(late, stopD)
                cP(ptr) = cP(ptr) + take
                rmn = rmn - take
                If cA(ptr) - cP(ptr) <= 0.005 Then ptr = ptr + 1
            Loop
            If rmn > 0.005 Then credit = credit + rmn
        Next q
        sumU = 0
        sumPen = 0
        sumC = 0
        For q = 0 To nC - 1
            u = cA(q) - cP(q)
            If u < 0.005 Then u = 0
            late = CLng(asOf - cD(q)) - grace
            fct = 1
            If cA(q) > 0.005 Then fct = (cA(q) - cF(q)) / cA(q)
            If late > 0 And u > 0 Then cN(q) = cN(q) + u * fct * rate * PenDays(late, stopD)
            If cN(q) > (cA(q) - cF(q)) * capP Then cN(q) = (cA(q) - cF(q)) * capP
            sumU = sumU + u
            sumPen = sumPen + cN(q)
            sumC = sumC + cA(q)
        Next q
        If hasDs Then
            If dLim >= ds Then sumPen = sumPen + VD(pv, r, 20)
        End If
        If dq.Exists(k) Then sumPen = sumPen - dq(k)
        If sumPen < 0 Then sumPen = 0
        rest(i) = Round(sumU - credit, 2)
        pen(i) = Round(sumPen, 2)
        tChg(i) = Round(sumC, 2)
        tPay(i) = Round(payTot, 2)
    Next i
End Sub

' ------------------------------------------------------------
'  Coloane lista de cheltuieli (definitii, aplicare, panou)
' ------------------------------------------------------------

Private Function ColDefs(ByVal aid As Long, ByVal d As Date, ByRef k() As String, ByRef h() As String) As Long
    Dim fv As Variant, nf As Long, r As Long, dd As Date, cats() As String, md() As String, nc As Long, ci As Long, n As Long
    ReDim k(1 To 200)
    ReDim h(1 To 200)
    ReDim cats(0 To 60)
    ReDim md(0 To 60)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    For ci = 0 To nc - 1
                        If Norm(cats(ci)) = Norm(VS(fv, r, 8)) Then Exit For
                    Next ci
                    If ci >= nc And nc < 60 Then
                        cats(nc) = VS(fv, r, 8)
                        md(nc) = Norm(EffMode(aid, cats(nc), VS(fv, r, 10)))
                        nc = nc + 1
                    End If
                End If
            End If
        End If
    Next r
    n = 0
    n = n + 1: k(n) = "nr": h(n) = "Nr."
    n = n + 1: k(n) = "bloc": h(n) = "Bloc"
    n = n + 1: k(n) = "scara": h(n) = "Scara"
    n = n + 1: k(n) = "ap": h(n) = "Ap."
    n = n + 1: k(n) = "prop": h(n) = "Proprietar"
    n = n + 1: k(n) = "pers": h(n) = "Nr. persoane"
    n = n + 1: k(n) = "cota": h(n) = "Cota parte %"
    For ci = 0 To nc - 1
        Select Case md(ci)
            Case "consum apa rece", "consum apa calda"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|citit": h(n) = cats(ci) & " - citit apometre (mc)"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|dif": h(n) = cats(ci) & " - diferenta repartizata (mc)"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|tot": h(n) = cats(ci) & " - total (mc)"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|val": h(n) = cats(ci) & " - valoare (lei)"
            Case "consum agent termic"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|tot": h(n) = cats(ci) & " - total (mc)"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|val": h(n) = cats(ci) & " - valoare (lei)"
            Case "incalzire (pe tip)"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|set": h(n) = cats(ci) & " - SET / suprafata (mp)"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|tip": h(n) = cats(ci) & " - tip incalzire"
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|val": h(n) = cats(ci) & " - valoare (lei)"
            Case Else
                n = n + 1: k(n) = "c|" & Norm(cats(ci)) & "|val": h(n) = cats(ci) & " (lei)"
        End Select
    Next ci
    n = n + 1: k(n) = "total": h(n) = "Total cheltuieli luna"
    n = n + 1: k(n) = "rest": h(n) = "Restanta"
    n = n + 1: k(n) = "pen": h(n) = "Penalizari"
    n = n + 1: k(n) = "plata": h(n) = "TOTAL DE PLATA"
    n = n + 1: k(n) = "sfr": h(n) = "Sold fond rulment la inceput de luna (informativ)"
    ColDefs = n
End Function

Private Function IsValKey(ByVal s As String) As Boolean
    IsValKey = (Left$(s, 2) = "c|" And Right$(s, 4) = "|val")
End Function

Private Sub ApplyCfg(ByVal wl As Worksheet, ByVal aid As Long, ByRef lastC As Long, ByRef kk() As String, ByVal rwTot As Long)
    Dim sc As Collection, j As Long, t As Long, g As String, gl() As String, gn As Long, gi As Long, f As String
    Dim pos As Long, c1 As Long, found As Boolean, mem() As Long, nm As Long, kv As String
    Set sc = SetAll(aid)
    ReDim gl(0 To 30)
    For j = 1 To lastC
        If IsValKey(kk(j)) Then
            g = SetFrom(sc, "cl_grp|" & kk(j), "")
            If g <> "" Then
                found = False
                For gi = 0 To gn - 1
                    If Norm(gl(gi)) = Norm(g) Then found = True
                Next gi
                If Not found And gn < 30 Then
                    gl(gn) = g
                    gn = gn + 1
                End If
            End If
        End If
    Next j
    For gi = 0 To gn - 1
        pos = 0
        nm = 0
        ReDim mem(0 To lastC)
        For j = 1 To lastC
            If IsValKey(kk(j)) Then
                If Norm(SetFrom(sc, "cl_grp|" & kk(j), "")) = Norm(gl(gi)) Then
                    If pos = 0 Then pos = j
                    mem(nm) = j
                    nm = nm + 1
                End If
            End If
        Next j
        If nm > 0 Then
            wl.Columns(pos + 1).Insert
            For t = lastC To pos + 1 Step -1
                kk(t + 1) = kk(t)
            Next t
            kk(pos + 1) = "g|" & gl(gi)
            lastC = lastC + 1
            f = "="
            For j = 0 To nm - 1
                c1 = mem(j)
                If c1 > pos Then c1 = c1 + 1
                If j > 0 Then f = f & "+"
                f = f & wl.Cells(6, c1).Address(False, False)
            Next j
            wl.Cells(5, pos + 1).Value = gl(gi) & " (lei)"
            wl.Range(wl.Cells(6, pos + 1), wl.Cells(rwTot - 1, pos + 1)).Formula = f
            wl.Cells(rwTot, pos + 1).Formula = "=SUM(" & wl.Cells(6, pos + 1).Address(False, False) & ":" & wl.Cells(rwTot - 1, pos + 1).Address(False, False) & ")"
            wl.Range(wl.Cells(6, pos + 1), wl.Cells(rwTot, pos + 1)).NumberFormat = "0.00"
            wl.Columns(pos + 1).ColumnWidth = 15
        End If
    Next gi
    For j = 1 To lastC
        kv = kk(j)
        If kv = "nr" Or kv = "prop" Then
            wl.Columns(j).Hidden = False
        ElseIf Left$(kv, 2) = "g|" Then
            If SetFrom(sc, "cl_vis|" & kv, "1") = "0" Then wl.Columns(j).Hidden = True
        Else
            If SetFrom(sc, "cl_vis|" & kv, "1") = "0" Then wl.Columns(j).Hidden = True
            If IsValKey(kv) Then
                If SetFrom(sc, "cl_grp|" & kv, "") <> "" Then wl.Columns(j).Hidden = True
            End If
        End If
    Next j
End Sub

Private Sub BuildCl(ByVal pg As Object)
    Dim c As Object
    Set frCl = FrameOver(pg, "frCl")
    Set c = MkLbl(frCl, "lblClTitle", "Coloanele listei de cheltuieli", 10, 6, 800, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(frCl, "lblClNote", "Bifeaza coloanele care sa apara pe lista (pentru luna aleasa). Coloanele cu valori in lei pot fi CUPLATE: da acelorasi coloane acelasi nume de grup (ex. Apa) si se aduna intr-o singura coloana; fara grup = de sine statatoare. Nr. si Proprietar sunt mereu afisate; primele 5 coloane raman fixate la derulare.", 10, 28, 306, 84)
    c.ForeColor = RGB(89, 89, 89)
    MkLbl frCl, "lbCl1", "Coloana in lei de cuplat", 10, 118, 306, 12
    MkCbo frCl, "cboClCol", 10, 131, 306, 18, False
    MkLbl frCl, "lbCl2", "Nume grup (ex. Apa, Utilitati)", 10, 156, 306, 12
    MkTxt frCl, "txtClGrp", 10, 169, 306, 18
    Set btnClSetG = MkBtn(frCl, "btnClSetG", "Pune coloana in grup", 10, 194, 150, 24)
    Set btnClClrG = MkBtn(frCl, "btnClClrG", "Scoate din grup", 166, 194, 150, 24)
    Set btnClAll = MkBtn(frCl, "btnClAll", "Bifeaza toate", 10, 226, 150, 24)
    Set btnClNone = MkBtn(frCl, "btnClNone", "Debifeaza (optionale)", 166, 226, 150, 24)
    Set c = MkLbl(frCl, "lblClMsg", "", 10, 258, 306, 40)
    c.ForeColor = RGB(0, 120, 0)
    MkChk frCl, "chkClScara", "Lista de plata pe scari (pagina noua pentru fiecare scara)", 10, 336, 306, 36
    Ctl("chkClScara").WordWrap = True
    Set btnClClose = MkBtn(frCl, "btnClClose", "Salveaza si inapoi >>", 10, 386, 306, 24)
    ColHead frCl, "hC", 28, 332, "Coloana", 330
    ColHead frCl, "hC", 28, 664, "Grup (cuplare)", 150
    Set lstCl = frCl.Controls.Add("Forms.ListBox.1", "lstCl", True)
    lstCl.Left = 330
    lstCl.Top = 42
    lstCl.Width = 496
    lstCl.Height = 340
    lstCl.ColumnCount = 2
    lstCl.ColumnWidths = "340;150"
    lstCl.ListStyle = 1
    lstCl.MultiSelect = 1
    reg.Add lstCl, "lstCl"
    frCl.Visible = False
End Sub

Private Sub btnFaCl_Click()
    Dim aid As Long, d As Date, sc As Collection, i As Long, hh() As String, old As Boolean, g As String, nv As Long
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna (ll.aaaa) - coloanele depind de facturile lunii.", False
        Exit Sub
    End If
    old = busy
    busy = True
    clN = ColDefs(aid, d, clK, hh)
    ReDim clH(1 To clN + 1)
    ReDim clG(1 To clN + 1)
    ReDim clV(0 To clN + 1)
    Set sc = SetAll(aid)
    Ctl("lstCl").Clear
    Ctl("cboClCol").Clear
    For i = 1 To clN
        clH(i) = hh(i)
        Ctl("lstCl").AddItem hh(i)
        g = ""
        If IsValKey(clK(i)) Then
            g = SetFrom(sc, "cl_grp|" & clK(i), "")
            Ctl("cboClCol").AddItem hh(i)
            nv = nv + 1
            clV(nv) = i
        End If
        clG(i) = g
        If g <> "" Then Ctl("lstCl").List(i - 1, 1) = g
        If clK(i) = "nr" Or clK(i) = "prop" Then
            Ctl("lstCl").Selected(i - 1) = True
        Else
            Ctl("lstCl").Selected(i - 1) = (SetFrom(sc, "cl_vis|" & clK(i), "1") <> "0")
        End If
    Next i
    clNv = nv
    If nv > 0 Then Ctl("cboClCol").ListIndex = 0
    SetT "txtClGrp", ""
    Ctl("lblClMsg").Caption = ""
    Ctl("chkClScara").Value = (SetFrom(sc, "lista_scara", "0") = "1")
    busy = old
    PageVis ncFa, False
    frCl.Visible = True
    frCl.ZOrder 0
End Sub

Private Sub btnClSetG_Click()
    Dim i As Long, aid As Long, g As String
    aid = SelAsId()
    If Ctl("cboClCol").ListIndex < 0 Then Exit Sub
    g = Gt("txtClGrp")
    If g = "" Then
        Ctl("lblClMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblClMsg").Caption = "Scrie mai intai numele grupului."
        Exit Sub
    End If
    i = clV(Ctl("cboClCol").ListIndex + 1)
    clG(i) = g
    Ctl("lstCl").List(i - 1, 1) = g
    SetPut aid, "cl_grp|" & clK(i), g
    Ctl("lblClMsg").ForeColor = RGB(0, 120, 0)
    Ctl("lblClMsg").Caption = "Coloana este in grupul '" & g & "'. Coloanele cu acelasi grup se aduna intr-una singura."
End Sub

Private Sub btnClClrG_Click()
    Dim i As Long, aid As Long
    aid = SelAsId()
    If Ctl("cboClCol").ListIndex < 0 Then Exit Sub
    i = clV(Ctl("cboClCol").ListIndex + 1)
    clG(i) = ""
    Ctl("lstCl").List(i - 1, 1) = ""
    SetPut aid, "cl_grp|" & clK(i), ""
    Ctl("lblClMsg").ForeColor = RGB(0, 120, 0)
    Ctl("lblClMsg").Caption = "Coloana este din nou de sine statatoare."
End Sub

Private Sub btnClAll_Click()
    Dim i As Long
    For i = 0 To clN - 1
        Ctl("lstCl").Selected(i) = True
    Next i
End Sub

Private Sub btnClNone_Click()
    Dim i As Long
    For i = 1 To clN
        If clK(i) = "nr" Or clK(i) = "prop" Or clK(i) = "total" Or clK(i) = "plata" Then
            Ctl("lstCl").Selected(i - 1) = True
        Else
            Ctl("lstCl").Selected(i - 1) = False
        End If
    Next i
End Sub

Private Sub btnClClose_Click()
    Dim i As Long, aid As Long
    aid = SelAsId()
    FastOn
    SetPut aid, "lista_scara", IIf(Ctl("chkClScara").Value, "1", "0")
    For i = 1 To clN
        If clK(i) <> "nr" And clK(i) <> "prop" Then
            SetPut aid, "cl_vis|" & clK(i), IIf(Ctl("lstCl").Selected(i - 1), "1", "0")
        End If
    Next i
    FastOff
    frCl.Visible = False
    PageVis ncFa, True
    FaMsg "Coloanele au fost salvate. Apasa 'Repartizeaza luna' ca sa se aplice pe lista.", True
End Sub

' ------------------------------------------------------------
'  Pagina 5: Incasari, restante, penalizari
' ------------------------------------------------------------


Private Sub InMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblInMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblInMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblInMsg").Caption = t
    On Error Resume Next
    Ctl("lblDcMsg").Caption = t
    Ctl("lblDcMsg").ForeColor = Ctl("lblInMsg").ForeColor
    On Error GoTo 0
End Sub

Private Sub RefreshIn()
    Dim aid As Long, old As Boolean, pv As Variant, rws() As Long, m As Long, i As Long, r As Long, ar As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double, keep As Long
    old = busy
    busy = True
    keep = inCur
    inHitN = 0
    Ctl("lstInAp").Clear
    Ctl("lstInPl").Clear
    inN = 0
    inCur = -1
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblInAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia din bara de sus)."
        busy = old
        Exit Sub
    End If
    ar = AsRowOf(aid)
    Ctl("lblInAs").Caption = "Asociatia: " & CellS(WsA(), ar, 2)
    If Gt("txtInData") = "" Then SetT "txtInData", Format$(Date, "dd.mm.yyyy")
    FmtLoad
    Ctl("lblInNote").Caption = "Penalizare: " & CellS(WsA(), ar, 17) & " % / zi, perioada de gratie " & CellS(WsA(), ar, 16) & " zile, scadenta " & CellS(WsA(), ar, 15) & " zile (se modifica in Contabilitate > Setari contabile). Incasarile se aloca automat pe cea mai veche datorie. Restantele se calculeaza din listele repartizate lunar (pasul 4)."
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        busy = old
        Exit Sub
    End If
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    ReDim inK(0 To m - 1)
    For i = 1 To m
        r = rws(i - 1)
        inK(i - 1) = AptKey(pv, r)
        Ctl("lstInAp").AddItem VS(pv, r, 3)
        Ctl("lstInAp").List(i - 1, 1) = VS(pv, r, 4)
        Ctl("lstInAp").List(i - 1, 2) = VS(pv, r, 5)
        Ctl("lstInAp").List(i - 1, 3) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
        Ctl("lstInAp").List(i - 1, 4) = Format$(rest(i), "0.00")
        Ctl("lstInAp").List(i - 1, 5) = Format$(pen(i), "0.00")
        Ctl("lstInAp").List(i - 1, 6) = Format$(rest(i) + pen(i), "0.00")
    Next i
    inN = m
    If keep >= 0 And keep < m Then
        Ctl("lstInAp").ListIndex = keep
        inCur = keep
        InSelInfo
    Else
        Ctl("lblInAp").Caption = "Alege un apartament din lista"
        Ctl("lblInSold").Caption = ""
    End If
    busy = old
End Sub

Private Sub InSelInfo()
    Dim i As Long
    i = inCur
    If i < 0 Or i >= inN Then Exit Sub
    Ctl("lblInAp").Caption = "Bloc " & Ctl("lstInAp").List(i, 0) & " / Sc. " & Ctl("lstInAp").List(i, 1) & " / Ap. " & Ctl("lstInAp").List(i, 2) & " - " & Ctl("lstInAp").List(i, 3)
    If ToD(CStr(Ctl("lstInAp").List(i, 4))) < -0.005 Then
        Ctl("lblInSold").Caption = "Avans cote intretinere: " & Format$(-ToD(CStr(Ctl("lstInAp").List(i, 4))), "0.00") & " lei   |   Penalizari: " & Ctl("lstInAp").List(i, 5) & " lei"
    Else
        Ctl("lblInSold").Caption = "Restanta: " & Ctl("lstInAp").List(i, 4) & " lei   |   Penalizari: " & Ctl("lstInAp").List(i, 5) & " lei   |   TOTAL: " & Ctl("lstInAp").List(i, 6) & " lei"
    End If
    RefreshInPl
End Sub


Private Sub InFindBuild()
    Dim q As String, i As Long, j As Long, dup As Boolean
    inHitN = 0
    inHitK = 0
    If inN <= 0 Then Exit Sub
    ReDim inHit(0 To inN - 1)
    q = Norm(Trim$(Gt("txtInCauta")))
    If q = "" Then Exit Sub
    For i = 0 To inN - 1
        If Norm(CStr(Ctl("lstInAp").List(i, 2))) = q Then
            inHit(inHitN) = i
            inHitN = inHitN + 1
        End If
    Next i
    For i = 0 To inN - 1
        If InStr(1, Norm(CStr(Ctl("lstInAp").List(i, 3))), q) > 0 Then
            dup = False
            For j = 0 To inHitN - 1
                If inHit(j) = i Then dup = True
            Next j
            If Not dup Then
                inHit(inHitN) = i
                inHitN = inHitN + 1
            End If
        End If
    Next i
End Sub

Private Sub InShowHit()
    Dim i As Long
    If Trim$(Gt("txtInCauta")) = "" Then
        InMsg "", True
        Exit Sub
    End If
    If inHitN = 0 Then
        InMsg "Nicio potrivire pentru '" & Trim$(Gt("txtInCauta")) & "'.", False
        Exit Sub
    End If
    i = inHit(inHitK)
    busy = True
    Ctl("lstInAp").ListIndex = i
    busy = False
    inCur = i
    InSelInfo
    InMsg "Potriviri: " & CStr(inHitN) & " (afisat " & CStr(inHitK + 1) & " din " & CStr(inHitN) & "). Apasa Urmatorul pentru alta.", True
End Sub

Private Sub txtInCauta_Change()
    If busy Then Exit Sub
    InFindBuild
    InShowHit
End Sub

Private Sub btnInCaNxt_Click()
    If inHitN = 0 Then InFindBuild
    If inHitN = 0 Then
        InShowHit
        Exit Sub
    End If
    inHitK = inHitK + 1
    If inHitK >= inHitN Then inHitK = 0
    InShowHit
End Sub

Private Sub lstInAp_Click()
    If busy Then Exit Sub
    inCur = Ctl("lstInAp").ListIndex
    InSelInfo
    InMsg "", True
End Sub



Private Sub btnInRap_Click()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, j As Long, t As Long, r As Long, wr As Worksheet, prev As Object, nm As String
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double, arr() As Variant, rw As Long, n As Long
    Dim ord() As Long, tot() As Double, nLn() As Long, oldL() As String, k As Long, nR As Long
    Dim oT() As String, oD() As Date, oA() As Double, oP() As Double, oFnd() As Double, oPnz() As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        InMsg "Asociatia nu are apartamente.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    ReDim ord(1 To m)
    ReDim tot(1 To m)
    ReDim nLn(1 To m)
    ReDim oldL(1 To m)
    For i = 1 To m
        tot(i) = rest(i) + pen(i)
        If tot(i) > 0.005 Then
            n = n + 1
            t = n
            Do While t > 1
                If tot(ord(t - 1)) >= tot(i) Then Exit Do
                ord(t) = ord(t - 1)
                t = t - 1
            Loop
            ord(t) = i
            r = rws(i - 1)
            nR = RestLines(aid, AptKey(pv, r), pv, r, Date, oT, oD, oA, oP, oFnd, oPnz)
            For k = 1 To nR
                If Left$(oT(k), 11) = "Intretinere" Or oT(k) = "Restanta preluata" Then
                    nLn(i) = nLn(i) + 1
                    If oldL(i) = "" Then oldL(i) = oT(k)
                End If
            Next k
        End If
    Next i
    If n = 0 Then
        FastOff
        InMsg "Nu exista apartamente cu restante sau penalizari.", True
        Exit Sub
    End If
    DbWb.Activate
    Set prev = ActiveSheet
    nm = "RESTANTIERI_" & aid
    Set wr = DocSheet(nm, True)
    wr.Cells(1, 1).Value = "LISTA RESTANTIERILOR - " & CellS(WsA(), AsRowOf(aid), 2)
    wr.Cells(1, 1).Font.Bold = True
    wr.Cells(1, 1).Font.Size = 14
    wr.Cells(2, 1).Value = "Situatia la data de " & Format$(Date, "dd.mm.yyyy") & "  |  penalizare " & CellS(WsA(), AsRowOf(aid), 17) & " % / zi, gratie " & CellS(WsA(), AsRowOf(aid), 16) & " zile  |  ordonata descrescator dupa total de plata"
    wr.Range("A4:J4").Value = Array("Nr.", "Bloc", "Scara", "Ap.", "Proprietar", "Luni restante", "Cea mai veche restanta", "Restanta intretinere", "Penalizari", "Total de plata")
    TblHead wr, 4, 1, 10
    ReDim arr(1 To n, 1 To 10)
    wr.Range("B5:D" & (n + 5)).NumberFormat = "@"
    For j = 1 To n
        i = ord(j)
        r = rws(i - 1)
        arr(j, 1) = j
        arr(j, 2) = VS(pv, r, 3)
        arr(j, 3) = VS(pv, r, 4)
        arr(j, 4) = VS(pv, r, 5)
        arr(j, 5) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
        arr(j, 6) = nLn(i)
        arr(j, 7) = oldL(i)
        arr(j, 8) = rest(i)
        arr(j, 9) = pen(i)
        arr(j, 10) = tot(i)
    Next j
    wr.Range("A5").Resize(n, 10).Value = arr
    rw = n + 5
    wr.Cells(rw, 5).Value = "TOTAL (" & CStr(n) & " din " & CStr(m) & " apartamente)"
    For i = 8 To 10
        wr.Cells(rw, i).Formula = "=SUM(" & wr.Cells(5, i).Address(False, False) & ":" & wr.Cells(rw - 1, i).Address(False, False) & ")"
    Next i
    wr.Range(wr.Cells(5, 8), wr.Cells(rw, 10)).NumberFormat = "#,##0.00"
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 10)).Font.Bold = True
    wr.Range(wr.Cells(4, 1), wr.Cells(rw, 10)).Borders.LineStyle = 1
    wr.Columns(1).ColumnWidth = 5
    wr.Columns(2).ColumnWidth = 7
    wr.Columns(3).ColumnWidth = 7
    wr.Columns(4).ColumnWidth = 7
    wr.Columns(5).ColumnWidth = 30
    wr.Columns(6).ColumnWidth = 9
    wr.Columns(7).ColumnWidth = 24
    wr.Range(wr.Columns(8), wr.Columns(10)).ColumnWidth = 15
    wr.Rows(4).RowHeight = 34
    SignBlock wr, rw + 3, aid
    DbWb.Activate: prev.Activate
    FastOff
    InMsg "Lista restantierilor (" & n & " apartamente) in foaia " & nm & PrTail(PrintDirect(wr)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la raport: " & Err.Description, False
End Sub

'  Liniile datoriilor neachitate ale unui apartament, la data asOf (aceeasi regula ca in CalcRest):
'  platile se aloca pe cea mai veche datorie; penalizarea pe datorie nu depaseste baza ei.
Private Function RestLines(ByVal aid As Long, ByVal key As String, ByRef pv As Variant, ByVal r As Long, ByVal asOf As Date, _
                           ByRef oT() As String, ByRef oD() As Date, ByRef oA() As Double, ByRef oP() As Double, ByRef oFnd() As Double, ByRef oPnz() As Double) As Long
    Dim cD() As Date, cA() As Double, cT() As String, cF() As Double, cP() As Double, cN() As Double, nC As Long
    Dim pD() As Date, pA() As Double, nP As Long, iv As Variant, ni As Long, i As Long, q As Long, t As Long, dd As Date
    Dim rate As Double, grace As Long, frIn As Boolean, fct As Double, rmn As Double, take As Double, late As Long, ptr As Long, u As Double, n As Long, ar As Long, capP As Double, stopD As Long
    ar = AsRowOf(aid)
    capP = PenCapPct(aid) / 100
    stopD = PenStopD(aid)
    rate = ToD(CellS(WsA(), ar, 17)) / 100
    grace = CLng(ToD(CellS(WsA(), ar, 16)))
    frIn = PenFrIn(aid)
    nC = PenCharges(aid, key, pv, r, cD, cA, cT, cF)
    ReDim cP(0 To 400)
    ReDim cN(0 To 400)
    ReDim pD(0 To 300)
    ReDim pA(0 To 300)
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For i = 2 To ni
        If VS(iv, i, 2) = CStr(aid) And VS(iv, i, 3) = key Then
            If VDt(iv, i, 4, dd) Then
                If dd <= asOf And Norm(VS(iv, i, 6)) = "intretinere" And nP < 300 Then
                    t = nP
                    Do While t > 0
                        If pD(t - 1) <= dd Then Exit Do
                        pD(t) = pD(t - 1)
                        pA(t) = pA(t - 1)
                        t = t - 1
                    Loop
                    pD(t) = dd
                    pA(t) = VD(iv, i, 5)
                    nP = nP + 1
                End If
            End If
        End If
    Next i
    ptr = 0
    For q = 0 To nP - 1
        rmn = pA(q)
        Do While rmn > 0.005 And ptr < nC
            take = cA(ptr) - cP(ptr)
            If take > rmn Then take = rmn
            late = CLng(pD(q) - cD(ptr)) - grace
            fct = 1
            If Not frIn And cA(ptr) > 0.005 Then fct = (cA(ptr) - cF(ptr)) / cA(ptr)
            If late > 0 Then cN(ptr) = cN(ptr) + take * fct * rate * PenDays(late, stopD)
            cP(ptr) = cP(ptr) + take
            rmn = rmn - take
            If cA(ptr) - cP(ptr) <= 0.005 Then ptr = ptr + 1
        Loop
    Next q
    ReDim oT(1 To nC + 1)
    ReDim oD(1 To nC + 1)
    ReDim oA(1 To nC + 1)
    ReDim oP(1 To nC + 1)
    ReDim oFnd(1 To nC + 1)
    ReDim oPnz(1 To nC + 1)
    For i = 0 To nC - 1
        u = cA(i) - cP(i)
        If u > 0.005 Then
            late = CLng(asOf - cD(i)) - grace
            fct = 1
            If Not frIn And cA(i) > 0.005 Then fct = (cA(i) - cF(i)) / cA(i)
            If late > 0 Then cN(i) = cN(i) + u * fct * rate * PenDays(late, stopD)
            If cN(i) > cA(i) * fct * capP + 0.005 Then cN(i) = cA(i) * fct * capP
            n = n + 1
            oT(n) = cT(i)
            oD(n) = cD(i)
            oA(n) = cA(i)
            oP(n) = cP(i)
            oFnd(n) = IIf(cA(i) > 0.005, cF(i) * u / cA(i), 0)
            oPnz(n) = cN(i)
        End If
    Next i
    RestLines = n
End Function

'  Centralizator restante: o pagina pe apartament cu datoriile pe luni (ca in BlocManager)
'  Pagina de restante a unui apartament (folosita de centralizator si de emailuri); intoarce randul urmator liber
Private Function RestPage(ByVal wt As Worksheet, ByVal rw As Long, ByVal aid As Long, ByRef pv As Variant, ByVal r As Long, ByVal restV As Double, ByVal penV As Double, ByVal asOf As Date) As Long
    Dim ar As Long, k As Long, r1 As Long, nR As Long, sU As Double, sPn As Double, dif As Double
    Dim oT() As String, oD() As Date, oA() As Double, oP() As Double, oFnd() As Double, oPnz() As Double
    ar = AsRowOf(aid)
    nR = RestLines(aid, AptKey(pv, r), pv, r, asOf, oT, oD, oA, oP, oFnd, oPnz)
    wt.Cells(rw, 1).Value = CellS(WsA(), ar, 2)
    wt.Cells(rw, 1).Font.Bold = True
    wt.Cells(rw, 1).Font.Size = 13
    wt.Cells(rw + 1, 1).Value = AsInfo(aid)
    wt.Cells(rw + 1, 1).Font.Size = 9
    wt.Cells(rw + 3, 1).Value = "CENTRALIZATOR RESTANTE la " & Format$(asOf, "dd.mm.yyyy")
    wt.Cells(rw + 3, 1).Font.Bold = True
    wt.Cells(rw + 3, 1).Font.Size = 14
    wt.Cells(rw + 4, 1).Value = "Bloc " & VS(pv, r, 3) & ", scara " & VS(pv, r, 4) & ", ap. " & VS(pv, r, 5) & "  -  " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
    wt.Cells(rw + 4, 1).Font.Bold = True
    rw = rw + 6
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 8)).Value = Array("Luna de cheltuieli", "Scadenta", "Datorat (lei)", "Incasat (lei)", "Restanta intretinere", "Din care fond rulment", "Penalizare (lei)", "TOTAL (lei)")
    TblHead wt, rw, 1, 8
    wt.Rows(rw).RowHeight = 30
    r1 = rw + 1
    sU = 0: sPn = 0
    For k = 1 To nR
        rw = rw + 1
        wt.Cells(rw, 1).Value = oT(k)
        wt.Cells(rw, 2).Value = oD(k)
        wt.Cells(rw, 3).Value = oA(k)
        wt.Cells(rw, 4).Value = oP(k)
        wt.Cells(rw, 5).Value = oA(k) - oP(k)
        wt.Cells(rw, 6).Value = oFnd(k)
        wt.Cells(rw, 7).Value = oPnz(k)
        wt.Cells(rw, 8).Formula = "=E" & rw & "+G" & rw
        sU = sU + oA(k) - oP(k)
        sPn = sPn + oPnz(k)
    Next k
    dif = Round(restV - sU, 2)
    If Abs(dif) > 0.005 Then
        rw = rw + 1
        wt.Cells(rw, 1).Value = IIf(dif < 0, "Avans / suma incasata in plus", "Alte datorii preluate")
        wt.Cells(rw, 5).Value = dif
        wt.Cells(rw, 8).Formula = "=E" & rw & "+G" & rw
    End If
    dif = Round(penV - sPn, 2)
    If Abs(dif) > 0.005 Then
        rw = rw + 1
        wt.Cells(rw, 1).Value = "Penalizari preluate / ajustari"
        wt.Cells(rw, 7).Value = dif
        wt.Cells(rw, 8).Formula = "=E" & rw & "+G" & rw
    End If
    If rw < r1 Then rw = r1
    wt.Cells(rw + 1, 1).Value = "TOTAL"
    wt.Cells(rw + 1, 3).Formula = "=SUM(C" & r1 & ":C" & rw & ")"
    wt.Cells(rw + 1, 4).Formula = "=SUM(D" & r1 & ":D" & rw & ")"
    wt.Cells(rw + 1, 5).Formula = "=SUM(E" & r1 & ":E" & rw & ")"
    wt.Cells(rw + 1, 6).Formula = "=SUM(F" & r1 & ":F" & rw & ")"
    wt.Cells(rw + 1, 7).Formula = "=SUM(G" & r1 & ":G" & rw & ")"
    wt.Cells(rw + 1, 8).Formula = "=SUM(H" & r1 & ":H" & rw & ")"
    wt.Range(wt.Cells(rw + 1, 1), wt.Cells(rw + 1, 8)).Font.Bold = True
    wt.Range(wt.Cells(r1, 2), wt.Cells(rw, 2)).NumberFormat = "dd.mm.yyyy"
    wt.Range(wt.Cells(r1, 3), wt.Cells(rw + 1, 8)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(r1 - 1, 1), wt.Cells(rw + 1, 8)).Borders.LineStyle = 1
    rw = rw + 3
    wt.Cells(rw, 1).Value = "Penalizare: " & CellS(WsA(), ar, 17) & " % / zi, dupa " & CellS(WsA(), ar, 16) & " zile de gratie de la scadenta; nu depaseste suma datoriei." & PenRuleTxt(aid)
    wt.Cells(rw, 1).Font.Size = 8
    rw = SignBlock(wt, rw + 2, aid) + 1
    RestPage = rw
End Function

Private Sub DoCentRest()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, k As Long, r As Long, ar As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim oT() As String, oD() As Date, oA() As Double, oP() As Double, oFnd() As Double, oPnz() As Double, nR As Long
    Dim wt As Worksheet, rw As Long, r1 As Long, nN As Long, sU As Double, sPn As Double, sF As Double, sA As Double, sP As Double, dif As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        InMsg "Asociatia nu are apartamente.", False
        Exit Sub
    End If
    ar = AsRowOf(aid)
    FastOn
    On Error GoTo eh
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    Set wt = DocSheet("CENTRALIZATOR_REST_" & aid, False)
    wt.Columns(1).ColumnWidth = 24
    wt.Columns(2).ColumnWidth = 11
    wt.Columns(3).ColumnWidth = 12
    wt.Columns(4).ColumnWidth = 12
    wt.Columns(5).ColumnWidth = 12
    wt.Columns(6).ColumnWidth = 12
    wt.Columns(7).ColumnWidth = 12
    wt.Columns(8).ColumnWidth = 13
    rw = 1
    For i = 1 To m
        If rest(i) + pen(i) > 0.005 Then
            r = rws(i - 1)
            nN = nN + 1
            If nN > 1 Then wt.HPageBreaks.Add Before:=wt.Cells(rw, 1)
            rw = RestPage(wt, rw, aid, pv, r, rest(i), pen(i), Date)
        End If
    Next i
    If nN = 0 Then
        FastOff
        InMsg "Nu exista apartamente cu restante sau penalizari.", True
        Exit Sub
    End If
    DbWb.Activate: wt.Activate
    FastOff
    InMsg "Centralizator restante: " & CStr(nN) & " apartament(e) in foaia CENTRALIZATOR_REST_" & aid & " (o pagina pe apartament)" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la centralizator restante: " & Err.Description, False
End Sub

' ------------------------------------------------------------
'  Taburi colorate, pasi de completare, maximizare, culori butoane
' ------------------------------------------------------------

' ordinea butoanelor din Contabilitate, de la stanga la dreapta
Private Function SubPos(ByVal k As Long) As Long
    Select Case k
        Case 8: SubPos = 0
        Case 7: SubPos = 1
        Case 2: SubPos = 2
        Case 3: SubPos = 3
        Case 6: SubPos = 5
        Case 4: SubPos = 4
    End Select
End Function

Private Sub BuildTabs()
    Dim i As Long, c As Object, nmz As Variant, sb As Variant
    nmz = Array("1. Asociatie", "2. Structura", "3. Proprietari", "4. Contabilitate", "6. Personal", "7. Documente", "5. Avizier")
    For i = 0 To 6
        Set c = MkBtn(Me, "btnTab" & CStr(i + 1), CStr(nmz(i)), 6 + i * 94, 3, 92, 31)
        c.Font.Bold = True
        c.WordWrap = True
        Select Case i
            Case 0: Set btnTab1 = c
            Case 1: Set btnTab2 = c
            Case 2: Set btnTab3 = c
            Case 3: Set btnTab4 = c
            Case 4: Set btnTab5 = c
            Case 5: Set btnTab6 = c
            Case 6: Set btnTab7 = c
        End Select
    Next i
    sb = Array("Facturi lunare", "Emite chitante / Incasari", "Dispozitii de Plata / Incasare", "Registre plati si incasari", "Documente si rapoarte", "Setari contabile", "Facturi / Bon fiscal", "Registru furnizor")
    For i = 0 To 7
        Set c = MkBtn(Me, "btnSub" & CStr(i + 1), CStr(sb(i)), 6 + SubPos(i + 1) * 138, 36, 136, 22)
        c.Font.Bold = True
        c.Visible = False
        Select Case i
            Case 0: Set btnSub1 = c
            Case 1: Set btnSub2 = c
            Case 2: Set btnSub3 = c
            Case 3: Set btnSub4 = c
            Case 4: Set btnSub5 = c
            Case 5: Set btnSub6 = c
            Case 6: Set btnSub7 = c
            Case 7: Set btnSub8 = c
        End Select
    Next i
    Set btnAvS1 = MkBtn(Me, "btnAvS1", "Facturi lunare", 6, 36, 130, 22)
    Set btnAvS2 = MkBtn(Me, "btnAvS2", "Liste si documente lunare", 142, 36, 190, 22)
    Set btnAvS3 = MkBtn(Me, "btnAvS3", "Majorari de fonduri", 338, 36, 160, 22)
    btnAvS3.Font.Bold = True
    btnAvS3.Visible = False
    Set btnAvS4 = MkBtn(Me, "btnAvS4", "Citire index lunar", 504, 36, 160, 22)
    btnAvS4.Font.Bold = True
    btnAvS4.Visible = False
    Set btnAvS5 = MkBtn(Me, "btnAvS5", "Trimitere email", 670, 36, 150, 22)
    btnAvS5.Font.Bold = True
    btnAvS5.Visible = False
    btnAvS1.Font.Bold = True
    btnAvS2.Font.Bold = True
    btnAvS1.Visible = False
    btnAvS2.Visible = False
    avSub = 1
End Sub

Private Sub GoTab(ByVal i As Long)
    If i <> 4 Then docTab = False
    mp.Value = i
    RefreshSteps
End Sub

Private Sub btnTab1_Click()
    GoTab 0
End Sub

Private Sub btnTab2_Click()
    GoTab 1
End Sub

Private Sub btnTab3_Click()
    GoTab 2
End Sub

Private Sub btnTab4_Click()
    If (mp.Value = 3 Or mp.Value = 4) And Not docTab Then Exit Sub
    AcctNav 2
End Sub

Private Sub AcctHide()
    On Error Resume Next
    frDp.Visible = False
    frDc.Visible = False
    frCs.Visible = False
    frFp.Visible = False
    frRg.Visible = False
    frFz.Visible = False
    frPl.Visible = False
    frRr.Visible = False
    PageVis ncIn, True
    On Error GoTo 0
End Sub

Private Sub btnTab7_Click()
    GoTab 6
    AvGo avSub
End Sub

Private Sub btnTab6_Click()
    If mp.Value = 4 And docTab Then Exit Sub
    AcctNav 5, True
End Sub

Private Sub AcctNav(ByVal k As Long, Optional ByVal dt As Boolean = False)
    docTab = dt
    acSub = k
    AcctHide
    GoTab 4
    Select Case k
        Case 3: btnInDsp_Click
        Case 4
            If SelAsId() = 0 Then
                InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
            Else
                PageVis ncIn, False
                frRr.Visible = True
                frRr.ZOrder 0
                btnInReg_Click
            End If
        Case 5: DocOpen
        Case 6
            If SelAsId() = 0 Then
                InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
            Else
                RefreshSt
                PageVis ncIn, False
                frCs.Visible = True
                frCs.ZOrder 0
            End If
        Case 7
            If SelAsId() = 0 Then
                InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
            Else
                FpShow
            End If
        Case 8
            RefreshFz
            PageVis ncIn, False
            frFz.Visible = True
            frFz.ZOrder 0
    End Select
    RefreshSteps
End Sub

Private Sub btnSub2_Click()
    AcctNav 2
End Sub

Private Sub btnSub3_Click()
    AcctNav 3
End Sub

Private Sub btnSub4_Click()
    AcctNav 4
End Sub

Private Sub btnSub5_Click()
    AcctNav 5
End Sub

Private Sub btnSub6_Click()
    AcctNav 6
End Sub

Private Sub btnSub7_Click()
    AcctNav 7
End Sub

Private Sub btnSub8_Click()
    AcctNav 8
End Sub


Private Sub btnCsClose_Click()
    AcctHide
    acSub = 2
    RefreshIn
    RefreshSteps
End Sub

Private Sub RefreshSteps()
    Dim st(0 To 3) As Boolean, aid As Long, n As Long, r As Long, nmd As Long, tot As Long, v As Variant
    Dim nf As Long, nx As Long, i As Long, nmz As Variant, c As Object, fv As Variant, iv As Variant
    If btnTab1 Is Nothing Then Exit Sub
    If btnTab4 Is Nothing Then Exit Sub
    On Error Resume Next
    aid = SelAsId()
    st(0) = (asN > 0)
    If aid > 0 Then
        n = LastRow(WsP())
        If n >= 2 Then
            v = BlkC(WsP(), n, 7)
            For r = 2 To n
                If VS(v, r, 1) = CStr(aid) Then
                    tot = tot + 1
                    If VS(v, r, 6) <> "" Then nmd = nmd + 1
                End If
            Next r
        End If
        st(1) = (NrSt(aid) > 0)
        st(2) = (tot > 0 And nmd = tot)
        nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then st(3) = True
        Next r
        nf = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
        For r = 2 To nf
            If VS(iv, r, 2) = CStr(aid) Then st(3) = True
        Next r
    End If
    For i = 0 To 3
        tabSt(i) = st(i)
    Next i
    nx = -1
    For i = 0 To 3
        If Not st(i) Then
            nx = i
            Exit For
        End If
    Next i
    nmz = Array("1. Asociatie", "2. Structura", "3. Proprietari", "4. Contabilitate")
    For i = 0 To 3
        Set c = Ctl("btnTab" & CStr(i + 1))
        If st(i) Then
            c.Caption = CStr(nmz(i)) & vbLf & "(completat)"
            c.BackColor = RGB(169, 208, 142)
            c.ForeColor = RGB(0, 0, 0)
        ElseIf i = nx Then
            c.Caption = CStr(nmz(i)) & vbLf & "(urmatorul pas)"
            c.BackColor = RGB(255, 192, 0)
            c.ForeColor = RGB(0, 0, 0)
        Else
            c.Caption = CStr(nmz(i))
            c.BackColor = RGB(217, 217, 217)
            c.ForeColor = RGB(64, 64, 64)
        End If
        If mp.Value = i Or (i = 3 And mp.Value = 4 And Not docTab) Then
            c.BackColor = RGB(31, 78, 121)
            c.ForeColor = RGB(255, 255, 255)
        End If
    Next i
    ApplyAsUi
    For i = 1 To 8
        Set c = Ctl("btnSub" & CStr(i))
        c.Visible = (mp.Value = 3 Or mp.Value = 4) And Not docTab And i <> 5 And i <> 1
        If mp.Value = 3 Then
            acSub = 1
        ElseIf acSub = 1 Then
            acSub = 2
        End If
        If i = acSub Then
            c.BackColor = RGB(31, 78, 121)
            c.ForeColor = RGB(255, 255, 255)
        Else
            c.BackColor = RGB(221, 235, 247)
            c.ForeColor = RGB(0, 0, 0)
        End If
    Next i
    Ctl("btnAvS1").Visible = (mp.Value = 6)
    Ctl("btnAvS2").Visible = (mp.Value = 6)
    Ctl("btnAvS3").Visible = (mp.Value = 6)
    Ctl("btnAvS4").Visible = (mp.Value = 6)
    Ctl("btnAvS5").Visible = (mp.Value = 6)
    For i = 1 To 5
        Set c = Ctl("btnAvS" & CStr(i))
        If i = avSub Then
            c.BackColor = RGB(31, 78, 121)
            c.ForeColor = RGB(255, 255, 255)
        Else
            c.BackColor = RGB(221, 235, 247)
            c.ForeColor = RGB(0, 0, 0)
        End If
    Next i
    Set c = Ctl("btnTab7")
    If mp.Value = 6 Then
        c.BackColor = RGB(31, 78, 121)
        c.ForeColor = RGB(255, 255, 255)
    Else
        c.BackColor = RGB(217, 217, 217)
        c.ForeColor = RGB(64, 64, 64)
    End If
    Set c = Ctl("btnTab6")
    If mp.Value = 4 And docTab Then
        c.BackColor = RGB(31, 78, 121)
        c.ForeColor = RGB(255, 255, 255)
    Else
        c.BackColor = RGB(217, 217, 217)
        c.ForeColor = RGB(64, 64, 64)
    End If
    PsRefresh
    On Error GoTo 0
End Sub

Private Sub UserForm_Activate()
    Dim h As LongPtr, st As Long
    If wndSet Then Exit Sub
    wndSet = True
    On Error Resume Next
    h = FindWindowA("ThunderDFrame", Me.Caption)
    If h <> 0 Then
        st = GetWindowLongA(h, -16)
        st = st Or &H20000 Or &H10000 Or &H40000
        SetWindowLongA h, -16, st
        DrawMenuBar h
    End If
    rsW0 = Me.InsideWidth
    rsH0 = Me.InsideHeight
    rsDW = Me.Width - Me.InsideWidth
    rsDH = Me.Height - Me.InsideHeight
    Dim cc As Object
    cxN = 0
    For Each cc In Me.Controls
        If cc.Parent.Name = Me.Name And cxN < 120 Then
            cxN = cxN + 1
            cxNm(cxN) = cc.Name
            cxL(cxN) = cc.Left
        End If
    Next cc
    If h <> 0 Then ShowWindow h, 3
    On Error GoTo 0
End Sub

Private Sub UserForm_Resize()
    Dim z As Double, zw As Double, zh As Double
    If inRs Or Not wndSet Then Exit Sub
    If rsW0 <= 0 Or rsH0 <= 0 Then Exit Sub
    If Me.Width < 300 Or Me.Height < 200 Then Exit Sub
    inRs = True
    On Error Resume Next
    zw = (Me.Width - rsDW) / rsW0
    zh = (Me.Height - rsDH) / rsH0
    z = zw
    If zh < z Then z = zh
    If z < 0.5 Then z = 0.5
    If z > 4 Then z = 4
    Me.Zoom = CLng(z * 100)
    Dim dx As Single, k As Long
    dx = ((Me.Width - rsDW) / z - rsW0) / 2
    If dx < 0 Then dx = 0
    For k = 1 To cxN
        Me.Controls(cxNm(k)).Left = cxL(k) + dx
    Next k
    On Error GoTo 0
    inRs = False
End Sub

Private Sub StyleBtns()
    Dim c As Object, cap As String, i As Long
    For i = 1 To reg.Count
        Set c = reg(i)
        If TypeName(c) = "CommandButton" Then
            cap = c.Caption
            If Left$(c.Name, 6) = "btnTab" Or c.Name = "btnMax" Or Left$(c.Name, 6) = "btnSub" Or Left$(c.Name, 6) = "btnAvS" Then
                ' taburile se coloreaza separat
            ElseIf Left$(cap, 2) = "<<" Or Left$(cap, 6) = "Inchid" Or Left$(cap, 6) = "Inapoi" Then
                c.BackColor = RGB(217, 217, 217)
            ElseIf Left$(cap, 6) = "Sterge" Or Left$(cap, 5) = "Scoat" Or Left$(cap, 6) = "Revino" Then
                c.BackColor = RGB(244, 176, 176)
            ElseIf Left$(cap, 2) = "1." Or Left$(cap, 2) = "2." Or Left$(cap, 2) = "3." Or Left$(cap, 2) = "4." Then
                c.BackColor = RGB(255, 217, 102)
            ElseIf Left$(cap, 6) = "Adauga" Or Left$(cap, 7) = "Salveaz" Or Left$(cap, 6) = "Genere" Or Left$(cap, 7) = "Calcule" Or Left$(cap, 4) = "Pune" Then
                c.BackColor = RGB(169, 208, 142)
            ElseIf Left$(cap, 7) = "Modific" Then
                c.BackColor = RGB(255, 217, 102)
            ElseIf Right$(cap, 2) = ">>" Then
                c.BackColor = RGB(157, 195, 230)
            End If
            c.Font.Bold = True
        End If
    Next i
End Sub

Private Sub btnInchide_Click()
    SaveData
    QuitExcel
    Unload Me
End Sub

' ============================================================
'  Chitante, dispozitii, registre de casa / banca / fonduri
' ============================================================

Private Function W99(ByVal n As Long, ByVal fem As Boolean) As String
    Dim t As Variant, u As Variant
    t = Array("", "", "douazeci", "treizeci", "patruzeci", "cincizeci", "saizeci", "saptezeci", "optzeci", "nouazeci")
    u = Array("zero", "unu", "doi", "trei", "patru", "cinci", "sase", "sapte", "opt", "noua", "zece", _
              "unsprezece", "doisprezece", "treisprezece", "paisprezece", "cincisprezece", "saisprezece", _
              "saptesprezece", "optsprezece", "nouasprezece")
    If n <= 0 Then Exit Function
    If n < 20 Then
        W99 = CStr(u(n))
        If fem Then
            If n = 1 Then W99 = "una"
            If n = 2 Then W99 = "doua"
            If n = 12 Then W99 = "douasprezece"
        End If
    Else
        W99 = CStr(t(n \ 10))
        If n Mod 10 > 0 Then W99 = W99 & " si " & W99(n Mod 10, fem)
    End If
End Function

Private Function W999(ByVal n As Long, ByVal fem As Boolean) As String
    Dim h As Long, r As Long, s As String
    h = n \ 100
    r = n Mod 100
    If h = 1 Then
        s = "o suta"
    ElseIf h > 1 Then
        s = W99(h, True) & " sute"
    End If
    If r > 0 Then
        If s <> "" Then s = s & " "
        s = s & W99(r, fem)
    End If
    W999 = s
End Function

Private Function NrLitere(ByVal n As Long) As String
    Dim m As Long, k As Long, r As Long, s As String
    If n = 0 Then
        NrLitere = "zero"
        Exit Function
    End If
    m = n \ 1000000
    k = (n \ 1000) Mod 1000
    r = n Mod 1000
    If m > 0 Then
        If m = 1 Then
            s = "un milion"
        Else
            s = W999(m, False)
            If m Mod 100 >= 20 Or m Mod 100 = 0 Then s = s & " de"
            s = s & " milioane"
        End If
    End If
    If k > 0 Then
        If s <> "" Then s = s & " "
        If k = 1 Then
            s = s & "o mie"
        Else
            s = s & W999(k, True)
            If k Mod 100 >= 20 Or k Mod 100 = 0 Then s = s & " de"
            s = s & " mii"
        End If
    End If
    If r > 0 Then
        If s <> "" Then s = s & " "
        s = s & W999(r, False)
    End If
    NrLitere = s
End Function

Private Function SumaLitere(ByVal x As Double) As String
    Dim lei As Long, bani As Long, s As String
    x = Round(x, 2)
    lei = CLng(Int(x))
    bani = CLng(Round((x - lei) * 100, 0))
    If lei = 1 Then
        s = "un leu"
    ElseIf lei = 0 Then
        s = "zero lei"
    Else
        s = NrLitere(lei)
        If lei Mod 100 >= 20 Or lei Mod 100 = 0 Then s = s & " de"
        s = s & " lei"
    End If
    If bani > 0 Then
        s = s & " si "
        If bani = 1 Then
            s = s & "un ban"
        Else
            s = s & W99(bani, False)
            If bani >= 20 Then s = s & " de"
            s = s & " bani"
        End If
    End If
    SumaLitere = s
End Function

Private Function NextNo(ByVal wsn As String, ByVal aid As Long, ByVal cAn As Long, ByVal cNr As Long, ByVal an As Long, ByVal cTip As Long, ByVal tip As String) As Long
    Dim v As Variant, n As Long, r As Long, mx As Long, ok As Boolean
    n = LoadBlk(DbWb.Worksheets(wsn), v, 20)
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) And CLng(VD(v, r, cAn)) = an Then
            ok = True
            If cTip > 0 Then ok = (VS(v, r, cTip) = tip)
            If ok Then
                If CLng(VD(v, r, cNr)) > mx Then mx = CLng(VD(v, r, cNr))
            End If
        End If
    Next r
    NextNo = mx + 1
End Function

Private Sub AutoReg()
    Dim aid As Long
    On Error Resume Next
    aid = SelAsId()
    Application.ScreenUpdating = False
    If aid > 0 Then BuildRegistre aid
    Application.ScreenUpdating = True
    On Error GoTo 0
End Sub

Private Function AsInfo(ByVal aid As Long) As String
    Dim ar As Long, s As String
    ar = AsRowOf(aid)
    s = CellS(WsA(), ar, 4)
    If CellS(WsA(), ar, 5) <> "" Then s = s & ", " & CellS(WsA(), ar, 5)
    If CellS(WsA(), ar, 3) <> "" Then s = "CUI " & CellS(WsA(), ar, 3) & "  |  " & s
    AsInfo = s
End Function


' ---------------- Tab 5: chitante ----------------

Private Sub BuildIn(ByVal pg As Object)
    Dim c As Object
    Set c = MkLbl(pg, "lblInAs", "", 6, 4, 440, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    MkLbl pg, "lbInCa", "Cauta ap. / nume:", 452, 6, 104, 12
    Set txtInCauta = MkTxt(pg, "txtInCauta", 556, 2, 170, 18)
    Set btnInCaNxt = MkBtn(pg, "btnInCaNxt", "Urmatorul", 732, 1, 96, 20)
    Set c = MkLbl(pg, "lblInAp", "Alege un apartament din lista", 6, 24, 296, 16)
    c.Font.Bold = True
    Set c = MkLbl(pg, "lblInSold", "", 6, 42, 296, 28)
    c.Font.Bold = True
    c.ForeColor = RGB(160, 0, 0)
    MkLbl pg, "lbIn1", "Data chitantei (zz.ll.aaaa)", 6, 74, 146, 12
    MkTxt pg, "txtInData", 6, 87, 146, 18
    MkLbl pg, "lbIn4", "Modalitate", 156, 74, 146, 12
    Set c = MkCbo(pg, "cboInMod", 156, 87, 146, 18, False)
    c.AddItem "Numerar"
    c.AddItem "Banca (OP)"
    c.AddItem "Card"
    c.ListIndex = 0
    Set c = MkLbl(pg, "lbInHint", "Alege data si modalitatea, apoi apasa Incaseaza: apar datoriile apartamentului din listele de plata (luni de intretinere, penalizari, majorari de fonduri) si bifezi ce achita proprietarul. Ce depaseste datoria se inregistreaza pe chitanta ca Avans cote intretinere.", 6, 112, 296, 72)
    c.WordWrap = True
    c.ForeColor = RGB(0, 0, 160)
    MkLbl pg, "lbIn7", "Observatii", 6, 188, 296, 12
    MkTxt pg, "txtInObs", 6, 201, 296, 18
    Set c = MkLbl(pg, "lblInMsg", "", 6, 224, 296, 40)
    c.ForeColor = RGB(160, 0, 0)
    Set btnInAdd = MkBtn(pg, "btnInAdd", "Incaseaza >>", 6, 268, 146, 24)
    Set btnInTip = MkBtn(pg, "btnInTip", "Tipareste chitanta sel. >>", 156, 268, 146, 24)
    Set btnInDel = MkBtn(pg, "btnInDel", "Anuleaza chitanta sel.", 6, 296, 296, 24)
    Set c = MkLbl(pg, "lblInNote", "", 306, 386, 522, 30)
    c.ForeColor = RGB(89, 89, 89)
    c.Font.Size = 8
    ColHead pg, "hI", 24, 306, "Bloc", 36
    ColHead pg, "hI", 24, 346, "Sc.", 34
    ColHead pg, "hI", 24, 384, "Ap.", 34
    ColHead pg, "hI", 24, 422, "Proprietar", 170
    ColHead pg, "hI", 24, 616, "Restanta", 66
    ColHead pg, "hI", 24, 692, "Penalizari", 66
    ColHead pg, "hI", 24, 762, "Total", 60
    Set lstInAp = pg.Controls.Add("Forms.ListBox.1", "lstInAp", True)
    lstInAp.Left = 306
    lstInAp.Top = 38
    lstInAp.Width = 522
    lstInAp.Height = 200
    lstInAp.ColumnCount = 7
    lstInAp.ColumnWidths = "40;38;38;190;70;70;70"
    reg.Add lstInAp, "lstInAp"
    MkLbl pg, "lbInL2", "Chitantele apartamentului selectat", 306, 244, 400, 12
    ColHead pg, "hJ", 258, 306, "Nr. chitanta", 84
    ColHead pg, "hJ", 258, 392, "Data", 64
    ColHead pg, "hJ", 258, 458, "Total", 56
    ColHead pg, "hJ", 258, 516, "Intret.", 52
    ColHead pg, "hJ", 258, 570, "F.rul.", 50
    ColHead pg, "hJ", 258, 624, "F.rep.", 50
    ColHead pg, "hJ", 258, 678, "Penal.", 50
    ColHead pg, "hJ", 258, 732, "Mod / stare", 90
    Set lstInPl = pg.Controls.Add("Forms.ListBox.1", "lstInPl", True)
    lstInPl.Left = 306
    lstInPl.Top = 272
    lstInPl.Width = 522
    lstInPl.Height = 108
    lstInPl.ColumnCount = 8
    lstInPl.ColumnWidths = "86;66;56;52;50;50;50;90"
    reg.Add lstInPl, "lstInPl"
    SnapNames pg, ncIn
    Set frCs = FrameOver(pg, "frCs")
    Set c = MkLbl(frCs, "lblCsTitle", "Setari contabile ale asociatiei (conturi, bani in casa, scadenta si penalitati)", 10, 6, 800, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set btnCsClose = MkBtn(frCs, "btnCsClose", "<< Inapoi la incasari", 240, 392, 150, 20)
    Set c = MkLbl(frCs, "lblCsMsg", "", 400, 392, 420, 20)
    c.ForeColor = RGB(160, 0, 0)
    frCs.Visible = False
    BuildDp pg
    BuildDc pg
    BuildRg pg
    BuildFp pg
    BuildCh pg
End Sub

Private Sub RefreshInPl()
    Dim aid As Long, cv As Variant, nc As Long, r As Long, n As Long, dd As Date
    Ctl("lstInPl").Clear
    ReDim inPlRw(0 To 0)
    If inCur < 0 Or inCur >= inN Then Exit Sub
    aid = SelAsId()
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 18)
    ReDim inPlRw(0 To IIf(nc > 1, nc, 1))
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 7) = inK(inCur) Then
            Ctl("lstInPl").AddItem VS(cv, r, 18)
            If VDt(cv, r, 6, dd) Then Ctl("lstInPl").List(n, 1) = Format$(dd, "dd.mm.yyyy")
            Ctl("lstInPl").List(n, 2) = Format$(VD(cv, r, 9), "0.00")
            Ctl("lstInPl").List(n, 3) = Format$(VD(cv, r, 11), "0.00")
            Ctl("lstInPl").List(n, 4) = Format$(VD(cv, r, 12), "0.00")
            Ctl("lstInPl").List(n, 5) = Format$(VD(cv, r, 13), "0.00")
            Ctl("lstInPl").List(n, 6) = Format$(VD(cv, r, 14), "0.00")
            If VS(cv, r, 16) <> "" Then
                Ctl("lstInPl").List(n, 7) = "ANULATA"
            Else
                Ctl("lstInPl").List(n, 7) = VS(cv, r, 15)
            End If
            inPlRw(n) = r
            n = n + 1
        End If
    Next r
End Sub

Private Function InAmt(ByVal nm As String, ByRef bad As Boolean) As Double
    If Gt(nm) = "" Then Exit Function
    If Not IsNum(Gt(nm)) Then
        bad = True
        Exit Function
    End If
    InAmt = ToD(Gt(nm))
    If InAmt < 0 Then bad = True
End Function

' lunile de intretinere neachitate (dupa alocarea platilor anterioare pe cea mai veche datorie), in ordinea scadentei
Private Function InMonthsDue(ByVal aid As Long, ByVal key As String, ByRef mT() As String, ByRef mU() As Double) As Long
    Dim pv As Variant, rws() As Long, m As Long, ix As Long, r As Long, lv As Variant, nl As Long, iv As Variant, ni As Long
    Dim cD() As Date, cA() As Double, cT() As String, cP() As Double, nC As Long, i As Long, t As Long, dd As Date
    Dim ds As Date, hasDs As Boolean, zs As Long, rmn As Double, take As Double, n As Long, lbl As String
    zs = CLng(ToD(CellS(WsA(), AsRowOf(aid), 15)))
    ReDim cD(0 To 400)
    ReDim cA(0 To 400)
    ReDim cT(0 To 400)
    ReDim cP(0 To 400)
    hasDs = LunaOf(aid, ds)
    ix = FindAptIdx(aid, key, pv, rws, m)
    If ix > 0 And hasDs Then
        r = rws(ix - 1)
        If VD(pv, r, 19) > 0 Then
            cD(0) = ds
            cA(0) = VD(pv, r, 19)
            cT(0) = "Restanta intretinere preluata la inceputul programului"
            nC = 1
        End If
    End If
    nl = LoadBlk(DbWb.Worksheets(SH_LG), lv, 5)
    For i = 2 To nl
        If VS(lv, i, 1) = CStr(aid) And VS(lv, i, 3) = key Then
            If VDt(lv, i, 2, dd) And nC < 400 Then
                lbl = "Intretinere " & MonRo(Month(dd)) & " " & CStr(Year(dd))
                dd = DateSerial(Year(dd), Month(dd) + 1, 1) + zs
                t = nC
                Do While t > 0
                    If cD(t - 1) <= dd Then Exit Do
                    cD(t) = cD(t - 1)
                    cA(t) = cA(t - 1)
                    cT(t) = cT(t - 1)
                    t = t - 1
                Loop
                cD(t) = dd
                cA(t) = VD(lv, i, 4)
                cT(t) = lbl
                nC = nC + 1
            End If
        End If
    Next i
    rmn = 0
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For i = 2 To ni
        If VS(iv, i, 2) = CStr(aid) And VS(iv, i, 3) = key And Norm(VS(iv, i, 6)) = "intretinere" Then rmn = rmn + VD(iv, i, 5)
    Next i
    For i = 0 To nC - 1
        take = cA(i)
        If take > rmn Then take = rmn
        If take < 0 Then take = 0
        cP(i) = take
        rmn = rmn - take
    Next i
    ReDim mT(0 To nC)
    ReDim mU(0 To nC)
    For i = 0 To nC - 1
        If cA(i) - cP(i) > 0.005 Then
            mT(n) = cT(i)
            mU(n) = Round(cA(i) - cP(i), 2)
            n = n + 1
        End If
    Next i
    InMonthsDue = n
End Function

' ---------------- Incasare dinamica: datoriile apartamentului din lista de plata ----------------

Private Sub ChAddRow(ByVal l As Object, ByVal ty As String, ByVal ds As String, ByVal lb As String, ByVal due As Double, ByVal kind As String)
    chTyp(chN) = ty
    chDue(chN) = due
    chDsc(chN) = ds
    chLbl(chN) = lb
    l.AddItem ds
    l.List(chN, 1) = kind
    l.List(chN, 2) = Format$(due, "0.00")
    l.List(chN, 3) = ""
    chN = chN + 1
End Sub

Private Sub ChMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblChMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblChMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblChMsg").Caption = t
End Sub

Private Sub BuildCh(ByVal pg As Object)
    Dim c As Object
    Set frCh = FrameOver(pg, "frCh")
    Set c = MkLbl(frCh, "lblChTitle", "", 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(frCh, "lblChInfo", "", 10, 24, 810, 26)
    c.WordWrap = True
    c.ForeColor = RGB(0, 0, 160)
    MkLbl frCh, "lbChH1", "Datorie conform listelor de plata (cea mai veche prima)", 32, 52, 400, 12
    MkLbl frCh, "lbChH2", "Tip", 452, 52, 110, 12
    MkLbl frCh, "lbChH3", "Datorat (lei)", 572, 52, 100, 12
    MkLbl frCh, "lbChH4", "De incasat (lei)", 682, 52, 120, 12
    Set lstChDat = frCh.Controls.Add("Forms.ListBox.1", "lstChDat", True)
    lstChDat.Left = 10
    lstChDat.Top = 66
    lstChDat.Width = 810
    lstChDat.Height = 196
    lstChDat.ColumnCount = 4
    lstChDat.ColumnWidths = "420;120;110;110"
    lstChDat.MultiSelect = 1
    lstChDat.ListStyle = 1
    reg.Add lstChDat, "lstChDat"
    MkLbl frCh, "lbCh1", "Suma pentru randul selectat (lei)", 10, 270, 220, 12
    Set txtChSuma = MkTxt(frCh, "txtChSuma", 10, 283, 120, 18)
    MkLbl frCh, "lbCh2", "Suma primita de la proprietar (lei) - optional", 240, 270, 300, 12
    Set txtChPrim = MkTxt(frCh, "txtChPrim", 240, 283, 120, 18)
    Set c = MkLbl(frCh, "lbCh3", "Daca suma primita depaseste datoriile bifate, diferenta se inregistreaza pe chitanta ca Avans cote intretinere.", 370, 270, 450, 32)
    c.WordWrap = True
    c.ForeColor = RGB(89, 89, 89)
    Set c = MkLbl(frCh, "lblChSum", "", 10, 312, 810, 28)
    c.Font.Bold = True
    c.WordWrap = True
    Set c = MkLbl(frCh, "lblChMsg", "", 10, 344, 810, 34)
    c.WordWrap = True
    Set btnChOk = MkBtn(frCh, "btnChOk", "Emite chitanta >>", 10, 384, 170, 26)
    Set btnChBack = MkBtn(frCh, "btnChBack", "<< Inapoi la incasari", 186, 384, 170, 26)
    Set btnChAll = MkBtn(frCh, "btnChAll", "Bifeaza toate datoriile", 362, 384, 160, 26)
    Set btnChNone = MkBtn(frCh, "btnChNone", "Debifeaza tot", 528, 384, 120, 26)
    frCh.Visible = False
End Sub

Private Sub ChLoad()
    Dim aid As Long, key As String, i As Long, l As Object, pn As Double, ix As Long, old As Boolean
    Dim pv As Variant, rws() As Long, m As Long, mjRow() As Long, mjT() As Double, mjDue() As Double, mjPaid() As Double, w As String
    Dim nK As Long, mv As Variant, nmj As Long, k As Long, s As Date, kmon As Long, q As Double, fnd As String
    old = busy
    busy = True
    aid = SelAsId()
    key = inK(inCur)
    Set l = Ctl("lstChDat")
    l.Clear
    chNM = InMonthsDue(aid, key, chMT, chMU)
    ReDim chTyp(0 To chNM + 40)
    ReDim chDue(0 To chNM + 40)
    ReDim chDsc(0 To chNM + 40)
    ReDim chLbl(0 To chNM + 40)
    ReDim chPrev(0 To chNM + 40)
    chN = 0
    chCur = -1
    For i = 0 To chNM - 1
        ChAddRow l, "I", chMT(i), chMT(i), chMU(i), "Intretinere"
    Next i
    pn = ToD(CStr(Ctl("lstInAp").List(inCur, 5)))
    If pn > 0.005 Then ChAddRow l, "Z", "Penalizari de intarziere", "Penalizari de intarziere", pn, "Penalizari"
    m = SortedApts(aid, pv, rws)
    nK = MjRun(aid, Date, m, pv, rws, mjRow, mjT, mjDue, mjPaid, w)
    If nK > 0 Then
        nmj = LoadBlk(DbWb.Worksheets(SH_MJ), mv, 13)
        ix = inCur + 1
        For k = 0 To nK - 1
            If mjT(ix, k) > 0 Then
                q = Round(mjDue(ix, k) - mjPaid(ix, k), 2)
                If q > 0.005 Then
                    VDt mv, mjRow(k), 6, s
                    kmon = (Year(Date) - Year(s)) * 12 + Month(Date) - Month(s) + 1
                    fnd = VS(mv, mjRow(k), 3)
                    ChAddRow l, IIf(fnd = "Fond rulment", "R", "P"), MjCatName(mv, mjRow(k), kmon, mjT(ix, k)), MjCatName(mv, mjRow(k), kmon, mjT(ix, k)), q, fnd
                End If
            End If
        Next k
    End If
    ChAddRow l, "R", "Fond de rulment (alta suma)", "Fond de rulment", 0, "Fond rulment"
    ChAddRow l, "P", "Fond de reparatii (alta suma)", "Fond de reparatii", 0, "Fond reparatii"
    ChAddRow l, "A", "Avans cote intretinere (luni viitoare)", "Avans cote intretinere", 0, "Avans"
    SetT "txtChSuma", ""
    SetT "txtChPrim", ""
    Ctl("lblChTitle").Caption = "Incasare - " & Ctl("lblInAp").Caption
    Ctl("lblChInfo").Caption = "Data chitantei: " & IIf(Gt("txtInData") = "", Format$(Date, "dd.mm.yyyy"), Gt("txtInData")) & "   |   Modalitate: " & Ctl("cboInMod").Text & "   (se schimba pe ecranul Incasari).   Bifeaza datoriile achitate; suma de pe rand se poate modifica. Lunile se achita in ordine, de la cea mai veche."
    ChMsg "", True
    ChSyncPrev
    ChSummary
    busy = old
End Sub

' aloca suma bifata: lunile mai vechi se bifeaza impreuna cu cele mai noi, iar sumele implicite sunt datoriile
Private Sub ChCascade(ByVal i As Long)
    Dim j As Long, l As Object
    Set l = Ctl("lstChDat")
    If chTyp(i) = "I" Then
        If l.Selected(i) Then
            For j = 0 To i
                If chTyp(j) = "I" Then l.Selected(j) = True
            Next j
        Else
            For j = i To chN - 1
                If chTyp(j) = "I" Then l.Selected(j) = False
            Next j
        End If
    End If
    For j = 0 To chN - 1
        If l.Selected(j) Then
            If Trim$(CStr(l.List(j, 3))) = "" Then l.List(j, 3) = Format$(chDue(j), "0.00")
        Else
            l.List(j, 3) = ""
        End If
    Next j
End Sub

Private Function ChCompute(ByRef aI As Double, ByRef aR As Double, ByRef aP As Double, ByRef aZ As Double, _
                           ByRef av As Double, ByRef dt As String, ByRef er As String) As Boolean
    Dim l As Object, i As Long, a As Double, lastI As Long, prim As Double, sRows As Double, rmn As Double, take As Double, s As String
    aI = 0
    aR = 0
    aP = 0
    aZ = 0
    av = 0
    dt = ""
    er = ""
    Set l = Ctl("lstChDat")
    lastI = -1
    For i = 0 To chN - 1
        If l.Selected(i) And chTyp(i) = "I" Then lastI = i
    Next i
    For i = 0 To chN - 1
        If l.Selected(i) Then
            If Not IsNum(CStr(l.List(i, 3))) Then
                er = "Suma de pe randul '" & chDsc(i) & "' nu este un numar."
                Exit Function
            End If
            a = Round(ToD(CStr(l.List(i, 3))), 2)
            If a <= 0 Then
                er = "Randul '" & chDsc(i) & "' este bifat, dar are suma 0: scrie suma in caseta de jos sau debifeaza-l."
                Exit Function
            End If
            Select Case chTyp(i)
                Case "I"
                    If i < lastI And Abs(a - chDue(i)) > 0.005 Then
                        er = "Lunile mai vechi se achita integral inaintea celor noi: la '" & chDsc(i) & "' suma trebuie sa fie " & Format$(chDue(i), "0.00") & " (doar ultima luna bifata poate fi partiala)."
                        Exit Function
                    End If
                    aI = aI + a
                Case "A"
                    aI = aI + a
                Case "Z"
                    If a > chDue(i) + 0.005 Then
                        er = "Penalizarile incasate (" & Format$(a, "0.00") & ") depasesc penalizarile calculate (" & Format$(chDue(i), "0.00") & ")."
                        Exit Function
                    End If
                    aZ = aZ + a
                Case "R"
                    aR = aR + a
                Case "P"
                    aP = aP + a
            End Select
        End If
    Next i
    sRows = aI + aR + aP + aZ
    If Gt("txtChPrim") <> "" Then
        If Not IsNum(Gt("txtChPrim")) Then
            er = "Suma primita nu este un numar."
            Exit Function
        End If
        prim = Round(ToD(Gt("txtChPrim")), 2)
        If prim > 0 Then
            If prim < sRows - 0.005 Then
                er = "Suma primita (" & Format$(prim, "0.00") & ") este mai mica decat totalul bifat (" & Format$(sRows, "0.00") & ")."
                Exit Function
            End If
            aI = aI + Round(prim - sRows, 2)
        End If
    End If
    rmn = aI
    For i = 0 To chNM - 1
        If rmn > 0.005 Then
            take = chMU(i)
            If take > rmn Then take = rmn
            s = s & chMT(i) & ": " & Format$(take, "0.00") & " lei"
            If take < chMU(i) - 0.005 Then s = s & " (plata partiala, ramas " & Format$(chMU(i) - take, "0.00") & " lei)"
            s = s & vbLf
            rmn = rmn - take
        End If
    Next i
    If rmn > 0.005 Then av = Round(rmn, 2)
    For i = 0 To chN - 1
        If l.Selected(i) Then
            If chTyp(i) = "Z" Or chTyp(i) = "R" Or chTyp(i) = "P" Then s = s & chLbl(i) & ": " & Format$(ToD(CStr(l.List(i, 3))), "0.00") & " lei" & vbLf
        End If
    Next i
    If av > 0 Then s = s & "Avans cote intretinere: " & Format$(av, "0.00") & " lei" & vbLf
    If Len(s) > 0 Then s = Left$(s, Len(s) - 1)
    dt = s
    ChCompute = True
End Function

Private Sub ChSummary()
    Dim aI As Double, aR As Double, aP As Double, aZ As Double, av As Double, dt As String, er As String
    If ChCompute(aI, aR, aP, aZ, av, dt, er) Then
        Ctl("lblChSum").ForeColor = RGB(0, 90, 0)
        Ctl("lblChSum").Caption = "Total chitanta: " & Format$(aI + aR + aP + aZ, "0.00") & " lei" & IIf(av > 0.005, "   |   din care Avans cote intretinere: " & Format$(av, "0.00") & " lei", "")
    Else
        Ctl("lblChSum").ForeColor = RGB(160, 0, 0)
        Ctl("lblChSum").Caption = er
    End If
End Sub

' memoreaza starea bifelor, ca sa se vada randul schimbat de utilizator (evenimentul Click vine inainte de schimbarea bifei)
Private Sub ChSyncPrev()
    Dim j As Long, l As Object
    Set l = Ctl("lstChDat")
    For j = 0 To chN - 1
        chPrev(j) = l.Selected(j)
    Next j
End Sub

Private Function ChChanged() As Long
    Dim j As Long, l As Object
    Set l = Ctl("lstChDat")
    ChChanged = -1
    For j = 0 To chN - 1
        If l.Selected(j) <> chPrev(j) Then
            ChChanged = j
            Exit Function
        End If
    Next j
End Function

Private Sub ChProcess()
    Dim i As Long, l As Object, v As String
    If busy Then Exit Sub
    i = ChChanged()
    If i < 0 Then Exit Sub
    Set l = Ctl("lstChDat")
    busy = True
    ChCascade i
    ChSyncPrev
    chCur = i
    v = ""
    If l.Selected(i) Then
        If ToD(CStr(l.List(i, 3))) > 0 Then v = CStr(l.List(i, 3))
    End If
    SetT "txtChSuma", v
    busy = False
    If l.Selected(i) And v = "" Then
        On Error Resume Next
        Ctl("txtChSuma").SetFocus
        On Error GoTo 0
    End If
    ChMsg "", True
    ChSummary
End Sub

Private Sub lstChDat_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ChProcess
End Sub

Private Sub lstChDat_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ChProcess
End Sub

Private Sub txtChSuma_Change()
    Dim l As Object, v As String
    If busy Then Exit Sub
    If chCur < 0 Or chCur >= chN Then Exit Sub
    Set l = Ctl("lstChDat")
    v = Trim$(Gt("txtChSuma"))
    busy = True
    If IsNum(v) Then
        If ToD(v) > 0 Then
            l.Selected(chCur) = True
            ChCascade chCur
            l.List(chCur, 3) = Format$(ToD(v), "0.00")
        Else
            l.Selected(chCur) = False
            ChCascade chCur
        End If
    ElseIf v = "" Then
        l.Selected(chCur) = False
        ChCascade chCur
    End If
    ChSyncPrev
    busy = False
    ChSummary
End Sub

Private Sub txtChPrim_Change()
    If busy Then Exit Sub
    ChSummary
End Sub

Private Sub btnChAll_Click()
    Dim i As Long, l As Object
    Set l = Ctl("lstChDat")
    busy = True
    For i = 0 To chN - 1
        If chTyp(i) = "I" Or chTyp(i) = "Z" Or ((chTyp(i) = "R" Or chTyp(i) = "P") And chDue(i) > 0.005) Then
            l.Selected(i) = True
            l.List(i, 3) = Format$(chDue(i), "0.00")
        End If
    Next i
    chCur = -1
    SetT "txtChSuma", ""
    ChSyncPrev
    busy = False
    ChMsg "", True
    ChSummary
End Sub

Private Sub btnChNone_Click()
    Dim i As Long, l As Object
    Set l = Ctl("lstChDat")
    busy = True
    For i = 0 To chN - 1
        l.Selected(i) = False
        l.List(i, 3) = ""
    Next i
    chCur = -1
    SetT "txtChSuma", ""
    SetT "txtChPrim", ""
    ChSyncPrev
    busy = False
    ChMsg "", True
    ChSummary
End Sub

Private Sub btnChBack_Click()
    frCh.Visible = False
    PageVis ncIn, True
    RefreshIn
End Sub

Private Sub btnInAdd_Click()
    If SelAsId() = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If inCur < 0 Or inCur >= inN Then
        InMsg "Alege mai intai apartamentul din lista din dreapta.", False
        Exit Sub
    End If
    ChLoad
    PageVis ncIn, False
    frCh.Visible = True
    frCh.ZOrder 0
End Sub

Private Sub btnChOk_Click()
    Dim aid As Long, dt As Date, aI As Double, aR As Double, aP As Double, aZ As Double, av As Double, det As String, er As String, tot As Double
    Dim ws As Worksheet, wi As Worksheet, rr As Long, keep As Long, an As Long, nr As Long, nrc As String, pl As String
    Dim mo As String, k As Long, tp As Variant, am As Variant, sm As Double
    aid = SelAsId()
    If aid = 0 Or inCur < 0 Or inCur >= inN Then
        ChMsg "Selecteaza asociatia si apartamentul.", False
        Exit Sub
    End If
    If Gt("txtInData") = "" Then
        dt = Date
    ElseIf Not ParseDt(Gt("txtInData"), dt) Then
        ChMsg "Data chitantei: foloseste formatul zz.ll.aaaa (se schimba pe ecranul Incasari).", False
        Exit Sub
    End If
    If Not ChCompute(aI, aR, aP, aZ, av, det, er) Then
        ChMsg er, False
        Exit Sub
    End If
    tot = Round(aI + aR + aP + aZ, 2)
    If tot <= 0 Then
        ChMsg "Bifeaza cel putin o datorie (sau completeaza suma primita).", False
        Exit Sub
    End If
    mo = Ctl("cboInMod").Text
    an = Year(dt)
    nr = NextNo(SH_CH, aid, 5, 4, an, 0, "")
    nrc = "CH " & CStr(nr) & "/" & CStr(an)
    pl = Trim$(Ctl("lstInAp").List(inCur, 3))
    Set ws = DbWb.Worksheets(SH_CH)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = NewId(ws)
    ws.Cells(rr, 2).Value = aid
    ws.Cells(rr, 3).Value = "CH"
    ws.Cells(rr, 4).Value = nr
    ws.Cells(rr, 5).Value = an
    ws.Cells(rr, 6).Value = dt
    ws.Cells(rr, 6).NumberFormat = "dd.mm.yyyy"
    ws.Cells(rr, 7).NumberFormat = "@"
    ws.Cells(rr, 7).Value = inK(inCur)
    ws.Cells(rr, 8).Value = pl
    ws.Cells(rr, 9).Value = tot
    ws.Cells(rr, 10).Value = SumaLitere(tot)
    ws.Cells(rr, 11).Value = aI
    ws.Cells(rr, 12).Value = aR
    ws.Cells(rr, 13).Value = aP
    ws.Cells(rr, 14).Value = aZ
    ws.Cells(rr, 15).Value = mo
    ws.Cells(rr, 17).Value = Gt("txtInObs")
    ws.Cells(rr, 18).Value = nrc
    ws.Cells(rr, 19).Value = det
    ws.Range(ws.Cells(rr, 9), ws.Cells(rr, 9)).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 11), ws.Cells(rr, 14)).NumberFormat = "0.00"
    Set wi = DbWb.Worksheets(SH_IN)
    tp = Array("Intretinere", "Fond rulment", "Fond reparatii", "Penalizari")
    am = Array(aI, aR, aP, aZ)
    For k = 0 To 3
        sm = CDbl(am(k))
        If sm > 0 Then
            rr = LastRow(wi) + 1
            wi.Cells(rr, 1).Value = NewId(wi)
            wi.Cells(rr, 2).Value = aid
            wi.Cells(rr, 3).NumberFormat = "@"
            wi.Cells(rr, 3).Value = inK(inCur)
            wi.Cells(rr, 4).Value = dt
            wi.Cells(rr, 4).NumberFormat = "dd.mm.yyyy"
            wi.Cells(rr, 5).Value = sm
            wi.Cells(rr, 5).NumberFormat = "0.00"
            wi.Cells(rr, 6).Value = CStr(tp(k))
            wi.Cells(rr, 7).Value = nrc
            wi.Cells(rr, 8).Value = mo
            wi.Cells(rr, 9).Value = Gt("txtInObs")
        End If
    Next k
    SetT "txtInObs", ""
    keep = inCur
    frCh.Visible = False
    PageVis ncIn, True
    inCur = keep
    RefreshIn
    AutoReg
    InMsg "Chitanta " & nrc & " (" & Format$(tot, "0.00") & " lei) a fost emisa si inregistrata in registre." & IIf(av > 0.005, " Avans cote intretinere: " & Format$(av, "0.00") & " lei.", ""), True
    RefreshSteps
End Sub

Private Sub btnInDel_Click()
    Dim i As Long, keep As Long, aid As Long, ws As Worksheet, wi As Worksheet, r As Long, nrc As String
    If inCur < 0 Then
        InMsg "Alege apartamentul si chitanta de anulat.", False
        Exit Sub
    End If
    i = Ctl("lstInPl").ListIndex
    If i < 0 Then
        InMsg "Alege din lista de jos chitanta de anulat.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_CH)
    If CellS(ws, inPlRw(i), 16) <> "" Then
        InMsg "Chitanta este deja anulata.", False
        Exit Sub
    End If
    nrc = CellS(ws, inPlRw(i), 18)
    If MsgBox("Anulezi chitanta " & nrc & "? Numarul ei ramane in registru, marcat ANULATA.", vbYesNo + vbQuestion, "Anulare chitanta") = vbNo Then Exit Sub
    aid = SelAsId()
    ws.Cells(inPlRw(i), 16).Value = "Da"
    Set wi = DbWb.Worksheets(SH_IN)
    For r = LastRow(wi) To 2 Step -1
        If CellS(wi, r, 2) = CStr(aid) And CellS(wi, r, 7) = nrc Then wi.Rows(r).Delete
    Next r
    keep = inCur
    inCur = keep
    RefreshIn
    AutoReg
    InMsg "Chitanta " & nrc & " a fost anulata.", True
End Sub

Private Sub PrintHead(ByVal wt As Worksheet, ByVal aid As Long, ByVal titlu As String, ByVal nr As String, ByVal dt As String)
    wt.Cells(1, 1).Value = CellS(WsA(), AsRowOf(aid), 2)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 1).Font.Size = 14
    wt.Cells(2, 1).Value = AsInfo(aid)
    wt.Cells(2, 1).Font.Size = 9
    If CellS(WsA(), AsRowOf(aid), 10) <> "" Then wt.Cells(3, 1).Value = "IBAN: " & CellS(WsA(), AsRowOf(aid), 10)
    wt.Cells(3, 1).Font.Size = 9
    wt.Cells(5, 1).Value = titlu & " Nr. " & nr
    wt.Cells(5, 1).Font.Bold = True
    wt.Cells(5, 1).Font.Size = 16
    wt.Cells(6, 1).Value = "Data: " & dt
End Sub

Private Sub btnInTip_Click()
    Dim i As Long, ws As Worksheet, wt As Worksheet, aid As Long, r As Long, rw As Long, prev As Object, s As String, mm As Double
    Dim dl() As String, k As Long
    If inCur < 0 Then
        InMsg "Alege apartamentul si chitanta de tiparit.", False
        Exit Sub
    End If
    i = Ctl("lstInPl").ListIndex
    If i < 0 Then
        InMsg "Alege din lista de jos chitanta de tiparit.", False
        Exit Sub
    End If
    aid = SelAsId()
    r = inPlRw(i)
    Set ws = DbWb.Worksheets(SH_CH)
    mm = FmtMm(False)
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    If SheetExists("TIPAR_CHITANTA") Then
        Set wt = DbWb.Worksheets("TIPAR_CHITANTA")
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = "TIPAR_CHITANTA"
    End If
    wt.Cells.Clear
    wt.Columns(1).ColumnWidth = 34
    wt.Columns(2).ColumnWidth = 24
    wt.Columns(3).ColumnWidth = 24
    PrintHead wt, aid, "CHITANTA", CellS(ws, r, 18), Format$(CDate(ws.Cells(r, 6).Value), "dd.mm.yyyy")
    If CellS(ws, r, 16) <> "" Then
        wt.Cells(6, 3).Value = "ANULATA"
        wt.Cells(6, 3).Font.Bold = True
        wt.Cells(6, 3).Font.Color = RGB(190, 0, 0)
    End If
    wt.Cells(8, 1).Value = "Am primit de la: " & CellS(ws, r, 8)
    wt.Cells(9, 1).Value = "Apartament: Bloc " & Replace(Replace(CellS(ws, r, 7), "|", " / Sc. ", 1, 1), "|", " / Ap. ", 1, 1)
    wt.Cells(11, 1).Value = "Suma de: " & Format$(CellD(ws, r, 9), "0.00") & " lei"
    wt.Cells(11, 1).Font.Bold = True
    wt.Cells(11, 1).Font.Size = 13
    wt.Cells(12, 1).Value = "adica: " & CellS(ws, r, 10)
    rw = 14
    wt.Cells(rw, 1).Value = "Reprezentand:"
    wt.Cells(rw, 1).Font.Bold = True
    If CellS(ws, r, 19) <> "" Then
        dl = Split(CellS(ws, r, 19), vbLf)
        For k = 0 To UBound(dl)
            rw = rw + 1
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 3)).Merge
            wt.Cells(rw, 1).Value = "  - " & dl(k)
            If Left$(dl(k), 22) = "Avans cote intretinere" Then wt.Cells(rw, 1).Font.Bold = True
            wt.Cells(rw, 1).WrapText = True
            wt.Cells(rw, 1).VerticalAlignment = -4160
            If Len(dl(k)) > 62 Then wt.Rows(rw).RowHeight = 28
        Next k
    Else
        If CellD(ws, r, 11) > 0 Then
            rw = rw + 1
            wt.Cells(rw, 1).Value = "  Cota de intretinere"
            wt.Cells(rw, 3).Value = ws.Cells(r, 11).Value
        End If
        If CDbl(ws.Cells(r, 12).Value) > 0 Then
            rw = rw + 1
            wt.Cells(rw, 1).Value = "  Fond de rulment"
            wt.Cells(rw, 3).Value = ws.Cells(r, 12).Value
        End If
        If CDbl(ws.Cells(r, 13).Value) > 0 Then
            rw = rw + 1
            wt.Cells(rw, 1).Value = "  Fond de reparatii"
            wt.Cells(rw, 3).Value = ws.Cells(r, 13).Value
        End If
        If CDbl(ws.Cells(r, 14).Value) > 0 Then
            rw = rw + 1
            wt.Cells(rw, 1).Value = "  Penalizari de intarziere"
            wt.Cells(rw, 3).Value = ws.Cells(r, 14).Value
        End If
        wt.Range(wt.Cells(15, 3), wt.Cells(rw, 3)).NumberFormat = "0.00"
    End If
    s = CellS(ws, r, 17)
    If s <> "" Then wt.Cells(rw + 1, 1).Value = "Observatii: " & s
    wt.Cells(rw + 3, 1).Value = "Modalitate: " & CellS(ws, r, 15)
    wt.Cells(rw + 5, 1).Value = "Administrator / casier: " & RolName(aid, "adm")
    wt.Cells(rw + 5, 3).Value = "Semnatura si stampila"
    On Error Resume Next
    With wt.PageSetup
        If mm >= 148 Then .PaperSize = IIf(mm >= 200, 9, 11)
        .Orientation = IIf(mm >= 200, 1, 2)
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
    On Error GoTo eh
    If mm < 148 Then ThermalFit wt, mm
    DbWb.Activate: wt.Activate
    FastOff
    InMsg "Chitanta (" & FmtName(False) & ") este in foaia TIPAR_CHITANTA" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la tiparire: " & Err.Description, False
End Sub

' ---------------- Dispozitii ----------------

Private Sub BuildDp(ByVal pg As Object)
    Dim c As Object
    Set frDp = FrameOver(pg, "frDp")
    Set c = MkLbl(frDp, "lblDpTitle", "Dispozitii de plata si de incasare", 10, 6, 800, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    MkLbl frDp, "lbDp1", "Tip dispozitie", 10, 30, 100, 12
    Set cboDpTip = MkCbo(frDp, "cboDpTip", 10, 43, 100, 18, False)
    cboDpTip.AddItem "Plata"
    cboDpTip.AddItem "Incasare"
    cboDpTip.AddItem "Depunere in banca"
    cboDpTip.AddItem "Ridicare din banca"
    cboDpTip.ListIndex = 0
    MkLbl frDp, "lbDp2", "Data (zz.ll.aaaa)", 114, 30, 100, 12
    MkTxt frDp, "txtDpData", 114, 43, 100, 18
    MkLbl frDp, "lbDp6", "Modalitate", 218, 30, 98, 12
    Set c = MkCbo(frDp, "cboDpMod", 218, 43, 98, 18, False)
    c.AddItem "Numerar"
    c.AddItem "Banca (OP)"
    c.ListIndex = 0
    MkLbl frDp, "lbDpP", "Proprietar din lista (sau lasa gol: alta persoana / firma)", 10, 68, 306, 12
    Set cboDpPers = MkCbo(frDp, "cboDpPers", 10, 81, 306, 18, False)
    MkLbl frDp, "lbDp3", "Nume si prenume / denumire (beneficiar sau platitor)", 10, 106, 306, 12
    MkTxt frDp, "txtDpBen", 10, 119, 306, 18
    MkLbl frDp, "lbDp4", "CNP / CUI", 10, 144, 100, 12
    MkTxt frDp, "txtDpCui", 10, 157, 100, 18
    MkLbl frDp, "lbDpA", "Act identitate (seria, nr.)", 114, 144, 100, 12
    MkTxt frDp, "txtDpAct", 114, 157, 100, 18
    MkLbl frDp, "lbDp5", "Suma (lei)", 218, 144, 98, 12
    MkTxt frDp, "txtDpSuma", 218, 157, 98, 18
    MkLbl frDp, "lbDpC", "Functia / calitatea", 10, 182, 306, 12
    Set cboDpCal = MkCbo(frDp, "cboDpCal", 10, 195, 306, 18, True)
    cboDpCal.AddItem "Proprietar"
    cboDpCal.AddItem "Furnizor"
    cboDpCal.AddItem "Persoana fizica"
    cboDpCal.AddItem "Persoana juridica"
    cboDpCal.AddItem "Colaborator / prestator"
    MkLbl frDp, "lbDp7", "Factura de achitat (doar la plata)", 10, 220, 306, 12
    Set cboDpFa = MkCbo(frDp, "cboDpFa", 10, 233, 306, 18, False)
    MkLbl frDp, "lbDp8", "Din fond (optional)", 10, 258, 150, 12
    Set cboDpFond = MkCbo(frDp, "cboDpFond", 10, 271, 150, 18, False)
    cboDpFond.AddItem "(fara fond)"
    cboDpFond.AddItem "Fond rulment"
    cboDpFond.AddItem "Fond reparatii"
    cboDpFond.AddItem "Fond penalizari"
    cboDpFond.AddItem "Sume speciale"
    cboDpFond.ListIndex = 0
    MkLbl frDp, "lbDp9", "Destinatie (fond penalizari)", 166, 258, 150, 12
    Set c = MkCbo(frDp, "cboDpDest", 166, 271, 150, 18, False)
    c.AddItem "(alege)"
    c.AddItem "Penalitati impuse de terti"
    c.AddItem "Reparatii proprietate comuna"
    c.AddItem "Reabilitare termica"
    c.AddItem "Consolidare"
    c.ListIndex = 0
    MkLbl frDp, "lbDp10", "Scopul platii / incasarii", 10, 296, 306, 12
    MkTxt frDp, "txtDpExp", 10, 309, 306, 18
    Set c = MkLbl(frDp, "lblDpMsg", "", 10, 330, 306, 26)
    c.ForeColor = RGB(160, 0, 0)
    c.Font.Size = 8
    Set btnDpAdd = MkBtn(frDp, "btnDpAdd", "Emite dispozitia", 10, 358, 150, 22)
    Set btnDpAn = MkBtn(frDp, "btnDpAn", "Anuleaza selectata", 166, 358, 150, 22)
    Set btnDpTip = MkBtn(frDp, "btnDpTip", "Tipareste (formular 14-4-4) >>", 10, 384, 150, 22)
    Set btnDpClose = MkBtn(frDp, "btnDpClose", "<< Inapoi la incasari", 166, 384, 150, 22)
    MkLbl frDp, "lbFmt2", "Format tiparire:", 330, 392, 84, 12
    Set cboFmt2 = MkCbo(frDp, "cboFmt2", 416, 388, 190, 18, False)
    FmtItems cboFmt2
    MkTxt frDp, "txtFmtMm2", 612, 388, 80, 18
    ColHead frDp, "hD", 28, 332, "Nr.", 86
    ColHead frDp, "hD", 28, 420, "Data", 62
    ColHead frDp, "hD", 28, 484, "Tip", 48
    ColHead frDp, "hD", 28, 534, "Beneficiar / platitor", 150
    ColHead frDp, "hD", 28, 686, "Suma", 60
    ColHead frDp, "hD", 28, 750, "Stare", 60
    Set lstDp = frDp.Controls.Add("Forms.ListBox.1", "lstDp", True)
    lstDp.Left = 330
    lstDp.Top = 42
    lstDp.Width = 496
    lstDp.Height = 340
    lstDp.ColumnCount = 6
    lstDp.ColumnWidths = "88;64;50;152;62;60"
    reg.Add lstDp, "lstDp"
    frDp.Visible = False
End Sub

Private Sub DpMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblDpMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblDpMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblDpMsg").Caption = t
End Sub

Private Sub RefreshDp()
    Dim aid As Long, old As Boolean, dv As Variant, nd As Long, r As Long, n As Long, dd As Date
    Dim fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double, fn As Collection, sd As Double
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lstDp").Clear
    ReDim dpRw(0 To 0)
    Ctl("cboDpFa").Clear
    ReDim dpFa(0 To 0)
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    ReDim dpRw(0 To IIf(nd > 1, nd, 1))
    For r = nd To 2 Step -1
        If VS(dv, r, 2) = CStr(aid) Then
            Ctl("lstDp").AddItem VS(dv, r, 20)
            If VDt(dv, r, 7, dd) Then Ctl("lstDp").List(n, 1) = Format$(dd, "dd.mm.yyyy")
            Ctl("lstDp").List(n, 2) = IIf(VS(dv, r, 23) <> "", VS(dv, r, 23), VS(dv, r, 3))
            Ctl("lstDp").List(n, 3) = VS(dv, r, 8)
            Ctl("lstDp").List(n, 4) = Format$(VD(dv, r, 10), "0.00")
            If VS(dv, r, 19) <> "" Then Ctl("lstDp").List(n, 5) = "ANULATA"
            dpRw(n) = r
            n = n + 1
        End If
    Next r
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 Then
        paid = PaidArr(fv, nf, pv, np)
        Set fn = FzNames()
        ReDim dpFa(0 To nf)
        n = 0
        Ctl("cboDpFa").AddItem "(fara factura)"
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then
                sd = VD(fv, r, 9) - paid(r)
                If sd > 0.005 Then
                    n = n + 1
                    dpFa(n) = r
                    Ctl("cboDpFa").AddItem VS(fv, r, 5) & " | " & FzNm(fn, VS(fv, r, 4)) & " | " & VS(fv, r, 8) & " | sold " & Format$(sd, "0.00")
                End If
            End If
        Next r
        Ctl("cboDpFa").ListIndex = 0
    End If
    Ctl("cboDpPers").Clear
    Ctl("cboDpPers").AddItem "(alta persoana / firma)"
    np = SortedApts(aid, dpPv, dpPr)
    For r = 1 To np
        Ctl("cboDpPers").AddItem "Bl. " & VS(dpPv, dpPr(r - 1), 3) & " / Sc. " & VS(dpPv, dpPr(r - 1), 4) & " / Ap. " & VS(dpPv, dpPr(r - 1), 5) & " - " & Trim$(VS(dpPv, dpPr(r - 1), 6) & " " & VS(dpPv, dpPr(r - 1), 7))
    Next r
    Ctl("cboDpPers").ListIndex = 0
    If Gt("txtDpData") = "" Then SetT "txtDpData", Format$(Date, "dd.mm.yyyy")
    busy = old
End Sub

Private Sub cboDpPers_Change()
    Dim i As Long, r As Long
    If busy Then Exit Sub
    i = Ctl("cboDpPers").ListIndex
    If i <= 0 Then Exit Sub
    r = dpPr(i - 1)
    SetT "txtDpBen", Trim$(VS(dpPv, r, 6) & " " & VS(dpPv, r, 7))
    SetT "txtDpCui", VS(dpPv, r, 8)
    busy = True
    Ctl("cboDpCal").Text = "Proprietar - Bl. " & VS(dpPv, r, 3) & ", Sc. " & VS(dpPv, r, 4) & ", Ap. " & VS(dpPv, r, 5)
    busy = False
End Sub

Private Sub btnInDsp_Click()
    If SelAsId() = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    RefreshDp
    DpMsg "", True
    PageVis ncIn, False
    frDp.Visible = True
    frDp.ZOrder 0
End Sub

Private Sub btnDpClose_Click()
    frDp.Visible = False
    PageVis ncIn, True
    RefreshIn
End Sub

Private Sub cboDpTip_Change()
    If busy Then Exit Sub
    If Ctl("cboDpTip").Text = "Incasare" Then
        busy = True
        Ctl("cboDpFa").ListIndex = 0
        Ctl("cboDpFond").ListIndex = 0
        busy = False
    ElseIf Ctl("cboDpTip").Text = "Depunere in banca" Or Ctl("cboDpTip").Text = "Ridicare din banca" Then
        busy = True
        Ctl("cboDpFa").ListIndex = 0
        Ctl("cboDpFond").ListIndex = 0
        Ctl("cboDpMod").Text = "Numerar"
        If Ctl("cboDpTip").Text = "Depunere in banca" Then
            SetT "txtDpBen", "Cont curent asociatie (banca)"
            SetT "txtDpExp", "Depunere numerar in contul asociatiei (art. 67 alin. 2 Legea 196/2018)"
        Else
            SetT "txtDpBen", "Cont curent asociatie (banca)"
            SetT "txtDpExp", "Ridicare numerar din cont pentru cheltuieli neprevazute (max. 1.000 lei/luna, cu aprobarea AG)"
        End If
        busy = False
    End If
End Sub

Private Sub cboDpFa_Change()
    Dim fv As Variant, nf As Long, i As Long, r As Long, fn As Collection, pv As Variant, np As Long, paid() As Double
    If busy Then Exit Sub
    i = Ctl("cboDpFa").ListIndex
    If i <= 0 Then Exit Sub
    r = dpFa(i)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    paid = PaidArr(fv, nf, pv, np)
    Set fn = FzNames()
    SetT "txtDpBen", FzNm(fn, VS(fv, r, 4))
    SetT "txtDpSuma", Format$(VD(fv, r, 9) - paid(r), "0.00")
    SetT "txtDpExp", "Plata factura " & VS(fv, r, 5) & " - " & VS(fv, r, 8)
    Ctl("cboDpCal").Text = "Furnizor"
    busy = True
    Ctl("cboDpTip").Text = "Plata"
    busy = False
End Sub

Private Function FondAptOk(ByVal aid As Long, ByVal tip As String, ByVal fd As String, ByVal sm As Double) As Boolean
    Dim ix As Long, r As Long, k As String, oc As Long, it As String, iv As Variant, ni As Long, dv As Variant, nd As Long, i As Long, av As Double
    FondAptOk = True
    If tip <> "Plata" Then Exit Function
    If fd = "Fond rulment" Then
        oc = 21
        it = "fond rulment"
    ElseIf fd = "Fond reparatii" Then
        oc = 22
        it = "fond reparatii"
    Else
        Exit Function
    End If
    ix = Ctl("cboDpPers").ListIndex
    If ix <= 0 Then Exit Function
    r = dpPr(ix - 1)
    k = AptKey(dpPv, r)
    av = VD(dpPv, r, oc)
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For i = 2 To ni
        If VS(iv, i, 2) = CStr(aid) And VS(iv, i, 3) = k And Norm(VS(iv, i, 6)) = it Then av = av + VD(iv, i, 5)
    Next i
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For i = 2 To nd
        If VS(dv, i, 2) = CStr(aid) And VS(dv, i, 19) = "" And VS(dv, i, 3) = "Plata" And VS(dv, i, 15) = fd And VS(dv, i, 24) = k Then av = av - VD(dv, i, 10)
    Next i
    If sm > av + 0.005 Then
        DpMsg "Restituirea depaseste suma pe care apartamentul o are in " & LCase$(fd) & ": " & Format$(av, "0.00") & " lei disponibili.", False
        FondAptOk = False
    End If
End Function

Private Sub btnDpAdd_Click()
    Dim aid As Long, dt As Date, sm As Double, tip As String, mo As String, fd As String, ds As String, nr As Long, an As Long, nrc As String
    Dim ws As Worksheet, rr As Long, fi As Long, wp As Worksheet, pv As Variant, rws() As Long, m As Long, cons As Double, chel As Double
    Dim iv As Variant, ni As Long, r As Long, dv As Variant, nd As Long, ar As Long, sold As Double, fv As Variant, nf As Long, tr As String
    aid = SelAsId()
    tip = Ctl("cboDpTip").Text
    mo = Ctl("cboDpMod").Text
    fd = Ctl("cboDpFond").Text
    ds = Ctl("cboDpDest").Text
    If Gt("txtDpData") = "" Then
        dt = Date
    ElseIf Not ParseDt(Gt("txtDpData"), dt) Then
        DpMsg "Data: foloseste formatul zz.ll.aaaa.", False
        Exit Sub
    End If
    If Gt("txtDpBen") = "" Then
        DpMsg "Completeaza beneficiarul / platitorul.", False
        Exit Sub
    End If
    If Not IsNum(Gt("txtDpSuma")) Then
        DpMsg "Suma trebuie sa fie un numar pozitiv.", False
        Exit Sub
    End If
    sm = ToD(Gt("txtDpSuma"))
    If sm <= 0 Then
        DpMsg "Suma trebuie sa fie mai mare ca zero.", False
        Exit Sub
    End If
    If tip = "Incasare" And fd <> "Sume speciale" Then fd = "(fara fond)"
    tr = ""
    If tip = "Depunere in banca" Then
        tr = "Depunere"
        tip = "Plata"
    ElseIf tip = "Ridicare din banca" Then
        tr = "Ridicare"
        tip = "Incasare"
    End If
    If tr <> "" Then
        AutoReg
        fd = "(fara fond)"
        mo = "Numerar"
        If tr = "Depunere" And sm > gCasa + 0.005 Then
            DpMsg "Sold insuficient in casa: " & Format$(gCasa, "0.00") & " lei disponibili pentru depunere.", False
            Exit Sub
        End If
        If tr = "Ridicare" And sm > gBanca + 0.005 Then
            DpMsg "Sold insuficient in banca: " & Format$(gBanca, "0.00") & " lei disponibili pentru ridicare.", False
            Exit Sub
        End If
    End If
    If fd = "Sume speciale" And tip = "Plata" Then
        AutoReg
        If sm > gSs + 0.005 Then
            DpMsg "Sold insuficient in sumele speciale: " & Format$(gSs, "0.00") & " lei disponibili.", False
            Exit Sub
        End If
    End If
    If (fd = "Fond rulment" Or fd = "Fond reparatii") And tip = "Plata" Then
        AutoReg
        If fd = "Fond rulment" And sm > gFr + 0.005 Then
            DpMsg "Sold insuficient in fondul de rulment: " & Format$(gFr, "0.00") & " lei disponibili. Plata ar duce fondul pe minus.", False
            Exit Sub
        End If
        If fd = "Fond reparatii" And sm > gFrep + 0.005 Then
            DpMsg "Sold insuficient in fondul de reparatii: " & Format$(gFrep, "0.00") & " lei disponibili. Plata ar duce fondul pe minus.", False
            Exit Sub
        End If
    End If
    If fd = "Fond penalizari" Then
        If Ctl("cboDpDest").ListIndex <= 0 Then
            DpMsg "Fondul de penalizari se poate folosi doar pentru: penalitati impuse de terti, reparatii la proprietatea comuna, reabilitare termica sau consolidare. Alege destinatia.", False
            Exit Sub
        End If
        ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
        For r = 2 To ni
            If VS(iv, r, 2) = CStr(aid) And Norm(VS(iv, r, 6)) = "penalizari" Then cons = cons + VD(iv, r, 5)
        Next r
        nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
        For r = 2 To nd
            If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" And VS(dv, r, 15) = "Fond penalizari" Then chel = chel + VD(dv, r, 10)
        Next r
        If sm > cons - chel + 0.005 Then
            DpMsg "Sold insuficient in fondul de penalizari: " & Format$(cons - chel, "0.00") & " lei disponibili.", False
            Exit Sub
        End If
    Else
        ds = ""
    End If
    If Not FondAptOk(aid, tip, fd, sm) Then Exit Sub
    fi = Ctl("cboDpFa").ListIndex
    If tip = "Incasare" Or tr <> "" Then fi = 0
    an = Year(dt)
    nr = NextNo(SH_DP, aid, 6, 5, an, 3, tip)
    If tip = "Plata" Then
        nrc = "DP " & CStr(nr) & "/" & CStr(an)
    Else
        nrc = "DI " & CStr(nr) & "/" & CStr(an)
    End If
    ar = AsRowOf(aid)
    Set ws = DbWb.Worksheets(SH_DP)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = NewId(ws)
    ws.Cells(rr, 2).Value = aid
    ws.Cells(rr, 3).Value = tip
    ws.Cells(rr, 4).Value = IIf(tip = "Plata", "DP", "DI")
    ws.Cells(rr, 5).Value = nr
    ws.Cells(rr, 6).Value = an
    ws.Cells(rr, 7).Value = dt
    ws.Cells(rr, 7).NumberFormat = "dd.mm.yyyy"
    ws.Cells(rr, 8).Value = Gt("txtDpBen")
    ws.Cells(rr, 9).NumberFormat = "@"
    ws.Cells(rr, 9).Value = Gt("txtDpCui")
    ws.Cells(rr, 10).Value = sm
    ws.Cells(rr, 10).NumberFormat = "0.00"
    ws.Cells(rr, 11).Value = SumaLitere(sm)
    ws.Cells(rr, 12).Value = Gt("txtDpExp")
    If fi > 0 Then
        ws.Cells(rr, 13).Value = DbWb.Worksheets(SH_FA).Cells(dpFa(fi), 1).Value
    End If
    ws.Cells(rr, 14).Value = mo
    If fd <> "(fara fond)" Then ws.Cells(rr, 15).Value = fd
    If Ctl("cboDpPers").ListIndex > 0 Then
        ws.Cells(1, 24).Value = "Apartament (cheie)"
        ws.Cells(rr, 24).NumberFormat = "@"
        ws.Cells(rr, 24).Value = AptKey(dpPv, dpPr(Ctl("cboDpPers").ListIndex - 1))
    End If
    ws.Cells(rr, 16).Value = ds
    ws.Cells(rr, 18).Value = CellS(WsA(), ar, 7)
    ws.Cells(rr, 20).Value = nrc
    ws.Cells(rr, 21).Value = Ctl("cboDpCal").Text
    ws.Cells(rr, 22).NumberFormat = "@"
    ws.Cells(rr, 22).Value = Gt("txtDpAct")
    If tr <> "" Then
        ws.Cells(1, 23).Value = "Transfer casa-banca"
        ws.Cells(rr, 23).Value = tr
    End If
    If fi > 0 Then
        Set wp = DbWb.Worksheets(SH_PL)
        rr = LastRow(wp) + 1
        wp.Cells(rr, 1).Value = NewId(wp)
        wp.Cells(rr, 2).Value = DbWb.Worksheets(SH_FA).Cells(dpFa(fi), 1).Value
        wp.Cells(rr, 3).Value = dt
        wp.Cells(rr, 3).NumberFormat = "dd.mm.yyyy"
        wp.Cells(rr, 4).Value = sm
        wp.Cells(rr, 4).NumberFormat = "0.00"
        If mo = "Numerar" Then
            wp.Cells(rr, 5).Value = "Casa"
        Else
            wp.Cells(rr, 5).Value = "Banca"
        End If
        wp.Cells(rr, 6).Value = nrc
        wp.Cells(rr, 7).Value = "Dispozitie de plata"
    End If
    SetT "txtDpSuma", ""
    SetT "txtDpBen", ""
    SetT "txtDpCui", ""
    SetT "txtDpAct", ""
    busy = True
    Ctl("cboDpPers").ListIndex = 0
    busy = False
    SetT "txtDpExp", ""
    RefreshDp
    AutoReg
    DpMsg "Dispozitia " & nrc & " a fost emisa si inregistrata in registre." & IIf(gAlert <> "", " ATENTIE: " & Replace(gAlert, vbLf, " "), ""), (gAlert = "")
End Sub

Private Sub btnDpAn_Click()
    Dim i As Long, ws As Worksheet, nrc As String, wp As Worksheet, r As Long
    i = Ctl("lstDp").ListIndex
    If i < 0 Then
        DpMsg "Alege din lista dispozitia de anulat.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_DP)
    If CellS(ws, dpRw(i), 19) <> "" Then
        DpMsg "Dispozitia este deja anulata.", False
        Exit Sub
    End If
    nrc = CellS(ws, dpRw(i), 20)
    If MsgBox("Anulezi dispozitia " & nrc & "? Numarul ei ramane in registru, marcat ANULATA.", vbYesNo + vbQuestion, "Anulare dispozitie") = vbNo Then Exit Sub
    ws.Cells(dpRw(i), 19).Value = "Da"
    Set wp = DbWb.Worksheets(SH_PL)
    For r = LastRow(wp) To 2 Step -1
        If CellS(wp, r, 6) = nrc Then wp.Rows(r).Delete
    Next r
    RefreshDp
    AutoReg
    DpMsg "Dispozitia " & nrc & " a fost anulata.", True
End Sub

Private Sub btnDpTip_Click()
    Dim i As Long, ws As Worksheet, wt As Worksheet, aid As Long, r As Long, ar As Long, pl As Boolean, sm As String, ttl As String, mm As Double
    i = Ctl("lstDp").ListIndex
    If i < 0 Then
        DpMsg "Alege din lista dispozitia de tiparit.", False
        Exit Sub
    End If
    aid = SelAsId()
    ar = AsRowOf(aid)
    r = dpRw(i)
    Set ws = DbWb.Worksheets(SH_DP)
    pl = (CellS(ws, r, 3) = "Plata")
    sm = Format$(CDbl(ws.Cells(r, 10).Value), "#,##0.00") & " lei"
    mm = FmtMm(True)
    FastOn
    On Error GoTo eh
    If SheetExists("TIPAR_DISPOZITIE") Then
        Set wt = DbWb.Worksheets("TIPAR_DISPOZITIE")
        wt.ResetAllPageBreaks
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = "TIPAR_DISPOZITIE"
    End If
    wt.Cells.Clear
    wt.Columns(1).ColumnWidth = 34
    wt.Columns(2).ColumnWidth = 22
    wt.Columns(3).ColumnWidth = 30
    wt.Cells(1, 1).Value = "Unitatea: " & CellS(WsA(), ar, 2)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 3).Value = "Cod 14-4-4"
    wt.Cells(2, 1).Value = AsInfo(aid)
    wt.Cells(2, 1).Font.Size = 9
    If pl Then
        ttl = "DISPOZITIE DE PLATA CATRE CASIERIE"
    Else
        ttl = "DISPOZITIE DE INCASARE CATRE CASIERIE"
    End If
    wt.Cells(4, 1).Value = ttl
    wt.Cells(4, 1).Font.Bold = True
    wt.Cells(4, 1).Font.Size = 14
    wt.Cells(5, 1).Value = "nr. " & CellS(ws, r, 20) & "  din data " & Format$(CDate(ws.Cells(r, 7).Value), "dd.mm.yyyy")
    wt.Cells(5, 1).Font.Bold = True
    If CellS(ws, r, 19) <> "" Then
        wt.Cells(5, 3).Value = "ANULATA"
        wt.Cells(5, 3).Font.Bold = True
        wt.Cells(5, 3).Font.Color = RGB(190, 0, 0)
    End If
    wt.Cells(7, 1).Value = "Numele si prenumele / denumirea:"
    wt.Cells(7, 2).Value = CellS(ws, r, 8)
    wt.Cells(8, 1).Value = "Functia / calitatea:"
    wt.Cells(8, 2).Value = CellS(ws, r, 21)
    wt.Cells(9, 1).Value = IIf(pl, "Se plateste suma de (in cifre):", "Se incaseaza suma de (in cifre):")
    wt.Cells(9, 2).Value = sm
    wt.Cells(9, 2).Font.Bold = True
    wt.Cells(10, 1).Value = "adica (in litere):"
    wt.Cells(10, 2).Value = CellS(ws, r, 11)
    wt.Cells(11, 1).Value = IIf(pl, "Scopul platii:", "Scopul incasarii:")
    wt.Cells(11, 2).Value = CellS(ws, r, 12) & IIf(CellS(ws, r, 15) <> "", " (din " & CellS(ws, r, 15) & IIf(CellS(ws, r, 16) <> "", " - " & CellS(ws, r, 16), "") & ")", "")
    wt.Cells(13, 1).Value = "Conducatorul unitatii (presedinte):"
    wt.Cells(13, 2).Value = CellS(ws, r, 18)
    wt.Cells(14, 1).Value = "Semnatura: ____________________"
    wt.Cells(16, 1).Value = "Viza de control financiar preventiv / financiar-contabil:"
    wt.Cells(17, 1).Value = RolName(aid, "adm") & " (administrator)"
    wt.Range("A7:A16").Font.Bold = False
    wt.Range("B7:C11").WrapText = False
    wt.Cells(19, 1).Value = "CONFIRMAREA PRIMIRII / PREDARII SUMEI"
    wt.Cells(19, 1).Font.Bold = True
    wt.Cells(20, 1).Value = "Actul de identitate (seria, nr.) / CNP / CUI:"
    wt.Cells(20, 2).Value = Trim$(CellS(ws, r, 22) & "  " & CellS(ws, r, 9))
    wt.Cells(22, 1).Value = IIf(pl, "Am primit suma de:", "Am predat suma de:")
    wt.Cells(22, 2).Value = sm
    wt.Cells(22, 2).Font.Bold = True
    wt.Cells(23, 1).Value = "Data: ____________"
    wt.Cells(23, 2).Value = "Semnatura: ____________________"
    wt.Cells(25, 1).Value = "CASIER"
    wt.Cells(25, 1).Font.Bold = True
    wt.Cells(25, 2).Value = RolName(aid, "adm")
    wt.Cells(26, 1).Value = IIf(pl, "Suma platita (in cifre):", "Suma incasata (in cifre):")
    wt.Cells(26, 2).Value = sm
    wt.Cells(27, 1).Value = "Data: ____________"
    wt.Cells(27, 2).Value = "Semnatura: ____________________"
    wt.Range("A4:C27").Font.Size = 11
    wt.Cells(4, 1).Font.Size = 14
    wt.Range("A1:C2").Font.Size = 10
    wt.Cells(2, 1).Font.Size = 9
    On Error Resume Next
    With wt.PageSetup
        If mm >= 148 Then .PaperSize = IIf(mm >= 200, 9, 11)
        .Orientation = 1
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
    On Error GoTo eh
    If mm < 148 Then ThermalFit wt, mm
    DbWb.Activate: wt.Activate
    FastOff
    DpMsg "Formularul 14-4-4 (o singura pagina, " & FmtName(True) & ") este in foaia TIPAR_DISPOZITIE" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    DpMsg "Eroare la tiparire: " & Err.Description, False
End Sub

' ---------------- Registre plati si incasari (casa / banca) / fonduri ----------------

Private Function AsOfD() As Date
    If gAsOf = 0 Then
        AsOfD = Date
    Else
        AsOfD = gAsOf
    End If
End Function

Private Function InAsOf(ByRef v As Variant, ByVal r As Long, ByVal c As Long) As Boolean
    Dim d As Date
    If VDt(v, r, c, d) Then InAsOf = (d <= AsOfD())
End Function

Private Sub RgAdd(ByVal cash As Boolean, ByVal dt As Date, ByVal doc As String, ByVal ex As String, ByVal inn As Double, ByVal outt As Double, Optional ByVal tr As Boolean = False)
    If dt > AsOfD() Then Exit Sub
    If rgN >= UBound(rgD) Then Exit Sub
    rgN = rgN + 1
    rgC(rgN) = cash
    rgT(rgN) = tr
    rgD(rgN) = dt
    rgDoc(rgN) = doc
    rgEx(rgN) = ex
    rgIn(rgN) = inn
    rgOut(rgN) = outt
End Sub

Private Sub RgWrite(ByVal nm As String, ByVal titlu As String, ByVal aid As Long, ByVal wantCash As Boolean, ByVal opening As Double)
    Dim wr As Worksheet, ord() As Long, i As Long, j As Long, t As Long, n As Long, arr() As Variant, bal As Double, rw As Long
    Dim ti As Double, to2 As Double
    If SheetExists(nm) Then
        Set wr = DbWb.Worksheets(nm)
    Else
        Set wr = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wr.Name = nm
    End If
    wr.Cells.Clear
    wr.Cells(1, 1).Value = titlu & " - " & CellS(WsA(), AsRowOf(aid), 2)
    wr.Cells(1, 1).Font.Bold = True
    wr.Cells(1, 1).Font.Size = 14
    wr.Cells(2, 1).Value = "Generat automat din chitante, dispozitii si platile facturilor, la " & Format$(AsOfD(), "dd.mm.yyyy")
    wr.Range("A4:G4").Value = Array("Nr.", "Data", "Document", "Explicatie", "Incasari (lei)", "Plati (lei)", "Sold (lei)")
    wr.Range("A4:G4").Font.Bold = True
    wr.Range("A4:G4").Interior.Color = RGB(31, 78, 121)
    wr.Range("A4:G4").Font.Color = RGB(255, 255, 255)
    ReDim ord(1 To rgN + 1)
    For i = 1 To rgN
        If rgC(i) = wantCash Then
            n = n + 1
            t = i
            j = n - 1
            Do While j >= 1
                If rgD(ord(j)) <= rgD(t) Then Exit Do
                ord(j + 1) = ord(j)
                j = j - 1
            Loop
            ord(j + 1) = t
        End If
    Next i
    ReDim arr(1 To n + 1, 1 To 7)
    bal = opening
    arr(1, 1) = ""
    arr(1, 4) = "Sold la inceput"
    arr(1, 7) = Round(bal, 2)
    For i = 1 To n
        t = ord(i)
        bal = bal + rgIn(t) - rgOut(t)
        ti = ti + rgIn(t)
        to2 = to2 + rgOut(t)
        arr(i + 1, 1) = i
        arr(i + 1, 2) = rgD(t)
        arr(i + 1, 3) = rgDoc(t)
        arr(i + 1, 4) = rgEx(t)
        arr(i + 1, 5) = IIf(rgIn(t) <> 0, rgIn(t), "")
        arr(i + 1, 6) = IIf(rgOut(t) <> 0, rgOut(t), "")
        arr(i + 1, 7) = Round(bal, 2)
    Next i
    wr.Range("A5").Resize(n + 1, 7).Value = arr
    rw = n + 6
    wr.Cells(rw, 4).Value = "TOTAL / SOLD FINAL"
    wr.Cells(rw, 5).Value = ti
    wr.Cells(rw, 6).Value = to2
    wr.Cells(rw, 7).Value = Round(bal, 2)
    rgBal = Round(bal, 2)
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 7)).Font.Bold = True
    wr.Range(wr.Cells(5, 2), wr.Cells(rw, 2)).NumberFormat = "dd.mm.yyyy"
    wr.Range(wr.Cells(5, 5), wr.Cells(rw, 7)).NumberFormat = "#,##0.00"
    wr.Range(wr.Cells(4, 1), wr.Cells(rw, 7)).Borders.LineStyle = 1
    wr.Columns(1).ColumnWidth = 5
    wr.Columns(2).ColumnWidth = 12
    wr.Columns(3).ColumnWidth = 14
    wr.Columns(4).ColumnWidth = 80
    wr.Columns(4).WrapText = True
    wr.Range(wr.Columns(5), wr.Columns(7)).ColumnWidth = 15
    wr.Range(wr.Cells(5, 1), wr.Cells(rw, 7)).VerticalAlignment = -4160
    wr.Rows("5:" & CStr(rw)).AutoFit
    On Error Resume Next
    With wr.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$4:$4"
    End With
    On Error GoTo 0
End Sub

Private Sub FondSheet(ByVal aid As Long, ByVal nm As String, ByVal titlu As String, ByVal incTip As String, ByVal dpFond As String, ByVal opCol As Long, ByRef apv As Variant, ByRef rws() As Long, ByVal m As Long, ByRef pen() As Double)
    Dim ws As Worksheet, iv As Variant, ni As Long, dv As Variant, nd As Long, i As Long, ii As Long, j As Long, t As Long
    Dim fDt(0 To 3000) As Date, fDoc(0 To 3000) As String, fEx(0 To 3000) As String, fIn(0 To 3000) As Double, fOut(0 To 3000) As Double
    Dim n As Long, o() As Long, rw As Long, xd As Date, bal As Double, op As Double, inc As Double, k As String, who As String
    Dim a As Double, tIn As Double, tOu As Double, r As Long, sd As Double, tPen As Double
    If SheetExists(nm) Then
        Set ws = DbWb.Worksheets(nm)
    Else
        Set ws = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        ws.Name = nm
    End If
    ws.Cells.Clear
    ws.Cells(1, 1).Value = titlu & " - " & CellS(WsA(), AsRowOf(aid), 2)
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(2, 1).Value = "Situatie la " & Format$(AsOfD(), "dd.mm.yyyy") & " (generat automat din chitante si dispozitii de plata)"
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    If incTip = "penalizari" Then
        ws.Range("A4:H4").Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Sold la inceput", "Incasat", "Total", "Penalizari calculate de incasat")
    Else
        ws.Range("A4:H4").Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Sold la inceput", "Incasat", "Restituit / cheltuit din fond", "Sold fond apartament")
    End If
    Dim lc As String: lc = "H"
    Dim ptot As Double
    ws.Range("A4:" & lc & "4").Font.Bold = True
    ws.Range("A4:" & lc & "4").Interior.Color = RGB(31, 78, 121)
    ws.Range("A4:" & lc & "4").Font.Color = RGB(255, 255, 255)
    ws.Range("A4:" & lc & "4").WrapText = True
    ws.Rows(4).RowHeight = 46
    For i = 1 To m
        r = rws(i - 1)
        k = AptKey(apv, r)
        who = Trim$(VS(apv, r, 6) & " " & VS(apv, r, 7))
        inc = 0
        op = 0
        If opCol > 0 Then op = VD(apv, r, opCol)
        For ii = 2 To ni
            If VS(iv, ii, 2) = CStr(aid) And VS(iv, ii, 3) = k And InAsOf(iv, ii, 4) Then
                If Norm(VS(iv, ii, 6)) = incTip Then
                    inc = inc + VD(iv, ii, 5)
                    If VDt(iv, ii, 4, xd) And n < 3000 Then
                        n = n + 1
                        fDt(n) = xd
                        fDoc(n) = VS(iv, ii, 7)
                        fEx(n) = "Incasare de la " & who & " (ap. " & VS(apv, r, 3) & "/" & VS(apv, r, 4) & "/" & VS(apv, r, 5) & ")"
                        fIn(n) = VD(iv, ii, 5)
                        fOut(n) = 0
                    End If
                End If
            End If
        Next ii
        rw = 4 + i
        ws.Cells(rw, 1).NumberFormat = "@"
        ws.Cells(rw, 2).NumberFormat = "@"
        ws.Cells(rw, 3).NumberFormat = "@"
        ws.Cells(rw, 1).Value = VS(apv, r, 3)
        ws.Cells(rw, 2).Value = VS(apv, r, 4)
        ws.Cells(rw, 3).Value = VS(apv, r, 5)
        ws.Cells(rw, 4).Value = who
        ws.Cells(rw, 5).Value = op
        ws.Cells(rw, 6).Value = inc
        If incTip = "penalizari" Then
            ws.Cells(rw, 7).Formula = "=E" & rw & "+F" & rw
            ws.Cells(rw, 8).Value = pen(i)
        Else
            ptot = 0
            For ii = 2 To nd
                If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 3) = "Plata" And VS(dv, ii, 15) = dpFond And VS(dv, ii, 24) = k And InAsOf(dv, ii, 7) Then ptot = ptot + VD(dv, ii, 10)
            Next ii
            ws.Cells(rw, 7).Value = ptot
            ws.Cells(rw, 8).Formula = "=E" & rw & "+F" & rw & "-G" & rw
        End If
        sd = sd + op
    Next i
    rw = 5 + m
    ws.Cells(rw, 4).Value = "TOTAL"
    For j = 5 To 8
        ws.Cells(rw, j).Formula = "=SUM(" & ws.Cells(5, j).Address(False, False) & ":" & ws.Cells(rw - 1, j).Address(False, False) & ")"
    Next j
    ws.Range(ws.Cells(rw, 1), ws.Cells(rw, 8)).Font.Bold = True
    ws.Range(ws.Cells(5, 5), ws.Cells(rw, 8)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(4, 1), ws.Cells(rw, 8)).Borders.LineStyle = 1
    For ii = 2 To nd
        If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 3) = "Plata" And VS(dv, ii, 15) = dpFond And InAsOf(dv, ii, 7) Then
            If VDt(dv, ii, 7, xd) And n < 3000 Then
                n = n + 1
                fDt(n) = xd
                fDoc(n) = VS(dv, ii, 20)
                fEx(n) = "Plata catre " & VS(dv, ii, 8) & IIf(VS(dv, ii, 12) <> "", " - " & VS(dv, ii, 12), "") & IIf(VS(dv, ii, 16) <> "", " [" & VS(dv, ii, 16) & "]", "")
                fIn(n) = 0
                fOut(n) = VD(dv, ii, 10)
            End If
        End If
    Next ii
    Dim iD() As Date, iA() As Double, iE() As String, iC() As String, nIv As Long
    If opCol > 0 Then
        nIv = FondInvList(aid, dpFond, iD, iA, iE, iC)
        For ii = 1 To nIv
            If n < 3000 Then
                n = n + 1
                fDt(n) = iD(ii)
                fDoc(n) = iC(ii)
                fEx(n) = iE(ii)
                fIn(n) = 0
                fOut(n) = iA(ii)
            End If
        Next ii
    End If
    ReDim o(1 To n + 1)
    For i = 1 To n
        t = i
        j = i - 1
        Do While j >= 1
            If fDt(o(j)) <= fDt(t) Then Exit Do
            o(j + 1) = o(j)
            j = j - 1
        Loop
        o(j + 1) = t
    Next i
    rw = rw + 2
    ws.Cells(rw, 1).Value = "REGISTRU CRONOLOGIC - " & titlu
    ws.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    ws.Range(ws.Cells(rw, 1), ws.Cells(rw, 7)).Value = Array("Nr.", "Data", "Document", "Explicatie", "Incasari (lei)", "Plati (lei)", "Sold (lei)")
    ws.Range(ws.Cells(rw, 1), ws.Cells(rw, 7)).Font.Bold = True
    ws.Range(ws.Cells(rw, 1), ws.Cells(rw, 7)).Interior.Color = RGB(31, 78, 121)
    ws.Range(ws.Cells(rw, 1), ws.Cells(rw, 7)).Font.Color = RGB(255, 255, 255)
    j = rw
    rw = rw + 1
    bal = sd
    ws.Cells(rw, 4).Value = "Sold la inceput"
    ws.Cells(rw, 7).Value = Round(bal, 2)
    For i = 1 To n
        t = o(i)
        bal = bal + fIn(t) - fOut(t)
        tIn = tIn + fIn(t)
        tOu = tOu + fOut(t)
        rw = rw + 1
        ws.Cells(rw, 1).Value = i
        ws.Cells(rw, 2).Value = fDt(t)
        ws.Cells(rw, 2).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rw, 3).Value = fDoc(t)
        ws.Cells(rw, 4).Value = fEx(t)
        If fIn(t) <> 0 Then ws.Cells(rw, 5).Value = fIn(t)
        If fOut(t) <> 0 Then ws.Cells(rw, 6).Value = fOut(t)
        ws.Cells(rw, 7).Value = Round(bal, 2)
    Next i
    rw = rw + 1
    ws.Cells(rw, 4).Value = "TOTAL / SOLD FINAL"
    ws.Cells(rw, 5).Value = tIn
    ws.Cells(rw, 6).Value = tOu
    ws.Cells(rw, 7).Value = Round(bal, 2)
    ws.Range(ws.Cells(rw, 1), ws.Cells(rw, 7)).Font.Bold = True
    ws.Range(ws.Cells(j + 1, 5), ws.Cells(rw, 7)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(j, 1), ws.Cells(rw, 7)).Borders.LineStyle = 1
    ws.Columns(1).ColumnWidth = 8
    ws.Columns(2).ColumnWidth = 12
    ws.Columns(3).ColumnWidth = 14
    ws.Columns(4).ColumnWidth = 60
    ws.Range(ws.Columns(5), ws.Columns(8)).ColumnWidth = 15
    On Error Resume Next
    With ws.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    On Error GoTo 0
End Sub

Private Function CashAlerts() As String
    Dim i As Long, lim As Date, pend As Double, dep As Double, mk As Collection, k As String, s As String, v As Double, mm As Variant
    Dim keys() As String, vals() As Double, n As Long, j As Long, found As Boolean
    lim = AsOfD() - 1
    ReDim keys(1 To 120)
    ReDim vals(1 To 120)
    For i = 1 To rgN
        If rgC(i) Then
            If rgT(i) Then
                dep = dep + rgOut(i)
            Else
                If rgIn(i) <> 0 And rgD(i) <= lim Then pend = pend + rgIn(i)
                If rgOut(i) <> 0 Then
                    k = Format$(rgD(i), "mm.yyyy")
                    found = False
                    For j = 1 To n
                        If keys(j) = k Then
                            vals(j) = vals(j) + rgOut(i)
                            found = True
                            Exit For
                        End If
                    Next j
                    If Not found And n < 120 Then
                        n = n + 1
                        keys(n) = k
                        vals(n) = rgOut(i)
                    End If
                End If
            End If
        End If
    Next i
    If pend - dep > 0.005 Then s = s & "Incasari in numerar nedepuse in cont in 24 de ore: " & Format$(pend - dep, "0.00") & " lei (art. 67 alin. 2)." & vbLf
    For j = 1 To n
        If vals(j) > 1000.005 Then s = s & "Plati in numerar peste 1.000 lei in " & keys(j) & ": " & Format$(vals(j), "0.00") & " lei (art. 67 alin. 5, doar cu aprobarea AG)." & vbLf
    Next j
    If Right$(s, 1) = vbLf Then s = Left$(s, Len(s) - 1)
    CashAlerts = s
End Function

Private Sub SsSheet(ByVal aid As Long)
    Dim ws As Worksheet, dv As Variant, nd As Long, ii As Long, n As Long, xd As Date, i As Long, j As Long, t As Long, rw As Long
    Dim fDt(0 To 3000) As Date, fDoc(0 To 3000) As String, fEx(0 To 3000) As String, fIn(0 To 3000) As Double, fOut(0 To 3000) As Double, o() As Long
    Dim bal As Double, tIn As Double, tOu As Double, nm As String
    nm = "SUME_SPECIALE_" & aid
    If SheetExists(nm) Then
        Set ws = DbWb.Worksheets(nm)
    Else
        Set ws = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        ws.Name = nm
    End If
    ws.Cells.Clear
    ws.Cells(1, 1).Value = "REGISTRUL SUMELOR SPECIALE (14-6-25/c) - " & CellS(WsA(), AsRowOf(aid), 2)
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(2, 1).Value = "Venituri din folosirea partilor comune (chirii, antene, panouri publicitare, taxe operatori) si cheltuielile din ele - situatie la " & Format$(AsOfD(), "dd.mm.yyyy")
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For ii = 2 To nd
        If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 15) = "Sume speciale" And InAsOf(dv, ii, 7) Then
            If VDt(dv, ii, 7, xd) And n < 3000 Then
                n = n + 1
                fDt(n) = xd
                fDoc(n) = VS(dv, ii, 20)
                If VS(dv, ii, 3) = "Incasare" Then
                    fEx(n) = "Incasat de la " & VS(dv, ii, 8) & IIf(VS(dv, ii, 12) <> "", " - " & VS(dv, ii, 12), "")
                    fIn(n) = VD(dv, ii, 10)
                Else
                    fEx(n) = "Platit catre " & VS(dv, ii, 8) & IIf(VS(dv, ii, 12) <> "", " - " & VS(dv, ii, 12), "")
                    fOut(n) = VD(dv, ii, 10)
                End If
            End If
        End If
    Next ii
    ReDim o(1 To n + 1)
    For i = 1 To n
        t = i
        j = i - 1
        Do While j >= 1
            If fDt(o(j)) <= fDt(t) Then Exit Do
            o(j + 1) = o(j)
            j = j - 1
        Loop
        o(j + 1) = t
    Next i
    ws.Range("A4:G4").Value = Array("Nr.", "Data", "Document", "Operatiune", "Incasat de la terti (lei)", "Platit pentru lucrari (lei)", "Sold (lei)")
    ws.Range("A4:G4").Font.Bold = True
    ws.Range("A4:G4").Interior.Color = RGB(31, 78, 121)
    ws.Range("A4:G4").Font.Color = RGB(255, 255, 255)
    ws.Range("A4:G4").WrapText = True
    ws.Rows(4).RowHeight = 32
    rw = 4
    For i = 1 To n
        t = o(i)
        bal = bal + fIn(t) - fOut(t)
        tIn = tIn + fIn(t)
        tOu = tOu + fOut(t)
        rw = rw + 1
        ws.Cells(rw, 1).Value = i
        ws.Cells(rw, 2).Value = fDt(t)
        ws.Cells(rw, 2).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rw, 3).Value = fDoc(t)
        ws.Cells(rw, 4).Value = fEx(t)
        If fIn(t) <> 0 Then ws.Cells(rw, 5).Value = fIn(t)
        If fOut(t) <> 0 Then ws.Cells(rw, 6).Value = fOut(t)
        ws.Cells(rw, 7).Value = Round(bal, 2)
    Next i
    rw = rw + 1
    ws.Cells(rw, 4).Value = "TOTAL / SOLD"
    ws.Cells(rw, 5).Value = tIn
    ws.Cells(rw, 6).Value = tOu
    ws.Cells(rw, 7).Value = Round(bal, 2)
    ws.Range(ws.Cells(rw, 1), ws.Cells(rw, 7)).Font.Bold = True
    ws.Range(ws.Cells(5, 5), ws.Cells(rw, 7)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(4, 1), ws.Cells(rw, 7)).Borders.LineStyle = 1
    ws.Columns(1).ColumnWidth = 6
    ws.Columns(2).ColumnWidth = 12
    ws.Columns(3).ColumnWidth = 14
    ws.Columns(4).ColumnWidth = 60
    ws.Range(ws.Columns(5), ws.Columns(7)).ColumnWidth = 18
    ws.Cells(rw + 2, 1).Value = "Cum se inregistreaza: Contabilitate > Dispozitii > tip Incasare, 'Din fond' = Sume speciale (venit de la un tert); pentru cheltuieli: tip Plata, 'Din fond' = Sume speciale."
    gSs = Round(bal, 2)
    On Error Resume Next
    With ws.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    On Error GoTo 0
End Sub

Private Sub BuildRegistre(ByVal aid As Long)
    Dim cv As Variant, nc As Long, dv As Variant, nd As Long, pv As Variant, np As Long, fv As Variant, nf As Long
    Dim r As Long, dd As Date, i As Long, fn As Collection, fa As Collection, fr As Long, ar As Long, op1 As Double, op2 As Double
    Dim wi As Worksheet, ii As Long, ci As Variant, ni As Long, prev As Object, iv As Variant
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double, rws() As Long, apv As Variant, m As Long, k As Long
    Dim wf As Worksheet, rw As Long, a1 As Double, a2 As Double, a3 As Double, tot1 As Double, tot2 As Double, tot3 As Double, cons As Double, chel As Double
    Dim ini1 As Double, ini2 As Double, tPen As Double, ex1 As Double, ex2 As Double, cs As Double
    ReDim rgC(0 To 3000)
    ReDim rgT(0 To 3000)
    ReDim rgD(0 To 3000)
    ReDim rgDoc(0 To 3000)
    ReDim rgEx(0 To 3000)
    ReDim rgIn(0 To 3000)
    ReDim rgOut(0 To 3000)
    rgN = 0
    ar = AsRowOf(aid)
    Set fn = FzNames()
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 19)
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 16) = "" Then
            If VDt(cv, r, 6, dd) Then RgAdd (Norm(VS(cv, r, 15)) = "numerar"), dd, VS(cv, r, 18), "Incasare de la " & VS(cv, r, 8) & " (ap. " & Replace(VS(cv, r, 7), "|", "/") & ")" & IIf(VS(cv, r, 19) <> "", " - reprezentand: " & Replace(VS(cv, r, 19), vbLf, "; "), ""), VD(cv, r, 9), 0
        End If
    Next r
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For r = 2 To nd
        If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" Then
            If VDt(dv, r, 7, dd) Then
                If VS(dv, r, 23) = "Depunere" Then
                    RgAdd True, dd, VS(dv, r, 20), "Depunere numerar in banca - " & VS(dv, r, 12), 0, VD(dv, r, 10), True
                    RgAdd False, dd, VS(dv, r, 20), "Depunere numerar din casa - " & VS(dv, r, 12), VD(dv, r, 10), 0, True
                ElseIf VS(dv, r, 23) = "Ridicare" Then
                    RgAdd False, dd, VS(dv, r, 20), "Ridicare numerar din banca - " & VS(dv, r, 12), 0, VD(dv, r, 10), True
                    RgAdd True, dd, VS(dv, r, 20), "Ridicare numerar din banca in casa - " & VS(dv, r, 12), VD(dv, r, 10), 0, True
                ElseIf VS(dv, r, 3) = "Incasare" Then
                    RgAdd (VS(dv, r, 14) = "Numerar"), dd, VS(dv, r, 20), IIf(VS(dv, r, 15) = "Sume speciale", "Incasare sume speciale (parti comune) de la ", "Incasare de la ") & VS(dv, r, 8) & " - " & VS(dv, r, 12), VD(dv, r, 10), 0
                ElseIf VS(dv, r, 13) = "" Then
                    RgAdd (VS(dv, r, 14) = "Numerar"), dd, VS(dv, r, 20), "Plata catre " & VS(dv, r, 8) & " - " & VS(dv, r, 12) & IIf(VS(dv, r, 15) <> "", " [" & VS(dv, r, 15) & "]", ""), 0, VD(dv, r, 10)
                End If
            End If
        End If
    Next r
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 And np >= 2 Then
        Set fa = New Collection
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then fa.Add r, "k" & VS(fv, r, 1)
        Next r
        On Error Resume Next
        For r = 2 To np
            fr = 0
            fr = fa("k" & VS(pv, r, 2))
            If fr > 0 Then
                If VDt(pv, r, 3, dd) Then RgAdd (Norm(VS(pv, r, 5)) = "casa"), dd, VS(pv, r, 6), "Plata factura " & VS(fv, fr, 5) & " - " & FzNm(fn, VS(fv, fr, 4)) & " (" & VS(fv, fr, 8) & ")", 0, VD(pv, r, 4)
            End If
        Next r
        On Error GoTo 0
    End If
    op1 = CellD(WsA(), ar, 21)
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) Then op2 = op2 + CellD(wi, r, 5)
    Next r
    DbWb.Activate
    Set prev = ActiveSheet
    RgWrite "CASA_" & aid, "REGISTRU DE PLATI SI INCASARI - CASA", aid, True, op1
    gCasa = rgBal
    gAlert = CashAlerts()
    DbWb.Worksheets("CASA_" & aid).Cells(3, 1).Value = IIf(gAlert <> "", "ATENTIE (art. 67 Legea 196/2018): " & Replace(gAlert, vbLf, " | "), "")
    DbWb.Worksheets("CASA_" & aid).Cells(3, 1).Font.Color = RGB(190, 0, 0)
    DbWb.Worksheets("CASA_" & aid).Cells(3, 1).Font.Bold = True
    RgWrite "BANCA_" & aid, "REGISTRU DE PLATI SI INCASARI - BANCA", aid, False, op2
    gBanca = rgBal
    gFr = 0
    gFrep = 0
    gFpen = 0
    gSs = 0
    gDeb = 0
    gPenC = 0
    gF1 = 0
    gF2 = 0
    ' ---- fonduri ----
    m = SortedApts(aid, apv, rws)
    If SheetExists("FONDURI_" & aid) Then
        Set wf = DbWb.Worksheets("FONDURI_" & aid)
    Else
        Set wf = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wf.Name = "FONDURI_" & aid
    End If
    wf.Cells.Clear
    wf.Cells(1, 1).Value = "REGISTRE DE FONDURI - " & CellS(WsA(), ar, 2)
    wf.Cells(1, 1).Font.Bold = True
    wf.Cells(1, 1).Font.Size = 14
    wf.Cells(2, 1).Value = "Situatie la " & Format$(AsOfD(), "dd.mm.yyyy") & " (generat automat din chitante si dispozitii)"
    If m > 0 Then
        ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
        CalcRest aid, IIf(gAsOf = 0, DateSerial(2100, 1, 1), DateAdd("d", 1, gAsOf)), AsOfD(), apv, rws, m, rest, pen, tc, tp
        wf.Range("A4:K4").Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Fond rulment - la inceput", "Fond rulment - incasat", "Fond rulment - total", "Fond reparatii - la inceput", "Fond reparatii - incasat", "Fond reparatii - total", "Penalizari incasate")
        wf.Range("L4").Value = "Penalizari calculate de incasat"
        wf.Range("A4:L4").Font.Bold = True
        wf.Range("A4:L4").Interior.Color = RGB(31, 78, 121)
        wf.Range("A4:L4").Font.Color = RGB(255, 255, 255)
        wf.Range("A4:L4").WrapText = True
        wf.Rows(4).RowHeight = 46
        For i = 1 To m
            r = rws(i - 1)
            k = 0
            a1 = 0
            a2 = 0
            a3 = 0
            For ii = 2 To ni
                If VS(iv, ii, 2) = CStr(aid) And VS(iv, ii, 3) = AptKey(apv, r) And InAsOf(iv, ii, 4) Then
                    Select Case Norm(VS(iv, ii, 6))
                        Case "fond rulment"
                            a1 = a1 + VD(iv, ii, 5)
                        Case "fond reparatii"
                            a2 = a2 + VD(iv, ii, 5)
                        Case "penalizari"
                            a3 = a3 + VD(iv, ii, 5)
                    End Select
                End If
            Next ii
            rw = 4 + i
            wf.Cells(rw, 1).NumberFormat = "@"
            wf.Cells(rw, 2).NumberFormat = "@"
            wf.Cells(rw, 3).NumberFormat = "@"
            wf.Cells(rw, 1).Value = VS(apv, r, 3)
            wf.Cells(rw, 2).Value = VS(apv, r, 4)
            wf.Cells(rw, 3).Value = VS(apv, r, 5)
            wf.Cells(rw, 4).Value = Trim$(VS(apv, r, 6) & " " & VS(apv, r, 7))
            wf.Cells(rw, 5).Value = VD(apv, r, 21)
            wf.Cells(rw, 6).Value = a1
            wf.Cells(rw, 7).Formula = "=E" & rw & "+F" & rw
            wf.Cells(rw, 8).Value = VD(apv, r, 22)
            wf.Cells(rw, 9).Value = a2
            wf.Cells(rw, 10).Formula = "=H" & rw & "+I" & rw
            wf.Cells(rw, 11).Value = a3
            wf.Cells(rw, 12).Value = pen(i)
            cons = cons + a3
            gF1 = gF1 + VD(apv, r, 21) + a1
            gF2 = gF2 + VD(apv, r, 22) + a2
            gDeb = gDeb + rest(i)
            gPenC = gPenC + pen(i)
        Next i
        rw = 5 + m
        wf.Cells(rw, 4).Value = "TOTAL"
        For k = 5 To 12
            wf.Cells(rw, k).Formula = "=SUM(" & wf.Cells(5, k).Address(False, False) & ":" & wf.Cells(rw - 1, k).Address(False, False) & ")"
        Next k
        wf.Range(wf.Cells(rw, 1), wf.Cells(rw, 12)).Font.Bold = True
        wf.Range(wf.Cells(5, 5), wf.Cells(rw, 12)).NumberFormat = "#,##0.00"
        wf.Range(wf.Cells(4, 1), wf.Cells(rw, 12)).Borders.LineStyle = 1
        rw = rw + 2
        For ii = 2 To nd
            If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 3) = "Plata" And InAsOf(dv, ii, 7) Then
                Select Case VS(dv, ii, 15)
                    Case "Fond rulment"
                        ex1 = ex1 + VD(dv, ii, 10)
                    Case "Fond reparatii"
                        ex2 = ex2 + VD(dv, ii, 10)
                    Case "Fond penalizari"
                        chel = chel + VD(dv, ii, 10)
                End Select
            End If
        Next ii
        ex1 = ex1 + FondInvSpent(aid, "Fond rulment")
        ex2 = ex2 + FondInvSpent(aid, "Fond reparatii")
        gFr = gF1 - ex1
        gFrep = gF2 - ex2
        gFpen = cons - chel
        wf.Cells(rw, 1).Value = "SITUATIA FONDURILOR ASOCIATIEI"
        wf.Cells(rw, 1).Font.Bold = True
        wf.Cells(rw + 1, 1).Value = "Fond rulment: constituit"
        wf.Cells(rw + 1, 5).Formula = "=G" & (5 + m)
        wf.Cells(rw + 2, 1).Value = "Fond rulment: cheltuit (dispozitii de plata)"
        wf.Cells(rw + 2, 5).Value = ex1
        wf.Cells(rw + 3, 1).Value = "Fond rulment: SOLD"
        wf.Cells(rw + 3, 5).Formula = "=E" & (rw + 1) & "-E" & (rw + 2)
        wf.Cells(rw + 4, 1).Value = "Fond reparatii: constituit"
        wf.Cells(rw + 4, 5).Formula = "=J" & (5 + m)
        wf.Cells(rw + 5, 1).Value = "Fond reparatii: cheltuit (dispozitii de plata)"
        wf.Cells(rw + 5, 5).Value = ex2
        wf.Cells(rw + 6, 1).Value = "Fond reparatii: SOLD"
        wf.Cells(rw + 6, 5).Formula = "=E" & (rw + 4) & "-E" & (rw + 5)
        wf.Cells(rw + 7, 1).Value = "Fond penalizari: constituit (penalizari incasate)"
        wf.Cells(rw + 7, 5).Value = cons
        wf.Cells(rw + 8, 1).Value = "Fond penalizari: cheltuit (doar destinatii legale)"
        wf.Cells(rw + 8, 5).Value = chel
        wf.Cells(rw + 9, 1).Value = "Fond penalizari: SOLD DISPONIBIL"
        wf.Cells(rw + 9, 5).Formula = "=E" & (rw + 7) & "-E" & (rw + 8)
        wf.Range(wf.Cells(rw + 1, 5), wf.Cells(rw + 9, 5)).NumberFormat = "#,##0.00"
        wf.Cells(rw + 3, 1).Font.Bold = True
        wf.Cells(rw + 6, 1).Font.Bold = True
        wf.Cells(rw + 9, 1).Font.Bold = True
        If gFr < -0.005 Then
            wf.Cells(rw + 3, 6).Value = "ATENTIE: sold negativ - cheltuielile depasesc fondul constituit"
            wf.Cells(rw + 3, 6).Font.Color = RGB(190, 0, 0)
            wf.Cells(rw + 3, 6).Font.Bold = True
        End If
        If gFrep < -0.005 Then
            wf.Cells(rw + 6, 6).Value = "ATENTIE: sold negativ - cheltuielile depasesc fondul constituit"
            wf.Cells(rw + 6, 6).Font.Color = RGB(190, 0, 0)
            wf.Cells(rw + 6, 6).Font.Bold = True
        End If
        rw = rw + 11
        wf.Cells(rw, 1).Value = "Cheltuieli din fondul de penalizari (destinatii legale)"
        wf.Cells(rw, 1).Font.Bold = True
        For ii = 2 To nd
            If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 15) = "Fond penalizari" Then
                rw = rw + 1
                wf.Cells(rw, 1).Value = VS(dv, ii, 20)
                If VDt(dv, ii, 7, dd) Then wf.Cells(rw, 2).Value = Format$(dd, "dd.mm.yyyy")
                wf.Cells(rw, 4).Value = VS(dv, ii, 16) & " - " & VS(dv, ii, 8)
                wf.Cells(rw, 5).Value = VD(dv, ii, 10)
                wf.Cells(rw, 5).NumberFormat = "#,##0.00"
            End If
        Next ii
    End If
    wf.Columns(1).ColumnWidth = 8
    wf.Columns(2).ColumnWidth = 8
    wf.Columns(3).ColumnWidth = 8
    wf.Columns(4).ColumnWidth = 30
    wf.Range(wf.Columns(5), wf.Columns(12)).ColumnWidth = 15
    If m > 0 Then
        FondSheet aid, "FOND_RULMENT_" & aid, "REGISTRU FOND DE RULMENT", "fond rulment", "Fond rulment", 21, apv, rws, m, pen
        FondSheet aid, "FOND_REPARATII_" & aid, "REGISTRU FOND DE REPARATII", "fond reparatii", "Fond reparatii", 22, apv, rws, m, pen
        FondSheet aid, "FOND_PENALIZARI_" & aid, "REGISTRU FOND DE PENALIZARI", "penalizari", "Fond penalizari", 0, apv, rws, m, pen
    End If
    SsSheet aid
    JurnalSheet aid
    Application.DisplayAlerts = False
    wf.Delete
    Application.DisplayAlerts = True
    DbWb.Activate: prev.Activate
End Sub

Private Sub RrMsg(ByVal t As String, ByVal ok As Boolean)
    InMsg t, ok
    Ctl("lblRrMsg").ForeColor = IIf(ok, RGB(0, 120, 0), RGB(160, 0, 0))
    Ctl("lblRrMsg").Caption = t
End Sub

Private Sub btnRrGo_Click()
    btnInReg_Click
End Sub

Private Sub BuildRr(ByVal pg As Object)
    Dim c As Object
    Set frRr = FrameOver(pg, "frRr")
    Set c = MkLbl(frRr, "lblRrTitle", "Registre de plati si incasari", 10, 6, 800, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(frRr, "lbRr1", "Registrele se genereaza din chitante, dispozitii si facturi: CASA, BANCA, FOND_RULMENT, FOND_REPARATII, FOND_PENALIZARI (cu situatia fondurilor si avertizari pentru sold negativ), plus registrul-jurnal. Se actualizeaza la fiecare intrare in acest ecran sau cu butonul de mai jos; foile se gasesc in fisierul asociatiei.", 10, 30, 810, 44)
    c.WordWrap = True
    c.ForeColor = RGB(0, 0, 160)
    Set btnRrGo = MkBtn(frRr, "btnRrGo", "Actualizeaza registrele >>", 10, 84, 240, 26)
    btnRrGo.Font.Bold = True
    Set c = MkLbl(frRr, "lblRrMsg", "", 10, 122, 816, 80)
    c.WordWrap = True
    frRr.Visible = False
End Sub

Private Sub btnInReg_Click()
    Dim aid As Long, pm As String
    aid = SelAsId()
    If aid = 0 Then
        RrMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    BuildRegistre aid
    FastOff
    RrMsg IIf(gAlert <> "", "ATENTIE: " & Replace(gAlert, vbLf, " ") & "  ", "") & "Registrele de plati si incasari (CASA_" & aid & ", BANCA_" & aid & ") FOND_RULMENT_" & aid & ", FOND_REPARATII_" & aid & " si FOND_PENALIZARI_" & aid & " au fost actualizate.", True
    Exit Sub
eh:
    FastReset
    RrMsg "Eroare la registre: " & Err.Description, False
End Sub

' ============================================================
'  Documente: fisa apartament, situatia soldurilor, notificari,
'  lista avizier anonima
' ============================================================

Private Function FindAptIdx(ByVal aid As Long, ByVal key As String, ByRef pv As Variant, ByRef rws() As Long, ByRef m As Long) As Long
    Dim i As Long
    m = SortedApts(aid, pv, rws)
    For i = 1 To m
        If AptKey(pv, rws(i - 1)) = key Then
            FindAptIdx = i
            Exit Function
        End If
    Next i
End Function

Private Function DocSheet(ByVal nm As String, ByVal land As Boolean) As Worksheet
    Dim wt As Worksheet
    If SheetExists(nm) Then
        Set wt = DbWb.Worksheets(nm)
        wt.ResetAllPageBreaks
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = nm
    End If
    wt.Cells.Clear
    wt.Cells.Font.Name = "Calibri"
    wt.Cells.Font.Size = 10
    On Error Resume Next
    With wt.PageSetup
        .PaperSize = 9
        .Orientation = IIf(land, 2, 1)
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    On Error GoTo 0
    Set DocSheet = wt
End Function

Private Sub DocHead(ByVal wt As Worksheet, ByVal aid As Long, ByVal titlu As String, ByVal sub1 As String)
    Dim ar As Long
    ar = AsRowOf(aid)
    wt.Cells(1, 1).Value = CellS(WsA(), ar, 2)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 1).Font.Size = 13
    wt.Cells(2, 1).Value = AsInfo(aid)
    wt.Cells(2, 1).Font.Size = 9
    If CellS(WsA(), ar, 10) <> "" Then wt.Cells(3, 1).Value = "IBAN: " & CellS(WsA(), ar, 10)
    wt.Cells(3, 1).Font.Size = 9
    wt.Cells(5, 1).Value = titlu
    wt.Cells(5, 1).Font.Bold = True
    wt.Cells(5, 1).Font.Size = 15
    wt.Cells(6, 1).Value = sub1
    wt.Cells(6, 1).Font.Bold = True
End Sub

Private Sub TblHead(ByVal wt As Worksheet, ByVal rw As Long, ByVal c1 As Long, ByVal c2 As Long)
    With wt.Range(wt.Cells(rw, c1), wt.Cells(rw, c2))
        .Font.Bold = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .WrapText = True
        .HorizontalAlignment = -4108
    End With
End Sub

' ---------------- Fisa apartament ----------------

Private Function PenFrIn(ByVal aid As Long) As Boolean
    PenFrIn = (SetFrom(SetAll(aid), "pen_fr", "1") <> "0")
End Function

'  Regula penalizarilor, in UN singur loc: plafon (% din datorie) si oprire (zile penalizate)
Private Function PenCapPct(ByVal aid As Long) As Double
    Dim v As String
    v = SetFrom(SetAll(aid), "pen_cap", "100")
    If IsNum(v) Then PenCapPct = ToD(v)
    If PenCapPct <= 0 Or PenCapPct > 100 Then PenCapPct = 100
End Function

Private Function PenStopD(ByVal aid As Long) As Long
    Dim v As String
    v = SetFrom(SetAll(aid), "pen_stop", "0")
    If IsNum(v) Then PenStopD = CLng(ToD(v))
    If PenStopD < 0 Then PenStopD = 0
End Function

'  zile penalizate = zilele de intarziere (dupa gratie), limitate la oprire daca este setata
Private Function PenDays(ByVal late As Long, ByVal stopD As Long) As Long
    If late <= 0 Then
        PenDays = 0
    ElseIf stopD > 0 And late > stopD Then
        PenDays = stopD
    Else
        PenDays = late
    End If
End Function

Private Function PenRuleTxt(ByVal aid As Long) As String
    Dim c As Double, z As Long
    c = PenCapPct(aid)
    z = PenStopD(aid)
    If c < 99.999 Then PenRuleTxt = PenRuleTxt & " Plafon: penalizarea unei datorii nu depaseste " & Format$(c, "0.##") & " % din ea."
    If z > 0 Then PenRuleTxt = PenRuleTxt & " Oprire: penalizarea nu mai creste dupa " & CStr(z) & " zile penalizate."
End Function

' lista datoriilor lunare ale unui apartament (cronologic): restanta preluata + luni din evidenta
Private Function PenCharges(ByVal aid As Long, ByVal key As String, ByRef pv As Variant, ByVal r As Long, ByRef cD() As Date, ByRef cA() As Double, _
                            ByRef cT() As String, ByRef cF() As Double) As Long
    Dim lv As Variant, nl As Long, i As Long, t As Long, nC As Long, dd As Date, ds As Date, hasDs As Boolean, zs As Long, lbl As String
    ReDim cD(0 To 400)
    ReDim cA(0 To 400)
    ReDim cT(0 To 400)
    ReDim cF(0 To 400)
    zs = CLng(ToD(CellS(WsA(), AsRowOf(aid), 15)))
    hasDs = LunaOf(aid, ds)
    If hasDs Then
        If VD(pv, r, 19) > 0 Then
            cD(0) = ds
            cA(0) = VD(pv, r, 19)
            cT(0) = "Restanta preluata"
            nC = 1
        End If
    End If
    nl = LoadBlk(DbWb.Worksheets(SH_LG), lv, 5)
    For i = 2 To nl
        If VS(lv, i, 1) = CStr(aid) And VS(lv, i, 3) = key Then
            If VDt(lv, i, 2, dd) And nC < 400 Then
                lbl = "Intretinere " & MonRo(Month(dd)) & " " & CStr(Year(dd))
                dd = DateSerial(Year(dd), Month(dd) + 1, 1) + zs
                t = nC
                Do While t > 0
                    If cD(t - 1) <= dd Then Exit Do
                    cD(t) = cD(t - 1)
                    cA(t) = cA(t - 1)
                    cT(t) = cT(t - 1)
                    cF(t) = cF(t - 1)
                    t = t - 1
                Loop
                cD(t) = dd
                cA(t) = VD(lv, i, 4)
                cT(t) = lbl
                cF(t) = VD(lv, i, 5)
                nC = nC + 1
            End If
        End If
    Next i
    PenCharges = nC
End Function

' ---- Calculul detaliat al penalizarilor (apartament) - aceeasi regula ca in CalcRest ----
Private Sub PenDetail(ByVal wt As Worksheet, ByRef rw As Long, ByVal aid As Long, ByVal key As String, ByRef pv As Variant, ByVal r As Long, ByVal asOf As Date)
    Dim cD() As Date, cA() As Double, cT() As String, cF() As Double, nC As Long, openPen As Double, frIn As Boolean, fct As Double, wd As Double, kc As Long, bs As Double
    Dim ar As Long, rate As Double, grace As Long, iv As Variant, ni As Long, i As Long, t As Long, dd As Date, rs As String
    Dim pD() As Date, pA() As Double, nP As Long, cP() As Double, sCh() As Long, sAm() As Double, sEnd() As Date, sPd() As Boolean, nS As Long
    Dim ptr As Long, rmn As Double, take As Double, paidPen As Double, zi As Long, zp As Long, q As Long, subT As Double, r1 As Long, rN As Long, capP As Double, stopD As Long
    ar = AsRowOf(aid)
    capP = PenCapPct(aid) / 100
    stopD = PenStopD(aid)
    rate = ToD(CellS(WsA(), ar, 17)) / 100
    grace = CLng(ToD(CellS(WsA(), ar, 16)))
    rs = Replace(CStr(rate), ",", ".")
    frIn = PenFrIn(aid)
    nC = PenCharges(aid, key, pv, r, cD, cA, cT, cF)
    If LunaOf(aid, dd) Then openPen = VD(pv, r, 20)
    ReDim pD(0 To 300)
    ReDim pA(0 To 300)
    ReDim cP(0 To 400)
    ReDim sCh(0 To 1200)
    ReDim sAm(0 To 1200)
    ReDim sEnd(0 To 1200)
    ReDim sPd(0 To 1200)
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For i = 2 To ni
        If VS(iv, i, 2) = CStr(aid) And VS(iv, i, 3) = key Then
            If VDt(iv, i, 4, dd) Then
                If dd <= asOf Then
                    If Norm(VS(iv, i, 6)) = "penalizari" Then
                        paidPen = paidPen + VD(iv, i, 5)
                    ElseIf Norm(VS(iv, i, 6)) = "intretinere" And nP < 300 Then
                        t = nP
                        Do While t > 0
                            If pD(t - 1) <= dd Then Exit Do
                            pD(t) = pD(t - 1)
                            pA(t) = pA(t - 1)
                            t = t - 1
                        Loop
                        pD(t) = dd
                        pA(t) = VD(iv, i, 5)
                        nP = nP + 1
                    End If
                End If
            End If
        End If
    Next i
    ptr = 0
    For q = 0 To nP - 1
        rmn = pA(q)
        Do While rmn > 0.005 And ptr < nC
            take = cA(ptr) - cP(ptr)
            If take > rmn Then take = rmn
            If nS < 1200 Then
                nS = nS + 1
                sCh(nS) = ptr
                sAm(nS) = take
                sEnd(nS) = pD(q)
                sPd(nS) = True
            End If
            cP(ptr) = cP(ptr) + take
            rmn = rmn - take
            If cA(ptr) - cP(ptr) <= 0.005 Then ptr = ptr + 1
        Loop
    Next q
    For i = 0 To nC - 1
        If cA(i) - cP(i) > 0.005 And nS < 1200 Then
            nS = nS + 1
            sCh(nS) = i
            sAm(nS) = cA(i) - cP(i)
            sEnd(nS) = asOf
            sPd(nS) = False
        End If
    Next i
    wt.Cells(rw, 1).Value = "CALCULUL PENALIZARILOR DE INTARZIERE"
    wt.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 8)).Merge
    wt.Cells(rw, 1).Value = "Regula: penalizare = suma neachitata x " & Format$(rate * 100, "0.0##") & "% x zilele de intarziere dupa perioada de gratie (" & CStr(grace) & " zile de la scadenta). " & _
        "Se calculeaza pana la data platii; sumele inca neachitate, pana la azi (" & Format$(asOf, "dd.mm.yyyy") & "). Penalizarea unei datorii nu depaseste suma datoriei. Datoriile achitate in termen nu genereaza penalizari." & PenRuleTxt(aid) & _
        IIf(frIn, "", " Fondul de rulment inclus in cota lunara NU intra in baza de calcul (setare: Contabilitate > Setari contabile).")
    wt.Cells(rw, 1).WrapText = True
    wt.Cells(rw, 1).Font.Italic = True
    wt.Cells(rw, 1).VerticalAlignment = -4160
    For kc = 1 To 8
        wd = wd + wt.Columns(kc).ColumnWidth
    Next kc
    wt.Rows(rw).RowHeight = 13.5 * (Int(Len(wt.Cells(rw, 1).Value) / (wd * 0.9)) + 1) + 2
    rw = rw + 1
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 8)).Value = Array("Datorie", "Scadenta", "Baza calcul (lei)", "Pana la data", "Zile intarziere", "Zile penalizate", "Penalizare (lei)", "Situatie")
    TblHead wt, rw, 1, 8
    wt.Rows(rw).RowHeight = 30
    r1 = rw + 1
    For i = 0 To nC - 1
        subT = 0
        For q = 1 To nS
            If sCh(q) = i Then
                zi = CLng(sEnd(q) - cD(i))
                zp = zi - grace
                If zp < 0 Then zp = 0
                zp = PenDays(zp, stopD)
                If zp > 0 Or Not sPd(q) Then
                    rw = rw + 1
                    wt.Cells(rw, 1).Value = cT(i)
                    wt.Cells(rw, 2).Value = cD(i)
                    fct = 1
                    If Not frIn And cA(i) > 0.005 Then fct = (cA(i) - cF(i)) / cA(i)
                    bs = sAm(q) * fct
                    wt.Cells(rw, 3).Value = bs
                    wt.Cells(rw, 4).Value = sEnd(q)
                    wt.Cells(rw, 5).Value = IIf(zi > 0, zi, 0)
                    wt.Cells(rw, 6).Value = zp
                    wt.Cells(rw, 7).Formula = "=C" & rw & "*" & rs & "*F" & rw
                    wt.Cells(rw, 8).Value = IIf(sPd(q), "achitat " & Format$(sEnd(q), "dd.mm.yyyy"), IIf(zp > 0, "neachitat", "in termen")) & IIf(fct < 0.9999, " (fara fond rulment " & Format$(cF(i), "0.00") & ")", "")
                    subT = subT + bs * rate * zp
                End If
            End If
        Next q
        bs = cA(i)
        If Not frIn Then bs = cA(i) - cF(i)
        If subT > bs * capP + 0.005 Then
            rw = rw + 1
            wt.Cells(rw, 1).Value = "Plafonare penalizare (" & cT(i) & ")"
            wt.Cells(rw, 7).Value = -(subT - bs * capP)
            wt.Cells(rw, 8).Value = "max. " & Format$(bs * capP, "0.00") & " lei"
        End If
    Next i
    rN = rw
    If rN < r1 Then
        rw = rw + 1
        wt.Cells(rw, 1).Value = "(nu exista datorii cu penalizari sau neachitate)"
        rN = rw
    Else
        wt.Range(wt.Cells(r1, 2), wt.Cells(rN, 2)).NumberFormat = "dd.mm.yyyy"
        wt.Range(wt.Cells(r1, 4), wt.Cells(rN, 4)).NumberFormat = "dd.mm.yyyy"
        wt.Range(wt.Cells(r1, 3), wt.Cells(rN, 3)).NumberFormat = "#,##0.00"
        wt.Range(wt.Cells(r1, 7), wt.Cells(rN, 7)).NumberFormat = "#,##0.00"
        wt.Range(wt.Cells(r1 - 1, 1), wt.Cells(rN, 8)).Borders.LineStyle = 1
        wt.Range(wt.Cells(r1, 1), wt.Cells(rN, 8)).WrapText = True
        wt.Range(wt.Cells(r1, 1), wt.Cells(rN, 8)).VerticalAlignment = -4160
        wt.Rows(r1 & ":" & rN).AutoFit
    End If
    rw = rw + 2
    wt.Cells(rw, 1).Value = "Penalizari calculate pe datorii"
    If rN >= r1 Then wt.Cells(rw, 7).Formula = "=SUM(G" & r1 & ":G" & rN & ")" Else wt.Cells(rw, 7).Value = 0
    rw = rw + 1
    wt.Cells(rw, 1).Value = "+ Penalizari din deschidere (la inceputul programului)"
    wt.Cells(rw, 7).Value = openPen
    rw = rw + 1
    wt.Cells(rw, 1).Value = "- Penalizari deja incasate"
    wt.Cells(rw, 7).Value = paidPen
    rw = rw + 1
    wt.Cells(rw, 1).Value = "PENALIZARI DE PLATA LA " & Format$(asOf, "dd.mm.yyyy")
    wt.Cells(rw, 7).Formula = "=MAX(0,G" & (rw - 3) & "+G" & (rw - 2) & "-G" & (rw - 1) & ")"
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 8)).Font.Bold = True
    wt.Range(wt.Cells(rw - 3, 7), wt.Cells(rw, 7)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(rw - 3, 1), wt.Cells(rw, 8)).Borders.LineStyle = 1
End Sub

Private Sub DoFisa()
    Dim aid As Long, key As String, pv As Variant, rws() As Long, m As Long, ix As Long, r As Long, ar As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim wt As Worksheet, rw As Long, lv As Variant, nl As Long, iv As Variant, ni As Long
    Dim cD() As Date, cA() As Double, cT() As String, nC As Long, i As Long, t As Long, dd As Date, ds As Date, hasDs As Boolean, zs As Long
    Dim payI As Double, rmn As Double, take As Double, a1 As Double, a2 As Double, a3 As Double, totC As Double, tsc As String
    Dim totP As Double, chv As Variant, nch As Long, lastNr As String, dtx As String, j As Long
    Dim oiR() As Long, nOi As Long, qq As Long, jj As Long, dA As Date, dB As Date
    aid = SelAsId()
    If aid = 0 Or inCur < 0 Or inCur >= inN Then
        InMsg "Alege mai intai apartamentul din lista (tabul Contabilitate > Incasari).", False
        Exit Sub
    End If
    key = inK(inCur)
    ix = FindAptIdx(aid, key, pv, rws, m)
    If ix = 0 Then Exit Sub
    r = rws(ix - 1)
    ar = AsRowOf(aid)
    FastOn
    On Error GoTo eh
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    zs = CLng(ToD(CellS(WsA(), ar, 15)))
    hasDs = LunaOf(aid, ds)
    ReDim cD(0 To 400)
    ReDim cA(0 To 400)
    ReDim cT(0 To 400)
    If hasDs Then
        If VD(pv, r, 19) > 0 Then
            cD(0) = ds
            cA(0) = VD(pv, r, 19)
            cT(0) = "Restanta preluata"
            nC = 1
        End If
    End If
    nl = LoadBlk(DbWb.Worksheets(SH_LG), lv, 5)
    For i = 2 To nl
        If VS(lv, i, 1) = CStr(aid) And VS(lv, i, 3) = key Then
            If VDt(lv, i, 2, dd) And nC < 400 Then
                tsc = "Intretinere " & MonRo(Month(dd)) & " " & CStr(Year(dd))
                dd = DateSerial(Year(dd), Month(dd) + 1, 1) + zs
                t = nC
                Do While t > 0
                    If cD(t - 1) <= dd Then Exit Do
                    cD(t) = cD(t - 1)
                    cA(t) = cA(t - 1)
                    cT(t) = cT(t - 1)
                    t = t - 1
                Loop
                cD(t) = dd
                cA(t) = VD(lv, i, 4)
                cT(t) = tsc
                nC = nC + 1
            End If
        End If
    Next i
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For i = 2 To ni
        If VS(iv, i, 2) = CStr(aid) And VS(iv, i, 3) = key Then
            If VDt(iv, i, 4, dd) Then
                If dd <= Date Then
                    Select Case Norm(VS(iv, i, 6))
                        Case "intretinere"
                            payI = payI + VD(iv, i, 5)
                        Case "fond rulment"
                            a1 = a1 + VD(iv, i, 5)
                        Case "fond reparatii"
                            a2 = a2 + VD(iv, i, 5)
                        Case "penalizari"
                            a3 = a3 + VD(iv, i, 5)
                    End Select
                End If
            End If
        End If
    Next i
    Set wt = DocSheet("FISA_AP", False)
    DocHead wt, aid, "FISA APARTAMENT", "Bloc " & VS(pv, r, 3) & ", Scara " & VS(pv, r, 4) & ", Apartament " & VS(pv, r, 5) & "  -  situatia la " & Format$(Date, "dd.mm.yyyy")
    wt.Columns(1).ColumnWidth = 30
    wt.Range(wt.Columns(2), wt.Columns(7)).ColumnWidth = 15
    wt.Columns(8).ColumnWidth = 30
    wt.Cells(8, 1).Value = "Proprietar:"
    wt.Cells(8, 2).Value = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
    wt.Cells(9, 1).Value = "Suprafata (mp):"
    wt.Cells(9, 2).Value = VD(pv, r, 11)
    wt.Cells(10, 1).Value = "Nr. persoane:"
    wt.Cells(10, 2).Value = VD(pv, r, 26)
    wt.Cells(11, 1).Value = "Cota parte indiviza (%):"
    wt.Cells(11, 2).Value = VD(pv, r, 14)
    wt.Cells(11, 2).NumberFormat = "0.0000"
    wt.Range("A8:A11").Font.Bold = True
    wt.Range("B8:B11").HorizontalAlignment = -4131
    rw = 13
    wt.Cells(rw, 1).Value = "DATORII LUNARE SI ACHITARE (alocare pe cea mai veche datorie)"
    wt.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 6)).Value = Array("Document / luna", "Scadenta", "Suma datorata", "Achitat", "Ramas de plata", "Stare")
    TblHead wt, rw, 1, 6
    rmn = payI
    For i = 0 To nC - 1
        rw = rw + 1
        take = cA(i)
        If take > rmn Then take = rmn
        If take < 0 Then take = 0
        rmn = rmn - take
        totC = totC + cA(i)
        wt.Cells(rw, 1).Value = cT(i)
        wt.Cells(rw, 2).Value = cD(i)
        wt.Cells(rw, 2).NumberFormat = "dd.mm.yyyy"
        wt.Cells(rw, 3).Value = cA(i)
        wt.Cells(rw, 4).Value = take
        wt.Cells(rw, 5).Formula = "=C" & rw & "-D" & rw
        If cA(i) - take <= 0.005 Then
            wt.Cells(rw, 6).Value = "Achitat"
        ElseIf take > 0.005 Then
            wt.Cells(rw, 6).Value = "Partial"
        ElseIf cD(i) < Date Then
            wt.Cells(rw, 6).Value = "Scadent"
        Else
            wt.Cells(rw, 6).Value = "Neajuns la scadenta"
        End If
    Next i
    If nC > 0 Then
        wt.Range(wt.Cells(15, 3), wt.Cells(rw, 5)).NumberFormat = "#,##0.00"
        wt.Range(wt.Cells(14, 1), wt.Cells(rw, 6)).Borders.LineStyle = 1
        rw = rw + 1
        wt.Cells(rw, 1).Value = "TOTAL"
        wt.Cells(rw, 3).Formula = "=SUM(C15:C" & (rw - 1) & ")"
        wt.Cells(rw, 4).Formula = "=SUM(D15:D" & (rw - 1) & ")"
        wt.Cells(rw, 5).Formula = "=SUM(E15:E" & (rw - 1) & ")"
        wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 6)).Font.Bold = True
        wt.Range(wt.Cells(rw, 3), wt.Cells(rw, 5)).NumberFormat = "#,##0.00"
    Else
        rw = rw + 1
        wt.Cells(rw, 1).Value = "(nu exista datorii inregistrate)"
    End If
    If rmn > 0.005 Then
        rw = rw + 1
        wt.Cells(rw, 1).Value = "Avans / suma incasata peste datorii: " & Format$(rmn, "0.00") & " lei"
    End If
    rw = rw + 2
    PenDetail wt, rw, aid, key, pv, r, Date
    rw = rw + 2
    wt.Cells(rw, 1).Value = "INCASARI INREGISTRATE"
    wt.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 5)).Value = Array("Document", "Data", "Suma", "Se plateste", "Modalitate")
    TblHead wt, rw, 1, 5
    t = rw
    nch = LoadBlk(DbWb.Worksheets(SH_CH), chv, 19)
    lastNr = ""
    ReDim oiR(1 To ni + 1)
    nOi = 0
    For i = 2 To ni
        If VS(iv, i, 2) = CStr(aid) And VS(iv, i, 3) = key Then
            If Not VDt(iv, i, 4, dA) Then dA = 0
            qq = nOi
            Do While qq >= 1
                If Not VDt(iv, oiR(qq), 4, dB) Then Exit Do
                If dB <= dA Then Exit Do
                oiR(qq + 1) = oiR(qq)
                qq = qq - 1
            Loop
            oiR(qq + 1) = i
            nOi = nOi + 1
        End If
    Next i
    For jj = 1 To nOi
        i = oiR(jj)
        If True Then
            If VS(iv, i, 7) <> lastNr Then
                lastNr = VS(iv, i, 7)
                dtx = ""
                For j = 2 To nch
                    If VS(chv, j, 2) = CStr(aid) And VS(chv, j, 18) = lastNr Then dtx = VS(chv, j, 19)
                Next j
                If dtx <> "" Then
                    rw = rw + 1
                    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 5)).Merge
                    wt.Cells(rw, 1).Value = lastNr & " - reprezentand: " & Replace(dtx, vbLf, "; ")
                    wt.Cells(rw, 1).WrapText = True
                    wt.Cells(rw, 1).Font.Italic = True
                    wt.Cells(rw, 1).VerticalAlignment = -4160
                    wt.Rows(rw).RowHeight = 13 * (1 + Len(wt.Cells(rw, 1).Value) \ 85)
                    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 5)).Interior.Color = RGB(242, 242, 242)
                End If
            End If
            rw = rw + 1
            wt.Cells(rw, 1).Value = VS(iv, i, 7)
            If VDt(iv, i, 4, dd) Then wt.Cells(rw, 2).Value = dd
            wt.Cells(rw, 2).NumberFormat = "dd.mm.yyyy"
            wt.Cells(rw, 3).Value = VD(iv, i, 5)
            wt.Cells(rw, 3).NumberFormat = "#,##0.00"
            wt.Cells(rw, 4).Value = VS(iv, i, 6)
            wt.Cells(rw, 5).Value = VS(iv, i, 8)
        End If
    Next jj
    If rw = t Then
        rw = rw + 1
        wt.Cells(rw, 1).Value = "(nu exista incasari)"
    Else
        wt.Range(wt.Cells(t, 1), wt.Cells(rw, 5)).Borders.LineStyle = 1
    End If
    rw = rw + 2
    wt.Cells(rw, 1).Value = "SITUATIA SUMELOR"
    wt.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Restanta intretinere (la zi)"
    wt.Cells(rw, 3).Value = rest(ix)
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Penalizari de plata (calculate)"
    wt.Cells(rw, 3).Value = pen(ix)
    rw = rw + 1
    wt.Cells(rw, 1).Value = "TOTAL DE PLATA"
    wt.Cells(rw, 3).Formula = "=C" & (rw - 2) & "+C" & (rw - 1)
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 3)).Font.Bold = True
    wt.Range(wt.Cells(rw - 2, 3), wt.Cells(rw, 3)).NumberFormat = "#,##0.00"
    rw = rw + 2
    wt.Cells(rw, 1).Value = "FONDURI"
    wt.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 4)).Value = Array("Fond", "La inceput", "Incasat", "Total")
    TblHead wt, rw, 1, 4
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Fond de rulment"
    wt.Cells(rw, 2).Value = VD(pv, r, 21)
    wt.Cells(rw, 3).Value = a1
    wt.Cells(rw, 4).Formula = "=B" & rw & "+C" & rw
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Fond de reparatii"
    wt.Cells(rw, 2).Value = VD(pv, r, 22)
    wt.Cells(rw, 3).Value = a2
    wt.Cells(rw, 4).Formula = "=B" & rw & "+C" & rw
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Penalizari incasate"
    wt.Cells(rw, 2).Value = VD(pv, r, 20)
    wt.Cells(rw, 3).Value = a3
    wt.Cells(rw, 4).Formula = "=B" & rw & "+C" & rw
    wt.Range(wt.Cells(rw - 2, 2), wt.Cells(rw, 4)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(rw - 3, 1), wt.Cells(rw, 4)).Borders.LineStyle = 1
    rw = rw + 3
    wt.Cells(rw, 1).Value = "Administrator: " & RolName(aid, "adm")
    wt.Cells(rw, 4).Value = ""
    DbWb.Activate: wt.Activate
    FastOff
    InMsg "Fisa apartamentului este in foaia FISA_AP (A4)" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la fisa: " & Err.Description, False
End Sub

' ---------------- Situatia soldurilor ----------------

Private Sub DoSolduri()
    Dim aid As Long, wt As Worksheet, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double, r As Long, cred As Double
    Dim rw As Long, ar As Long
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    BuildRegistre aid
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 Then
        paid = PaidArr(fv, nf, pv, np)
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then
                If VD(fv, r, 9) - paid(r) > 0.005 Then cred = cred + VD(fv, r, 9) - paid(r)
            End If
        Next r
    End If
    ar = AsRowOf(aid)
    Set wt = DocSheet("SOLDURI_" & aid, False)
    DocHead wt, aid, "SITUATIA SOLDURILOR ELEMENTELOR DE ACTIV SI PASIV", "Formular 14-6-30/D  -  la data de " & Format$(Date, "dd.mm.yyyy")
    wt.Columns(1).ColumnWidth = 60
    wt.Columns(2).ColumnWidth = 20
    wt.Cells(8, 1).Value = "ACTIV"
    wt.Cells(8, 2).Value = "Suma (lei)"
    TblHead wt, 8, 1, 2
    wt.Cells(9, 1).Value = "Casa (numerar)"
    wt.Cells(9, 2).Value = gCasa
    wt.Cells(10, 1).Value = "Conturi la banca"
    wt.Cells(10, 2).Value = gBanca
    wt.Cells(11, 1).Value = "Debitori - restante intretinere proprietari"
    wt.Cells(11, 2).Value = gDeb
    wt.Cells(12, 1).Value = "Alte creante - penalizari de intarziere calculate"
    wt.Cells(12, 2).Value = gPenC
    wt.Cells(13, 1).Value = "TOTAL ACTIV"
    wt.Cells(13, 2).Formula = "=SUM(B9:B12)"
    wt.Cells(15, 1).Value = "PASIV"
    wt.Cells(15, 2).Value = "Suma (lei)"
    TblHead wt, 15, 1, 2
    wt.Cells(16, 1).Value = "Fond de rulment"
    wt.Cells(16, 2).Value = gFr
    wt.Cells(17, 1).Value = "Fond de reparatii"
    wt.Cells(17, 2).Value = gFrep
    wt.Cells(18, 1).Value = "Fond de penalizari (disponibil)"
    wt.Cells(18, 2).Value = gFpen
    wt.Cells(19, 1).Value = "Sume speciale (venituri din parti comune)"
    wt.Cells(19, 2).Value = gSs
    wt.Cells(20, 1).Value = "Creditori - facturi furnizori neachitate"
    wt.Cells(20, 2).Value = cred
    wt.Cells(21, 1).Value = "TOTAL PASIV"
    wt.Cells(21, 2).Formula = "=SUM(B16:B20)"
    wt.Cells(23, 1).Value = "DIFERENTA ACTIV - PASIV"
    wt.Cells(23, 2).Formula = "=B13-B21"
    wt.Range("B9:B23").NumberFormat = "#,##0.00"
    wt.Range("A13:B13").Font.Bold = True
    wt.Range("A21:B21").Font.Bold = True
    wt.Range("A23:B23").Font.Bold = True
    wt.Range("A8:B13").Borders.LineStyle = 1
    wt.Range("A15:B21").Borders.LineStyle = 1
    wt.Cells(25, 1).Value = "Diferenta apare cand soldurile de la inceput (casa, banca, restante, fonduri) nu au fost introduse echilibrat; ea nu este o eroare de calcul a lunii curente. Verifica: Asociatie - bani in casa, IBANURI - suma initiala, Proprietari - restante si fonduri."
    wt.Cells(25, 1).WrapText = True
    wt.Rows(25).RowHeight = 54
    wt.Cells(28, 1).Value = "Administrator: " & RolName(aid, "adm") & "          Presedinte: " & RolName(aid, "pres")
    DbWb.Activate: wt.Activate
    FastOff
    InMsg "Situatia soldurilor este in foaia SOLDURI_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la situatia soldurilor: " & Err.Description, False
End Sub

' ---------------- Notificari de restanta ----------------

Private Sub PutPar(ByVal wt As Worksheet, ByVal rw As Long, ByVal t As String)
    Dim n As Long
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 8)).Merge
    wt.Cells(rw, 1).Value = t
    wt.Cells(rw, 1).WrapText = True
    wt.Cells(rw, 1).VerticalAlignment = -4160
    n = (Len(t) + 94) \ 95
    If n < 1 Then n = 1
    wt.Rows(rw).RowHeight = 14 * n + 3
End Sub

Private Function NotifBlock(ByVal wt As Worksheet, ByVal rw As Long, ByVal aid As Long, ByVal pv As Variant, ByVal r As Long, ByVal rest As Double, ByVal pen As Double, ByVal zile As Long, ByVal nrN As Long) As Long
    Dim ar As Long, q As Long
    ar = AsRowOf(aid)
    wt.Cells(rw, 1).Value = CellS(WsA(), ar, 2)
    wt.Cells(rw, 1).Font.Bold = True
    wt.Cells(rw, 1).Font.Size = 13
    wt.Cells(rw + 1, 1).Value = AsInfo(aid)
    wt.Cells(rw + 1, 1).Font.Size = 9
    If CellS(WsA(), ar, 10) <> "" Then wt.Cells(rw + 2, 1).Value = "IBAN: " & CellS(WsA(), ar, 10)
    wt.Cells(rw + 2, 1).Font.Size = 9
    wt.Cells(rw + 4, 1).Value = "NOTIFICARE DE RESTANTA nr. " & CStr(nrN) & "/" & Format$(Date, "dd.mm.yyyy")
    wt.Cells(rw + 4, 1).Font.Bold = True
    wt.Cells(rw + 4, 1).Font.Size = 14
    wt.Cells(rw + 5, 1).Value = "(art. 78 din Legea nr. 196/2018)"
    wt.Cells(rw + 5, 1).Font.Size = 9
    wt.Cells(rw + 7, 1).Value = "Catre: " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7)) & " - proprietar al apartamentului " & VS(pv, r, 5) & ", scara " & VS(pv, r, 4) & ", bloc " & VS(pv, r, 3)
    wt.Cells(rw + 7, 1).Font.Bold = True
    PutPar wt, rw + 9, "In conformitate cu art. 78 din Legea nr. 196/2018 privind infiintarea, organizarea si functionarea asociatiilor de proprietari si administrarea condominiilor, va notificam in scris ca, la data de " & Format$(Date, "dd.mm.yyyy") & ", conform evidentelor asociatiei de proprietari, figurati cu urmatoarele plati restante:"
    wt.Cells(rw + 10, 1).Value = "   - restanta la cotele de intretinere si contributii:  " & Format$(rest, "#,##0.00") & " lei"
    wt.Cells(rw + 11, 1).Value = "   - penalizari de intarziere calculate:  " & Format$(pen, "#,##0.00") & " lei  (" & CellS(WsA(), ar, 17) & " % / zi, dupa o perioada de gratie de " & CellS(WsA(), ar, 16) & " zile)" & PenRuleTxt(aid)
    wt.Cells(rw + 12, 1).Value = "   TOTAL DE PLATA:  " & Format$(rest + pen, "#,##0.00") & " lei"
    wt.Cells(rw + 12, 1).Font.Bold = True
    q = rw + 14
    If pen > 0.005 Then
        PenDetail wt, q, aid, VS(pv, r, 3) & "|" & VS(pv, r, 4) & "|" & VS(pv, r, 5), pv, r, Date
        q = q + 2
    End If
    PutPar wt, q + 0, "Penalizarile se calculeaza potrivit sistemului de penalizari stabilit de adunarea generala a proprietarilor (art. 53 lit. j) si cu respectarea art. 77 din lege: cel mult 0,2 % pentru fiecare zi de intarziere, aplicate dupa expirarea termenului de plata de maximum 30 de zile calendaristice de la data afisarii listei de plata, fara ca suma penalizarilor sa poata depasi suma la care s-au aplicat."
    PutPar wt, q + 1, "Va rugam sa achitati suma de mai sus in termen de " & CStr(zile) & " zile de la primirea prezentei, la casieria asociatiei sau prin transfer bancar in contul indicat mai sus, mentionand apartamentul."
    PutPar wt, q + 2, "In lipsa achitarii, potrivit art. 78 din lege, asociatia de proprietari, prin presedinte, poate introduce actiune in instanta dupa 60 de zile de la termenul scadent, respectiv 90 de zile de la afisarea listei de plata. Actiunea este scutita de taxa de timbru, iar hotararea favorabila asociatiei poate fi pusa in executare potrivit Legii nr. 134/2010 privind Codul de procedura civila, cheltuielile aferente ramanand in sarcina debitorului."
    PutPar wt, q + 3, "Daca ati achitat deja aceste sume, va rugam sa ne prezentati chitanta sau ordinul de plata pentru a corecta evidenta."
    wt.Cells(q + 5, 1).Value = "Administrator: " & RolName(aid, "adm")
    wt.Cells(q + 6, 1).Value = "Semnatura si stampila: ____________________"
    wt.Cells(q + 7, 1).Value = "Prezenta se comunica si presedintelui si comitetului executiv al asociatiei (art. 78 alin. (1))."
    wt.Cells(q + 7, 1).Font.Size = 8
    NotifBlock = q + 10
End Function

Private Sub DoNotif(ByVal allAp As Boolean)
    Dim aid As Long, key As String, pv As Variant, rws() As Long, m As Long, ix As Long, r As Long, i As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim wt As Worksheet, rw As Long, nN As Long, zile As Long, okN As Boolean
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not allAp Then
        If inCur < 0 Or inCur >= inN Then
            InMsg "Alege mai intai apartamentul din lista (tabul Contabilitate > Incasari).", False
            Exit Sub
        End If
    End If
    If Gt("txtDcZile") = "" Then
        zile = 10
    ElseIf Not IsNum(Gt("txtDcZile")) Then
        InMsg "Termenul de plata (zile) trebuie sa fie un numar.", False
        Exit Sub
    Else
        zile = CLng(ToD(Gt("txtDcZile")))
    End If
    m = SortedApts(aid, pv, rws)
    If m = 0 Then Exit Sub
    FastOn
    On Error GoTo eh
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    Set wt = DocSheet("NOTIF_" & aid, False)
    wt.Columns(1).ColumnWidth = 30
    wt.Columns(2).ColumnWidth = 10
    wt.Columns(3).ColumnWidth = 11
    wt.Columns(4).ColumnWidth = 11
    wt.Columns(5).ColumnWidth = 8
    wt.Columns(6).ColumnWidth = 9
    wt.Columns(7).ColumnWidth = 12
    wt.Columns(8).ColumnWidth = 14
    rw = 1
    For i = 1 To m
        r = rws(i - 1)
        okN = False
        If allAp Then
            okN = (rest(i) + pen(i) > 0.005)
        Else
            okN = (AptKey(pv, r) = inK(inCur))
        End If
        If okN Then
            nN = nN + 1
            If nN > 1 Then wt.HPageBreaks.Add Before:=wt.Cells(rw, 1)
            rw = NotifBlock(wt, rw, aid, pv, r, rest(i), pen(i), zile, nN)
        End If
    Next i
    If nN = 0 Then
        FastOff
        InMsg "Nu exista apartamente cu restante sau penalizari de notificat.", False
        Exit Sub
    End If
    DbWb.Activate: wt.Activate
    FastOff
    InMsg CStr(nN) & " notificare(i) in foaia NOTIF_" & aid & " (o pagina pe apartament)" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la notificari: " & Err.Description, False
End Sub

' ---------------- Lista de plata anonima (avizier) ----------------

' ---------------- Panou documente (tab 5) ----------------

Private Sub BuildDc(ByVal pg As Object)
    Dim c As Object
    Set frDc = FrameOver(pg, "frDc")
    Set c = MkLbl(frDc, "lblDcTitle", "Documente si rapoarte", 10, 6, 800, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(frDc, "lblDcAp", "", 10, 28, 600, 14)
    c.Font.Bold = True
    MkLbl frDc, "lbDc1", "Termen de plata in notificare (zile)", 10, 52, 220, 12
    MkTxt frDc, "txtDcZile", 10, 65, 100, 18
    SetT "txtDcZile", "10"
    Set btnDcFisa = MkBtn(frDc, "btnDcFisa", "Fisa apartamentului selectat >>", 10, 96, 300, 28)
    Set btnDcNot = MkBtn(frDc, "btnDcNot", "Notificare de restanta - apartamentul selectat >>", 10, 130, 300, 28)
    Set btnDcNotAll = MkBtn(frDc, "btnDcNotAll", "Notificari - toti restantierii (o pagina / ap.) >>", 10, 164, 300, 28)
    Set btnDcSold = MkBtn(frDc, "btnDcSold", "Situatia soldurilor activ / pasiv (14-6-30/D) >>", 10, 198, 300, 28)
    Set btnDcRap = MkBtn(frDc, "btnDcRap", "Lista restantierilor >>", 10, 232, 300, 28)
    Set btnDcCen = MkBtn(frDc, "btnDcCen", "Centralizator restante - o pagina / apartament >>", 10, 266, 300, 28)
    Set btnDcReg = MkBtn(frDc, "btnDcReg", "Registre plati si incasari / fonduri >>", 10, 300, 300, 28)
    Set btnDcClose = MkBtn(frDc, "btnDcClose", "<< Inapoi la Contabilitate", 10, 344, 300, 28)
    Set c = MkLbl(frDc, "lbDc2", "Activ-Pasiv la sfarsitul unei luni (cu salarii)", 330, 226, 400, 12)
    c.Font.Bold = True
    MkCbo frDc, "cboDcLuna", 330, 240, 110, 18, False
    Set c = MkLbl(frDc, "lbDc3", "Se genereaza si automat la 'Repartizeaza luna' (daca deschiderea e validata).", 330, 264, 230, 24)
    c.WordWrap = True
    c.ForeColor = RGB(89, 89, 89)
    Set btnDcAp = MkBtn(frDc, "btnDcAp", "Activ-Pasiv la sfarsit de luna >>", 330, 282, 300, 28)
    Set btnDcJur = MkBtn(frDc, "btnDcJur", "Registru-jurnal 14-1-1/A >>", 330, 96, 230, 28)
    Set btnDcCrea = MkBtn(frDc, "btnDcCrea", "Recuperare creante / excedente (art. 74, 78, 80) >>", 330, 130, 230, 28)
    Set btnDcAdev = MkBtn(frDc, "btnDcAdev", "Adeverinta lipsa datorii - ap. selectat (art. 33) >>", 330, 164, 230, 28)
    Set btnDcSem = MkBtn(frDc, "btnDcSem", "Raport semestrial venituri / cheltuieli >>", 570, 96, 240, 28)
    Set btnDcTer = MkBtn(frDc, "btnDcTer", "Termene legale si alerte >>", 570, 130, 240, 28)
    Set btnDcBug = MkBtn(frDc, "btnDcBug", "Buget anual si executie >>", 570, 164, 240, 28)
    Set btnDcExc = MkBtn(frDc, "btnDcExc", "Excedent / deficit (art. 74) >>", 330, 198, 230, 28)
    Set btnDcInv = MkBtn(frDc, "btnDcInv", "Registru-inventar 14-1-2 >>", 570, 330, 240, 28)
    Set btnDcPen = MkBtn(frDc, "btnDcPen", "Penalizari - explicatie pe apartament >>", 570, 250, 240, 28)
    Set btnDcCond = MkBtn(frDc, "btnDcCond", "Conducere, mandate, procese-verbale si corespondenta >>", 570, 198, 240, 40)
    btnDcCond.WordWrap = True
    Set btnDcPred = MkBtn(frDc, "btnDcPred", "Proces-verbal predare-primire (art. 69) >>", 570, 364, 240, 28)
    Set c = MkLbl(frDc, "lblDcNote", "", 330, 330, 230, 60)
    c.Font.Size = 9
    c.ForeColor = RGB(89, 89, 89)
    c.Caption = "Fisa, notificarea si adeverinta se fac pentru apartamentul ales in Contabilitate > Incasari. Fiecare buton deschide previzualizarea; de acolo tiparesti."
    MkLbl frDc, "lblDcMsg", "", 10, 400, 810, 40
    frDc.Visible = False
End Sub

Private Sub btnInDoc_Click()
    AcctNav 5, True
End Sub

Private Sub DocOpen()
    If SelAsId() = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If inCur >= 0 And inCur < inN Then
        Ctl("lblDcAp").Caption = Ctl("lblInAp").Caption
    Else
        Ctl("lblDcAp").Caption = "(niciun apartament ales - alege unul in Contabilitate > Incasari pentru fisa / notificare)"
    End If
    PFillLuni "cboDcLuna"
    PageVis ncIn, False
    frDc.Visible = True
    frDc.ZOrder 0
End Sub

Private Sub DcBack()
    If docTab Then Exit Sub
    frDc.Visible = False
    PageVis ncIn, True
End Sub

Private Sub btnDcClose_Click()
    If docTab Then
        AcctNav 2
        Exit Sub
    End If
    DcBack
End Sub

Private Sub btnDcFisa_Click()
    DcBack
    DoFisa
End Sub

Private Sub btnDcNot_Click()
    DcBack
    DoNotif False
End Sub

Private Sub btnDcNotAll_Click()
    DcBack
    DoNotif True
End Sub

' ============================================================
'  Legea 196/2018 + OMFP 3103/2017: jurnal, creante, adeverinta,
'  rapoarte, termene, buget, inventar, predare-primire, registre AG
' ============================================================

Private Sub JurnalSheet(ByVal aid As Long)
    Dim ws As Worksheet, fv As Variant, nf As Long, fn As Collection, i As Long, j As Long, t As Long, n As Long, r As Long, xd As Date
    Dim jD(0 To 4000) As Date, jDoc(0 To 4000) As String, jEx(0 To 4000) As String, jSm(0 To 4000) As Double, jTp(0 To 4000) As String, o() As Long, rw As Long
    Dim nm As String
    nm = "JURNAL_" & aid
    If SheetExists(nm) Then
        Set ws = DbWb.Worksheets(nm)
    Else
        Set ws = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        ws.Name = nm
    End If
    ws.Cells.Clear
    ws.Cells(1, 1).Value = "REGISTRU-JURNAL (14-1-1/A) - " & CellS(WsA(), AsRowOf(aid), 2)
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(2, 1).Value = "Toate operatiunile in ordine cronologica: facturi primite, incasari, plati, transferuri casa-banca (generat automat la " & Format$(AsOfD(), "dd.mm.yyyy") & ")"
    For i = 1 To rgN
        If n < 4000 Then
            n = n + 1
            jD(n) = rgD(i)
            jDoc(n) = rgDoc(i)
            jEx(n) = rgEx(i)
            If rgIn(i) <> 0 Then
                jSm(n) = rgIn(i)
                jTp(n) = IIf(rgC(i), "Casa - intrare", "Banca - intrare")
            Else
                jSm(n) = rgOut(i)
                jTp(n) = IIf(rgC(i), "Casa - iesire", "Banca - iesire")
            End If
        End If
    Next i
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set fn = FzNames()
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 6, xd) And n < 4000 Then
                If xd <= AsOfD() Then
                    n = n + 1
                    jD(n) = xd
                    jDoc(n) = "Factura " & VS(fv, r, 5)
                    jEx(n) = "Factura primita de la " & FzNm(fn, VS(fv, r, 4)) & " (" & VS(fv, r, 8) & ")"
                    jSm(n) = VD(fv, r, 9)
                    jTp(n) = "Factura primita"
                End If
            End If
        End If
    Next r
    ReDim o(1 To n + 1)
    For i = 1 To n
        t = i
        j = i - 1
        Do While j >= 1
            If jD(o(j)) <= jD(t) Then Exit Do
            o(j + 1) = o(j)
            j = j - 1
        Loop
        o(j + 1) = t
    Next i
    ws.Range("A4:F4").Value = Array("Nr. crt.", "Data inregistrarii", "Document (tip, numar)", "Explicatii", "Suma (lei)", "Natura operatiunii")
    ws.Range("A4:F4").Font.Bold = True
    ws.Range("A4:F4").Interior.Color = RGB(31, 78, 121)
    ws.Range("A4:F4").Font.Color = RGB(255, 255, 255)
    rw = 4
    For i = 1 To n
        t = o(i)
        rw = rw + 1
        ws.Cells(rw, 1).Value = i
        ws.Cells(rw, 2).Value = jD(t)
        ws.Cells(rw, 3).Value = jDoc(t)
        ws.Cells(rw, 4).Value = jEx(t)
        ws.Cells(rw, 5).Value = jSm(t)
        ws.Cells(rw, 6).Value = jTp(t)
    Next i
    ws.Range(ws.Cells(5, 2), ws.Cells(rw, 2)).NumberFormat = "dd.mm.yyyy"
    ws.Range(ws.Cells(5, 5), ws.Cells(rw, 5)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(4, 1), ws.Cells(rw, 6)).Borders.LineStyle = 1
    ws.Columns(1).ColumnWidth = 8
    ws.Columns(2).ColumnWidth = 14
    ws.Columns(3).ColumnWidth = 18
    ws.Columns(4).ColumnWidth = 80
    ws.Columns(5).ColumnWidth = 14
    ws.Columns(6).ColumnWidth = 18
    ws.Columns(4).WrapText = True
    ws.Rows("5:" & CStr(rw + 1)).AutoFit
    On Error Resume Next
    With ws.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$4:$4"
    End With
    On Error GoTo 0
End Sub

Private Sub DoCreante()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, t As Long, rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim cD() As Date, cA() As Double, cT() As String, cF() As Double, nC As Long, cum As Double, d0 As Date, dz As Long, dp As Long, zs As Long, wt As Worksheet
    Dim rw As Long, sal As Double, a1 As String, a2 As String, a3 As String, r As Long, nEx As Long, k As String
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    m = SortedApts(aid, pv, rws)
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    zs = CLng(ToD(CellS(WsA(), AsRowOf(aid), 15)))
    sal = ToD(SetFrom(SetAll(aid), "sal_min", "4325"))
    Set wt = DocSheet("CREANTE_" & aid, True)
    wt.Cells(1, 1).Value = "RECUPERAREA CREANTELOR - " & CellS(WsA(), AsRowOf(aid), 2)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 1).Font.Size = 14
    wt.Cells(2, 1).Value = "Situatie la " & Format$(Date, "dd.mm.yyyy") & ". Art. 78: actiune in instanta dupa 60 zile de la scadenta sau 90 zile de la afisarea listei; art. 80: ipoteca legala; art. 33 alin. 9-10: notare in cartea funciara pentru datorii mai vechi de 3 luni si peste salariul minim brut (" & Format$(sal, "0") & " lei - modifica in SETARI, cheia sal_min)."
    wt.Range("A2:K2").Merge
    wt.Range("A2").WrapText = True
    wt.Rows(2).RowHeight = 40
    wt.Range("A4:K4").Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Datorie intretinere (lei)", "Penalizari (lei)", "Scadenta cea mai veche", "Zile de la scadenta", "Actiune in instanta (art. 78)", "Ipoteca legala (art. 80)", "Notare carte funciara (art. 33)")
    TblHead wt, 4, 1, 11
    wt.Rows(4).RowHeight = 44
    rw = 4
    For i = 1 To m
        If rest(i) > 0.005 Then
            r = rws(i - 1)
            k = AptKey(pv, r)
            nC = PenCharges(aid, k, pv, r, cD, cA, cT, cF)
            cum = 0
            d0 = Date
            For t = 0 To nC - 1
                cum = cum + cA(t)
                If cum > tp(i) + 0.005 Then
                    d0 = cD(t)
                    Exit For
                End If
            Next t
            dz = Date - d0
            If dz < 0 Then dz = 0
            dp = dz + zs
            a1 = IIf(dz > 60 Or dp > 90, "DA - se poate actiona", "nu inca")
            a2 = IIf(dz > 60 Or dp > 90, "DA - la cererea presedintelui", "nu inca")
            a3 = IIf(dz > 90 And rest(i) > sal, "DA - se poate cere notarea", "nu")
            rw = rw + 1
            wt.Cells(rw, 1).NumberFormat = "@"
            wt.Cells(rw, 2).NumberFormat = "@"
            wt.Cells(rw, 3).NumberFormat = "@"
            wt.Cells(rw, 1).Value = VS(pv, r, 3)
            wt.Cells(rw, 2).Value = VS(pv, r, 4)
            wt.Cells(rw, 3).Value = VS(pv, r, 5)
            wt.Cells(rw, 4).Value = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
            wt.Cells(rw, 5).Value = rest(i)
            wt.Cells(rw, 6).Value = pen(i)
            wt.Cells(rw, 7).Value = d0
            wt.Cells(rw, 8).Value = dz
            wt.Cells(rw, 9).Value = a1
            wt.Cells(rw, 10).Value = a2
            wt.Cells(rw, 11).Value = a3
        End If
    Next i
    If rw = 4 Then
        wt.Cells(5, 1).Value = "Nu exista proprietari cu datorii la aceasta data."
        rw = 5
    End If
    wt.Range(wt.Cells(5, 5), wt.Cells(rw, 6)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(5, 7), wt.Cells(rw, 7)).NumberFormat = "dd.mm.yyyy"
    wt.Range(wt.Cells(4, 1), wt.Cells(rw, 11)).Borders.LineStyle = 1
    rw = rw + 2
    wt.Cells(rw, 1).Value = "EXCEDENTE (sume platite in plus) - art. 74 alin. 2: se compenseaza pe lista lunii urmatoare sau se restituie in 30 de zile de la constatare"
    wt.Cells(rw, 1).Font.Bold = True
    For i = 1 To m
        If rest(i) < -0.005 Then
            r = rws(i - 1)
            rw = rw + 1
            wt.Cells(rw, 1).Value = "Bl. " & VS(pv, r, 3) & " Sc. " & VS(pv, r, 4) & " Ap. " & VS(pv, r, 5) & " - " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7)) & ": " & Format$(-rest(i), "0.00") & " lei"
            nEx = nEx + 1
        End If
    Next i
    If nEx = 0 Then
        rw = rw + 1
        wt.Cells(rw, 1).Value = "Nu exista excedente."
    End If
    wt.Cells(rw + 2, 1).Value = "Dupa notificarea scrisa a debitorului (art. 78 alin. 1) se informeaza presedintele si comitetul executiv. Termenele sunt calculate de la scadenta lunii cea mai veche neachitata; verifica data afisarii listei."
    wt.Columns(1).ColumnWidth = 7
    wt.Columns(2).ColumnWidth = 7
    wt.Columns(3).ColumnWidth = 7
    wt.Columns(4).ColumnWidth = 28
    wt.Range(wt.Columns(5), wt.Columns(8)).ColumnWidth = 14
    wt.Range(wt.Columns(9), wt.Columns(11)).ColumnWidth = 26
    FastOff
    InMsg "Situatia recuperarii creantelor este in foaia CREANTE_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la situatia creantelor: " & Err.Description, False
End Sub

Private Sub DoAdev()
    Dim aid As Long, key As String, pv As Variant, rws() As Long, m As Long, ix As Long, r As Long, rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim wt As Worksheet, rw As Long, ar As Long, s As String
    aid = SelAsId()
    If aid = 0 Or inCur < 0 Or inCur >= inN Then
        InMsg "Alege mai intai apartamentul din lista (Contabilitate > Incasari).", False
        Exit Sub
    End If
    key = inK(inCur)
    ix = FindAptIdx(aid, key, pv, rws, m)
    If ix = 0 Then Exit Sub
    r = rws(ix - 1)
    ar = AsRowOf(aid)
    FastOn
    On Error GoTo eh
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    Set wt = DocSheet("ADEVERINTA_DATORII", False)
    wt.Columns(1).ColumnWidth = 14
    wt.Range("B:F").ColumnWidth = 14
    rw = 1
    PLine wt, rw, CellS(WsA(), ar, 2), True, 12
    PLine wt, rw, AsInfo(aid), False, 9
    rw = rw + 1
    PLine wt, rw, "ADEVERINTA DE LIPSA / EXISTENTA DATORII", True, 14
    PLine wt, rw, "nr. ______ din " & Format$(Date, "dd.mm.yyyy"), False, 10
    rw = rw + 1
    s = "Se adevereste prin prezenta ca proprietarul " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7)) & ", care detine apartamentul nr. " & VS(pv, r, 5) & ", scara " & VS(pv, r, 4) & ", blocul " & VS(pv, r, 3) & ", "
    If rest(ix) > 0.005 Or pen(ix) > 0.005 Then
        s = s & "ARE DATORII fata de asociatia de proprietari la data de " & Format$(Date, "dd.mm.yyyy") & ": cheltuieli de intretinere si fonduri " & Format$(rest(ix), "0.00") & " lei, penalizari " & Format$(pen(ix), "0.00") & " lei, in total " & Format$(rest(ix) + pen(ix), "0.00") & " lei."
    Else
        s = s & "NU ARE DATORII fata de asociatia de proprietari la data de " & Format$(Date, "dd.mm.yyyy") & "."
    End If
    PLine wt, rw, s, False, 11
    rw = rw + 1
    PLine wt, rw, "Adeverinta se elibereaza pentru incheierea actului de vanzare-cumparare / transmitere a dreptului de proprietate (art. 33 alin. 2 si 8 din Legea nr. 196/2018) si este valabila 30 de zile de la data emiterii.", False, 10
    rw = rw + 3
    PLine wt, rw, "Presedinte: " & RolName(aid, "pres") & "          Administrator: " & RolName(aid, "adm"), False, 10
    rw = rw + 2
    PLine wt, rw, "Semnaturi si stampila: ____________________", False, 10
    FastOff
    InMsg "Adeverinta este in foaia ADEVERINTA_DATORII" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la adeverinta: " & Err.Description, False
End Sub

Private Sub DoSemestrial()
    Dim aid As Long, wt As Worksheet, i As Long, d1 As Date, d2 As Date, inc As Double, pay As Double, ar As Long, rw As Long, s1 As String
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    If Month(Date) >= 7 Then
        d1 = DateSerial(Year(Date), 1, 1)
        d2 = DateSerial(Year(Date), 6, 30)
        s1 = "Semestrul I " & CStr(Year(Date))
    Else
        d1 = DateSerial(Year(Date) - 1, 7, 1)
        d2 = DateSerial(Year(Date) - 1, 12, 31)
        s1 = "Semestrul II " & CStr(Year(Date) - 1)
    End If
    FastOn
    On Error GoTo eh
    gAsOf = d2
    BuildRegistre aid
    For i = 1 To rgN
        If Not rgT(i) And rgD(i) >= d1 And rgD(i) <= d2 Then
            inc = inc + rgIn(i)
            pay = pay + rgOut(i)
        End If
    Next i
    ar = AsRowOf(aid)
    Set wt = DocSheet("RAPORT_SEMESTRIAL_" & aid, False)
    wt.Columns(1).ColumnWidth = 48
    wt.Columns(2).ColumnWidth = 20
    rw = 1
    PLine wt, rw, CellS(WsA(), ar, 2), True, 12
    PLine wt, rw, "SITUATIA VENITURILOR SI CHELTUIELILOR SI A ACTIVELOR / DATORIILOR - " & s1, True, 12
    PLine wt, rw, "(art. 66 alin. 1 lit. n si art. 70 alin. 2 din Legea 196/2018 - se afiseaza la avizier si se depune semestrial la compartimentul de specialitate al primariei)", False, 9
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Perioada"
    wt.Cells(rw, 2).Value = Format$(d1, "dd.mm.yyyy") & " - " & Format$(d2, "dd.mm.yyyy")
    wt.Cells(rw + 1, 1).Value = "Total incasari (casa + banca, fara transferuri)"
    wt.Cells(rw + 1, 2).Value = inc
    wt.Cells(rw + 2, 1).Value = "Total plati (casa + banca, fara transferuri)"
    wt.Cells(rw + 2, 2).Value = pay
    wt.Cells(rw + 3, 1).Value = "Sold casa la sfarsitul perioadei"
    wt.Cells(rw + 3, 2).Value = gCasa
    wt.Cells(rw + 4, 1).Value = "Sold banca la sfarsitul perioadei"
    wt.Cells(rw + 4, 2).Value = gBanca
    wt.Cells(rw + 5, 1).Value = "Fond de rulment"
    wt.Cells(rw + 5, 2).Value = gFr
    wt.Cells(rw + 6, 1).Value = "Fond de reparatii"
    wt.Cells(rw + 6, 2).Value = gFrep
    wt.Cells(rw + 7, 1).Value = "Fond de penalizari (disponibil)"
    wt.Cells(rw + 7, 2).Value = gFpen
    wt.Cells(rw + 8, 1).Value = "Sume speciale (venituri din parti comune)"
    wt.Cells(rw + 8, 2).Value = gSs
    wt.Cells(rw + 9, 1).Value = "Debitori - restante proprietari"
    wt.Cells(rw + 9, 2).Value = gDeb
    wt.Range(wt.Cells(rw + 1, 2), wt.Cells(rw + 9, 2)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw + 9, 2)).Borders.LineStyle = 1
    wt.Cells(rw + 11, 1).Value = "Administrator: " & RolName(aid, "adm") & "      Presedinte: " & RolName(aid, "pres") & ComTxt(aid)
    wt.Cells(rw + 12, 1).Value = "Cenzor: ______________"
    gAsOf = 0
    BuildRegistre aid
    DbWb.Activate
    wt.Activate
    FastOff
    InMsg "Raportul semestrial (" & s1 & ") este in foaia RAPORT_SEMESTRIAL_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    gAsOf = 0
    FastReset
    InMsg "Eroare la raportul semestrial: " & Err.Description, False
End Sub

Private Function EnsureRegSheet(ByVal nm As String, ByVal titlu As String, ByVal hdr As Variant, ByVal wid As Variant, ByVal note As String) As Worksheet
    Dim ws As Worksheet, i As Long
    If SheetExists(nm) Then
        Set EnsureRegSheet = DbWb.Worksheets(nm)
        Exit Function
    End If
    Set ws = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
    ws.Name = nm
    ws.Cells(1, 1).Value = titlu
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(2, 1).Value = note
    For i = 0 To UBound(hdr)
        ws.Cells(4, i + 1).Value = hdr(i)
        ws.Columns(i + 1).ColumnWidth = wid(i)
    Next i
    With ws.Range(ws.Cells(4, 1), ws.Cells(4, UBound(hdr) + 1))
        .Font.Bold = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .WrapText = True
    End With
    ws.Range(ws.Cells(4, 1), ws.Cells(54, UBound(hdr) + 1)).Borders.LineStyle = 1
    ws.Range(ws.Cells(5, 1), ws.Cells(54, UBound(hdr) + 1)).WrapText = True
    Set EnsureRegSheet = ws
End Function



Private Sub DoTermene()
    Dim aid As Long, wt As Worksheet, wp As Worksheet, wm As Worksheet, rw As Long, r As Long, lastAg As Date, lastCom As Date, d As Date, o As String, fv As Variant, nf As Long
    Dim lastInv As Date, nUn As Long, nrm As String
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    Set wt = DocSheet("TERMENE_" & aid, True)
    wt.Cells(1, 1).Value = "TERMENE LEGALE SI OBLIGATII PERIODICE - " & CellS(WsA(), AsRowOf(aid), 2)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 1).Font.Size = 14
    wt.Cells(2, 1).Value = "Situatie la " & Format$(Date, "dd.mm.yyyy") & " (Legea 196/2018). Se completeaza din foile PV_" & aid & " si MANDATE_" & aid & " (butonul din tabul Asociatie)."
    wt.Range("A4:D4").Value = Array("Obligatie", "Temei legal", "Termen / stare", "Situatie")
    TblHead wt, 4, 1, 4
    If SheetExists("PV_" & aid) Then
        Set wp = DbWb.Worksheets("PV_" & aid)
        For r = 5 To 54
            If IsDate(wp.Cells(r, 2).Value) Then
                d = CDate(wp.Cells(r, 2).Value)
                o = CStr(wp.Cells(r, 3).Value)
                If Left$(o, 2) = "AG" And d > lastAg Then lastAg = d
                If o = "Comitet executiv" And d > lastCom Then lastCom = d
            End If
        Next r
    End If
    rw = 5
    wt.Cells(rw, 1).Value = "Adunare generala ordinara (cel putin anual, primul trimestru)"
    wt.Cells(rw, 2).Value = "art. 47 alin. 1"
    If lastAg = 0 Then
        wt.Cells(rw, 3).Value = "Nicio AG inregistrata in PV_" & aid
        wt.Cells(rw, 4).Value = "DE FACUT"
    Else
        wt.Cells(rw, 3).Value = "Ultima AG: " & Format$(lastAg, "dd.mm.yyyy")
        wt.Cells(rw, 4).Value = IIf(Year(lastAg) = Year(Date), "ok (anul curent)", IIf(Date > DateSerial(Year(Date), 3, 31), "ATENTIE: termen 31.03." & CStr(Year(Date)) & " depasit", "pregateste AG pana la 31.03." & CStr(Year(Date))))
    End If
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Sedinta lunara a comitetului executiv"
    wt.Cells(rw, 2).Value = "art. 55 alin. 3"
    If lastCom = 0 Then
        wt.Cells(rw, 3).Value = "Nicio sedinta inregistrata"
        wt.Cells(rw, 4).Value = "DE FACUT"
    Else
        wt.Cells(rw, 3).Value = "Ultima sedinta: " & Format$(lastCom, "dd.mm.yyyy")
        wt.Cells(rw, 4).Value = IIf(Date - lastCom > 31, "ATENTIE: peste o luna de la ultima sedinta", "ok")
    End If
    rw = rw + 1
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And VS(fv, r, 12) = "" Then
            nUn = nUn + 1
            If VDt(fv, r, 6, d) Then If d > lastInv Then lastInv = d
        End If
    Next r
    wt.Cells(rw, 1).Value = "Lista de plata lunara: se afiseaza in 5 zile de la ultima factura a lunii"
    wt.Cells(rw, 2).Value = "art. 66 alin. 1 lit. m"
    If nUn = 0 Then
        wt.Cells(rw, 3).Value = "Nu exista facturi nerepartizate"
        wt.Cells(rw, 4).Value = "ok"
    Else
        wt.Cells(rw, 3).Value = nUn & " facturi nerepartizate; ultima din " & Format$(lastInv, "dd.mm.yyyy") & "; termen " & Format$(lastInv + 5, "dd.mm.yyyy")
        wt.Cells(rw, 4).Value = IIf(Date > lastInv + 5, "ATENTIE: termen depasit", "in termen")
    End If
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Termen de plata a listei: maximum 30 de zile de la afisare; penalizari doar dupa 30 de zile, max. 0,2%/zi"
    wt.Cells(rw, 2).Value = "art. 77"
    wt.Cells(rw, 3).Value = "Setat: " & CellS(WsA(), AsRowOf(aid), 15) & " zile termen, " & CellS(WsA(), AsRowOf(aid), 16) & " zile gratie, " & CellS(WsA(), AsRowOf(aid), 17) & "%/zi"
    wt.Cells(rw, 4).Value = IIf(ToD(CellS(WsA(), AsRowOf(aid), 15)) > 30 Or ToD(CellS(WsA(), AsRowOf(aid), 17)) > 0.2, "ATENTIE: depaseste limitele legale", "ok")
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Raport semestrial (venituri/cheltuieli, activ-pasiv) la compartimentul de specialitate"
    wt.Cells(rw, 2).Value = "art. 66 alin. 1 lit. n, art. 70 alin. 2"
    wt.Cells(rw, 3).Value = "30.06 si 31.12 (Documente > Raport semestrial)"
    wt.Cells(rw, 4).Value = "periodic"
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Incasari in numerar depuse in cont in 24 de ore; numerar max. 1.000 lei/luna"
    wt.Cells(rw, 2).Value = "art. 67 alin. 2 si 5"
    BuildRegistre aid
    wt.Cells(rw, 3).Value = IIf(gAlert = "", "Nicio abatere in registrul CASA", Replace(gAlert, vbLf, " | "))
    wt.Cells(rw, 4).Value = IIf(gAlert = "", "ok", "ATENTIE")
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Actualizarea datelor presedinte / comitet / cenzori / administrator la primarie (30 zile de la schimbare)"
    wt.Cells(rw, 2).Value = "art. 62, 105"
    wt.Cells(rw, 3).Value = "La fiecare schimbare"
    wt.Cells(rw, 4).Value = "periodic"
    If SheetExists("MANDATE_" & aid) Then
        Set wm = DbWb.Worksheets("MANDATE_" & aid)
        For r = 5 To 54
            If CellS(wm, r, 1) <> "" Then
                nrm = CellS(wm, r, 1) & " (" & CellS(wm, r, 2) & ")"
                If IsDate(wm.Cells(r, 4).Value) Then
                    rw = rw + 1
                    wt.Cells(rw, 1).Value = "Mandat: " & nrm
                    wt.Cells(rw, 2).Value = "art. 46 alin. 1 (max. 4 ani)"
                    wt.Cells(rw, 3).Value = "Expira " & Format$(CDate(wm.Cells(r, 4).Value), "dd.mm.yyyy")
                    wt.Cells(rw, 4).Value = IIf(CDate(wm.Cells(r, 4).Value) < Date, "EXPIRAT", IIf(CDate(wm.Cells(r, 4).Value) - Date < 90, "expira in sub 90 zile", "ok"))
                End If
                If IsDate(wm.Cells(r, 6).Value) Then
                    rw = rw + 1
                    wt.Cells(rw, 1).Value = "Atestat administrator: " & nrm
                    wt.Cells(rw, 2).Value = "art. 64 alin. 10-11 (valabil 4 ani)"
                    wt.Cells(rw, 3).Value = "Valabil pana la " & Format$(CDate(wm.Cells(r, 6).Value), "dd.mm.yyyy")
                    wt.Cells(rw, 4).Value = IIf(CDate(wm.Cells(r, 6).Value) < Date, "EXPIRAT - nu poate administra", IIf(CDate(wm.Cells(r, 6).Value) - Date < 90, "expira in sub 90 zile", "ok"))
                End If
                If Not IsDate(wm.Cells(r, 5).Value) And (InStr(1, CellS(wm, r, 2), "Cenzor", 1) > 0 Or InStr(1, CellS(wm, r, 2), "Presed", 1) > 0 Or InStr(1, CellS(wm, r, 2), "Comitet", 1) > 0 Or InStr(1, CellS(wm, r, 2), "Admin", 1) > 0) Then
                    rw = rw + 1
                    wt.Cells(rw, 1).Value = "Cazier judiciar (fara condamnari economico-financiare): " & nrm
                    wt.Cells(rw, 2).Value = "art. 46 alin. 7-9"
                    wt.Cells(rw, 3).Value = "Nu este completata data depunerii"
                    wt.Cells(rw, 4).Value = "DE COMPLETAT"
                End If
            End If
        Next r
    End If
    wt.Range(wt.Cells(4, 1), wt.Cells(rw, 4)).Borders.LineStyle = 1
    wt.Range(wt.Cells(5, 1), wt.Cells(rw, 4)).WrapText = True
    wt.Range(wt.Cells(5, 1), wt.Cells(rw, 4)).VerticalAlignment = -4160
    wt.Columns(1).ColumnWidth = 62
    wt.Columns(2).ColumnWidth = 30
    wt.Columns(3).ColumnWidth = 52
    wt.Columns(4).ColumnWidth = 34
    wt.Rows("5:" & CStr(rw)).AutoFit
    FastOff
    InMsg "Termenele legale sunt in foaia TERMENE_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la termene: " & Err.Description, False
End Sub

Private Sub DoBuget()
    Dim aid As Long, wb As Worksheet, fv As Variant, nf As Long, r As Long, i As Long, dic As Object, old As Object, ks As Variant, rw As Long, xd As Date, an As Long, k As Variant
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    an = Year(Date)
    Set dic = CreateObject("Scripting.Dictionary")
    Set old = CreateObject("Scripting.Dictionary")
    If SheetExists("BUGET_" & aid) Then
        Set wb = DbWb.Worksheets("BUGET_" & aid)
        For r = 5 To 80
            If CellS(wb, r, 1) <> "" And CellS(wb, r, 1) <> "TOTAL" Then
                If IsNumeric(wb.Cells(r, 2).Value) Then old(CellS(wb, r, 1)) = CDbl(wb.Cells(r, 2).Value)
            End If
        Next r
        If IsNumeric(wb.Cells(2, 2).Value) Then an = CLng(wb.Cells(2, 2).Value)
    Else
        Set wb = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wb.Name = "BUGET_" & aid
    End If
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 6, xd) Then
                If Year(xd) = an Then dic(VS(fv, r, 8)) = dic(VS(fv, r, 8)) + VD(fv, r, 9)
            End If
        End If
    Next r
    For Each k In old.Keys
        If Not dic.Exists(k) Then dic(k) = 0
    Next k
    wb.Cells.Clear
    wb.Cells(1, 1).Value = "BUGET ANUAL SI EXECUTIE BUGETARA - " & CellS(WsA(), AsRowOf(aid), 2)
    wb.Cells(1, 1).Font.Bold = True
    wb.Cells(1, 1).Font.Size = 14
    wb.Cells(2, 1).Value = "Anul bugetar (modificabil):"
    wb.Cells(2, 2).Value = an
    wb.Cells(3, 1).Value = "Completati coloana B (buget aprobat de AG - art. 53). Coloana C se calculeaza din facturile anului pe categorii. Executia se pune la dispozitia proprietarilor cu 3 zile inainte de AG (art. 49 alin. 6); cenzorul o verifica lunar (art. 61)."
    wb.Range("A4:E4").Value = Array("Categorie de cheltuieli", "Buget anual aprobat (lei)", "Executat din facturi (lei)", "Diferenta (lei)", "Executie (%)")
    TblHead wb, 4, 1, 5
    rw = 4
    For Each k In dic.Keys
        rw = rw + 1
        wb.Cells(rw, 1).Value = CStr(k)
        If old.Exists(k) Then wb.Cells(rw, 2).Value = old(k)
        wb.Cells(rw, 3).Value = dic(k)
        wb.Cells(rw, 4).Formula = "=B" & rw & "-C" & rw
        wb.Cells(rw, 5).Formula = "=IF(B" & rw & "=0,"""",C" & rw & "/B" & rw & ")"
    Next k
    rw = rw + 1
    wb.Cells(rw, 1).Value = "TOTAL"
    wb.Cells(rw, 2).Formula = "=SUM(B5:B" & rw - 1 & ")"
    wb.Cells(rw, 3).Formula = "=SUM(C5:C" & rw - 1 & ")"
    wb.Cells(rw, 4).Formula = "=B" & rw & "-C" & rw
    wb.Cells(rw, 5).Formula = "=IF(B" & rw & "=0,"""",C" & rw & "/B" & rw & ")"
    wb.Range(wb.Cells(rw, 1), wb.Cells(rw, 5)).Font.Bold = True
    wb.Range(wb.Cells(5, 2), wb.Cells(rw, 4)).NumberFormat = "#,##0.00"
    wb.Range(wb.Cells(5, 5), wb.Cells(rw, 5)).NumberFormat = "0.0%"
    wb.Range(wb.Cells(4, 1), wb.Cells(rw, 5)).Borders.LineStyle = 1
    wb.Columns(1).ColumnWidth = 44
    wb.Range(wb.Columns(2), wb.Columns(5)).ColumnWidth = 22
    On Error Resume Next
    With wb.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    On Error GoTo eh
    wb.Cells(rw + 2, 1).Value = "Raport anual al cenzorului (art. 61 lit. d): ______________________________________________"
    wb.Cells(rw + 3, 1).Value = "Cenzor: ______________      Presedinte: " & RolName(aid, "pres") & "      Administrator: " & RolName(aid, "adm") & ComTxt(aid)
    FastOff
    InMsg "Bugetul si executia anului " & an & " sunt in foaia BUGET_" & aid & " (completeaza coloana B)" & PrTail(PrintDirect(wb)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la buget: " & Err.Description, False
End Sub

Private Sub DoInventar()
    Dim aid As Long, wt As Worksheet, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double, cred As Double, r As Long, rw As Long, i As Long
    Dim nmv As Variant, vl As Variant
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    BuildRegistre aid
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 Then
        paid = PaidArr(fv, nf, pv, np)
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then
                If VD(fv, r, 9) - paid(r) > 0.005 Then cred = cred + VD(fv, r, 9) - paid(r)
            End If
        Next r
    End If
    Set wt = DocSheet("INVENTAR_" & aid, True)
    wt.Cells(1, 1).Value = "REGISTRUL-INVENTAR (14-1-2) - " & CellS(WsA(), AsRowOf(aid), 2)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 1).Font.Size = 14
    wt.Cells(2, 1).Value = "Inventariere la " & Format$(Date, "dd.mm.yyyy") & " (la inceputul activitatii, la sfarsitul anului sau la incetare). Valoarea de inventar si cauzele diferentelor se completeaza dupa numararea / confirmarea soldurilor. Se pastreaza 10 ani."
    wt.Range("A4:F4").Value = Array("Nr.", "Elemente inventariate", "Valoare contabila (lei)", "Valoare de inventar (lei)", "Diferente (lei)", "Cauzele diferentelor")
    TblHead wt, 4, 1, 6
    nmv = Array("Casa (numerar) - proces-verbal de numarare", "Conturi la banca - extras de cont", "Debitori - restante intretinere proprietari (confruntare)", "Penalizari de intarziere de incasat", "Fond de rulment", "Fond de reparatii", "Fond de penalizari (disponibil)", "Sume speciale (venituri din parti comune)", "Creditori - facturi furnizori neachitate (confirmare)")
    vl = Array(gCasa, gBanca, gDeb, gPenC, gFr, gFrep, gFpen, gSs, cred)
    For i = 0 To 8
        rw = 5 + i
        wt.Cells(rw, 1).Value = i + 1
        wt.Cells(rw, 2).Value = nmv(i)
        wt.Cells(rw, 3).Value = vl(i)
        wt.Cells(rw, 5).Formula = "=IF(D" & rw & "="""",""""," & "D" & rw & "-C" & rw & ")"
    Next i
    wt.Range("C5:E13").NumberFormat = "#,##0.00"
    wt.Range("A4:F13").Borders.LineStyle = 1
    wt.Columns(1).ColumnWidth = 6
    wt.Columns(2).ColumnWidth = 60
    wt.Range("C:E").ColumnWidth = 20
    wt.Columns(6).ColumnWidth = 40
    wt.Cells(15, 1).Value = "Comisia de inventariere: ______________  ______________      Administrator: " & RolName(aid, "adm") & "      Presedinte: " & RolName(aid, "pres") & ComTxt(aid)
    DbWb.Activate
    wt.Activate
    FastOff
    InMsg "Registrul-inventar este in foaia INVENTAR_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la inventar: " & Err.Description, False
End Sub

Private Sub DoPredare()
    Dim aid As Long, wt As Worksheet, rw As Long, ar As Long
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    BuildRegistre aid
    ar = AsRowOf(aid)
    Set wt = DocSheet("PREDARE_PRIMIRE_" & aid, False)
    wt.Columns(1).ColumnWidth = 14
    wt.Range("B:F").ColumnWidth = 14
    rw = 1
    PLine wt, rw, CellS(WsA(), ar, 2), True, 12
    PLine wt, rw, AsInfo(aid), False, 9
    rw = rw + 1
    PLine wt, rw, "PROCES-VERBAL DE PREDARE-PRIMIRE", True, 14
    PLine wt, rw, "nr. ______ din " & Format$(Date, "dd.mm.yyyy"), False, 10
    PLine wt, rw, "(art. 55 alin. 6-7, art. 56 alin. 3, art. 69 si art. 71 alin. 5 din Legea 196/2018 - in 5 zile de la incetarea mandatului / contractului)", False, 9
    rw = rw + 1
    PLine wt, rw, "Predator: ______________________    Primitor: ______________________", False, 10
    rw = rw + 1
    PLine wt, rw, "Se preda: documentele asociatiei, registrele (registru-jurnal, registrul de casa si banca, registrele de fonduri, registrul unic de procese-verbale), cartea tehnica a constructiei, lista debitorilor, contractele, arhiva financiar-contabila si bunurile asociatiei.", False, 10
    rw = rw + 1
    PLine wt, rw, "Situatia financiara la data predarii:", True, 10
    PLine wt, rw, "Casa: " & Format$(gCasa, "0.00") & " lei;  Banca: " & Format$(gBanca, "0.00") & " lei", False, 10
    PLine wt, rw, "Fond de rulment: " & Format$(gFr, "0.00") & " lei;  Fond de reparatii: " & Format$(gFrep, "0.00") & " lei;  Fond de penalizari: " & Format$(gFpen, "0.00") & " lei;  Sume speciale: " & Format$(gSs, "0.00") & " lei", False, 10
    PLine wt, rw, "Debitori (restante proprietari): " & Format$(gDeb, "0.00") & " lei;  Penalizari de incasat: " & Format$(gPenC, "0.00") & " lei", False, 10
    rw = rw + 1
    PLine wt, rw, "Mentiuni / documente lipsa: ________________________________________________", False, 10
    rw = rw + 2
    PLine wt, rw, "Predator (semnatura): ______________      Primitor (semnatura): ______________      Presedinte: " & RolName(aid, "pres") & "      Cenzor: ______________", False, 10
    FastOff
    InMsg "Procesul-verbal de predare-primire este in foaia PREDARE_PRIMIRE_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la predare-primire: " & Err.Description, False
End Sub

Private Sub btnDcJur_Click()
    Dim aid As Long
    DcBack
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    BuildRegistre aid
    DbWb.Activate
    DbWb.Worksheets("JURNAL_" & aid).Activate
    FastOff
    InMsg "Registrul-jurnal este in foaia JURNAL_" & aid & PrTail(PrintDirect(DbWb.Worksheets("JURNAL_" & aid))) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la registrul-jurnal: " & Err.Description, False
End Sub

Private Sub btnDcCrea_Click()
    DcBack
    DoCreante
End Sub

Private Sub btnDcAdev_Click()
    DcBack
    DoAdev
End Sub

Private Sub btnDcSem_Click()
    DcBack
    DoSemestrial
End Sub

Private Sub btnDcTer_Click()
    DcBack
    DoTermene
End Sub

Private Sub btnDcBug_Click()
    DcBack
    DoBuget
End Sub

Private Sub btnDcInv_Click()
    DcBack
    DoInventar
End Sub

Private Sub btnDcPred_Click()
    DcBack
    DoPredare
End Sub



Private Sub DoExcDef()
    Dim aid As Long, wt As Worksheet, fv As Variant, nf As Long, iv As Variant, ni As Long, r As Long, xd As Date, an As Long
    Dim ch As Double, inc As Double, rw As Long, df As Double, pv As Variant, rws() As Long, m As Long, rest() As Double, pen() As Double, tc() As Double, tp() As Double, i As Long, deb As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    an = Year(Date)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 6, xd) Then
                If Year(xd) = an Then ch = ch + VD(fv, r, 9)
            End If
        End If
    Next r
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For r = 2 To ni
        If VS(iv, r, 2) = CStr(aid) Then
            If VDt(iv, r, 4, xd) Then
                If Year(xd) = an Then inc = inc + VD(iv, r, 5)
            End If
        End If
    Next r
    m = SortedApts(aid, pv, rws)
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    For i = 1 To m
        If rest(i) > 0.005 Then deb = deb + rest(i)
    Next i
    df = inc - ch
    Set wt = DocSheet("EXCEDENT_DEFICIT_" & aid, False)
    wt.Columns(1).ColumnWidth = 60
    wt.Columns(2).ColumnWidth = 20
    rw = 1
    PLine wt, rw, CellS(WsA(), AsRowOf(aid), 2), True, 12
    PLine wt, rw, "SITUATIA EXCEDENT / DEFICIT - anul " & an & " (la " & Format$(Date, "dd.mm.yyyy") & ")", True, 12
    PLine wt, rw, "(art. 73-74 Legea 196/2018)", False, 9
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Cheltuieli facturate in anul curent (lei)"
    wt.Cells(rw, 2).Value = ch
    wt.Cells(rw + 1, 1).Value = "Incasari de la proprietari in anul curent (lei)"
    wt.Cells(rw + 1, 2).Value = inc
    wt.Cells(rw + 2, 1).Value = IIf(df >= 0, "EXCEDENT (incasari - cheltuieli)", "DEFICIT (incasari - cheltuieli)")
    wt.Cells(rw + 2, 2).Value = df
    wt.Cells(rw + 3, 1).Value = "Din care restante de incasat de la proprietari (debitori)"
    wt.Cells(rw + 3, 2).Value = deb
    wt.Range(wt.Cells(rw, 2), wt.Cells(rw + 3, 2)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw + 3, 2)).Borders.LineStyle = 1
    wt.Cells(rw + 2, 1).Font.Bold = True
    rw = rw + 5
    If df < -0.005 Then
        PLine wt, rw, "Deficitul se acopera din fondul de rulment, apoi, daca nu este suficient, se repartizeaza proprietarilor pe lista de plata a lunii urmatoare, cu termen de 30 de zile (art. 74). Restantele proprietarilor (" & Format$(deb, "0.00") & " lei) explica o parte din deficit si se recupereaza conform art. 77-80.", False, 10
        Dim tm As Double, ap As Long
        tm = 0
        For i = 1 To m
            tm = tm + VD(pv, rws(i - 1), 11)
        Next i
        If tm > 0 Then
            rw = rw + 2
            PLine wt, rw, "Repartizarea deficitului pe cota-parte indiviza (pe suprafata utila):", True, 10
            rw = rw + 1
            wt.Cells(rw, 1).Value = "Apartament"
            wt.Cells(rw, 2).Value = "Cota (%)"
            wt.Cells(rw, 3).Value = "De plata (lei)"
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 3)).Font.Bold = True
            For i = 1 To m
                rw = rw + 1
                wt.Cells(rw, 1).Value = "Bl. " & VS(pv, rws(i - 1), 3) & " Sc. " & VS(pv, rws(i - 1), 4) & " Ap. " & VS(pv, rws(i - 1), 5) & " - " & Trim$(VS(pv, rws(i - 1), 6) & " " & VS(pv, rws(i - 1), 7))
                wt.Cells(rw, 2).Value = VD(pv, rws(i - 1), 11) / tm * 100
                wt.Cells(rw, 3).Value = Round(-df * VD(pv, rws(i - 1), 11) / tm, 2)
                wt.Cells(rw, 2).NumberFormat = "0.0000"
                wt.Cells(rw, 3).NumberFormat = "#,##0.00"
            Next i
            wt.Columns(3).ColumnWidth = 16
        End If
    Else
        PLine wt, rw, "Excedentul se compenseaza pe lista lunii urmatoare sau se restituie proprietarilor in 30 de zile de la constatare (art. 74 alin. 2). Detalii pe apartament: Documente > Recuperare creante / excedente.", False, 10
    End If
    rw = rw + 1
    PLine wt, rw, "Situatia este orientativa (pe incasat, din facturile si incasarile inregistrate); se confrunta cu registrele de casa/banca si cu fondurile.", False, 9
    FastOff
    InMsg "Situatia excedent/deficit este in foaia EXCEDENT_DEFICIT_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la excedent/deficit: " & Err.Description, False
End Sub

Private Sub btnDcExc_Click()
    DcBack
    DoExcDef
End Sub

Private Sub btnDcSold_Click()
    DcBack
    DoSolduri
End Sub

Private Sub btnDcAp_Click()
    Dim aid As Long, d As Date, ok As Boolean, df As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboDcLuna", d) Then
        InMsg "Alege luna (mm.aaaa).", False
        Exit Sub
    End If
    DcBack
    df = MakeActivPasiv(aid, d, True, ok)
    If ok Then
        InMsg "Activ-Pasiv la " & Format$(DateSerial(Year(d), Month(d) + 1, 0), "dd.mm.yyyy") & " este in foaia ACTIVPASIV_" & aid & IIf(Abs(df) < 0.005, " (echilibrat).", " (diferenta " & Format$(df, "0.00") & " lei - vezi nota din foaie)."), (Abs(df) < 0.005)
    End If
End Sub

Private Function MakeActivPasiv(ByVal aid As Long, ByVal d As Date, ByVal show As Boolean, ByRef ok As Boolean) As Double
    Dim asOf As Date, wt As Worksheet, fv As Variant, nf As Long, pv As Variant, np As Long
    Dim r As Long, k As Long, dd As Date, dm As Date, idx As Collection, pd() As Double, cred As Double, nrep As Double
    Dim dif As Double, ds As String, prev As Object
    ok = False
    asOf = DateSerial(Year(d), Month(d) + 1, 0)
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    gAsOf = asOf
    BuildRegistre aid
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 Then
        ReDim pd(0 To nf)
        Set idx = New Collection
        For r = 2 To nf
            idx.Add r, "k" & VS(fv, r, 1)
        Next r
        On Error Resume Next
        For r = 2 To np
            k = 0
            k = idx("k" & VS(pv, r, 2))
            If k > 0 Then
                If InAsOf(pv, r, 3) Then pd(k) = pd(k) + VD(pv, r, 4)
            End If
        Next r
        On Error GoTo eh
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then
                If InAsOf(fv, r, 6) Then
                    If VD(fv, r, 9) - pd(r) > 0.005 Then cred = cred + VD(fv, r, 9) - pd(r)
                    ' repartizata pana la data? (luna listei <= luna aleasa)
                    k = 0
                    If VS(fv, r, 12) <> "" Then
                        If ParseMon(VS(fv, r, 12), dm) Then
                            If dm <= DateSerial(Year(d), Month(d), 1) Then k = 1
                        End If
                    End If
                    If k = 0 Then nrep = nrep + VD(fv, r, 9)
                End If
            End If
        Next r
    End If
    Set wt = DocSheet("ACTIVPASIV_" & aid, False)
    DocHead wt, aid, "SITUATIA ACTIV - PASIV", "Formular 14-6-30/D  -  la data de " & Format$(asOf, "dd.mm.yyyy") & " (sfarsit de luna)"
    wt.Columns(1).ColumnWidth = 66
    wt.Columns(2).ColumnWidth = 20
    wt.Cells(8, 1).Value = "ACTIV"
    wt.Cells(8, 2).Value = "Suma (lei)"
    TblHead wt, 8, 1, 2
    wt.Cells(9, 1).Value = "Casa (numerar)"
    wt.Cells(9, 2).Value = gCasa
    wt.Cells(10, 1).Value = "Conturi la banca"
    wt.Cells(10, 2).Value = gBanca
    wt.Cells(11, 1).Value = "Debitori - restante intretinere proprietari"
    wt.Cells(11, 2).Value = gDeb
    wt.Cells(12, 1).Value = "Penalizari de intarziere calculate, de incasat"
    wt.Cells(12, 2).Value = gPenC
    wt.Cells(13, 1).Value = "Cheltuieli de repartizat (facturi si salarii neincluse inca intr-o lista)"
    wt.Cells(13, 2).Value = nrep
    wt.Cells(14, 1).Value = "TOTAL ACTIV"
    wt.Cells(14, 2).Formula = "=SUM(B9:B13)"
    wt.Cells(16, 1).Value = "PASIV"
    wt.Cells(16, 2).Value = "Suma (lei)"
    TblHead wt, 16, 1, 2
    wt.Cells(17, 1).Value = "Fond de rulment"
    wt.Cells(17, 2).Value = gFr
    wt.Cells(18, 1).Value = "Fond de reparatii"
    wt.Cells(18, 2).Value = gFrep
    wt.Cells(19, 1).Value = "Fond de penalizari (incasat, disponibil)"
    wt.Cells(19, 2).Value = gFpen
    wt.Cells(20, 1).Value = "Fond de penalizari - calculat, de incasat"
    wt.Cells(20, 2).Value = gPenC
    wt.Cells(21, 1).Value = "Sume speciale (venituri din parti comune)"
    wt.Cells(21, 2).Value = gSs
    wt.Cells(22, 1).Value = "Creditori - facturi furnizori si salarii neachitate"
    wt.Cells(22, 2).Value = cred
    wt.Cells(23, 1).Value = "TOTAL PASIV"
    wt.Cells(23, 2).Formula = "=SUM(B17:B22)"
    dif = Round(gCasa + gBanca + gDeb + gPenC + nrep - (gFr + gFrep + gFpen + gSs + gPenC + cred), 2)
    wt.Cells(25, 1).Value = "DIFERENTA ACTIV - PASIV"
    wt.Cells(25, 2).Formula = "=B14-B23"
    wt.Range("B9:B25").NumberFormat = "#,##0.00"
    wt.Range("A14:B14").Font.Bold = True
    wt.Range("A23:B23").Font.Bold = True
    wt.Range("A25:B25").Font.Bold = True
    wt.Range("A8:B14").Borders.LineStyle = 1
    wt.Range("A16:B23").Borders.LineStyle = 1
    ds = OpLockText(aid)
    If Abs(dif) < 0.005 Then
        wt.Cells(27, 1).Value = "ACTIV = PASIV (echilibrat). " & ds
        wt.Cells(27, 1).Font.Color = RGB(0, 110, 0)
    Else
        wt.Cells(27, 1).Value = "ATENTIE: ACTIV <> PASIV, diferenta " & Format$(dif, "0.00") & " lei. " & ds & " Cauta cauza: soldurile de deschidere (Setari contabile, pct. 4), o plata sau o incasare inregistrata fara document, sau o factura/chitanta anulata dupa intocmirea listei."
        wt.Cells(27, 1).Font.Color = RGB(192, 0, 0)
    End If
    wt.Cells(27, 1).Font.Bold = True
    wt.Cells(27, 1).WrapText = True
    wt.Rows(27).RowHeight = 66
    wt.Cells(29, 1).Value = "Se calculeaza automat la sfarsitul lunii listei de cheltuieli, din deschiderea validata, chitante, dispozitii, facturi, plati, restante si statul de plata (salariile intra in lista ca factura STAT-<luna>)."
    wt.Cells(29, 1).WrapText = True
    wt.Rows(29).RowHeight = 40
    wt.Cells(32, 1).Value = "Administrator: " & RolName(aid, "adm") & "          Presedinte: " & RolName(aid, "pres")
    gAsOf = 0
    BuildRegistre aid
    DbWb.Activate
    If show Then
        wt.Activate
    Else
        prev.Activate
    End If
    FastOff
    If show Then PrintDirect wt
    ok = True
    MakeActivPasiv = dif
    Exit Function
eh:
    gAsOf = 0
    FastReset
    InMsg "Eroare la Activ-Pasiv: " & Err.Description, False
End Function

'  --- deschiderea (bilant initial) ---

Private Function OpLocked(ByVal aid As Long) As Boolean
    OpLocked = (SetFrom(SetAll(aid), "open_lock", "") <> "")
End Function

Private Function OpLockText(ByVal aid As Long) As String
    Dim s As String
    s = SetFrom(SetAll(aid), "open_lock", "")
    If s = "" Then
        OpLockText = "Deschiderea NU este validata (Contabilitate > Setari contabile, pct. 4)."
    Else
        OpLockText = "Deschidere validata la " & s & "."
    End If
End Function

Private Function OpCalc(ByVal aid As Long, ByRef casa As Double, ByRef banca As Double, ByRef rest As Double, ByRef fr As Double, ByRef frep As Double, ByRef alte As Double) As Double
    Dim wi As Worksheet, r As Long, wp As Worksheet, n As Long
    casa = 0: banca = 0: rest = 0: fr = 0: frep = 0: alte = 0
    If AsRowOf(aid) > 0 Then casa = CellD(WsA(), AsRowOf(aid), 21)
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) Then banca = banca + CellD(wi, r, 5)
    Next r
    Set wp = WsP()
    n = LastRow(wp)
    For r = 2 To n
        If CellS(wp, r, 1) = CStr(aid) Then
            rest = rest + CellD(wp, r, 19)
            fr = fr + CellD(wp, r, 21)
            frep = frep + CellD(wp, r, 22)
            alte = alte + CellD(wp, r, 23)
        End If
    Next r
    OpCalc = Round(casa + banca + rest - (fr + frep + alte), 2)
End Function

Private Sub OpRefresh()
    Dim aid As Long, casa As Double, banca As Double, rest As Double, fr As Double, frep As Double, alte As Double, dif As Double, s As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    dif = OpCalc(aid, casa, banca, rest, fr, frep, alte)
    s = "ACTIV: casa " & Format$(casa, "0.00") & " + banca " & Format$(banca, "0.00") & " + restante " & Format$(rest, "0.00") & " = " & Format$(casa + banca + rest, "0.00") & vbCr & _
        "PASIV: fond rulment " & Format$(fr, "0.00") & " + fond reparatii " & Format$(frep, "0.00") & " + alte fonduri " & Format$(alte, "0.00") & " = " & Format$(fr + frep + alte, "0.00") & vbCr & _
        "DIFERENTA: " & Format$(dif, "0.00") & " lei"
    Ctl("lblOpVal").Caption = s
    If OpLocked(aid) Then
        Ctl("lblOpMsg").Caption = OpLockText(aid) & " Soldurile de deschidere nu mai pot fi modificate."
        Ctl("lblOpMsg").ForeColor = RGB(0, 110, 0)
    ElseIf Abs(dif) < 0.005 Then
        Ctl("lblOpMsg").Caption = "Echilibrat. Apasa 'Valideaza si blocheaza' ca sa fixezi deschiderea."
        Ctl("lblOpMsg").ForeColor = RGB(0, 110, 0)
    Else
        Ctl("lblOpMsg").Caption = "Nu este echilibrat. Corecteaza: bani in casa / suma din conturi (aici), restante si fonduri pe apartamente (tabul Proprietari)."
        Ctl("lblOpMsg").ForeColor = RGB(160, 0, 0)
    End If
End Sub

Private Sub btnOpChk_Click()
    If SelAsId() = 0 Then Exit Sub
    OpRefresh
End Sub

Private Sub btnOpLock_Click()
    Dim aid As Long, casa As Double, banca As Double, rest As Double, fr As Double, frep As Double, alte As Double, dif As Double
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If OpLocked(aid) Then
        OpRefresh
        Exit Sub
    End If
    dif = OpCalc(aid, casa, banca, rest, fr, frep, alte)
    If Abs(dif) >= 0.005 Then
        OpRefresh
        Ctl("lblOpMsg").Caption = "Nu se poate valida: Activ difera de Pasiv cu " & Format$(dif, "0.00") & " lei. Corecteaza sumele mai intai."
        Exit Sub
    End If
    If MsgBox("Dupa validare, soldurile de deschidere (bani in casa, sume in conturi, restante si fonduri preluate) nu mai pot fi modificate. Continui?", vbYesNo + vbQuestion, "Valideaza deschiderea") = vbNo Then Exit Sub
    SetPut aid, "open_lock", Format$(Date, "dd.mm.yyyy")
    OpRefresh
    RefreshSt
End Sub

Private Sub btnDcRap_Click()
    DcBack
    btnInRap_Click
End Sub

Private Sub btnDcCen_Click()
    DcBack
    DoCentRest
End Sub

Private Sub btnDcPen_Click()
    DcBack
    DoPenExpl
End Sub

'  Explicatia penalizarilor: o pagina pe apartament cu penalizari, calculul pe fiecare datorie
Private Sub DoPenExpl()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, r As Long, ar As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim wt As Worksheet, rw As Long, nN As Long
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        InMsg "Asociatia nu are apartamente.", False
        Exit Sub
    End If
    ar = AsRowOf(aid)
    FastOn
    On Error GoTo eh
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    Set wt = DocSheet("PENALIZARI_" & aid, False)
    wt.Columns(1).ColumnWidth = 30
    wt.Columns(2).ColumnWidth = 10
    wt.Columns(3).ColumnWidth = 11
    wt.Columns(4).ColumnWidth = 11
    wt.Columns(5).ColumnWidth = 8
    wt.Columns(6).ColumnWidth = 9
    wt.Columns(7).ColumnWidth = 12
    wt.Columns(8).ColumnWidth = 14
    rw = 1
    For i = 1 To m
        If pen(i) > 0.005 Then
            r = rws(i - 1)
            nN = nN + 1
            If nN > 1 Then wt.HPageBreaks.Add Before:=wt.Cells(rw, 1)
            wt.Cells(rw, 1).Value = CellS(WsA(), ar, 2)
            wt.Cells(rw, 1).Font.Bold = True
            wt.Cells(rw, 1).Font.Size = 13
            wt.Cells(rw + 2, 1).Value = "CALCULUL PENALIZARILOR la " & Format$(Date, "dd.mm.yyyy")
            wt.Cells(rw + 2, 1).Font.Bold = True
            wt.Cells(rw + 2, 1).Font.Size = 14
            wt.Cells(rw + 3, 1).Value = "Bloc " & VS(pv, r, 3) & ", scara " & VS(pv, r, 4) & ", ap. " & VS(pv, r, 5) & "  -  " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
            wt.Cells(rw + 3, 1).Font.Bold = True
            rw = rw + 5
            PenDetail wt, rw, aid, AptKey(pv, r), pv, r, Date
            rw = rw + 3
        End If
    Next i
    If nN = 0 Then
        FastOff
        InMsg "Nu exista apartamente cu penalizari de explicat.", True
        Exit Sub
    End If
    DbWb.Activate: wt.Activate
    FastOff
    InMsg "Explicatia penalizarilor: " & CStr(nN) & " apartament(e) in foaia PENALIZARI_" & aid & " (o pagina pe apartament)" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la explicatia penalizarilor: " & Err.Description, False
End Sub

Private Sub btnDcReg_Click()
    DcBack
    btnInReg_Click
End Sub

' ============================================================
'  Faza 6: roluri asociatie, format tiparire variabil
' ============================================================

Private Function RolGet(ByVal aid As Long, ByVal k As String) As String
    If aid = 0 Then Exit Function
    If k = "pres" Then
        RolGet = CellS(WsA(), AsRowOf(aid), 7)
    ElseIf SheetExists(SH_SE) Then
        RolGet = SetFrom(SetAll(aid), "rol_" & k, "")
    End If
End Function

Private Function RolName(ByVal aid As Long, ByVal k As String) As String
    RolName = Trim$(RolGet(aid, k))
    If RolName = "" Then RolName = "______________"
End Function

Private Function ComTxt(ByVal aid As Long) As String
    Dim v As Variant, k As Long, p As Long, t As String, nm As String, fn As String
    v = Split(RolGet(aid, "com"), ";")
    For k = 0 To UBound(v)
        p = InStr(CStr(v(k)), "|")
        If p > 0 Then
            nm = Trim$(Left$(CStr(v(k)), p - 1))
            fn = Trim$(Mid$(CStr(v(k)), p + 1))
        Else
            nm = Trim$(CStr(v(k)))
            fn = ""
        End If
        If nm <> "" Then
            If t <> "" Then t = t & ", "
            t = t & nm
            If fn <> "" Then t = t & " (" & fn & ")"
        End If
    Next k
    If t <> "" Then ComTxt = "          Comitet executiv: " & t
End Function

' semnaturi pe listele de plata si centralizator: doar presedinte, cenzor, administrator (fara membrii comitetului executiv)
Private Function SignBlock(ByVal ws As Worksheet, ByVal r0 As Long, ByVal aid As Long) As Long
    Dim t As Variant, k As Variant, i As Long, r As Long
    t = Array("PRESEDINTE", "CENZOR", "ADMINISTRATOR")
    k = Array("pres", "cen", "adm")
    r = r0
    For i = 0 To 2
        ws.Cells(r, 1).Value = t(i) & ": " & RolName(aid, CStr(k(i))) & "          Semnatura: ______________________"
        ws.Cells(r, 1).Font.Bold = True
        r = r + 2
    Next i
    SignBlock = r
End Function

Private Sub RolLoad(ByVal aid As Long)
    SetT "txtRolAdm", RolGet(aid, "adm")
    SetT "txtRolCen", RolGet(aid, "cen")
    Dim v As Variant, k As Long, p As Long, s As String
    Ctl("lstRolCom").Clear
    v = Split(RolGet(aid, "com"), ";")
    For k = 0 To UBound(v)
        s = Trim$(CStr(v(k)))
        If s <> "" Then
            p = InStr(s, "|")
            If p > 0 Then
                Ctl("lstRolCom").AddItem Left$(s, p - 1)
                Ctl("lstRolCom").List(Ctl("lstRolCom").ListCount - 1, 1) = Mid$(s, p + 1)
            Else
                Ctl("lstRolCom").AddItem s
                Ctl("lstRolCom").List(Ctl("lstRolCom").ListCount - 1, 1) = ""
            End If
        End If
    Next k
    SetT "txtRcN", ""
    SetT "txtRcF", ""
End Sub

Private Sub RolClear()
    SetT "txtRolAdm", ""
    SetT "txtRolCen", ""
    Ctl("lstRolCom").Clear
    SetT "txtRcN", ""
    SetT "txtRcF", ""
End Sub

Private Sub RcAddPending()
    Dim n As String, fn As String
    n = Replace(Replace(Trim$(Gt("txtRcN")), ";", ","), "|", "/")
    fn = Replace(Replace(Trim$(Gt("txtRcF")), ";", ","), "|", "/")
    If n = "" Then Exit Sub
    Ctl("lstRolCom").AddItem n
    Ctl("lstRolCom").List(Ctl("lstRolCom").ListCount - 1, 1) = fn
    SetT "txtRcN", ""
    SetT "txtRcF", ""
End Sub

Private Sub btnRcAdd_Click()
    If Trim$(Gt("txtRcN")) = "" Then
        StMsg "Scrie numele si prenumele membrului.", False
        Exit Sub
    End If
    RcAddPending
    StMsg "Membrul a fost adaugat in lista. Apasa Salveaza ca sa il pastrezi.", True
End Sub

Private Sub btnRcDel_Click()
    Dim i As Long
    i = Ctl("lstRolCom").ListIndex
    If i < 0 Then
        StMsg "Alege din lista membrul pe care vrei sa il stergi.", False
        Exit Sub
    End If
    Ctl("lstRolCom").RemoveItem i
    StMsg "Membrul a fost scos din lista. Apasa Salveaza ca sa pastrezi modificarea.", True
End Sub

Private Sub RolSave(ByVal aid As Long)
    Dim t As String, k As Long
    If aid = 0 Then Exit Sub
    SetPut aid, "rol_adm", Trim$(Gt("txtRolAdm"))
    SetPut aid, "rol_cen", Trim$(Gt("txtRolCen"))
    RcAddPending
    t = ""
    For k = 0 To Ctl("lstRolCom").ListCount - 1
        If t <> "" Then t = t & ";"
        t = t & Ctl("lstRolCom").List(k, 0) & "|" & Ctl("lstRolCom").List(k, 1)
    Next k
    SetPut aid, "rol_com", t
End Sub

' ---------------- format tiparire ----------------

Private Sub FmtItems(ByVal cb As Object)
    Dim old As Boolean
    old = busy
    busy = True
    cb.AddItem "A4 (210 mm)"
    cb.AddItem "A5 (148 mm)"
    cb.AddItem "Termica 112 mm"
    cb.AddItem "Termica 80 mm"
    cb.AddItem "Termica 58 mm"
    cb.AddItem "Termica 48 mm"
    cb.AddItem "Alta latime (mm) >>"
    cb.ListIndex = 1
    busy = old
End Sub

Private Sub FmtEnable()
    Dim e As Boolean
    e = (Ctl("cboFmt").ListIndex = 6)
    Ctl("txtFmtMm").Enabled = e
    Ctl("txtFmtMm2").Enabled = e
End Sub

Private Sub FmtLoad()
    Dim c As Collection, old As Boolean, i As Long, mm As String
    If Not SheetExists(SH_SE) Then Exit Sub
    Set c = SetAll(0)
    old = busy
    busy = True
    i = CLng(Val(SetFrom(c, "fmt_tip", "1")))
    If i < 0 Or i > 6 Then i = 1
    mm = SetFrom(c, "fmt_mm", "80")
    Ctl("cboFmt").ListIndex = i
    Ctl("cboFmt2").ListIndex = i
    SetT "txtFmtMm", mm
    SetT "txtFmtMm2", mm
    FmtEnable
    busy = old
End Sub

Private Sub FmtSync(ByVal src As String)
    Dim old As Boolean, o As String
    If busy Then Exit Sub
    old = busy
    busy = True
    If src = "cboFmt" Then o = "cboFmt2" Else o = "cboFmt"
    Ctl(o).ListIndex = Ctl(src).ListIndex
    FmtEnable
    If SheetExists(SH_SE) Then SetPut 0, "fmt_tip", CStr(Ctl(src).ListIndex)
    busy = old
End Sub

Private Sub cboFmt_Change()
    FmtSync "cboFmt"
End Sub

Private Sub cboFmt2_Change()
    FmtSync "cboFmt2"
End Sub

Private Function FmtMm(ByVal dp As Boolean) As Double
    Dim v As Double, t As String
    Select Case Ctl("cboFmt").ListIndex
        Case 0: FmtMm = 210
        Case 2: FmtMm = 112
        Case 3: FmtMm = 80
        Case 4: FmtMm = 58
        Case 5: FmtMm = 48
        Case 6
            If dp Then t = Gt("txtFmtMm2") Else t = Gt("txtFmtMm")
            v = 80
            If IsNum(t) Then v = ToD(t)
            If v < 30 Then v = 30
            If v > 300 Then v = 300
            FmtMm = v
            SetT "txtFmtMm", CStr(v)
            SetT "txtFmtMm2", CStr(v)
            If SheetExists(SH_SE) Then SetPut 0, "fmt_mm", CStr(v)
        Case Else: FmtMm = 148
    End Select
End Function

Private Function FmtName(ByVal dp As Boolean) As String
    Dim m As Double
    m = FmtMm(dp)
    If m >= 200 Then
        FmtName = "A4"
    ElseIf m >= 148 Then
        FmtName = "A5"
    Else
        FmtName = "latime " & CStr(m) & " mm, imprimanta termica"
    End If
End Function

Private Sub ThermalFit(ByVal wt As Worksheet, ByVal mm As Double)
    Dim lr As Long, r As Long, t1 As String, t2 As String, t3 As String, s As String, bs As Single, sp As String
    Dim arr() As String, big() As Boolean
    wt.Cells.UnMerge
    lr = wt.UsedRange.Row + wt.UsedRange.Rows.Count - 1
    ReDim arr(1 To lr)
    ReDim big(1 To lr)
    bs = IIf(mm <= 58, 8, 9)
    For r = 1 To lr
        t1 = CStr(wt.Cells(r, 1).Text)
        t2 = CStr(wt.Cells(r, 2).Text)
        t3 = CStr(wt.Cells(r, 3).Text)
        s = t1
        If t2 <> "" Then
            If t1 = "" Then
                s = t2
            ElseIf Left$(t1, 2) = "  " Or Right$(t1, 1) = ":" Then
                s = t1 & " " & t2
            Else
                s = t1 & ": " & t2
            End If
        End If
        If t3 <> "" Then
            If s = "" Then
                s = t3
            ElseIf Left$(t1, 2) = "  " And t2 = "" Then
                s = t1 & ": " & t3
            Else
                s = s & "  " & t3
            End If
        End If
        arr(r) = s
        big(r) = (wt.Cells(r, 1).Font.Size >= 13)
    Next r
    For r = 1 To lr
        wt.Cells(r, 2).ClearContents
        wt.Cells(r, 3).ClearContents
        wt.Cells(r, 1).Value = arr(r)
    Next r
    wt.Cells.Font.Size = bs
    For r = 1 To lr
        If big(r) Then wt.Cells(r, 1).Font.Size = bs + 2
    Next r
    wt.Columns(1).ColumnWidth = (mm - 5) / 1.852
    wt.Columns(2).ColumnWidth = 1
    wt.Columns(3).ColumnWidth = 1
    wt.Range(wt.Cells(1, 1), wt.Cells(lr, 1)).WrapText = True
    wt.Range(wt.Cells(1, 1), wt.Cells(lr, 1)).VerticalAlignment = -4160
    wt.Range(wt.Cells(1, 1), wt.Cells(lr, 1)).HorizontalAlignment = -4131
    wt.Rows("1:" & CStr(lr)).AutoFit
    On Error Resume Next
    With wt.PageSetup
        .Orientation = 1
        .Zoom = 100
        .LeftMargin = Application.InchesToPoints(0.08)
        .RightMargin = Application.InchesToPoints(0.08)
        .TopMargin = Application.InchesToPoints(0.1)
        .BottomMargin = Application.InchesToPoints(0.1)
        .HeaderMargin = 0
        .FooterMargin = 0
        .CenterHorizontally = False
    End With
    On Error GoTo 0
End Sub

' ============================================================
'  Faza 7: Personal - angajati, functii, pontaj, stat de plata,
'  contracte individuale de munca, adeverinte
' ============================================================

Private Sub EnsurePers()
    EnsureSheet SH_AN, Array("Id", "Id asoc.", "Nume", "Prenume", "CNP", "Domiciliu", "Act identitate", "Telefon", "IBAN", "Functia", "Data angajarii", "Salar baza brut (lei)", "Norma (ore/zi)", "Pers. in intretinere", "Functie de baza", "Stare", "Data incetarii", "Observatii"), Array(7, 9, 20, 20, 16, 34, 34, 15, 28, 28, 13, 14, 10, 10, 10, 10, 13, 30)
    EnsureSheet SH_FU, Array("Id asoc.", "Functia", "Cod COR", "Subordonat fata de", "Scopul postului", "Atributii (separate prin |)", "Cerinte", "Conditii de munca"), Array(9, 30, 10, 34, 50, 80, 50, 40)
    EnsureSheet SH_PO, Array("Id asoc.", "Luna", "Id angajat", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "28", "29", "30", "31"), Array(9, 10, 10, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4)
    EnsureSheet SH_SB, Array("Data", "Denumire"), Array(14, 40)
    EnsureSheet SH_SP, Array("Id asoc.", "Luna", "Id angajat", "Angajat", "Functia", "Salar baza", "Zile norma", "Zile platite", "Brut", "Scutire", "Baza CAS/CASS", "CAS", "CASS", "Deducere personala", "Baza impozit", "Impozit", "Net", "CAM", "Cost total", "Pers. intretinere"), Array(9, 10, 10, 26, 24, 12, 10, 10, 11, 10, 12, 10, 10, 12, 12, 10, 11, 10, 12, 10)
    EnsureSheet SH_CO, Array("Id", "Id asoc.", "Id angajat", "Tip", "Nr.", "An", "Data", "Durata", "Data inceperii", "Data sfarsitului", "Functia", "Salar baza brut (lei)", "Norma (ore/zi)", "Perioada de proba (zile)", "REGES transmis la", "Stare", "Data incetarii", "Motiv incetare", "Locul muncii", "Zile CO / an", "Zi plata salariu", "Hotarare AG nr.", "Hotarare AG data"), Array(7, 9, 10, 8, 6, 6, 12, 14, 13, 13, 28, 14, 10, 12, 14, 10, 13, 30, 34, 10, 10, 14, 14)
    EnsureSheet SH_AD, Array("Id", "Id asoc.", "Nr.", "An", "Data", "Id angajat", "Tip", "Scop", "Luni", "Anulata"), Array(7, 9, 6, 6, 12, 10, 26, 40, 8, 9)
End Sub

Private Function RoundH(ByVal x As Double) As Double
    RoundH = Int(x + 0.5)
End Function

Private Function FmtDt(ByVal d As Date) As String
    FmtDt = Format$(d, "dd.mm.yyyy")
End Function

Private Sub PMsg(ByVal k As String, ByVal t As String, ByVal ok As Boolean)
    Dim c As Object
    Set c = Ctl("lbl" & k & "Msg")
    If ok Then
        c.ForeColor = RGB(0, 120, 0)
    Else
        c.ForeColor = RGB(160, 0, 0)
    End If
    c.Caption = t
End Sub

Private Function PFld(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                      ByVal l As Single, ByVal t As Single, ByVal w As Single) As Object
    MkLbl host, "lb" & nm, cap, l, t, w, 12
    Set PFld = MkTxt(host, nm, l, t + 12, w, 18)
End Function

Private Function PMemo(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    MkLbl host, "lb" & nm, cap, l, t, w, 12
    Set c = MkTxt(host, nm, l, t + 12, w, h)
    c.MultiLine = True
    c.EnterKeyBehavior = True
    c.WordWrap = True
    c.ScrollBars = 2
    Set PMemo = c
End Function

Private Function PList(ByVal host As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
                       ByVal w As Single, ByVal h As Single, ByVal nc As Long, ByVal cw As String) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.ListBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    c.ColumnCount = nc
    c.ColumnWidths = cw
    reg.Add c, nm
    Set PList = c
End Function

Private Function PNote(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = MkLbl(host, nm, cap, l, t, w, h)
    c.Font.Size = 8
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    Set PNote = c
End Function

Private Function PTitle(ByVal host As Object, ByVal nm As String, ByVal cap As String) As Object
    Dim c As Object
    Set c = MkLbl(host, nm, cap, 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set PTitle = c
End Function

' ---------------- interfata ----------------

Private Sub BuildPers(ByVal pg As Object)
    Dim i As Long, c As Object, sb As Variant
    sb = Array("Angajati", "Functii / fise post", "Pontaj", "Stat de plata", "Contracte", "Adeverinte")
    For i = 0 To 5
        Set c = MkBtn(Me, "btnPs" & CStr(i + 1), CStr(sb(i)), 6 + i * 138, 36, 136, 22)
        c.Font.Bold = True
        c.Visible = False
        Select Case i
            Case 0: Set btnPs1 = c
            Case 1: Set btnPs2 = c
            Case 2: Set btnPs3 = c
            Case 3: Set btnPs4 = c
            Case 4: Set btnPs5 = c
            Case 5: Set btnPs6 = c
        End Select
    Next i
    BuildPe pg
    BuildPf pg
    BuildPo pg
    BuildPs pg
    BuildPc pg
    BuildPa pg
    Ctl("frPe").Visible = True
End Sub

Private Sub BuildPe(ByVal pg As Object)
    Dim f As Object, c As Object
    Set f = FrameOver(pg, "frPe")
    PTitle f, "lblPeTitle", "Angajati"
    PFld f, "txtPeNume", "Nume", 10, 26, 148
    PFld f, "txtPePren", "Prenume", 162, 26, 148
    PFld f, "txtPeCnp", "CNP", 10, 59, 148
    PFld f, "txtPeTel", "Telefon", 162, 59, 148
    PFld f, "txtPeAdr", "Domiciliul", 10, 92, 300
    PFld f, "txtPeAct", "Act identitate (ex.: CI seria XX nr. 123456, eliberata de ...)", 10, 125, 300
    PFld f, "txtPeIban", "IBAN (pentru plata salariului)", 10, 158, 300
    MkLbl f, "lbPeFn", "Functia (se defineste in sectiunea Functii)", 10, 191, 300, 12
    Set c = MkCbo(f, "cboPeFn", 10, 203, 300, 18, False)
    PFld f, "txtPeDa", "Data angajarii", 10, 224, 96
    PFld f, "txtPeSal", "Salar baza brut (lei)", 110, 224, 92
    MkLbl f, "lbPeNorma", "Norma (h/zi)", 206, 224, 50, 12
    Set c = MkCbo(f, "cboPeNorma", 206, 236, 50, 18, False)
    c.AddItem "8"
    c.AddItem "6"
    c.AddItem "4"
    c.AddItem "2"
    MkLbl f, "lbPePi", "Pers. int.", 260, 224, 50, 12
    Set c = MkCbo(f, "cboPePi", 260, 236, 50, 18, False)
    c.AddItem "0"
    c.AddItem "1"
    c.AddItem "2"
    c.AddItem "3"
    c.AddItem "4+"
    MkChk f, "chkPeFb", "Functie de baza (deducere personala / scutire salariu minim)", 10, 260, 300, 16
    MkLbl f, "lbPeSt", "Stare", 10, 280, 96, 12
    Set c = MkCbo(f, "cboPeSt", 10, 292, 96, 18, False)
    c.AddItem "Activ"
    c.AddItem "Incetat"
    PFld f, "txtPeDi", "Data incetarii", 110, 280, 96
    PFld f, "txtPeObs", "Observatii", 10, 316, 300
    Set c = MkLbl(f, "lblPeMsg", "", 10, 350, 300, 26)
    c.WordWrap = True
    Set btnPeAdd = MkBtn(f, "btnPeAdd", "Adauga", 10, 380, 96, 24)
    Set btnPeUpd = MkBtn(f, "btnPeUpd", "Salveaza modif.", 110, 380, 96, 24)
    Set btnPeDel = MkBtn(f, "btnPeDel", "Sterge", 210, 380, 100, 24)
    ColHead f, "hE", 28, 332, "Angajat", 150
    ColHead f, "hE", 28, 484, "Functia", 120
    ColHead f, "hE", 28, 606, "Angajat din", 66
    ColHead f, "hE", 28, 674, "Salar brut", 60
    ColHead f, "hE", 28, 736, "Stare", 60
    Set lstPe = PList(f, "lstPe", 330, 42, 496, 330, 5, "152;122;68;62;60")
    PNote f, "lblPeNote", "Salariul de baza nu poate fi sub salariul minim brut pe tara (proportional cu norma). Functia de baza = locul unde se acorda deducerea personala.", 330, 376, 496, 28
    f.Visible = False
End Sub

Private Sub BuildPf(ByVal pg As Object)
    Dim f As Object, c As Object
    Set f = FrameOver(pg, "frPf")
    PTitle f, "lblPfTitle", "Functii si fisa postului (specifice asociatiei)"
    MkLbl f, "lbPf1", "Functia (alege una existenta sau scrie o functie noua)", 10, 28, 300, 12
    Set cboPfFn = MkCbo(f, "cboPfFn", 10, 40, 300, 18, True)
    PFld f, "txtPfCor", "Cod COR", 10, 66, 100
    PFld f, "txtPfSub", "Subordonat fata de", 116, 66, 194
    PMemo f, "txtPfScop", "Scopul postului", 10, 104, 300, 56
    PMemo f, "txtPfCond", "Conditii de munca", 10, 178, 300, 56
    Set c = MkLbl(f, "lblPfMsg", "", 10, 248, 300, 40)
    c.WordWrap = True
    Set btnPfSave = MkBtn(f, "btnPfSave", "Salveaza functia", 10, 300, 146, 24)
    Set btnPfDel = MkBtn(f, "btnPfDel", "Sterge functia", 164, 300, 146, 24)
    Set btnPfDef = MkBtn(f, "btnPfDef", "Reia modelul implicit", 10, 330, 146, 24)
    Set btnPfDoc = MkBtn(f, "btnPfDoc", "Fisa postului (model)", 164, 330, 146, 24)
    PMemo f, "txtPfAtr", "Atributii si responsabilitati (cate una pe rand)", 330, 28, 496, 200
    PMemo f, "txtPfCer", "Cerinte (studii, experienta, aptitudini)", 330, 246, 496, 100
    PNote f, "lblPfNote", "Textele sunt un model orientativ, se adapteaza fiecarei asociatii. Codul COR este completat doar acolo unde a fost verificat; pentru celelalte functii il completezi tu din COR.", 330, 362, 496, 36
    f.Visible = False
End Sub

Private Sub BuildPo(ByVal pg As Object)
    Dim f As Object, c As Object
    Set f = FrameOver(pg, "frPo")
    PTitle f, "lblPoTitle", "Pontaj (foaie colectiva de prezenta)"
    MkLbl f, "lbPo1", "Luna", 10, 28, 100, 12
    Set cboPoLuna = MkCbo(f, "cboPoLuna", 10, 40, 100, 18, False)
    Set btnPoGen = MkBtn(f, "btnPoGen", "Genereaza / completeaza pontajul", 116, 39, 194, 20)
    MkLbl f, "lbPo2", "Angajat selectat (alege din lista)", 10, 70, 300, 12
    Set c = MkLbl(f, "lblPoEmp", "-", 10, 83, 300, 14)
    c.Font.Bold = True
    MkLbl f, "lbPo3", "Cod de aplicat", 10, 104, 300, 12
    Set c = MkCbo(f, "cboPoCod", 10, 116, 300, 18, False)
    c.AddItem "P - prezent"
    c.AddItem "CO - concediu de odihna"
    c.AddItem "CM - concediu medical"
    c.AddItem "N - absent nemotivat"
    c.AddItem "CFS - concediu fara salariu"
    c.ListIndex = 1
    PFld f, "txtPoDe", "De la ziua", 10, 142, 96
    PFld f, "txtPoPana", "Pana la ziua", 114, 142, 96
    Set btnPoAp = MkBtn(f, "btnPoAp", "Aplica codul (doar zilele lucratoare)", 10, 178, 300, 24)
    Set btnPoTip = MkBtn(f, "btnPoTip", "Tipareste foaia de pontaj", 10, 208, 300, 24)
    PNote f, "lblPoLeg", "P = prezent, CO = concediu de odihna, CM = concediu medical, N = absent nemotivat, CFS = concediu fara salariu, S = sarbatoare legala, L = sambata / duminica, - = neangajat. Pontajul este baza statului de plata. Indemnizatia de CM se suporta din FNUASS si nu este calculata aici.", 10, 240, 300, 64
    Set c = MkLbl(f, "lblPoMsg", "", 10, 310, 300, 60)
    c.WordWrap = True
    ColHead f, "hO", 28, 332, "Angajat", 150
    ColHead f, "hO", 28, 504, "P", 26
    ColHead f, "hO", 28, 548, "CO", 26
    ColHead f, "hO", 28, 592, "CM", 26
    ColHead f, "hO", 28, 636, "N", 26
    ColHead f, "hO", 28, 680, "CFS", 26
    ColHead f, "hO", 28, 724, "Zile lucrate / norma", 100
    Set lstPo = PList(f, "lstPo", 330, 42, 496, 330, 7, "172;44;44;44;44;44;104")
    PNote f, "lblPoNote", "Zilele se pot modifica si direct in foaia PONTAJ (un rand / angajat / luna).", 330, 376, 496, 20
    f.Visible = False
End Sub

Private Sub BuildPs(ByVal pg As Object)
    Dim f As Object, c As Object
    Set f = FrameOver(pg, "frPs")
    PTitle f, "lblPsTitle", "Stat de plata"
    MkLbl f, "lbPs1", "Luna", 10, 28, 100, 12
    Set cboPsLuna = MkCbo(f, "cboPsLuna", 10, 40, 100, 18, False)
    Set btnPsCalc = MkBtn(f, "btnPsCalc", "Calculeaza si salveaza statul", 116, 39, 194, 20)
    Set c = MkLbl(f, "lbPs2", "Parametri de calcul", 10, 68, 300, 12)
    c.Font.Bold = True
    PFld f, "txtPsCas", "CAS %", 10, 82, 72
    PFld f, "txtPsCass", "CASS %", 86, 82, 72
    PFld f, "txtPsImp", "Impozit %", 162, 82, 72
    PFld f, "txtPsCam", "CAM %", 238, 82, 72
    PFld f, "txtPsMin", "Salariu minim brut", 10, 118, 100
    PFld f, "txtPsScut", "Scutire (lei)", 116, 118, 90
    PFld f, "txtPsPlaf", "Plafon venit", 212, 118, 98
    Set btnPsPrm = MkBtn(f, "btnPsPrm", "Salveaza parametrii", 10, 156, 148, 22)
    Set btnPsDef = MkBtn(f, "btnPsDef", "Valori implicite", 162, 156, 148, 22)
    PNote f, "lblPsNote", "Cotele (CAS, CASS, impozit, CAM) se pastreaza pentru asociatie; salariul minim, scutirea si plafonul se salveaza pentru luna aleasa. Scutirea (OUG 89/2025: 300 lei ian-iun 2026, 200 lei iul-dec 2026) se acorda doar la functia de baza, cu salariul de baza egal cu minimul pe tara si venit brut sub plafon (4300 / 4600 lei). Deducerea personala: 20% din salariul minim, 25 / 30 / 35 / 45% cu 1 / 2 / 3 / 4+ persoane in intretinere, scazand pe trepte de 50 lei intre minim si minim + 2000 lei.", 10, 184, 300, 104
    Set btnPsTip = MkBtn(f, "btnPsTip", "Tipareste statul de plata", 10, 296, 300, 24)
    Set btnPsFl = MkBtn(f, "btnPsFl", "Fluturasi de salariu (toti angajatii)", 10, 326, 300, 24)
    Set c = MkLbl(f, "lblPsMsg", "", 10, 356, 300, 50)
    c.WordWrap = True
    ColHead f, "hS", 28, 332, "Angajat", 150
    ColHead f, "hS", 28, 484, "Brut", 52
    ColHead f, "hS", 28, 538, "CAS", 46
    ColHead f, "hS", 28, 590, "CASS", 46
    ColHead f, "hS", 28, 642, "Impozit", 46
    ColHead f, "hS", 28, 694, "Net", 56
    ColHead f, "hS", 28, 756, "CAM", 50
    PList f, "lstPs", 330, 42, 496, 300, 7, "152;54;52;52;52;62;56"
    Set c = MkLbl(f, "lblPsTot", "", 330, 346, 496, 56)
    c.Font.Bold = True
    c.WordWrap = True
    f.Visible = False
End Sub

Private Sub BuildPc(ByVal pg As Object)
    Dim f As Object, c As Object
    Set f = FrameOver(pg, "frPc")
    PTitle f, "lblPcTitle", "Contracte de munca si de mandat - evidenta"
    MkLbl f, "lbPc1", "Angajat (activ)", 10, 28, 300, 12
    Set cboPcAng = MkCbo(f, "cboPcAng", 10, 40, 300, 18, False)
    cboPcAng.ColumnCount = 2
    cboPcAng.ColumnWidths = "300;0"
    PFld f, "txtPcData", "Data contractului", 10, 64, 96
    PFld f, "txtPcIni", "Data inceperii", 110, 64, 96
    PFld f, "txtPcSf", "Pana la (determinat)", 210, 64, 100
    MkLbl f, "lbPc2", "Durata", 10, 100, 140, 12
    Set c = MkCbo(f, "cboPcDur", 10, 112, 140, 18, False)
    c.AddItem "Nedeterminata"
    c.AddItem "Determinata"
    c.ListIndex = 0
    PFld f, "txtPcProba", "Perioada de proba (zile calend.)", 156, 100, 154
    PFld f, "txtPcLoc", "Locul muncii", 10, 136, 300
    PFld f, "txtPcCo", "Zile CO / an", 10, 172, 90
    PFld f, "txtPcZi", "Plata salariului (ziua)", 104, 172, 100
    PFld f, "txtPcReges", "REGES transmis la", 208, 172, 102
    PFld f, "txtPcAgNr", "Hotarare AG nr. (mandat)", 10, 208, 140
    PFld f, "txtPcAgDt", "din data (zz.ll.aaaa)", 156, 208, 154
    Set c = MkLbl(f, "lblPcMsg", "", 10, 246, 300, 40)
    c.WordWrap = True
    Set btnPcEmit = MkBtn(f, "btnPcEmit", "Emite contract de MUNCA + fisa postului", 10, 286, 300, 26)
    Set btnPcMd = MkBtn(f, "btnPcMd", "Emite contract de MANDAT (presedinte / comitet / cenzor)", 10, 314, 300, 26)
    Set btnPcRe = MkBtn(f, "btnPcRe", "Reimprima contractul selectat", 10, 344, 148, 24)
    Set btnPcFp = MkBtn(f, "btnPcFp", "Fisa postului selectat", 162, 344, 148, 24)
    Set btnPcReg = MkBtn(f, "btnPcReg", "Marcheaza REGES transmis", 10, 370, 148, 24)
    Set btnPcInc = MkBtn(f, "btnPcInc", "Incetare contract", 162, 370, 148, 24)
    Set btnPcDel = MkBtn(f, "btnPcDel", "Sterge inregistrarea", 10, 396, 148, 24)
    ColHead f, "hC", 28, 332, "Nr / an", 52
    ColHead f, "hC", 28, 386, "Angajat", 130
    ColHead f, "hC", 28, 518, "Functia", 110
    ColHead f, "hC", 28, 630, "Data", 62
    ColHead f, "hC", 28, 694, "Durata", 66
    ColHead f, "hC", 28, 762, "Stare", 60
    Set lstPc = PList(f, "lstPc", 330, 42, 496, 330, 6, "54;132;112;64;68;62")
    PNote f, "lblPcNote", "Contractul se inregistreaza in REGES inainte de inceperea activitatii (HG 905/2017); data transmiterii se noteaza aici.", 330, 376, 496, 28
    f.Visible = False
End Sub

Private Sub BuildPa(ByVal pg As Object)
    Dim f As Object, c As Object
    Set f = FrameOver(pg, "frPa")
    PTitle f, "lblPaTitle", "Adeverinte"
    MkLbl f, "lbPa1", "Angajat", 10, 28, 300, 12
    Set c = MkCbo(f, "cboPaAng", 10, 40, 300, 18, False)
    c.ColumnCount = 2
    c.ColumnWidths = "300;0"
    MkLbl f, "lbPa2", "Tip adeverinta", 10, 64, 300, 12
    Set c = MkCbo(f, "cboPaTip", 10, 76, 300, 18, False)
    c.AddItem "Adeverinta de salariat"
    c.AddItem "Adeverinta de venit (ultimele luni)"
    c.AddItem "Adeverinta de vechime la asociatie"
    c.ListIndex = 0
    PFld f, "txtPaLuni", "Nr. luni (pentru adeverinta de venit)", 10, 100, 190
    PFld f, "txtPaData", "Data eliberarii", 206, 100, 104
    PFld f, "txtPaScop", "Se elibereaza pentru (ex.: banca, institutie)", 10, 136, 300
    Set c = MkLbl(f, "lblPaMsg", "", 10, 176, 300, 40)
    c.WordWrap = True
    Set btnPaEmit = MkBtn(f, "btnPaEmit", "Emite adeverinta si inregistreaza", 10, 222, 300, 26)
    Set btnPaRe = MkBtn(f, "btnPaRe", "Reimprima adeverinta selectata", 10, 254, 148, 24)
    Set btnPaAn = MkBtn(f, "btnPaAn", "Anuleaza adeverinta", 162, 254, 148, 24)
    ColHead f, "hA2", 28, 332, "Nr / an", 52
    ColHead f, "hA2", 28, 386, "Data", 62
    ColHead f, "hA2", 28, 450, "Angajat", 130
    ColHead f, "hA2", 28, 582, "Tip", 130
    ColHead f, "hA2", 28, 714, "Scop", 100
    Set lstPa = PList(f, "lstPa", 330, 42, 496, 330, 5, "54;64;132;132;110")
    PNote f, "lblPaNote", "Adeverintele se numeroteaza pe an, separat pentru fiecare asociatie, si sunt semnate de presedinte si administrator.", 330, 376, 496, 28
    f.Visible = False
End Sub

' ---------------- navigare ----------------

Private Sub PsHideAll()
    Dim k As Variant
    On Error Resume Next
    For Each k In Array("frPe", "frPf", "frPo", "frPs", "frPc", "frPa")
        Ctl(CStr(k)).Visible = False
    Next k
    On Error GoTo 0
End Sub

Private Sub PsNav(ByVal k As Long)
    Dim old As Boolean
    psSub = k
    PsHideAll
    GoTab 5
    Select Case k
        Case 1
            Ctl("frPe").Visible = True
            Ctl("frPe").ZOrder 0
            RefreshPe
        Case 2
            Ctl("frPf").Visible = True
            Ctl("frPf").ZOrder 0
            RefreshPf
        Case 3
            Ctl("frPo").Visible = True
            Ctl("frPo").ZOrder 0
            RefreshPo
        Case 4
            Ctl("frPs").Visible = True
            Ctl("frPs").ZOrder 0
            RefreshPs
        Case 5
            Ctl("frPc").Visible = True
            Ctl("frPc").ZOrder 0
            RefreshPc
        Case 6
            Ctl("frPa").Visible = True
            Ctl("frPa").ZOrder 0
            RefreshPa
    End Select
    RefreshSteps
End Sub

Private Sub PsOnAs()
    If psSub < 1 Then Exit Sub
    If mp.Value <> 5 Then Exit Sub
    PsNav psSub
End Sub

Private Sub PsRefresh()
    Dim i As Long, c As Object
    On Error Resume Next
    For i = 1 To 6
        Set c = Ctl("btnPs" & CStr(i))
        c.Visible = (mp.Value = 5)
        If i = psSub Then
            c.BackColor = RGB(31, 78, 121)
            c.ForeColor = RGB(255, 255, 255)
        Else
            c.BackColor = RGB(221, 235, 247)
            c.ForeColor = RGB(0, 0, 0)
        End If
    Next i
    Set c = Ctl("btnTab5")
    If mp.Value = 5 Then
        c.BackColor = RGB(31, 78, 121)
        c.ForeColor = RGB(255, 255, 255)
    Else
        c.BackColor = RGB(217, 217, 217)
        c.ForeColor = RGB(64, 64, 64)
    End If
    On Error GoTo 0
End Sub

Private Sub btnTab5_Click()
    If mp.Value = 5 Then Exit Sub
    If psSub < 1 Then psSub = 1
    PsNav psSub
End Sub

Private Sub btnPs1_Click()
    PsNav 1
End Sub

Private Sub btnPs2_Click()
    PsNav 2
End Sub

Private Sub btnPs3_Click()
    PsNav 3
End Sub

Private Sub btnPs4_Click()
    PsNav 4
End Sub

Private Sub btnPs5_Click()
    PsNav 5
End Sub

Private Sub btnPs6_Click()
    PsNav 6
End Sub

' ---------------- date comune ----------------

Private Function PAsNm(ByVal aid As Long) As String
    PAsNm = CellS(WsA(), AsRowOf(aid), 2)
End Function

Private Function PAsAdr(ByVal aid As Long) As String
    Dim ar As Long, s As String
    ar = AsRowOf(aid)
    s = CellS(WsA(), ar, 4)
    If CellS(WsA(), ar, 5) <> "" Then
        If s <> "" Then s = s & ", "
        s = s & CellS(WsA(), ar, 5)
    End If
    If CellS(WsA(), ar, 6) <> "" Then
        If s <> "" Then s = s & ", "
        s = s & "jud. " & CellS(WsA(), ar, 6)
    End If
    PAsAdr = s
End Function

Private Function PEmpNm(ByVal r As Long) As String
    Dim ws As Worksheet
    Set ws = DbWb.Worksheets(SH_AN)
    PEmpNm = Trim$(CellS(ws, r, 3) & " " & CellS(ws, r, 4))
End Function

Private Function PEmpRow(ByVal eid As Long) As Long
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_AN)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(eid) Then
            PEmpRow = r
            Exit Function
        End If
    Next r
End Function

Private Function PTitlu(ByVal cnp As String) As String
    Dim c As String
    c = Left$(Trim$(cnp), 1)
    Select Case c
        Case "1", "3", "5", "7"
            PTitlu = "domnul"
        Case "2", "4", "6", "8"
            PTitlu = "doamna"
        Case Else
            PTitlu = "domnul / doamna"
    End Select
End Function

Private Function PParseNum(ByVal s As String, ByRef x As Double) As Boolean
    If Not IsNum(s) Then Exit Function
    x = ToD(s)
    PParseNum = True
End Function

' ---------------- sarbatori legale ----------------

Private Function EasterOrt(ByVal y As Long) As Date
    Dim a As Long, b As Long, c As Long, d As Long, e As Long, s As Long, m As Long, dz As Long
    a = y Mod 4
    b = y Mod 7
    c = y Mod 19
    d = (19 * c + 15) Mod 30
    e = (2 * a + 4 * b - d + 34) Mod 7
    s = d + e + 114
    m = s \ 31
    dz = (s Mod 31) + 1
    EasterOrt = DateSerial(y, m, dz) + 13
End Function

Private Sub SarbAdd(ByVal ws As Worksheet, ByVal d As Date, ByVal nm As String)
    Dim r As Long
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = d
    ws.Cells(r, 1).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 2).Value = nm
End Sub

Private Sub EnsureSarb(ByVal y As Long)
    Dim ws As Worksheet, n As Long, r As Long, d As Date, e As Date
    Set ws = DbWb.Worksheets(SH_SB)
    n = LastRow(ws)
    For r = 2 To n
        If CellDt(ws, r, 1, d) Then
            If Year(d) = y Then Exit Sub
        End If
    Next r
    e = EasterOrt(y)
    SarbAdd ws, DateSerial(y, 1, 1), "Anul Nou"
    SarbAdd ws, DateSerial(y, 1, 2), "A doua zi de Anul Nou"
    SarbAdd ws, DateSerial(y, 1, 6), "Boboteaza"
    SarbAdd ws, DateSerial(y, 1, 7), "Sf. Ioan Botezatorul"
    SarbAdd ws, DateSerial(y, 1, 24), "Ziua Unirii Principatelor Romane"
    SarbAdd ws, e - 2, "Vinerea Mare"
    SarbAdd ws, e, "Pastele ortodox"
    SarbAdd ws, e + 1, "A doua zi de Paste"
    SarbAdd ws, DateSerial(y, 5, 1), "Ziua Muncii"
    SarbAdd ws, e + 49, "Rusaliile"
    SarbAdd ws, e + 50, "A doua zi de Rusalii"
    If e + 50 <> DateSerial(y, 6, 1) Then SarbAdd ws, DateSerial(y, 6, 1), "Ziua Copilului"
    SarbAdd ws, DateSerial(y, 8, 15), "Adormirea Maicii Domnului"
    SarbAdd ws, DateSerial(y, 11, 30), "Sf. Andrei"
    SarbAdd ws, DateSerial(y, 12, 1), "Ziua Nationala a Romaniei"
    SarbAdd ws, DateSerial(y, 12, 25), "Craciunul"
    SarbAdd ws, DateSerial(y, 12, 26), "A doua zi de Craciun"
End Sub

Private Function HolSet(ByVal y As Long) As Collection
    Dim c As Collection, ws As Worksheet, n As Long, r As Long, d As Date
    EnsureSarb y
    EnsureSarb y + 1
    Set c = New Collection
    Set ws = DbWb.Worksheets(SH_SB)
    n = LastRow(ws)
    On Error Resume Next
    For r = 2 To n
        If CellDt(ws, r, 1, d) Then c.Add 1, Format$(d, "yyyymmdd")
    Next r
    On Error GoTo 0
    Set HolSet = c
End Function

Private Function IsHolD(ByVal c As Collection, ByVal d As Date) As Boolean
    Dim x As Long
    On Error Resume Next
    x = c(Format$(d, "yyyymmdd"))
    On Error GoTo 0
    IsHolD = (x = 1)
End Function

Private Function IsWorkD(ByVal c As Collection, ByVal d As Date) As Boolean
    If Weekday(d, vbMonday) >= 6 Then Exit Function
    If IsHolD(c, d) Then Exit Function
    IsWorkD = True
End Function

Private Function WorkDaysIn(ByVal d1 As Date) As Long
    Dim c As Collection, k As Long, n As Long, dd As Date
    Set c = HolSet(Year(d1))
    n = Day(DateSerial(Year(d1), Month(d1) + 1, 0))
    For k = 1 To n
        dd = DateSerial(Year(d1), Month(d1), k)
        If IsWorkD(c, dd) Then WorkDaysIn = WorkDaysIn + 1
    Next k
End Function

' ---------------- modele de functii ----------------

Private Function DefFn(ByVal i As Long, ByVal f As Long) As String
    Dim s As String
    Select Case i
        Case 1
            Select Case f
                Case 1: s = "Administrator de condominiu"
                Case 2: s = "515303"
                Case 3: s = "Presedintele asociatiei de proprietari si comitetul executiv"
                Case 4: s = "Asigura administrarea curenta a condominiului, executarea hotararilor adunarii generale si ale comitetului executiv si gestiunea corecta a evidentelor asociatiei."
                Case 5
                    s = "Asigura executarea hotararilor adunarii generale si ale comitetului executiv|Intocmeste lunar lista de plata si repartizeaza cheltuielile pe proprietari|Tine evidenta incasarilor si platilor si pregateste registrele asociatiei|Urmareste incasarea cotelor de intretinere si transmite notificarile de restanta|Relationeaza cu furnizorii de utilitati si cu prestatorii de servicii, verifica facturile|Pregateste documentele pentru adunarile generale si raportul anual de activitate|Pastreaza arhiva asociatiei si respecta regulile privind protectia datelor personale"
                Case 6: s = "Studii medii sau superioare; cunostinte de contabilitate primara si de legislatia asociatiilor de proprietari; abilitati de comunicare; operare PC."
                Case 7: s = "Program de birou, deplasari in teren la blocurile asociatiei."
            End Select
        Case 2
            Select Case f
                Case 1: s = "Contabil"
                Case 2: s = ""
                Case 3: s = "Presedintele asociatiei de proprietari"
                Case 4: s = "Tine contabilitatea asociatiei si asigura corectitudinea si legalitatea evidentelor financiar-contabile."
                Case 5
                    s = "Tine evidenta contabila in conformitate cu legislatia in vigoare|Inregistreaza documentele justificative (facturi, chitante, extrase de cont)|Intocmeste situatiile financiare si balanta de verificare|Calculeaza salariile si obligatiile catre bugetul de stat, intocmeste si depune declaratiile aferente|Pastreaza si arhiveaza documentele contabile|Colaboreaza cu administratorul si cu cenzorul asociatiei"
                Case 6: s = "Studii economice medii sau superioare; experienta in contabilitate; cunoasterea legislatiei fiscale."
                Case 7: s = "Program de birou."
            End Select
        Case 3
            Select Case f
                Case 1: s = "Casier"
                Case 2: s = ""
                Case 3: s = "Administratorul si presedintele asociatiei de proprietari"
                Case 4: s = "Incaseaza si plateste in numerar, tine registrul de casa si raspunde de numerarul asociatiei."
                Case 5
                    s = "Incaseaza cotele de intretinere si elibereaza chitante|Efectueaza plati in numerar pe baza de dispozitii de plata|Tine registrul de casa si il reconciliaza cu documentele justificative|Depune si ridica numerarul de la banca, in limitele legale|Raspunde de gestionarea numerarului incredintat"
                Case 6: s = "Studii medii; probitate; atentie la detalii."
                Case 7: s = "Program de lucru la sediu, gestionare de valori."
            End Select
        Case 4
            Select Case f
                Case 1: s = "Ingrijitor cladiri"
                Case 2: s = "515301"
                Case 3: s = "Administratorul si presedintele asociatiei de proprietari"
                Case 4: s = "Mentine curatenia si ordinea in spatiile comune ale blocului."
                Case 5
                    s = "Curata si dezinfecteaza scarile, holurile, lifturile si celelalte spatii comune, conform programului stabilit|Colecteaza gunoiul menajer din spatiile comune si respecta regulile de colectare selectiva|Sesizeaza administratorul asupra defectiunilor constatate|Respecta normele de securitate si sanatate in munca si foloseste echipamentul de protectie|Pastreaza materialele si utilajele de curatenie incredintate"
                Case 6: s = "Studii generale; fara cerinte de experienta; stare de sanatate corespunzatoare."
                Case 7: s = "Munca fizica; program stabilit de administrator; contact cu substante de curatare."
            End Select
        Case 5
            Select Case f
                Case 1: s = "Muncitor intretinere (instalator / electrician)"
                Case 2: s = ""
                Case 3: s = "Administratorul asociatiei de proprietari"
                Case 4: s = "Executa lucrari curente de intretinere si reparatii la instalatiile si partile comune ale blocului."
                Case 5
                    s = "Executa reparatii curente la instalatiile sanitare, termice si electrice din spatiile comune|Verifica periodic starea instalatiilor si a echipamentelor comune|Intervine la sesizari si avarii, in limita competentelor si a autorizarilor detinute|Respecta normele de securitate si sanatate in munca si de PSI|Raporteaza administratorului lucrarile efectuate si materialele folosite"
                Case 6: s = "Calificare in domeniu, atestate/autorizari necesare lucrarilor executate; experienta."
                Case 7: s = "Munca fizica, lucru la inaltime si in spatii tehnice, risc de accidentare."
            End Select
        Case 6
            Select Case f
                Case 1: s = "Paznic / portar"
                Case 2: s = ""
                Case 3: s = "Administratorul si presedintele asociatiei de proprietari"
                Case 4: s = "Asigura paza si controlul accesului in imobil."
                Case 5
                    s = "Supravegheaza accesul persoanelor si al vehiculelor in imobil|Tine evidenta vizitatorilor, coletelor si evenimentelor deosebite|Anunta de urgenta administratorul si serviciile de urgenta in caz de incident|Verifica inchiderea usilor si a accesului in spatiile comune la sfarsitul programului|Respecta regulamentul de ordine interioara"
                Case 6: s = "Studii medii; atestat de paznic unde este cazul; stare de sanatate corespunzatoare."
                Case 7: s = "Program in ture sau de noapte, conform contractului."
            End Select
    End Select
    DefFn = s
End Function

Private Function FnRow(ByVal aid As Long, ByVal nm As String) As Long
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_FU)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(nm) Then
                FnRow = r
                Exit Function
            End If
        End If
    Next r
End Function

Private Sub EnsureFn(ByVal aid As Long)
    Dim ws As Worksheet, n As Long, r As Long, i As Long, f As Long
    If aid = 0 Then Exit Sub
    Set ws = DbWb.Worksheets(SH_FU)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then Exit Sub
    Next r
    For i = 1 To 6
        r = LastRow(ws) + 1
        ws.Cells(r, 1).Value = aid
        For f = 1 To 7
            ws.Cells(r, f + 1).Value = DefFn(i, f)
        Next f
    Next i
End Sub

' ---------------- angajati ----------------

Private Sub PeFnLoad(ByVal aid As Long, ByVal keep As String)
    Dim ws As Worksheet, n As Long, r As Long, old As Boolean
    old = busy
    busy = True
    Ctl("cboPeFn").Clear
    EnsureFn aid
    Set ws = DbWb.Worksheets(SH_FU)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then Ctl("cboPeFn").AddItem CellS(ws, r, 2)
    Next r
    SelCombo "cboPeFn", keep, True
    busy = old
End Sub

Private Sub PeClear()
    Dim old As Boolean
    old = busy
    busy = True
    curPe = 0
    SetT "txtPeNume", ""
    SetT "txtPePren", ""
    SetT "txtPeCnp", ""
    SetT "txtPeTel", ""
    SetT "txtPeAdr", ""
    SetT "txtPeAct", ""
    SetT "txtPeIban", ""
    SetT "txtPeDa", ""
    SetT "txtPeSal", ""
    SetT "txtPeDi", ""
    SetT "txtPeObs", ""
    Ctl("chkPeFb").Value = True
    Ctl("cboPeNorma").ListIndex = 0
    Ctl("cboPePi").ListIndex = 0
    Ctl("cboPeSt").ListIndex = 0
    If Ctl("cboPeFn").ListCount > 0 Then Ctl("cboPeFn").ListIndex = 0
    busy = old
End Sub

Private Sub RefreshPe()
    Dim aid As Long, ws As Worksheet, n As Long, r As Long, k As Long, d As Date, ds As String
    Dim old As Boolean
    aid = SelAsId()
    old = busy
    busy = True
    Ctl("lstPe").Clear
    peN = 0
    ReDim peRw(0 To 0)
    If aid = 0 Then
        Ctl("lblPeTitle").Caption = "Angajati - selecteaza mai intai asociatia (bara de sus)"
        busy = old
        Exit Sub
    End If
    Ctl("lblPeTitle").Caption = "Angajati - " & PAsNm(aid)
    PeFnLoad aid, ""
    Set ws = DbWb.Worksheets(SH_AN)
    n = LastRow(ws)
    ReDim peRw(0 To IIf(n > 1, n, 1))
    For r = 2 To n
        If CellS(ws, r, 2) = CStr(aid) Then
            Ctl("lstPe").AddItem PEmpNm(r)
            k = Ctl("lstPe").ListCount - 1
            Ctl("lstPe").List(k, 1) = CellS(ws, r, 10)
            ds = ""
            If CellDt(ws, r, 11, d) Then ds = FmtDt(d)
            Ctl("lstPe").List(k, 2) = ds
            Ctl("lstPe").List(k, 3) = Format$(CellD(ws, r, 12), "0.00")
            Ctl("lstPe").List(k, 4) = CellS(ws, r, 16)
            peRw(k) = r
            peN = peN + 1
        End If
    Next r
    busy = old
    PeClear
    PMsg "Pe", "", True
End Sub

Private Sub lstPe_Click()
    Dim i As Long, r As Long, ws As Worksheet, d As Date, old As Boolean, pi As String
    If busy Then Exit Sub
    i = Ctl("lstPe").ListIndex
    If i < 0 Then Exit Sub
    r = peRw(i)
    Set ws = DbWb.Worksheets(SH_AN)
    old = busy
    busy = True
    curPe = r
    SetT "txtPeNume", CellS(ws, r, 3)
    SetT "txtPePren", CellS(ws, r, 4)
    SetT "txtPeCnp", CellS(ws, r, 5)
    SetT "txtPeAdr", CellS(ws, r, 6)
    SetT "txtPeAct", CellS(ws, r, 7)
    SetT "txtPeTel", CellS(ws, r, 8)
    SetT "txtPeIban", CellS(ws, r, 9)
    SelCombo "cboPeFn", CellS(ws, r, 10), True
    SetT "txtPeDa", ""
    If CellDt(ws, r, 11, d) Then SetT "txtPeDa", FmtDt(d)
    SetT "txtPeSal", Format$(CellD(ws, r, 12), "0.00")
    SelCombo "cboPeNorma", CStr(CLng(CellD(ws, r, 13))), True
    pi = CStr(CLng(CellD(ws, r, 14)))
    If CLng(CellD(ws, r, 14)) >= 4 Then pi = "4+"
    SelCombo "cboPePi", pi, False
    Ctl("chkPeFb").Value = (CellS(ws, r, 15) <> "0")
    SelCombo "cboPeSt", CellS(ws, r, 16), False
    SetT "txtPeDi", ""
    If CellDt(ws, r, 17, d) Then SetT "txtPeDi", FmtDt(d)
    SetT "txtPeObs", CellS(ws, r, 18)
    busy = old
    PMsg "Pe", "", True
End Sub

Private Function PeCheck(ByVal exceptRow As Long) As Boolean
    Dim d As Date, x As Double, aid As Long, sm As Double, nrm As Double, ws As Worksheet, n As Long, r As Long
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pe", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Function
    End If
    If Gt("txtPeNume") = "" Or Gt("txtPePren") = "" Then
        PMsg "Pe", "Completeaza numele si prenumele.", False
        Exit Function
    End If
    If Gt("txtPeCnp") <> "" Then
        If Not CnpOk(Gt("txtPeCnp")) Then
            If MsgBox("CNP-ul pare invalid (cifra de control). Il salvezi oricum?", vbYesNo + vbQuestion, "CNP") = vbNo Then Exit Function
        End If
    End If
    If Ctl("cboPeFn").Text = "" Then
        PMsg "Pe", "Alege functia (o definesti in sectiunea Functii).", False
        Exit Function
    End If
    If Not ParseDt(Gt("txtPeDa"), d) Then
        PMsg "Pe", "Data angajarii nu este valida (zz.ll.aaaa).", False
        Exit Function
    End If
    If Not PParseNum(Gt("txtPeSal"), x) Then
        PMsg "Pe", "Salariul de baza nu este valid.", False
        Exit Function
    End If
    If x <= 0 Then
        PMsg "Pe", "Salariul de baza trebuie sa fie mai mare ca zero.", False
        Exit Function
    End If
    nrm = Val(Ctl("cboPeNorma").Text)
    If nrm <= 0 Then nrm = 8
    sm = PsPrmOne(aid, Date, 5) * nrm / 8
    If x + 0.005 < sm Then
        If MsgBox("Salariul de baza (" & Format$(x, "0.00") & " lei) este sub salariul minim brut proportional cu norma (" & Format$(sm, "0.00") & " lei). Il salvezi oricum?", vbYesNo + vbExclamation, "Salariu minim") = vbNo Then Exit Function
    End If
    If Ctl("cboPeSt").Text = "Incetat" Then
        If Not ParseDt(Gt("txtPeDi"), d) Then
            PMsg "Pe", "Pentru un angajat incetat completeaza data incetarii.", False
            Exit Function
        End If
    End If
    PeCheck = True
End Function

Private Sub PeWrite(ByVal r As Long)
    Dim ws As Worksheet, d As Date, pi As Long
    Set ws = DbWb.Worksheets(SH_AN)
    If r = 0 Then
        r = LastRow(ws) + 1
        ws.Cells(r, 1).Value = NewId(ws)
        ws.Cells(r, 2).Value = SelAsId()
    End If
    ws.Cells(r, 3).Value = Gt("txtPeNume")
    ws.Cells(r, 4).Value = Gt("txtPePren")
    ws.Cells(r, 5).NumberFormat = "@"
    ws.Cells(r, 5).Value = Gt("txtPeCnp")
    ws.Cells(r, 6).Value = Gt("txtPeAdr")
    ws.Cells(r, 7).NumberFormat = "@"
    ws.Cells(r, 7).Value = Gt("txtPeAct")
    ws.Cells(r, 8).NumberFormat = "@"
    ws.Cells(r, 8).Value = Gt("txtPeTel")
    ws.Cells(r, 9).NumberFormat = "@"
    ws.Cells(r, 9).Value = Gt("txtPeIban")
    ws.Cells(r, 10).Value = Ctl("cboPeFn").Text
    ParseDt Gt("txtPeDa"), d
    ws.Cells(r, 11).Value = d
    ws.Cells(r, 11).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 12).Value = ToD(Gt("txtPeSal"))
    ws.Cells(r, 13).Value = Val(Ctl("cboPeNorma").Text)
    pi = Val(Ctl("cboPePi").Text)
    ws.Cells(r, 14).Value = pi
    If Ctl("chkPeFb").Value Then
        ws.Cells(r, 15).Value = 1
    Else
        ws.Cells(r, 15).Value = 0
    End If
    ws.Cells(r, 16).Value = Ctl("cboPeSt").Text
    ws.Cells(r, 17).ClearContents
    If Ctl("cboPeSt").Text = "Incetat" Then
        If ParseDt(Gt("txtPeDi"), d) Then
            ws.Cells(r, 17).Value = d
            ws.Cells(r, 17).NumberFormat = "dd.mm.yyyy"
        End If
    End If
    ws.Cells(r, 18).Value = Gt("txtPeObs")
End Sub

Private Sub btnPeAdd_Click()
    If Not PeCheck(0) Then Exit Sub
    PeWrite 0
    RefreshPe
    PMsg "Pe", "Angajat adaugat.", True
End Sub

Private Sub btnPeUpd_Click()
    If curPe = 0 Then
        PMsg "Pe", "Selecteaza mai intai un angajat din lista.", False
        Exit Sub
    End If
    If Not PeCheck(curPe) Then Exit Sub
    PeWrite curPe
    RefreshPe
    PMsg "Pe", "Angajat modificat.", True
End Sub

Private Function PeUsed(ByVal eid As String) As Boolean
    Dim v As Variant, n As Long, r As Long
    n = LoadBlk(DbWb.Worksheets(SH_CO), v, 3)
    For r = 2 To n
        If VS(v, r, 3) = eid Then PeUsed = True
    Next r
    n = LoadBlk(DbWb.Worksheets(SH_PO), v, 3)
    For r = 2 To n
        If VS(v, r, 3) = eid Then PeUsed = True
    Next r
    n = LoadBlk(DbWb.Worksheets(SH_SP), v, 3)
    For r = 2 To n
        If VS(v, r, 3) = eid Then PeUsed = True
    Next r
End Function

Private Sub btnPeDel_Click()
    Dim eid As String
    If curPe = 0 Then
        PMsg "Pe", "Selecteaza mai intai un angajat din lista.", False
        Exit Sub
    End If
    eid = CellS(DbWb.Worksheets(SH_AN), curPe, 1)
    If PeUsed(eid) Then
        PMsg "Pe", "Angajatul are pontaj, stat sau contract inregistrat si nu poate fi sters. Marcheaza-l ca Incetat.", False
        Exit Sub
    End If
    If MsgBox("Stergi angajatul selectat?", vbYesNo + vbQuestion, "Stergere angajat") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_AN).Rows(curPe).Delete
    RefreshPe
    PMsg "Pe", "Angajat sters.", True
End Sub

' ---------------- functii / fisa postului ----------------

Private Sub PfLoad(ByVal r As Long)
    Dim ws As Worksheet, old As Boolean, s As String
    Set ws = DbWb.Worksheets(SH_FU)
    old = busy
    busy = True
    SetT "txtPfCor", CellS(ws, r, 3)
    SetT "txtPfSub", CellS(ws, r, 4)
    SetT "txtPfScop", CellS(ws, r, 5)
    s = Replace(CellS(ws, r, 6), "|", vbCrLf)
    SetT "txtPfAtr", s
    SetT "txtPfCer", CellS(ws, r, 7)
    SetT "txtPfCond", CellS(ws, r, 8)
    busy = old
End Sub

Private Sub PfClear()
    Dim old As Boolean
    old = busy
    busy = True
    SetT "txtPfCor", ""
    SetT "txtPfSub", ""
    SetT "txtPfScop", ""
    SetT "txtPfAtr", ""
    SetT "txtPfCer", ""
    SetT "txtPfCond", ""
    busy = old
End Sub

Private Sub RefreshPf()
    Dim aid As Long, ws As Worksheet, n As Long, r As Long, old As Boolean
    aid = SelAsId()
    old = busy
    busy = True
    Ctl("cboPfFn").Clear
    PfClear
    If aid = 0 Then
        Ctl("lblPfTitle").Caption = "Functii si fisa postului - selecteaza mai intai asociatia (bara de sus)"
        busy = old
        Exit Sub
    End If
    Ctl("lblPfTitle").Caption = "Functii si fisa postului - " & PAsNm(aid)
    EnsureFn aid
    Set ws = DbWb.Worksheets(SH_FU)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then Ctl("cboPfFn").AddItem CellS(ws, r, 2)
    Next r
    busy = old
    If Ctl("cboPfFn").ListCount > 0 Then
        busy = True
        Ctl("cboPfFn").ListIndex = 0
        busy = old
        r = FnRow(aid, Ctl("cboPfFn").Text)
        If r > 0 Then PfLoad r
    End If
    PMsg "Pf", "", True
End Sub

Private Sub cboPfFn_Change()
    Dim r As Long
    If busy Then Exit Sub
    r = FnRow(SelAsId(), Ctl("cboPfFn").Text)
    If r > 0 Then PfLoad r
End Sub

Private Sub btnPfSave_Click()
    Dim aid As Long, ws As Worksheet, r As Long, nm As String, s As String
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pf", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    nm = Trim$(Ctl("cboPfFn").Text)
    If nm = "" Then
        PMsg "Pf", "Scrie denumirea functiei.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FU)
    r = FnRow(aid, nm)
    If r = 0 Then
        r = LastRow(ws) + 1
        ws.Cells(r, 1).Value = aid
    End If
    ws.Cells(r, 2).Value = nm
    ws.Cells(r, 3).NumberFormat = "@"
    ws.Cells(r, 3).Value = Gt("txtPfCor")
    ws.Cells(r, 4).Value = Gt("txtPfSub")
    ws.Cells(r, 5).Value = Gt("txtPfScop")
    s = Ctl("txtPfAtr").Text
    s = Replace(s, vbCrLf, "|")
    s = Replace(s, vbLf, "|")
    s = Replace(s, vbCr, "|")
    Do While InStr(s, "||") > 0
        s = Replace(s, "||", "|")
    Loop
    If Left$(s, 1) = "|" Then s = Mid$(s, 2)
    If Right$(s, 1) = "|" Then s = Left$(s, Len(s) - 1)
    ws.Cells(r, 6).Value = s
    ws.Cells(r, 7).Value = Ctl("txtPfCer").Text
    ws.Cells(r, 8).Value = Gt("txtPfCond")
    RefreshPf
    SelCombo "cboPfFn", nm, False
    PMsg "Pf", "Functia a fost salvata.", True
End Sub

Private Sub btnPfDel_Click()
    Dim aid As Long, r As Long, ws As Worksheet, an As Worksheet, n As Long, i As Long
    aid = SelAsId()
    r = FnRow(aid, Ctl("cboPfFn").Text)
    If r = 0 Then
        PMsg "Pf", "Alege o functie existenta.", False
        Exit Sub
    End If
    Set an = DbWb.Worksheets(SH_AN)
    n = LastRow(an)
    For i = 2 To n
        If CellS(an, i, 2) = CStr(aid) Then
            If Norm(CellS(an, i, 10)) = Norm(Ctl("cboPfFn").Text) Then
                PMsg "Pf", "Functia este folosita de un angajat si nu poate fi stearsa.", False
                Exit Sub
            End If
        End If
    Next i
    If MsgBox("Stergi functia selectata?", vbYesNo + vbQuestion, "Stergere functie") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_FU).Rows(r).Delete
    RefreshPf
    PMsg "Pf", "Functia a fost stearsa.", True
End Sub

Private Sub btnPfDef_Click()
    Dim i As Long, nm As String, old As Boolean, f As Long
    nm = Norm(Ctl("cboPfFn").Text)
    For i = 1 To 6
        If Norm(DefFn(i, 1)) = nm Then
            old = busy
            busy = True
            SetT "txtPfCor", DefFn(i, 2)
            SetT "txtPfSub", DefFn(i, 3)
            SetT "txtPfScop", DefFn(i, 4)
            SetT "txtPfAtr", Replace(DefFn(i, 5), "|", vbCrLf)
            SetT "txtPfCer", DefFn(i, 6)
            SetT "txtPfCond", DefFn(i, 7)
            busy = old
            PMsg "Pf", "S-a reincarcat modelul implicit. Apasa Salveaza functia ca sa il pastrezi.", True
            Exit Sub
        End If
    Next i
    PMsg "Pf", "Pentru aceasta functie nu exista un model implicit.", False
End Sub

Private Sub btnPfDoc_Click()
    Dim aid As Long, r As Long
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pf", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    r = FnRow(aid, Ctl("cboPfFn").Text)
    If r = 0 Then
        PMsg "Pf", "Salveaza mai intai functia.", False
        Exit Sub
    End If
    DocFisaPost aid, r, 0, "", ""
    PMsg "Pf", "Fisa postului (model) este in foaia TIPAR_FISAPOST.", True
End Sub

' ---------------- pontaj ----------------

Private Sub PFillLuni(ByVal nm As String)
    Dim old As Boolean, i As Long, b As Date, keep As String
    old = busy
    busy = True
    keep = Ctl(nm).Text
    Ctl(nm).Clear
    b = DateSerial(Year(Date), Month(Date), 1)
    For i = -24 To 3
        Ctl(nm).AddItem Format$(DateAdd("m", i, b), "mm.yyyy")
    Next i
    If keep = "" Then keep = Format$(b, "mm.yyyy")
    SelCombo nm, keep, True
    busy = old
End Sub

Private Function PLuna(ByVal nm As String, ByRef d As Date) As Boolean
    PLuna = ParseMon(Ctl(nm).Text, d)
End Function

Private Function EmpInMonth(ByVal r As Long, ByVal d1 As Date, ByVal d2 As Date) As Boolean
    Dim ws As Worksheet, h As Date, e As Date
    Set ws = DbWb.Worksheets(SH_AN)
    If Not CellDt(ws, r, 11, h) Then Exit Function
    If h > d2 Then Exit Function
    If CellS(ws, r, 16) = "Incetat" Then
        If CellDt(ws, r, 17, e) Then
            If e < d1 Then Exit Function
        End If
    End If
    EmpInMonth = True
End Function

Private Function PoRowOf(ByVal aid As Long, ByVal d As Date, ByVal eid As String) As Long
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, x As Date
    Set ws = DbWb.Worksheets(SH_PO)
    n = LoadBlk(ws, v, 3)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VS(v, r, 3) = eid Then
                If VDt(v, r, 2, x) Then
                    If Year(x) = Year(d) And Month(x) = Month(d) Then
                        PoRowOf = r
                        Exit Function
                    End If
                End If
            End If
        End If
    Next r
End Function

Private Function DayCode(ByVal dd As Date, ByVal hol As Collection, ByVal hire As Date, ByVal hasEnd As Boolean, ByVal endD As Date) As String
    If dd < hire Then
        DayCode = "-"
        Exit Function
    End If
    If hasEnd Then
        If dd > endD Then
            DayCode = "-"
            Exit Function
        End If
    End If
    If Weekday(dd, vbMonday) >= 6 Then
        DayCode = "L"
        Exit Function
    End If
    If IsHolD(hol, dd) Then
        DayCode = "S"
        Exit Function
    End If
    DayCode = "P"
End Function

Private Sub PoCnt(ByVal ws As Worksheet, ByVal r As Long, ByVal d1 As Date, ByVal hol As Collection, _
                  ByRef zp As Long, ByRef zn As Long, ByRef cP As Long, ByRef cCO As Long, _
                  ByRef cCM As Long, ByRef cN As Long, ByRef cF As Long)
    Dim v As Variant, k As Long, nd As Long, dd As Date, cd As String
    v = ws.Range(ws.Cells(r, 4), ws.Cells(r, 34)).Value
    nd = Day(DateSerial(Year(d1), Month(d1) + 1, 0))
    zp = 0
    zn = 0
    cP = 0
    cCO = 0
    cCM = 0
    cN = 0
    cF = 0
    For k = 1 To nd
        dd = DateSerial(Year(d1), Month(d1), k)
        cd = ""
        If Not IsError(v(1, k)) Then
            If Not IsEmpty(v(1, k)) Then cd = UCase$(Trim$(CStr(v(1, k))))
        End If
        Select Case cd
            Case "P": cP = cP + 1
            Case "CO": cCO = cCO + 1
            Case "CM": cCM = cCM + 1
            Case "N": cN = cN + 1
            Case "CFS": cF = cF + 1
        End Select
        If IsWorkD(hol, dd) Then
            zn = zn + 1
            If cd = "P" Or cd = "CO" Then zp = zp + 1
        End If
    Next k
End Sub

Private Sub RefreshPo()
    Dim aid As Long, d As Date, ws As Worksheet, we As Worksheet, v As Variant, n As Long, r As Long, k As Long
    Dim hol As Collection, zp As Long, zn As Long, cP As Long, cCO As Long, cCM As Long, cN As Long, cF As Long
    Dim x As Date, er As Long, old As Boolean
    aid = SelAsId()
    old = busy
    busy = True
    If Ctl("cboPoLuna").ListCount = 0 Then PFillLuni "cboPoLuna"
    Ctl("lstPo").Clear
    poN = 0
    curPo = 0
    ReDim poRw(0 To 0)
    Ctl("lblPoEmp").Caption = "-"
    If aid = 0 Then
        Ctl("lblPoTitle").Caption = "Pontaj - selecteaza mai intai asociatia (bara de sus)"
        busy = old
        Exit Sub
    End If
    Ctl("lblPoTitle").Caption = "Pontaj (foaie colectiva de prezenta) - " & PAsNm(aid)
    If Not PLuna("cboPoLuna", d) Then
        busy = old
        Exit Sub
    End If
    Set hol = HolSet(Year(d))
    Set ws = DbWb.Worksheets(SH_PO)
    n = LoadBlk(ws, v, 3)
    ReDim poRw(0 To IIf(n > 1, n, 1))
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    er = PEmpRow(CLng(VD(v, r, 3)))
                    If er > 0 Then
                        PoCnt ws, r, d, hol, zp, zn, cP, cCO, cCM, cN, cF
                        Ctl("lstPo").AddItem PEmpNm(er)
                        k = Ctl("lstPo").ListCount - 1
                        Ctl("lstPo").List(k, 1) = CStr(cP)
                        Ctl("lstPo").List(k, 2) = CStr(cCO)
                        Ctl("lstPo").List(k, 3) = CStr(cCM)
                        Ctl("lstPo").List(k, 4) = CStr(cN)
                        Ctl("lstPo").List(k, 5) = CStr(cF)
                        Ctl("lstPo").List(k, 6) = CStr(zp) & " / " & CStr(zn)
                        poRw(k) = r
                        poN = poN + 1
                    End If
                End If
            End If
        End If
    Next r
    busy = old
    PMsg "Po", "Zile lucratoare in luna: " & CStr(WorkDaysIn(d)) & ". " & CStr(poN) & " angajati in pontaj.", True
End Sub

Private Sub cboPoLuna_Change()
    If busy Then Exit Sub
    RefreshPo
End Sub

Private Sub lstPo_Click()
    Dim i As Long, r As Long, d As Date, er As Long, ws As Worksheet, old As Boolean
    If busy Then Exit Sub
    i = Ctl("lstPo").ListIndex
    If i < 0 Then Exit Sub
    r = poRw(i)
    curPo = r
    If Not PLuna("cboPoLuna", d) Then Exit Sub
    Set ws = DbWb.Worksheets(SH_PO)
    er = PEmpRow(CLng(CellD(ws, r, 3)))
    If er > 0 Then Ctl("lblPoEmp").Caption = PEmpNm(er)
    old = busy
    busy = True
    SetT "txtPoDe", "1"
    SetT "txtPoPana", CStr(Day(DateSerial(Year(d), Month(d) + 1, 0)))
    busy = old
End Sub

Private Sub btnPoGen_Click()
    Dim aid As Long, d As Date, d2 As Date, we As Worksheet, wp As Worksheet, n As Long, r As Long, k As Long
    Dim hol As Collection, h As Date, e As Date, hasE As Boolean, nr As Long, nadd As Long, nex As Long
    Dim eid As String, nd As Long, dd As Date
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Po", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPoLuna", d) Then
        PMsg "Po", "Alege luna.", False
        Exit Sub
    End If
    d2 = DateSerial(Year(d), Month(d) + 1, 0)
    nd = Day(d2)
    Set hol = HolSet(Year(d))
    Set we = DbWb.Worksheets(SH_AN)
    Set wp = DbWb.Worksheets(SH_PO)
    n = LastRow(we)
    For r = 2 To n
        If CellS(we, r, 2) = CStr(aid) Then
            If EmpInMonth(r, d, d2) Then
                eid = CellS(we, r, 1)
                If PoRowOf(aid, d, eid) > 0 Then
                    nex = nex + 1
                Else
                    CellDt we, r, 11, h
                    hasE = False
                    If CellS(we, r, 16) = "Incetat" Then hasE = CellDt(we, r, 17, e)
                    nr = LastRow(wp) + 1
                    wp.Cells(nr, 1).Value = aid
                    wp.Cells(nr, 2).Value = DateSerial(Year(d), Month(d), 1)
                    wp.Cells(nr, 2).NumberFormat = "mm.yyyy"
                    wp.Cells(nr, 3).Value = CLng(eid)
                    For k = 1 To 31
                        If k <= nd Then
                            dd = DateSerial(Year(d), Month(d), k)
                            wp.Cells(nr, 3 + k).Value = DayCode(dd, hol, h, hasE, e)
                        End If
                    Next k
                    nadd = nadd + 1
                End If
            End If
        End If
    Next r
    RefreshPo
    If nadd + nex = 0 Then
        PMsg "Po", "Nu exista angajati activi in luna aleasa (adauga-i in sectiunea Angajati).", False
    Else
        PMsg "Po", "Pontaj generat pentru " & CStr(nadd) & " angajati (" & CStr(nex) & " existau deja). Zilele de weekend si sarbatorile legale sunt completate automat.", True
    End If
End Sub

Private Sub btnPoAp_Click()
    Dim d As Date, ws As Worksheet, a As Long, b As Long, k As Long, nd As Long, dd As Date, cod As String, hol As Collection
    Dim nap As Long, cur As String, p As Long
    If curPo = 0 Then
        PMsg "Po", "Alege un angajat din lista.", False
        Exit Sub
    End If
    If Not PLuna("cboPoLuna", d) Then Exit Sub
    nd = Day(DateSerial(Year(d), Month(d) + 1, 0))
    If Not IsInt(Gt("txtPoDe")) Or Not IsInt(Gt("txtPoPana")) Then
        PMsg "Po", "Completeaza zilele (numere de la 1 la " & CStr(nd) & ").", False
        Exit Sub
    End If
    a = CLng(Gt("txtPoDe"))
    b = CLng(Gt("txtPoPana"))
    If a < 1 Or b > nd Or a > b Then
        PMsg "Po", "Interval de zile invalid (1 - " & CStr(nd) & ").", False
        Exit Sub
    End If
    cod = Ctl("cboPoCod").Text
    p = InStr(cod, " ")
    If p > 0 Then cod = Left$(cod, p - 1)
    Set hol = HolSet(Year(d))
    Set ws = DbWb.Worksheets(SH_PO)
    For k = a To b
        dd = DateSerial(Year(d), Month(d), k)
        If IsWorkD(hol, dd) Then
            cur = UCase$(Trim$(CellS(ws, curPo, 3 + k)))
            If cur <> "-" Then
                ws.Cells(curPo, 3 + k).Value = cod
                nap = nap + 1
            End If
        End If
    Next k
    RefreshPo
    PMsg "Po", "Codul " & cod & " a fost aplicat pe " & CStr(nap) & " zile lucratoare.", True
End Sub

Private Sub btnPoTip_Click()
    Dim aid As Long, d As Date
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Po", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPoLuna", d) Then
        PMsg "Po", "Alege luna.", False
        Exit Sub
    End If
    If poN = 0 Then
        PMsg "Po", "Genereaza mai intai pontajul lunii.", False
        Exit Sub
    End If
    DocPontaj aid, d
    PMsg "Po", "Foaia de pontaj este in foaia TIPAR_PONTAJ (A4 tip vedere).", True
End Sub

' ---------------- parametri salarii ----------------

Private Function PsDef(ByVal d As Date, ByVal k As Long) As Double
    Dim y As Long, m As Long, mn As Double, sc As Double, pl As Double
    y = Year(d)
    m = Month(d)
    If y = 2026 And m >= 7 Then
        mn = 4325
        sc = 200
        pl = 4600
    ElseIf y = 2026 Then
        mn = 4050
        sc = 300
        pl = 4300
    ElseIf y < 2026 Then
        mn = 4050
    Else
        mn = 4325
    End If
    Select Case k
        Case 5: PsDef = mn
        Case 6: PsDef = sc
        Case 7: PsDef = pl
    End Select
End Function

Private Function PsPrmOne(ByVal aid As Long, ByVal d As Date, ByVal k As Long) As Double
    Dim c As Collection, key As String, def As Double, s As String, ym As String
    Set c = SetAll(aid)
    ym = Format$(d, "yyyymm")
    Select Case k
        Case 1
            key = "sal_cas"
            def = 25
        Case 2
            key = "sal_cass"
            def = 10
        Case 3
            key = "sal_imp"
            def = 10
        Case 4
            key = "sal_cam"
            def = 2.25
        Case 5
            key = "sal_min_" & ym
            def = PsDef(d, 5)
        Case 6
            key = "sal_scut_" & ym
            def = PsDef(d, 6)
        Case Else
            key = "sal_plaf_" & ym
            def = PsDef(d, 7)
    End Select
    s = SetFrom(c, key, "")
    If s <> "" Then
        If IsNum(s) Then def = ToD(s)
    End If
    PsPrmOne = def
End Function

Private Sub PsPrmShow(ByVal aid As Long, ByVal d As Date)
    Dim old As Boolean
    old = busy
    busy = True
    SetT "txtPsCas", CStr(PsPrmOne(aid, d, 1))
    SetT "txtPsCass", CStr(PsPrmOne(aid, d, 2))
    SetT "txtPsImp", CStr(PsPrmOne(aid, d, 3))
    SetT "txtPsCam", CStr(PsPrmOne(aid, d, 4))
    SetT "txtPsMin", CStr(PsPrmOne(aid, d, 5))
    SetT "txtPsScut", CStr(PsPrmOne(aid, d, 6))
    SetT "txtPsPlaf", CStr(PsPrmOne(aid, d, 7))
    busy = old
End Sub

Private Function PsNumStr(ByVal x As Double) As String
    PsNumStr = Replace(CStr(x), ",", ".")
End Function

Private Sub btnPsPrm_Click()
    Dim aid As Long, d As Date, nm As Variant, a As Variant, x As Double, i As Long, ym As String
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Ps", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPsLuna", d) Then Exit Sub
    nm = Array("txtPsCas", "txtPsCass", "txtPsImp", "txtPsCam", "txtPsMin", "txtPsScut", "txtPsPlaf")
    For i = 0 To 6
        If Not PParseNum(Gt(CStr(nm(i))), x) Then
            PMsg "Ps", "Valoare invalida in parametri.", False
            Exit Sub
        End If
    Next i
    ym = Format$(d, "yyyymm")
    SetPut aid, "sal_cas", PsNumStr(ToD(Gt("txtPsCas")))
    SetPut aid, "sal_cass", PsNumStr(ToD(Gt("txtPsCass")))
    SetPut aid, "sal_imp", PsNumStr(ToD(Gt("txtPsImp")))
    SetPut aid, "sal_cam", PsNumStr(ToD(Gt("txtPsCam")))
    SetPut aid, "sal_min_" & ym, PsNumStr(ToD(Gt("txtPsMin")))
    SetPut aid, "sal_scut_" & ym, PsNumStr(ToD(Gt("txtPsScut")))
    SetPut aid, "sal_plaf_" & ym, PsNumStr(ToD(Gt("txtPsPlaf")))
    PMsg "Ps", "Parametrii au fost salvati. Recalculeaza statul pentru ca ei sa se aplice.", True
End Sub

Private Sub btnPsDef_Click()
    Dim aid As Long, d As Date, ws As Worksheet, n As Long, r As Long, k As String, ym As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not PLuna("cboPsLuna", d) Then Exit Sub
    ym = Format$(d, "yyyymm")
    Set ws = DbWb.Worksheets(SH_SE)
    n = LastRow(ws)
    For r = n To 2 Step -1
        If CellS(ws, r, 1) = CStr(aid) Then
            k = CellS(ws, r, 2)
            If k = "sal_cas" Or k = "sal_cass" Or k = "sal_imp" Or k = "sal_cam" Or k = "sal_min_" & ym Or k = "sal_scut_" & ym Or k = "sal_plaf_" & ym Then ws.Rows(r).Delete
        End If
    Next r
    PsPrmShow aid, d
    PMsg "Ps", "S-au reluat valorile implicite pentru luna aleasa.", True
End Sub

' ---------------- stat de plata ----------------

Private Sub PsCalcEmp(ByVal aid As Long, ByVal d As Date, ByVal sal As Double, ByVal norma As Double, _
                      ByVal fb As Boolean, ByVal pi As Long, ByVal zn As Long, ByVal zp As Long, ByRef o() As Double)
    Dim cas As Double, cass As Double, impz As Double, cam As Double, mn As Double, sc As Double, pl As Double
    Dim brut As Double, scut As Double, baza As Double, ded As Double, bi As Double, pct As Double, st As Long, bs As Double
    cas = PsPrmOne(aid, d, 1) / 100
    cass = PsPrmOne(aid, d, 2) / 100
    impz = PsPrmOne(aid, d, 3) / 100
    cam = PsPrmOne(aid, d, 4) / 100
    mn = PsPrmOne(aid, d, 5)
    sc = PsPrmOne(aid, d, 6)
    pl = PsPrmOne(aid, d, 7)
    If norma <= 0 Then norma = 8
    ReDim o(1 To 11)
    If zn > 0 Then brut = RoundH(sal * zp / zn)
    If brut > RoundH(sal) Then brut = RoundH(sal)
    If fb And zp > 0 And zn > 0 And sc > 0 And pl > 0 Then
        If Abs(sal - mn * norma / 8) < 0.5 Then
            If sal <= pl Then
                scut = RoundH(sc * norma / 8 * zp / zn)
                If scut > brut Then scut = brut
            End If
        End If
    End If
    baza = brut - scut
    o(1) = brut
    o(2) = scut
    o(3) = baza
    o(4) = RoundH(baza * cas)
    o(5) = RoundH(baza * cass)
    ded = 0
    If fb And brut > 0 Then
        Select Case pi
            Case 0: pct = 0.2
            Case 1: pct = 0.25
            Case 2: pct = 0.3
            Case 3: pct = 0.35
            Case Else: pct = 0.45
        End Select
        bs = pct * mn
        If brut <= mn Then
            ded = bs
        ElseIf brut <= mn + 2000 Then
            st = Int((brut - mn) / 50)
            ded = bs * (1 - st / 40)
        End If
        ded = RoundH(ded)
    End If
    o(6) = ded
    bi = baza - o(4) - o(5) - ded
    If bi < 0 Then bi = 0
    o(7) = bi
    o(8) = RoundH(bi * impz)
    o(9) = brut - o(4) - o(5) - o(8)
    o(10) = RoundH(baza * cam)
    o(11) = brut + o(10)
End Sub

Private Sub RefreshPs()
    Dim aid As Long, d As Date, ws As Worksheet, v As Variant, n As Long, r As Long, k As Long, x As Date, old As Boolean
    Dim tb As Double, tc As Double, tcs As Double, ti As Double, tn As Double, tm As Double, cnt As Long
    aid = SelAsId()
    old = busy
    busy = True
    If Ctl("cboPsLuna").ListCount = 0 Then PFillLuni "cboPsLuna"
    Ctl("lstPs").Clear
    Ctl("lblPsTot").Caption = ""
    If aid = 0 Then
        Ctl("lblPsTitle").Caption = "Stat de plata - selecteaza mai intai asociatia (bara de sus)"
        busy = old
        Exit Sub
    End If
    Ctl("lblPsTitle").Caption = "Stat de plata - " & PAsNm(aid)
    If Not PLuna("cboPsLuna", d) Then
        busy = old
        Exit Sub
    End If
    PsPrmShow aid, d
    Set ws = DbWb.Worksheets(SH_SP)
    n = LoadBlk(ws, v, 20)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    Ctl("lstPs").AddItem VS(v, r, 4)
                    k = Ctl("lstPs").ListCount - 1
                    Ctl("lstPs").List(k, 1) = Format$(VD(v, r, 9), "0")
                    Ctl("lstPs").List(k, 2) = Format$(VD(v, r, 12), "0")
                    Ctl("lstPs").List(k, 3) = Format$(VD(v, r, 13), "0")
                    Ctl("lstPs").List(k, 4) = Format$(VD(v, r, 16), "0")
                    Ctl("lstPs").List(k, 5) = Format$(VD(v, r, 17), "0")
                    Ctl("lstPs").List(k, 6) = Format$(VD(v, r, 18), "0")
                    tb = tb + VD(v, r, 9)
                    tc = tc + VD(v, r, 12)
                    tcs = tcs + VD(v, r, 13)
                    ti = ti + VD(v, r, 16)
                    tn = tn + VD(v, r, 17)
                    tm = tm + VD(v, r, 18)
                    cnt = cnt + 1
                End If
            End If
        End If
    Next r
    busy = old
    If cnt = 0 Then
        Ctl("lblPsTot").Caption = "Statul lunii " & Format$(d, "mm.yyyy") & " nu a fost calculat inca."
    Else
        Ctl("lblPsTot").Caption = "TOTAL (" & CStr(cnt) & " angajati): brut " & Format$(tb, "0") & " lei | net " & Format$(tn, "0") & " lei" & vbCr & _
            "De virat (D112): CAS " & Format$(tc, "0") & " + CASS " & Format$(tcs, "0") & " + impozit " & Format$(ti, "0") & " + CAM " & Format$(tm, "0") & " = " & Format$(tc + tcs + ti + tm, "0") & " lei"
    End If
End Sub

Private Sub cboPsLuna_Change()
    If busy Then Exit Sub
    RefreshPs
End Sub

Private Sub PsToFactura(ByVal aid As Long, ByVal d As Date)
    Dim wsp As Worksheet, wf As Worksheet, v As Variant, n As Long, r As Long, tot As Double, dd As Date, rr As Long
    Dim key As String, fid As Long
    Set wsp = DbWb.Worksheets(SH_SP)
    n = LoadBlk(wsp, v, 20)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then tot = tot + VD(v, r, 9) + VD(v, r, 18)
            End If
        End If
    Next r
    key = "STAT-" & Format$(d, "yyyymm")
    Set wf = DbWb.Worksheets(SH_FA)
    For r = 2 To LastRow(wf)
        If CellS(wf, r, 2) = CStr(aid) And CellS(wf, r, 5) = key Then rr = r
    Next r
    If rr = 0 Then
        If tot <= 0 Then Exit Sub
        rr = LastRow(wf) + 1
        wf.Cells(rr, 1).Value = NewId(wf)
    ElseIf Abs(CellD(wf, rr, 9) - tot) > 0.005 Then
        wf.Cells(rr, 12).ClearContents
    End If
    fid = FzIdOf("Personal asociatie - salarii", True)
    wf.Cells(rr, 2).Value = aid
    wf.Cells(rr, 3).NumberFormat = "mm.yyyy"
    wf.Cells(rr, 3).Value = DateSerial(Year(d), Month(d), 1)
    If fid > 0 Then wf.Cells(rr, 4).Value = fid
    wf.Cells(rr, 5).NumberFormat = "@"
    wf.Cells(rr, 5).Value = key
    wf.Cells(rr, 6).NumberFormat = "dd.mm.yyyy"
    wf.Cells(rr, 6).Value = DateSerial(Year(d), Month(d) + 1, 0)
    wf.Cells(rr, 8).Value = "Salarii si contributii"
    wf.Cells(rr, 9).NumberFormat = "0.00"
    wf.Cells(rr, 9).Value = tot
    wf.Cells(rr, 11).Value = "Generat automat din statul de plata (brut + CAM)"
End Sub

Private Sub btnPsCalc_Click()
    Dim aid As Long, d As Date, d2 As Date, we As Worksheet, wp As Worksheet, wsp As Worksheet, n As Long, r As Long, nr As Long
    Dim hol As Collection, pr As Long, zp As Long, zn As Long, cP As Long, cCO As Long, cCM As Long, cN As Long, cF As Long
    Dim o() As Double, sal As Double, fb As Boolean, ok As Long, miss As String, nrm As Double, pi As Long
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Ps", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPsLuna", d) Then
        PMsg "Ps", "Alege luna.", False
        Exit Sub
    End If
    d2 = DateSerial(Year(d), Month(d) + 1, 0)
    Set hol = HolSet(Year(d))
    Set we = DbWb.Worksheets(SH_AN)
    Set wp = DbWb.Worksheets(SH_PO)
    Set wsp = DbWb.Worksheets(SH_SP)
    FastOn
    On Error GoTo eh
    n = LastRow(wsp)
    For r = n To 2 Step -1
        If CellS(wsp, r, 1) = CStr(aid) Then
            If CellDt(wsp, r, 2, d2) Then
                If Year(d2) = Year(d) And Month(d2) = Month(d) Then wsp.Rows(r).Delete
            End If
        End If
    Next r
    d2 = DateSerial(Year(d), Month(d) + 1, 0)
    n = LastRow(we)
    For r = 2 To n
        If CellS(we, r, 2) = CStr(aid) Then
            If EmpInMonth(r, d, d2) Then
                pr = PoRowOf(aid, d, CellS(we, r, 1))
                If pr = 0 Then
                    miss = miss & PEmpNm(r) & "; "
                Else
                    PoCnt wp, pr, d, hol, zp, zn, cP, cCO, cCM, cN, cF
                    sal = CellD(we, r, 12)
                    nrm = CellD(we, r, 13)
                    fb = (CellS(we, r, 15) <> "0")
                    pi = CLng(CellD(we, r, 14))
                    PsCalcEmp aid, d, sal, nrm, fb, pi, zn, zp, o
                    nr = LastRow(wsp) + 1
                    wsp.Cells(nr, 1).Value = aid
                    wsp.Cells(nr, 2).Value = DateSerial(Year(d), Month(d), 1)
                    wsp.Cells(nr, 2).NumberFormat = "mm.yyyy"
                    wsp.Cells(nr, 3).Value = CLng(CellD(we, r, 1))
                    wsp.Cells(nr, 4).Value = PEmpNm(r)
                    wsp.Cells(nr, 5).Value = CellS(we, r, 10)
                    wsp.Cells(nr, 6).Value = sal
                    wsp.Cells(nr, 7).Value = zn
                    wsp.Cells(nr, 8).Value = zp
                    wsp.Cells(nr, 9).Value = o(1)
                    wsp.Cells(nr, 10).Value = o(2)
                    wsp.Cells(nr, 11).Value = o(3)
                    wsp.Cells(nr, 12).Value = o(4)
                    wsp.Cells(nr, 13).Value = o(5)
                    wsp.Cells(nr, 14).Value = o(6)
                    wsp.Cells(nr, 15).Value = o(7)
                    wsp.Cells(nr, 16).Value = o(8)
                    wsp.Cells(nr, 17).Value = o(9)
                    wsp.Cells(nr, 18).Value = o(10)
                    wsp.Cells(nr, 19).Value = o(11)
                    wsp.Cells(nr, 20).Value = pi
                    ok = ok + 1
                End If
            End If
        End If
    Next r
    If ok > 0 Then PsToFactura aid, d
    FastOff
    RefreshPs
    If ok = 0 Then
        If miss <> "" Then
            PMsg "Ps", "Genereaza mai intai pontajul lunii (sectiunea Pontaj).", False
        Else
            PMsg "Ps", "Nu exista angajati activi in luna aleasa.", False
        End If
    ElseIf miss <> "" Then
        PMsg "Ps", "Stat calculat pentru " & CStr(ok) & " angajati. Fara pontaj (omisi): " & miss, False
    Else
        PMsg "Ps", "Statul a fost calculat si salvat pentru " & CStr(ok) & " angajati.", True
    End If
    Exit Sub
eh:
    FastReset
    PMsg "Ps", "Eroare la calcul: " & Err.Description, False
End Sub

Private Sub btnPsTip_Click()
    Dim aid As Long, d As Date
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Ps", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPsLuna", d) Then Exit Sub
    If Ctl("lstPs").ListCount = 0 Then
        PMsg "Ps", "Calculeaza mai intai statul lunii.", False
        Exit Sub
    End If
    DocStat aid, d
    PMsg "Ps", "Statul de plata este in foaia TIPAR_STAT (A4 tip vedere).", True
End Sub

Private Sub btnPsFl_Click()
    Dim aid As Long, d As Date
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Ps", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPsLuna", d) Then Exit Sub
    If Ctl("lstPs").ListCount = 0 Then
        PMsg "Ps", "Calculeaza mai intai statul lunii.", False
        Exit Sub
    End If
    DocFluturasi aid, d
    PMsg "Ps", "Fluturasii sunt in foaia TIPAR_FLUTURAS (unul pe pagina).", True
End Sub

' ---------------- documente (foi de tiparit) ----------------

Private Function PTipar(ByVal nm As String) As Worksheet
    Dim wt As Worksheet
    If SheetExists(nm) Then
        Set wt = DbWb.Worksheets(nm)
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = nm
    End If
    On Error Resume Next
    wt.ResetAllPageBreaks
    wt.Cells.UnMerge
    On Error GoTo 0
    wt.Cells.Clear
    wt.Rows.RowHeight = 15
    Set PTipar = wt
End Function

Private Sub PSetup(ByVal wt As Worksheet, ByVal land As Boolean, ByVal fit As Boolean)
    On Error Resume Next
    With wt.PageSetup
        .PaperSize = 9
        If land Then
            .Orientation = 2
        Else
            .Orientation = 1
        End If
        .LeftMargin = Application.CentimetersToPoints(1.5)
        .RightMargin = Application.CentimetersToPoints(1.5)
        .TopMargin = Application.CentimetersToPoints(1.5)
        .BottomMargin = Application.CentimetersToPoints(1.5)
        If fit Then
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
        Else
            .Zoom = 100
        End If
    End With
    On Error GoTo 0
End Sub

Private Sub PDocCols(ByVal wt As Worksheet)
    wt.Columns(1).ColumnWidth = 16
    wt.Columns(2).ColumnWidth = 14
    wt.Columns(3).ColumnWidth = 14
    wt.Columns(4).ColumnWidth = 14
    wt.Columns(5).ColumnWidth = 14
    wt.Columns(6).ColumnWidth = 14
End Sub

Private Sub PLine(ByVal wt As Worksheet, ByRef r As Long, ByVal t As String, ByVal b As Boolean, ByVal sz As Single)
    Dim rg As Range, n As Long, cpl As Long
    Set rg = wt.Range(wt.Cells(r, 1), wt.Cells(r, 6))
    rg.Merge
    rg.NumberFormat = "@"
    wt.Cells(r, 1).Value = t
    rg.WrapText = True
    rg.VerticalAlignment = -4160
    rg.HorizontalAlignment = -4131
    rg.Font.Bold = b
    rg.Font.Size = sz
    cpl = CLng(78 * 10 / sz)
    n = 1
    If Len(t) > 0 Then n = Int((Len(t) - 1) / cpl) + 1
    wt.Rows(r).RowHeight = n * (sz * 1.35) + 3
    r = r + 1
End Sub

Private Sub PSign(ByVal wt As Worksheet, ByRef r As Long, ByVal a As String, ByVal b As String)
    Dim n As Long, n2 As Long, i As Long
    wt.Range(wt.Cells(r, 1), wt.Cells(r, 3)).Merge
    wt.Range(wt.Cells(r, 4), wt.Cells(r, 6)).Merge
    wt.Cells(r, 1).NumberFormat = "@"
    wt.Cells(r, 4).NumberFormat = "@"
    wt.Cells(r, 1).Value = a
    wt.Cells(r, 4).Value = b
    wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).WrapText = True
    wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).VerticalAlignment = -4160
    wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Font.Size = 10
    n = UBound(Split(a, vbLf)) + 1
    n2 = UBound(Split(b, vbLf)) + 1
    If n2 > n Then n = n2
    wt.Rows(r).RowHeight = n * 14 + 8
    r = r + 1
End Sub

Private Sub PHead(ByVal wt As Worksheet, ByVal aid As Long, ByVal ttl As String, ByVal st As String)
    wt.Cells(1, 1).Value = PAsNm(aid)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 1).Font.Size = 14
    wt.Cells(2, 1).Value = AsInfo(aid)
    wt.Cells(2, 1).Font.Size = 9
    wt.Cells(4, 1).Value = ttl
    wt.Cells(4, 1).Font.Bold = True
    wt.Cells(4, 1).Font.Size = 14
    wt.Cells(5, 1).NumberFormat = "@"
    wt.Cells(5, 1).Value = st
End Sub

Private Function MonRo(ByVal mm As Long) As String
    MonRo = CStr(Choose(mm, "Ianuarie", "Februarie", "Martie", "Aprilie", "Mai", "Iunie", "Iulie", "August", "Septembrie", "Octombrie", "Noiembrie", "Decembrie"))
End Function

' Deschide previzualizarea de tiparire (buton Tipareste). Shift apasat = doar afiseaza foaia.
Private Function PrintDirect(ByVal wsh As Worksheet) As String
    Dim fv As Boolean
    If noPrev Then Exit Function
    If GetKeyState(16) < 0 Then Exit Function
    On Error Resume Next
    BankFooter wsh
    fv = Me.Visible
    If fv Then Me.Hide
    DbWb.Activate
    wsh.Activate
    wsh.PrintPreview
    If Err.Number <> 0 Then
        PrintDirect = "previzualizarea nu s-a putut deschide (" & Err.Description & ") - tipareste din Excel"
        Err.Clear
    Else
        PrintDirect = "previzualizat"
    End If
    If fv Then Me.Show vbModeless
    On Error GoTo 0
End Function

Private Function PrTail(ByVal pm As String) As String
    If pm <> "" Then PrTail = " - " & pm
End Function

Private Sub PShow(ByVal wt As Worksheet)
    DbWb.Activate: wt.Activate
    wt.Range("A1").Select
    PrintDirect wt
End Sub

Private Sub DocPontaj(ByVal aid As Long, ByVal d As Date)
    Dim wt As Worksheet, ws As Worksheet, v As Variant, wv As Variant, n As Long, r As Long, rr As Long, k As Long, nd As Long
    Dim dd As Date, hol As Collection, x As Date, er As Long, nr As Long, prev As Object, r0 As Long
    Dim zp As Long, zn As Long, cP As Long, cCO As Long, cCM As Long, cN As Long, cF As Long, s As String
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wt = PTipar("TIPAR_PONTAJ")
    nd = Day(DateSerial(Year(d), Month(d) + 1, 0))
    Set hol = HolSet(Year(d))
    wt.Columns(1).ColumnWidth = 4
    wt.Columns(2).ColumnWidth = 26
    For k = 3 To 33
        wt.Columns(k).ColumnWidth = 3.3
    Next k
    For k = 34 To 38
        wt.Columns(k).ColumnWidth = 5
    Next k
    PHead wt, aid, "FOAIE COLECTIVA DE PREZENTA (PONTAJ)", "Luna: " & Format$(d, "mm.yyyy")
    r0 = 7
    wt.Cells(r0, 1).Value = "Nr."
    wt.Cells(r0, 2).Value = "Nume si prenume"
    For k = 1 To nd
        dd = DateSerial(Year(d), Month(d), k)
        wt.Cells(r0, 2 + k).Value = k
        wt.Cells(r0 + 1, 2 + k).Value = Choose(Weekday(dd, vbMonday), "L", "Ma", "Mi", "J", "V", "S", "D")
    Next k
    wt.Cells(r0, 34).Value = "P"
    wt.Cells(r0, 35).Value = "CO"
    wt.Cells(r0, 36).Value = "CM"
    wt.Cells(r0, 37).Value = "N"
    wt.Cells(r0, 38).Value = "CFS"
    Set ws = DbWb.Worksheets(SH_PO)
    n = LoadBlk(ws, v, 3)
    rr = r0 + 2
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    er = PEmpRow(CLng(VD(v, r, 3)))
                    If er > 0 Then
                        nr = nr + 1
                        wv = ws.Range(ws.Cells(r, 4), ws.Cells(r, 34)).Value
                        wt.Cells(rr, 1).Value = nr
                        wt.Cells(rr, 2).Value = PEmpNm(er)
                        For k = 1 To nd
                            s = ""
                            If Not IsEmpty(wv(1, k)) Then s = Trim$(CStr(wv(1, k)))
                            wt.Cells(rr, 2 + k).NumberFormat = "@"
                            wt.Cells(rr, 2 + k).Value = s
                        Next k
                        PoCnt ws, r, d, hol, zp, zn, cP, cCO, cCM, cN, cF
                        wt.Cells(rr, 34).Value = cP
                        wt.Cells(rr, 35).Value = cCO
                        wt.Cells(rr, 36).Value = cCM
                        wt.Cells(rr, 37).Value = cN
                        wt.Cells(rr, 38).Value = cF
                        rr = rr + 1
                    End If
                End If
            End If
        End If
    Next r
    rr = rr - 1
    With wt.Range(wt.Cells(r0, 1), wt.Cells(rr, 38))
        .Borders.LineStyle = 1
        .HorizontalAlignment = -4108
        .Font.Size = 8
    End With
    wt.Range(wt.Cells(r0 + 2, 2), wt.Cells(rr, 2)).HorizontalAlignment = -4131
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0 + 1, 38)).Font.Bold = True
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0 + 1, 38)).Interior.Color = RGB(221, 235, 247)
    For k = 1 To nd
        dd = DateSerial(Year(d), Month(d), k)
        If Not IsWorkD(hol, dd) Then wt.Range(wt.Cells(r0 + 2, 2 + k), wt.Cells(rr, 2 + k)).Interior.Color = RGB(217, 217, 217)
    Next k
    wt.Cells(rr + 2, 1).Value = "P = prezent, CO = concediu de odihna, CM = concediu medical, N = absent nemotivat, CFS = concediu fara salariu, S = sarbatoare legala, L = sambata / duminica, - = neangajat."
    wt.Cells(rr + 2, 1).Font.Size = 8
    wt.Cells(rr + 4, 1).Value = "Administrator: " & RolName(aid, "adm") & "                    Presedinte: " & RolName(aid, "pres")
    wt.Cells(rr + 4, 1).Font.Size = 10
    PSetup wt, True, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea pontajului: " & Err.Description, vbExclamation
End Sub

Private Sub DocStat(ByVal aid As Long, ByVal d As Date)
    Dim wt As Worksheet, ws As Worksheet, v As Variant, n As Long, r As Long, rr As Long, x As Date, nr As Long, prev As Object
    Dim t(1 To 13) As Double, k As Long, due As Date, r0 As Long, tt As Double
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wt = PTipar("TIPAR_STAT")
    wt.Columns(1).ColumnWidth = 4
    wt.Columns(2).ColumnWidth = 26
    wt.Columns(3).ColumnWidth = 22
    For k = 4 To 13
        wt.Columns(k).ColumnWidth = 10
    Next k
    wt.Columns(14).ColumnWidth = 18
    PHead wt, aid, "STAT DE PLATA A SALARIILOR", "Luna: " & Format$(d, "mm.yyyy")
    r0 = 7
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).Value = Array("Nr.", "Nume si prenume", "Functia", "Salar baza", "Zile lucr./norma", "Brut", "Scutire", "CAS", "CASS", "Deducere pers.", "Impozit", "Net de plata", "CAM (angajator)", "Semnatura")
    Set ws = DbWb.Worksheets(SH_SP)
    n = LoadBlk(ws, v, 20)
    rr = r0 + 1
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    nr = nr + 1
                    wt.Cells(rr, 1).Value = nr
                    wt.Cells(rr, 2).Value = VS(v, r, 4)
                    wt.Cells(rr, 3).Value = VS(v, r, 5)
                    wt.Cells(rr, 4).Value = VD(v, r, 6)
                    wt.Cells(rr, 5).NumberFormat = "@"
                    wt.Cells(rr, 5).Value = CStr(CLng(VD(v, r, 8))) & " / " & CStr(CLng(VD(v, r, 7)))
                    wt.Cells(rr, 6).Value = VD(v, r, 9)
                    wt.Cells(rr, 7).Value = VD(v, r, 10)
                    wt.Cells(rr, 8).Value = VD(v, r, 12)
                    wt.Cells(rr, 9).Value = VD(v, r, 13)
                    wt.Cells(rr, 10).Value = VD(v, r, 14)
                    wt.Cells(rr, 11).Value = VD(v, r, 16)
                    wt.Cells(rr, 12).Value = VD(v, r, 17)
                    wt.Cells(rr, 13).Value = VD(v, r, 18)
                    t(4) = t(4) + VD(v, r, 6)
                    t(6) = t(6) + VD(v, r, 9)
                    t(7) = t(7) + VD(v, r, 10)
                    t(8) = t(8) + VD(v, r, 12)
                    t(9) = t(9) + VD(v, r, 13)
                    t(10) = t(10) + VD(v, r, 14)
                    t(11) = t(11) + VD(v, r, 16)
                    t(12) = t(12) + VD(v, r, 17)
                    t(13) = t(13) + VD(v, r, 18)
                    rr = rr + 1
                End If
            End If
        End If
    Next r
    wt.Cells(rr, 2).Value = "TOTAL"
    For k = 4 To 13
        If k <> 5 Then wt.Cells(rr, k).Value = t(k)
    Next k
    wt.Range(wt.Cells(r0 + 1, 4), wt.Cells(rr, 13)).NumberFormat = "#,##0"
    With wt.Range(wt.Cells(r0, 1), wt.Cells(rr, 14))
        .Borders.LineStyle = 1
        .Font.Size = 9
    End With
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).Font.Bold = True
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).Interior.Color = RGB(221, 235, 247)
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).WrapText = True
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).HorizontalAlignment = -4108
    wt.Range(wt.Cells(rr, 1), wt.Cells(rr, 14)).Font.Bold = True
    due = DateSerial(Year(d), Month(d) + 1, 25)
    wt.Cells(rr + 2, 1).Value = "De virat la bugetul de stat pentru luna " & Format$(d, "mm.yyyy") & ": CAS " & Format$(t(8), "0") & " lei, CASS " & Format$(t(9), "0") & " lei, impozit pe venit " & Format$(t(11), "0") & " lei, CAM " & Format$(t(13), "0") & " lei (total " & Format$(t(8) + t(9) + t(11) + t(13), "0") & " lei)."
    wt.Cells(rr + 3, 1).Value = "Declaratia 112 si plata se fac pana la " & FmtDt(due) & " (daca este zi nelucratoare, in prima zi lucratoare urmatoare)."
    wt.Cells(rr + 4, 1).Value = "Salariul net = brut - CAS - CASS - impozit. Scutirea (OUG 89/2025) diminueaza baza de calcul a contributiilor si a impozitului; CAM se calculeaza la baza diminuata."
    wt.Range(wt.Cells(rr + 2, 1), wt.Cells(rr + 4, 1)).Font.Size = 8
    wt.Cells(rr + 6, 1).Value = "Intocmit (administrator): " & RolName(aid, "adm") & "                    Aprobat (presedinte): " & RolName(aid, "pres")
    wt.Cells(rr + 6, 1).Font.Size = 10
    PSetup wt, True, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea statului: " & Err.Description, vbExclamation
End Sub

Private Sub DocFluturasi(ByVal aid As Long, ByVal d As Date)
    Dim wt As Worksheet, ws As Worksheet, v As Variant, n As Long, r As Long, rr As Long, x As Date, prev As Object, cnt As Long
    Dim lab As Variant, vl As Variant, i As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wt = PTipar("TIPAR_FLUTURAS")
    wt.Columns(1).ColumnWidth = 46
    wt.Columns(2).ColumnWidth = 18
    Set ws = DbWb.Worksheets(SH_SP)
    n = LoadBlk(ws, v, 20)
    rr = 1
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    cnt = cnt + 1
                    If cnt > 1 Then wt.Rows(rr).PageBreak = -4135
                    wt.Cells(rr, 1).Value = PAsNm(aid)
                    wt.Cells(rr, 1).Font.Bold = True
                    wt.Cells(rr, 1).Font.Size = 12
                    wt.Cells(rr + 1, 1).Value = AsInfo(aid)
                    wt.Cells(rr + 1, 1).Font.Size = 8
                    wt.Cells(rr + 3, 1).Value = "FLUTURAS DE SALARIU - luna " & Format$(d, "mm.yyyy")
                    wt.Cells(rr + 3, 1).Font.Bold = True
                    wt.Cells(rr + 3, 1).Font.Size = 13
                    wt.Cells(rr + 5, 1).Value = "Angajat: " & VS(v, r, 4)
                    wt.Cells(rr + 5, 1).Font.Bold = True
                    wt.Cells(rr + 6, 1).Value = "Functia: " & VS(v, r, 5)
                    lab = Array("Salar de baza brut (lei)", "Zile lucrate / zile norma luna", "Venit brut realizat (lei)", "Scutire - baza neimpozabila (lei)", "CAS retinut (lei)", "CASS retinut (lei)", "Deducere personala (lei)", "Impozit pe venit (lei)", "SALARIU NET DE PLATA (lei)", "CAM suportat de angajator (lei) - informativ")
                    vl = Array(VD(v, r, 6), CStr(CLng(VD(v, r, 8))) & " / " & CStr(CLng(VD(v, r, 7))), VD(v, r, 9), VD(v, r, 10), VD(v, r, 12), VD(v, r, 13), VD(v, r, 14), VD(v, r, 16), VD(v, r, 17), VD(v, r, 18))
                    For i = 0 To 9
                        wt.Cells(rr + 8 + i, 1).Value = lab(i)
                        wt.Cells(rr + 8 + i, 2).NumberFormat = "@"
                        wt.Cells(rr + 8 + i, 2).HorizontalAlignment = -4152
                        If i = 1 Then
                            wt.Cells(rr + 8 + i, 2).Value = vl(i)
                        Else
                            wt.Cells(rr + 8 + i, 2).Value = Format$(vl(i), "0.00")
                        End If
                    Next i
                    wt.Range(wt.Cells(rr + 8, 1), wt.Cells(rr + 17, 2)).Borders.LineStyle = 1
                    wt.Range(wt.Cells(rr + 16, 1), wt.Cells(rr + 16, 2)).Font.Bold = True
                    wt.Cells(rr + 19, 1).Value = "Administrator: " & RolName(aid, "adm")
                    wt.Cells(rr + 19, 2).Value = "Primit, semnatura:"
                    rr = rr + 24
                End If
            End If
        End If
    Next r
    PSetup wt, False, False
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea fluturasilor: " & Err.Description, vbExclamation
End Sub

Private Sub DocFisaPost(ByVal aid As Long, ByVal fr As Long, ByVal er As Long, ByVal cNr As String, ByVal cDt As String)
    Dim wt As Worksheet, wf As Worksheet, we As Worksheet, r As Long, prev As Object, parts() As String, i As Long
    Dim fn As String, cor As String, sub1 As String, scop As String, atr As String, cer As String, cond As String
    Dim titular As String, nrm As String
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wf = DbWb.Worksheets(SH_FU)
    Set we = DbWb.Worksheets(SH_AN)
    If fr > 0 Then
        fn = CellS(wf, fr, 2)
        cor = CellS(wf, fr, 3)
        sub1 = CellS(wf, fr, 4)
        scop = CellS(wf, fr, 5)
        atr = CellS(wf, fr, 6)
        cer = CellS(wf, fr, 7)
        cond = CellS(wf, fr, 8)
    End If
    titular = "______________________________"
    If er > 0 Then
        titular = PEmpNm(er)
        If fr = 0 Then fn = CellS(we, er, 10)
        nrm = CStr(CLng(CellD(we, er, 13)))
    End If
    Set wt = PTipar("TIPAR_FISAPOST")
    PDocCols wt
    r = 1
    PLine wt, r, PAsNm(aid), True, 13
    PLine wt, r, AsInfo(aid), False, 9
    r = r + 1
    PLine wt, r, "FISA POSTULUI", True, 16
    If cNr <> "" Then PLine wt, r, "Anexa nr. 1 la contractul individual de munca nr. " & cNr & " din " & cDt, False, 10
    r = r + 1
    PLine wt, r, "Denumirea postului: " & fn, True, 10
    If cor <> "" Then PLine wt, r, "Cod COR: " & cor, False, 10
    PLine wt, r, "Titularul postului: " & titular, False, 10
    If sub1 <> "" Then PLine wt, r, "Subordonat fata de: " & sub1, False, 10
    PLine wt, r, "Locul muncii: " & PAsAdr(aid), False, 10
    If nrm <> "" Then PLine wt, r, "Norma de lucru: " & nrm & " ore/zi", False, 10
    r = r + 1
    PLine wt, r, "1. SCOPUL POSTULUI", True, 10
    PLine wt, r, scop, False, 10
    r = r + 1
    PLine wt, r, "2. ATRIBUTII SI RESPONSABILITATI", True, 10
    If atr <> "" Then
        parts = Split(atr, "|")
        For i = 0 To UBound(parts)
            PLine wt, r, "2." & CStr(i + 1) & ". " & Trim$(parts(i)) & ".", False, 10
        Next i
    End If
    r = r + 1
    PLine wt, r, "3. CERINTE PENTRU OCUPAREA POSTULUI", True, 10
    PLine wt, r, cer, False, 10
    r = r + 1
    PLine wt, r, "4. CONDITII DE MUNCA", True, 10
    PLine wt, r, cond, False, 10
    r = r + 1
    PLine wt, r, "5. EVALUARE SI RASPUNDERE", True, 10
    PLine wt, r, "Performantele profesionale se apreciaza dupa indeplinirea corecta si la termen a atributiilor, respectarea regulamentului intern si a instructiunilor primite. Salariatul raspunde disciplinar si material pentru nerespectarea atributiilor, in conditiile Codului muncii.", False, 10
    r = r + 2
    PSign wt, r, "APROBAT," & vbLf & "Presedinte: " & RolName(aid, "pres") & vbLf & "Semnatura si stampila: ____________", "LUAT LA CUNOSTINTA," & vbLf & "Salariat: " & titular & vbLf & "Data: ___________  Semnatura: ____________"
    r = r + 1
    PSign wt, r, "INTOCMIT," & vbLf & "Administrator: " & RolName(aid, "adm"), ""
    PSetup wt, False, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea fisei postului: " & Err.Description, vbExclamation
End Sub

Private Function NrmTxt(ByVal x As Double) As String
    If x = Int(x) Then
        NrmTxt = CStr(CLng(x))
    Else
        NrmTxt = CStr(x)
    End If
End Function

Private Sub PArt(ByVal wt As Worksheet, ByRef r As Long, ByRef ar As Long, ByVal t As String)
    ar = ar + 1
    PLine wt, r, "Art. " & CStr(ar) & ". " & t, False, 10
End Sub

Private Sub DocCim(ByVal aid As Long, ByVal cr As Long)
    Dim wc As Worksheet, we As Worksheet, wt As Worksheet, er As Long, r As Long, ar As Long, prev As Object
    Dim dt As Date, di As Date, df As Date, rg As Date, sal As Double, nrm As Double, proba As Long, det As Boolean
    Dim fn As String, cor As String, fr As Long, cui As String, nr As String, loc As String, nm As String, s As String
    Dim co As String, zi As String, h As Double
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wc = DbWb.Worksheets(SH_CO)
    Set we = DbWb.Worksheets(SH_AN)
    er = PEmpRow(CLng(CellD(wc, cr, 3)))
    If er = 0 Then
        FastOff
        MsgBox "Angajatul din contract nu mai exista.", vbExclamation
        Exit Sub
    End If
    CellDt wc, cr, 7, dt
    CellDt wc, cr, 9, di
    det = (CellS(wc, cr, 8) = "Determinata")
    If det Then CellDt wc, cr, 10, df
    sal = CellD(wc, cr, 12)
    nrm = CellD(wc, cr, 13)
    If nrm <= 0 Then nrm = 8
    proba = CLng(CellD(wc, cr, 14))
    fn = CellS(wc, cr, 11)
    fr = FnRow(aid, fn)
    If fr > 0 Then cor = CellS(DbWb.Worksheets(SH_FU), fr, 3)
    cui = CellS(WsA(), AsRowOf(aid), 3)
    nr = CellS(wc, cr, 5) & "/" & CellS(wc, cr, 6)
    loc = CellS(wc, cr, 19)
    co = CellS(wc, cr, 20)
    zi = CellS(wc, cr, 21)
    nm = PEmpNm(er)
    h = nrm
    Set wt = PTipar("TIPAR_CIM")
    PDocCols wt
    r = 1
    PLine wt, r, "CONTRACT INDIVIDUAL DE MUNCA", True, 15
    PLine wt, r, "Nr. " & nr & " din " & FmtDt(dt), True, 11
    PLine wt, r, "Incheiat in baza Legii nr. 53/2003 - Codul muncii, republicata, cu modificarile si completarile ulterioare.", False, 10
    r = r + 1
    PLine wt, r, "I. PARTILE CONTRACTULUI", True, 10
    s = "Angajator: " & PAsNm(aid) & ", cu sediul in " & PAsAdr(aid)
    If cui <> "" Then s = s & ", CUI " & cui
    s = s & ", reprezentata legal prin presedinte " & RolName(aid, "pres") & ", denumita in continuare angajator,"
    PLine wt, r, s, False, 10
    PLine wt, r, "si", False, 10
    s = "Salariatul: " & nm & ", domiciliat(a) in " & CellS(we, er, 6)
    If CellS(we, er, 7) <> "" Then s = s & ", " & CellS(we, er, 7)
    s = s & ", CNP " & CellS(we, er, 5) & ", denumit(a) in continuare salariat,"
    PLine wt, r, s, False, 10
    PLine wt, r, "au convenit incheierea prezentului contract individual de munca, in urmatoarele conditii:", False, 10
    r = r + 1
    PLine wt, r, "II. OBIECTUL CONTRACTULUI", True, 10
    s = "Salariatul se obliga sa presteze munca de " & fn
    If cor <> "" Then s = s & " (cod COR " & cor & ")"
    s = s & " in cadrul asociatiei, sub autoritatea angajatorului, iar angajatorul se obliga sa plateasca salariul si sa asigure conditiile de munca prevazute de lege si de prezentul contract."
    PArt wt, r, ar, s
    PArt wt, r, ar, "Atributiile postului sunt cele din fisa postului, care constituie Anexa nr. 1 si face parte integranta din contract. Salariatul declara ca a primit fisa postului."
    r = r + 1
    PLine wt, r, "III. DURATA CONTRACTULUI", True, 10
    If det Then
        PArt wt, r, ar, "Contractul se incheie pe durata determinata, de la " & FmtDt(di) & " pana la " & FmtDt(df) & " (durata maxima a unui contract pe durata determinata este de 36 de luni - art. 12 din Codul muncii)."
    Else
        PArt wt, r, ar, "Contractul se incheie pe durata nedeterminata."
    End If
    PArt wt, r, ar, "Data inceperii activitatii este " & FmtDt(di) & "."
    If proba > 0 Then
        PArt wt, r, ar, "Se stabileste o perioada de proba de " & CStr(proba) & " zile calendaristice, in conditiile art. 31 din Codul muncii."
    Else
        PArt wt, r, ar, "Nu se stabileste perioada de proba."
    End If
    r = r + 1
    PLine wt, r, "IV. LOCUL MUNCII", True, 10
    PArt wt, r, ar, "Locul muncii este: " & loc & "."
    r = r + 1
    PLine wt, r, "V. DURATA MUNCII SI PROGRAMUL DE LUCRU", True, 10
    If nrm >= 8 Then
        PArt wt, r, ar, "Durata normala a timpului de lucru este de 8 ore pe zi si 40 de ore pe saptamana (art. 112 din Codul muncii), repartizate pe 5 zile lucratoare."
    Else
        PArt wt, r, ar, "Contract cu timp partial (art. 104 din Codul muncii): norma de " & NrmTxt(nrm) & " ore pe zi si " & NrmTxt(nrm * 5) & " ore pe saptamana, repartizate pe 5 zile lucratoare."
    End If
    PArt wt, r, ar, "Programul de lucru este stabilit de angajator si comunicat salariatului. Repausul saptamanal se acorda, de regula, sambata si duminica."
    r = r + 1
    PLine wt, r, "VI. CONCEDIUL", True, 10
    PArt wt, r, ar, "Salariatul are dreptul la concediu de odihna anual de " & co & " zile lucratoare (durata minima legala este de 20 de zile lucratoare - art. 145 din Codul muncii), acordat proportional cu timpul lucrat in anul calendaristic respectiv, precum si la celelalte concedii prevazute de lege."
    r = r + 1
    PLine wt, r, "VII. SALARIZARE", True, 10
    PArt wt, r, ar, "Salariul de baza lunar brut este de " & Format$(sal, "0.00") & " lei (" & SumaLitere(sal) & ")."
    PArt wt, r, ar, "Salariul se plateste lunar, in data de " & zi & " a lunii urmatoare celei pentru care se datoreaza, in numerar sau prin virament bancar. Impozitul pe venit si contributiile sociale obligatorii se retin si se vireaza de catre angajator, potrivit legii."
    PArt wt, r, ar, "Alte drepturi salariale se acorda numai daca sunt prevazute de lege, de regulamentul intern sau de un act aditional la prezentul contract."
    r = r + 1
    PLine wt, r, "VIII. CONDITII DE MUNCA", True, 10
    PArt wt, r, ar, "Conditiile de munca sunt cele normale pentru functia respectiva. Angajatorul asigura instruirea salariatului privind securitatea si sanatatea in munca, potrivit Legii nr. 319/2006."
    r = r + 1
    PLine wt, r, "IX. DREPTURI SI OBLIGATII", True, 10
    PArt wt, r, ar, "Drepturile si obligatiile partilor sunt cele prevazute de Codul muncii (inclusiv art. 39 si 40), de regulamentul intern, daca exista, si de prezentul contract."
    PArt wt, r, ar, "Salariatul se obliga sa respecte disciplina muncii, sa pastreze confidentialitatea informatiilor si a datelor cu caracter personal la care are acces (inclusiv datele proprietarilor din asociatie) si sa foloseasca bunurile asociatiei conform destinatiei lor."
    r = r + 1
    PLine wt, r, "X. MODIFICAREA SI INCETAREA CONTRACTULUI", True, 10
    PArt wt, r, ar, "Contractul poate fi modificat numai prin act aditional, cu acordul partilor (art. 41 din Codul muncii), si inceteaza in cazurile si in conditiile prevazute de lege."
    PArt wt, r, ar, "In caz de demisie, preavizul este de cel mult 20 de zile lucratoare pentru functiile de executie (art. 81 din Codul muncii); in caz de concediere pentru motive neimputabile salariatului, preavizul este de cel putin 20 de zile lucratoare (art. 75 din Codul muncii)."
    r = r + 1
    PLine wt, r, "XI. PROTECTIA DATELOR", True, 10
    PArt wt, r, ar, "Datele cu caracter personal ale salariatului sunt prelucrate de angajator pentru executarea contractului si respectarea obligatiilor legale, in conformitate cu Regulamentul (UE) 2016/679."
    r = r + 1
    PLine wt, r, "XII. DISPOZITII FINALE", True, 10
    s = "Contractul se inregistreaza in registrul general de evidenta a salariatilor (REGES) inainte de inceperea activitatii (HG nr. 905/2017)."
    If CellDt(wc, cr, 15, rg) Then s = s & " Transmis in REGES la data de " & FmtDt(rg) & "."
    PArt wt, r, ar, s
    PArt wt, r, ar, "Salariatul declara ca a fost informat, inainte de semnare, cu privire la clauzele esentiale ale contractului (art. 17 din Codul muncii). Litigiile privind contractul se solutioneaza de instanta competenta, potrivit legii."
    PArt wt, r, ar, "Prezentul contract s-a incheiat in 2 exemplare, cate unul pentru fiecare parte, si produce efecte de la data inceperii activitatii."
    r = r + 2
    PSign wt, r, "ANGAJATOR," & vbLf & PAsNm(aid) & vbLf & "Presedinte: " & RolName(aid, "pres") & vbLf & "Semnatura si stampila: ____________", "SALARIAT," & vbLf & nm & vbLf & "Am primit un exemplar si fisa postului." & vbLf & "Semnatura: ____________"
    r = r + 1
    PLine wt, r, "Anexa nr. 1 - Fisa postului. Document completat automat din evidenta; verifica-l inainte de semnare.", False, 8
    PSetup wt, False, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea contractului: " & Err.Description, vbExclamation
End Sub

' ---------------- contracte: evidenta ----------------

Private Sub PEmpCombo(ByVal nm As String, ByVal aid As Long, ByVal onlyAct As Boolean)
    Dim ws As Worksheet, n As Long, r As Long, k As Long, old As Boolean, ok As Boolean
    old = busy
    busy = True
    Ctl(nm).Clear
    Set ws = DbWb.Worksheets(SH_AN)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 2) = CStr(aid) Then
            ok = True
            If onlyAct Then
                If CellS(ws, r, 16) = "Incetat" Then ok = False
            End If
            If ok Then
                Ctl(nm).AddItem PEmpNm(r)
                k = Ctl(nm).ListCount - 1
                Ctl(nm).List(k, 1) = CStr(r)
            End If
        End If
    Next r
    busy = old
End Sub

Private Function PCboEmp(ByVal nm As String) As Long
    Dim i As Long
    i = Ctl(nm).ListIndex
    If i < 0 Then Exit Function
    PCboEmp = CLng(Val(CStr(Ctl(nm).List(i, 1))))
End Function

Private Sub RefreshPc()
    Dim aid As Long, ws As Worksheet, we As Worksheet, v As Variant, n As Long, r As Long, k As Long, d As Date, er As Long
    Dim old As Boolean
    aid = SelAsId()
    old = busy
    busy = True
    Ctl("lstPc").Clear
    pcN = 0
    curPc = 0
    ReDim pcRw(0 To 0)
    If aid = 0 Then
        Ctl("lblPcTitle").Caption = "Contracte de munca si de mandat - selecteaza mai intai asociatia (bara de sus)"
        Ctl("cboPcAng").Clear
        busy = old
        Exit Sub
    End If
    Ctl("lblPcTitle").Caption = "Contracte de munca si de mandat - " & PAsNm(aid)
    busy = old
    PEmpCombo "cboPcAng", aid, True
    busy = True
    Set ws = DbWb.Worksheets(SH_CO)
    n = LoadBlk(ws, v, 23)
    ReDim pcRw(0 To IIf(n > 1, n, 1))
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) Then
            er = PEmpRow(CLng(VD(v, r, 3)))
            Ctl("lstPc").AddItem VS(v, r, 5) & "/" & VS(v, r, 6)
            k = Ctl("lstPc").ListCount - 1
            If er > 0 Then Ctl("lstPc").List(k, 1) = PEmpNm(er)
            Ctl("lstPc").List(k, 2) = VS(v, r, 11)
            If VDt(v, r, 7, d) Then Ctl("lstPc").List(k, 3) = FmtDt(d)
            Ctl("lstPc").List(k, 4) = IIf(VS(v, r, 4) = "MANDAT", "Mandat", VS(v, r, 8))
            Ctl("lstPc").List(k, 5) = VS(v, r, 16)
            pcRw(k) = r
            pcN = pcN + 1
        End If
    Next r
    SetT "txtPcData", ""
    SetT "txtPcIni", ""
    SetT "txtPcSf", ""
    SetT "txtPcProba", "30"
    SetT "txtPcLoc", PAsAdr(aid)
    SetT "txtPcCo", "20"
    SetT "txtPcZi", "10"
    SetT "txtPcReges", ""
    SetT "txtPcAgNr", ""
    SetT "txtPcAgDt", ""
    busy = old
    If Ctl("cboPcAng").ListCount > 0 Then
        busy = True
        Ctl("cboPcAng").ListIndex = 0
        busy = old
        PcDefaults
    End If
    PMsg "Pc", "", True
End Sub

Private Sub PcDefaults()
    Dim er As Long, d As Date, old As Boolean, we As Worksheet
    er = PCboEmp("cboPcAng")
    If er = 0 Then Exit Sub
    Set we = DbWb.Worksheets(SH_AN)
    old = busy
    busy = True
    If CellDt(we, er, 11, d) Then
        SetT "txtPcData", FmtDt(d)
        SetT "txtPcIni", FmtDt(d)
    End If
    busy = old
End Sub

Private Sub cboPcAng_Change()
    If busy Then Exit Sub
    PcDefaults
End Sub

Private Sub lstPc_Click()
    If busy Then Exit Sub
    If Ctl("lstPc").ListIndex < 0 Then Exit Sub
    curPc = pcRw(Ctl("lstPc").ListIndex)
End Sub

Private Sub btnPcEmit_Click()
    Dim aid As Long, er As Long, ws As Worksheet, we As Worksheet, dt As Date, di As Date, df As Date, r As Long, an As Long
    Dim proba As Long, det As Boolean, x As Double, fr As Long, nrs As String
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pc", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    er = PCboEmp("cboPcAng")
    If er = 0 Then
        PMsg "Pc", "Alege angajatul (sectiunea Angajati).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPcData"), dt) Then
        PMsg "Pc", "Data contractului nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPcIni"), di) Then
        PMsg "Pc", "Data inceperii nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    det = (Ctl("cboPcDur").Text = "Determinata")
    If det Then
        If Not ParseDt(Gt("txtPcSf"), df) Then
            PMsg "Pc", "Pentru durata determinata completeaza data pana la care se incheie contractul.", False
            Exit Sub
        End If
        If df <= di Then
            PMsg "Pc", "Data de sfarsit trebuie sa fie dupa data inceperii.", False
            Exit Sub
        End If
        If DateAdd("m", 36, di) < df Then
            PMsg "Pc", "Durata determinata nu poate depasi 36 de luni (art. 12 Codul muncii).", False
            Exit Sub
        End If
    End If
    If Not IsInt(Gt("txtPcProba")) Then
        PMsg "Pc", "Perioada de proba: numar de zile (0 daca nu exista).", False
        Exit Sub
    End If
    proba = CLng(Gt("txtPcProba"))
    If proba > 90 Then
        If MsgBox("Perioada de proba depaseste 90 de zile calendaristice (maximul pentru functiile de executie, art. 31 Codul muncii). Continui?", vbYesNo + vbExclamation, "Perioada de proba") = vbNo Then Exit Sub
    End If
    If Not IsInt(Gt("txtPcCo")) Or Not IsInt(Gt("txtPcZi")) Then
        PMsg "Pc", "Zilele de concediu si ziua de plata trebuie sa fie numere.", False
        Exit Sub
    End If
    If CLng(Gt("txtPcCo")) < 20 Then
        If MsgBox("Concediul de odihna minim legal este de 20 de zile lucratoare (art. 145). Continui?", vbYesNo + vbExclamation, "Concediu") = vbNo Then Exit Sub
    End If
    Set we = DbWb.Worksheets(SH_AN)
    Set ws = DbWb.Worksheets(SH_CO)
    r = LoadBlkRows(ws, CellS(we, er, 1), aid)
    If r > 0 Then
        If MsgBox("Angajatul are deja un contract activ inregistrat. Emiti un alt contract?", vbYesNo + vbQuestion, "Contract existent") = vbNo Then Exit Sub
    End If
    an = Year(dt)
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = NewId(ws)
    ws.Cells(r, 2).Value = aid
    ws.Cells(r, 3).Value = CLng(CellD(we, er, 1))
    ws.Cells(r, 4).Value = "CIM"
    ws.Cells(r, 5).Value = NextNo(SH_CO, aid, 6, 5, an, 0, "")
    ws.Cells(r, 6).Value = an
    ws.Cells(r, 7).Value = dt
    ws.Cells(r, 7).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 8).Value = Ctl("cboPcDur").Text
    ws.Cells(r, 9).Value = di
    ws.Cells(r, 9).NumberFormat = "dd.mm.yyyy"
    If det Then
        ws.Cells(r, 10).Value = df
        ws.Cells(r, 10).NumberFormat = "dd.mm.yyyy"
    End If
    ws.Cells(r, 11).Value = CellS(we, er, 10)
    ws.Cells(r, 12).Value = CellD(we, er, 12)
    ws.Cells(r, 13).Value = CellD(we, er, 13)
    ws.Cells(r, 14).Value = proba
    If ParseDt(Gt("txtPcReges"), dt) Then
        ws.Cells(r, 15).Value = dt
        ws.Cells(r, 15).NumberFormat = "dd.mm.yyyy"
    End If
    ws.Cells(r, 16).Value = "Activ"
    ws.Cells(r, 19).Value = Gt("txtPcLoc")
    ws.Cells(r, 20).Value = CLng(Gt("txtPcCo"))
    ws.Cells(r, 21).Value = CLng(Gt("txtPcZi"))
    we.Cells(er, 11).Value = di
    we.Cells(er, 11).NumberFormat = "dd.mm.yyyy"
    nrs = CellS(ws, r, 5) & "/" & CellS(ws, r, 6)
    fr = FnRow(aid, CellS(we, er, 10))
    RefreshPc
    DocFisaPost aid, fr, er, nrs, FmtDt(CDate(ws.Cells(r, 7).Value))
    DocCim aid, r
    PMsg "Pc", "Contractul " & nrs & " a fost inregistrat. Contractul este in foaia TIPAR_CIM, iar fisa postului in TIPAR_FISAPOST.", True
End Sub

Private Sub btnPcMd_Click()
    Dim aid As Long, er As Long, ws As Worksheet, we As Worksheet, dt As Date, di As Date, df As Date, ag As Date, r As Long, an As Long
    Dim det As Boolean, nrs As String
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pc", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    er = PCboEmp("cboPcAng")
    If er = 0 Then
        PMsg "Pc", "Alege persoana (adaug-o mai intai in sectiunea Angajati, cu functia ei: Presedinte, Membru comitet executiv sau Cenzor; la functie de baza alege Nu).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPcData"), dt) Then
        PMsg "Pc", "Data contractului nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPcIni"), di) Then
        PMsg "Pc", "Data inceperii nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    If Gt("txtPcAgNr") = "" Or Not ParseDt(Gt("txtPcAgDt"), ag) Then
        PMsg "Pc", "Completeaza hotararea adunarii generale care aproba mandatul si remuneratia (nr. si data).", False
        Exit Sub
    End If
    det = (Ctl("cboPcDur").Text = "Determinata")
    If det Then
        If Not ParseDt(Gt("txtPcSf"), df) Then
            PMsg "Pc", "Pentru durata determinata completeaza data pana la care dureaza mandatul.", False
            Exit Sub
        End If
        If df <= di Then
            PMsg "Pc", "Data de sfarsit trebuie sa fie dupa data inceperii.", False
            Exit Sub
        End If
    End If
    If Not IsInt(Gt("txtPcZi")) Then
        PMsg "Pc", "Ziua de plata trebuie sa fie un numar.", False
        Exit Sub
    End If
    Set we = DbWb.Worksheets(SH_AN)
    Set ws = DbWb.Worksheets(SH_CO)
    If LoadBlkRows(ws, CellS(we, er, 1), aid) > 0 Then
        If MsgBox("Persoana are deja un contract activ inregistrat. Emiti un alt contract?", vbYesNo + vbQuestion, "Contract existent") = vbNo Then Exit Sub
    End If
    an = Year(dt)
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = NewId(ws)
    ws.Cells(r, 2).Value = aid
    ws.Cells(r, 3).Value = CLng(CellD(we, er, 1))
    ws.Cells(r, 4).Value = "MANDAT"
    ws.Cells(r, 5).Value = NextNo(SH_CO, aid, 6, 5, an, 0, "")
    ws.Cells(r, 6).Value = an
    ws.Cells(r, 7).Value = dt
    ws.Cells(r, 7).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 8).Value = Ctl("cboPcDur").Text
    ws.Cells(r, 9).Value = di
    ws.Cells(r, 9).NumberFormat = "dd.mm.yyyy"
    If det Then
        ws.Cells(r, 10).Value = df
        ws.Cells(r, 10).NumberFormat = "dd.mm.yyyy"
    End If
    ws.Cells(r, 11).Value = CellS(we, er, 10)
    ws.Cells(r, 12).Value = CellD(we, er, 12)
    ws.Cells(r, 16).Value = "Activ"
    ws.Cells(r, 19).Value = Gt("txtPcLoc")
    ws.Cells(r, 21).Value = CLng(Gt("txtPcZi"))
    ws.Cells(r, 22).NumberFormat = "@"
    ws.Cells(r, 22).Value = Gt("txtPcAgNr")
    ws.Cells(r, 23).Value = ag
    ws.Cells(r, 23).NumberFormat = "dd.mm.yyyy"
    we.Cells(er, 11).Value = di
    we.Cells(er, 11).NumberFormat = "dd.mm.yyyy"
    nrs = CellS(ws, r, 5) & "/" & CellS(ws, r, 6)
    RefreshPc
    DocMandat aid, r
    PMsg "Pc", "Contractul de mandat " & nrs & " a fost inregistrat si este in foaia TIPAR_MANDAT.", True
End Sub

Private Sub DocMandat(ByVal aid As Long, ByVal cr As Long)
    Dim wc As Worksheet, we As Worksheet, wt As Worksheet, er As Long, r As Long, ar As Long
    Dim dt As Date, di As Date, df As Date, ag As Date, sal As Double, det As Boolean
    Dim fn As String, cui As String, nr As String, nm As String, s As String, zi As String, agn As String, rep As String, pres As String
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set wc = DbWb.Worksheets(SH_CO)
    Set we = DbWb.Worksheets(SH_AN)
    er = PEmpRow(CLng(CellD(wc, cr, 3)))
    If er = 0 Then
        FastOff
        MsgBox "Persoana din contract nu mai exista.", vbExclamation
        Exit Sub
    End If
    CellDt wc, cr, 7, dt
    CellDt wc, cr, 9, di
    det = (CellS(wc, cr, 8) = "Determinata")
    If det Then CellDt wc, cr, 10, df
    CellDt wc, cr, 23, ag
    agn = CellS(wc, cr, 22)
    sal = CellD(wc, cr, 12)
    fn = CellS(wc, cr, 11)
    zi = CellS(wc, cr, 21)
    cui = CellS(WsA(), AsRowOf(aid), 3)
    nr = CellS(wc, cr, 5) & "/" & CellS(wc, cr, 6)
    nm = PEmpNm(er)
    pres = RolName(aid, "pres")
    If InStr(1, fn, "resedinte", vbTextCompare) > 0 Or Trim$(pres) = "" Or StrComp(Trim$(pres), Trim$(nm), vbTextCompare) = 0 Then
        rep = "____________________ (persoana desemnata prin Hotararea adunarii generale nr. " & agn & " din " & FmtDt(ag) & ")"
    Else
        rep = "presedinte " & pres
    End If
    Set wt = PTipar("TIPAR_MANDAT")
    PDocCols wt
    r = 1
    PLine wt, r, "CONTRACT DE MANDAT", True, 15
    PLine wt, r, "Nr. " & nr & " din " & FmtDt(dt), True, 11
    PLine wt, r, "Incheiat in baza art. 58 din Legea nr. 196/2018 privind infiintarea, organizarea si functionarea asociatiilor de proprietari si administrarea condominiilor, a dispozitiilor Codului civil privind mandatul (art. 2009 si urmatoarele) si a Hotararii adunarii generale a proprietarilor nr. " & agn & " din " & FmtDt(ag) & ".", False, 10
    r = r + 1
    PLine wt, r, "I. PARTILE CONTRACTULUI", True, 10
    s = "Mandant: " & PAsNm(aid) & ", cu sediul in " & PAsAdr(aid)
    If cui <> "" Then s = s & ", CUI " & cui
    s = s & ", reprezentata prin " & rep & ", denumita in continuare mandant,"
    PLine wt, r, s, False, 10
    PLine wt, r, "si", False, 10
    s = "Mandatar: " & nm & ", domiciliat(a) in " & CellS(we, er, 6)
    If CellS(we, er, 7) <> "" Then s = s & ", " & CellS(we, er, 7)
    s = s & ", CNP " & CellS(we, er, 5) & ", ales(a) in functia de " & fn & ", denumit(a) in continuare mandatar,"
    PLine wt, r, s, False, 10
    PLine wt, r, "au convenit incheierea prezentului contract de mandat, in urmatoarele conditii:", False, 10
    r = r + 1
    PLine wt, r, "II. OBIECTUL CONTRACTULUI", True, 10
    PArt wt, r, ar, "Mandantul il imputerniceste pe mandatar sa exercite functia de " & fn & " in cadrul asociatiei si sa indeplineasca atributiile prevazute pentru aceasta functie de Legea nr. 196/2018, de statutul asociatiei si de hotararile adunarii generale a proprietarilor."
    PArt wt, r, ar, "Mandatarul actioneaza in numele si pe seama asociatiei, in limitele mandatului primit. Prezentul contract nu creeaza un raport de munca intre parti, iar mandatarul nu are calitatea de salariat al asociatiei."
    r = r + 1
    PLine wt, r, "III. DURATA MANDATULUI", True, 10
    If det Then
        PArt wt, r, ar, "Mandatul se acorda pentru perioada " & FmtDt(di) & " - " & FmtDt(df) & "."
    Else
        PArt wt, r, ar, "Mandatul se acorda de la data de " & FmtDt(di) & " si dureaza cat timp mandatarul este ales in functie de adunarea generala a proprietarilor, pana la expirarea mandatului functiei sau pana la incetarea contractului in conditiile prezentului contract."
    End If
    r = r + 1
    PLine wt, r, "IV. REMUNERATIA", True, 10
    PArt wt, r, ar, "Pentru exercitarea mandatului, mandatarul primeste o remuneratie lunara bruta de " & Format$(sal, "0.00") & " lei (" & SumaLitere(sal) & "), aprobata prin Hotararea adunarii generale a proprietarilor nr. " & agn & " din " & FmtDt(ag) & "."
    PArt wt, r, ar, "Remuneratia se plateste lunar, pana in data de " & zi & " a lunii urmatoare celei pentru care se datoreaza, in numerar sau prin virament bancar, din fondurile asociatiei."
    PArt wt, r, ar, "Remuneratia reprezinta venit asimilat salariilor (art. 76 alin. (2) din Codul fiscal). Mandantul retine si vireaza impozitul pe venit si contributiile sociale datorate, potrivit legii, si depune declaratia aferenta (D112)."
    r = r + 1
    PLine wt, r, "V. DREPTURILE SI OBLIGATIILE PARTILOR", True, 10
    PArt wt, r, ar, "Mandatarul se obliga sa exercite mandatul cu diligenta si buna-credinta, sa informeze comitetul executiv si adunarea generala despre actele indeplinite, sa prezinte rapoartele cerute de lege si sa nu depaseasca limitele mandatului primit."
    PArt wt, r, ar, "Mandatarul raspunde, potrivit legii, pentru prejudiciile cauzate asociatiei prin incalcarea obligatiilor sale. Mandatarul pastreaza confidentialitatea informatiilor si a datelor cu caracter personal ale proprietarilor, la care are acces."
    PArt wt, r, ar, "Mandantul se obliga sa puna la dispozitia mandatarului documentele si informatiile necesare, sa ramburseze cheltuielile justificate efectuate in interesul asociatiei, aprobate potrivit legii, si sa plateasca remuneratia."
    r = r + 1
    PLine wt, r, "VI. INCETAREA CONTRACTULUI", True, 10
    PArt wt, r, ar, "Contractul inceteaza: la expirarea duratei mandatului; prin revocarea mandatarului de catre adunarea generala a proprietarilor; prin renuntarea mandatarului, cu notificare scrisa transmisa cu 15 zile inainte; la pierderea calitatii in baza careia a fost ales; precum si in alte cazuri prevazute de lege."
    PArt wt, r, ar, "La incetare, mandatarul preda mandantului documentele si bunurile asociatiei aflate in posesia sa si prezinta o dare de seama a activitatii desfasurate."
    r = r + 1
    PLine wt, r, "VII. PROTECTIA DATELOR", True, 10
    PArt wt, r, ar, "Datele cu caracter personal ale mandatarului sunt prelucrate de mandant pentru executarea contractului si respectarea obligatiilor legale, in conformitate cu Regulamentul (UE) 2016/679."
    r = r + 1
    PLine wt, r, "VIII. DISPOZITII FINALE", True, 10
    PArt wt, r, ar, "Modificarea contractului se face prin act aditional, cu acordul partilor si cu respectarea hotararii adunarii generale. Litigiile se solutioneaza pe cale amiabila, iar in caz contrar de instanta competenta."
    PArt wt, r, ar, "Prezentul contract s-a incheiat in 2 exemplare, cate unul pentru fiecare parte, si produce efecte de la data de " & FmtDt(di) & "."
    r = r + 2
    PSign wt, r, "MANDANT," & vbLf & PAsNm(aid) & vbLf & "Reprezentant: ____________" & vbLf & "Semnatura si stampila: ____________", "MANDATAR," & vbLf & nm & vbLf & "Functia: " & fn & vbLf & "Semnatura: ____________"
    r = r + 1
    PLine wt, r, "Model completat automat din evidenta; verifica-l impreuna cu hotararea adunarii generale inainte de semnare.", False, 8
    PSetup wt, False, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea contractului de mandat: " & Err.Description, vbExclamation
End Sub

Private Function LoadBlkRows(ByVal ws As Worksheet, ByVal eid As String, ByVal aid As Long) As Long
    Dim v As Variant, n As Long, r As Long
    n = LoadBlk(ws, v, 21)
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) Then
            If VS(v, r, 3) = eid Then
                If VS(v, r, 16) = "Activ" Then LoadBlkRows = r
            End If
        End If
    Next r
End Function

Private Sub btnPcRe_Click()
    Dim aid As Long
    aid = SelAsId()
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    If CellS(DbWb.Worksheets(SH_CO), curPc, 4) = "MANDAT" Then
        DocMandat aid, curPc
        PMsg "Pc", "Contractul de mandat este in foaia TIPAR_MANDAT.", True
        Exit Sub
    End If
    DocCim aid, curPc
    PMsg "Pc", "Contractul este in foaia TIPAR_CIM.", True
End Sub

Private Sub btnPcFp_Click()
    Dim aid As Long, wc As Worksheet, er As Long, fr As Long, nrs As String, d As Date, ds As String
    aid = SelAsId()
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    Set wc = DbWb.Worksheets(SH_CO)
    If CellS(wc, curPc, 4) = "MANDAT" Then
        PMsg "Pc", "Contractul de mandat nu are fisa postului; atributiile sunt in contract.", False
        Exit Sub
    End If
    er = PEmpRow(CLng(CellD(wc, curPc, 3)))
    fr = FnRow(aid, CellS(wc, curPc, 11))
    nrs = CellS(wc, curPc, 5) & "/" & CellS(wc, curPc, 6)
    If CellDt(wc, curPc, 7, d) Then ds = FmtDt(d)
    DocFisaPost aid, fr, er, nrs, ds
    PMsg "Pc", "Fisa postului este in foaia TIPAR_FISAPOST.", True
End Sub

Private Sub btnPcReg_Click()
    Dim s As String, d As Date, wc As Worksheet
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    s = InputBox("Data transmiterii in REGES (zz.ll.aaaa):", "REGES", FmtDt(Date))
    If s = "" Then Exit Sub
    If Not ParseDt(s, d) Then
        PMsg "Pc", "Data nu este valida.", False
        Exit Sub
    End If
    Set wc = DbWb.Worksheets(SH_CO)
    wc.Cells(curPc, 15).Value = d
    wc.Cells(curPc, 15).NumberFormat = "dd.mm.yyyy"
    PMsg "Pc", "S-a notat transmiterea in REGES la " & FmtDt(d) & ".", True
End Sub

Private Sub btnPcInc_Click()
    Dim s As String, d As Date, wc As Worksheet, we As Worksheet, er As Long, mt As String
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    Set wc = DbWb.Worksheets(SH_CO)
    If CellS(wc, curPc, 16) <> "Activ" Then
        PMsg "Pc", "Contractul selectat este deja incetat.", False
        Exit Sub
    End If
    s = InputBox("Data incetarii contractului (zz.ll.aaaa):", "Incetare contract", FmtDt(Date))
    If s = "" Then Exit Sub
    If Not ParseDt(s, d) Then
        PMsg "Pc", "Data nu este valida.", False
        Exit Sub
    End If
    mt = InputBox("Motivul incetarii (ex.: demisie art. 81; acordul partilor art. 55 lit. b; expirarea termenului art. 56; concediere):", "Incetare contract", "Demisie (art. 81)")
    wc.Cells(curPc, 16).Value = "Incetat"
    wc.Cells(curPc, 17).Value = d
    wc.Cells(curPc, 17).NumberFormat = "dd.mm.yyyy"
    wc.Cells(curPc, 18).Value = mt
    er = PEmpRow(CLng(CellD(wc, curPc, 3)))
    If er > 0 Then
        Set we = DbWb.Worksheets(SH_AN)
        we.Cells(er, 16).Value = "Incetat"
        we.Cells(er, 17).Value = d
        we.Cells(er, 17).NumberFormat = "dd.mm.yyyy"
    End If
    RefreshPc
    PMsg "Pc", "Contractul a fost marcat ca incetat la " & FmtDt(d) & ". Angajatul este trecut ca Incetat; transmite si in REGES.", True
End Sub

Private Sub btnPcDel_Click()
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi inregistrarea contractului? Numarul lui nu va mai fi refolosit automat.", vbYesNo + vbQuestion, "Stergere contract") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_CO).Rows(curPc).Delete
    RefreshPc
    PMsg "Pc", "Inregistrarea a fost stearsa.", True
End Sub

' ---------------- adeverinte ----------------

Private Sub RefreshPa()
    Dim aid As Long, ws As Worksheet, v As Variant, n As Long, r As Long, k As Long, d As Date, er As Long, old As Boolean, t As String
    aid = SelAsId()
    old = busy
    busy = True
    Ctl("lstPa").Clear
    paN = 0
    curPa = 0
    ReDim paRw(0 To 0)
    If aid = 0 Then
        Ctl("lblPaTitle").Caption = "Adeverinte - selecteaza mai intai asociatia (bara de sus)"
        Ctl("cboPaAng").Clear
        busy = old
        Exit Sub
    End If
    Ctl("lblPaTitle").Caption = "Adeverinte - " & PAsNm(aid)
    busy = old
    PEmpCombo "cboPaAng", aid, False
    busy = True
    If Ctl("cboPaAng").ListCount > 0 Then Ctl("cboPaAng").ListIndex = 0
    Set ws = DbWb.Worksheets(SH_AD)
    n = LoadBlk(ws, v, 10)
    ReDim paRw(0 To IIf(n > 1, n, 1))
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) Then
            er = PEmpRow(CLng(VD(v, r, 6)))
            Ctl("lstPa").AddItem VS(v, r, 3) & "/" & VS(v, r, 4)
            k = Ctl("lstPa").ListCount - 1
            If VDt(v, r, 5, d) Then Ctl("lstPa").List(k, 1) = FmtDt(d)
            If er > 0 Then Ctl("lstPa").List(k, 2) = PEmpNm(er)
            t = VS(v, r, 7)
            If VS(v, r, 10) <> "" Then t = t & " (ANULATA)"
            Ctl("lstPa").List(k, 3) = t
            Ctl("lstPa").List(k, 4) = VS(v, r, 8)
            paRw(k) = r
            paN = paN + 1
        End If
    Next r
    SetT "txtPaLuni", "6"
    SetT "txtPaData", FmtDt(Date)
    SetT "txtPaScop", ""
    busy = old
    PMsg "Pa", "", True
End Sub

Private Sub lstPa_Click()
    If busy Then Exit Sub
    If Ctl("lstPa").ListIndex < 0 Then Exit Sub
    curPa = paRw(Ctl("lstPa").ListIndex)
End Sub

Private Function PcLastOf(ByVal aid As Long, ByVal eid As String) As Long
    Dim v As Variant, n As Long, r As Long
    n = LoadBlk(DbWb.Worksheets(SH_CO), v, 21)
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) Then
            If VS(v, r, 3) = eid Then PcLastOf = r
        End If
    Next r
End Function

Private Function Vechime(ByVal d1 As Date, ByVal d2 As Date) As String
    Dim m As Long, z As Long
    If d2 < d1 Then
        Vechime = "0 zile"
        Exit Function
    End If
    m = DateDiff("m", d1, d2)
    If DateAdd("m", m, d1) > d2 Then m = m - 1
    z = CLng(d2 - DateAdd("m", m, d1)) + 1
    Vechime = CStr(m \ 12) & " ani, " & CStr(m Mod 12) & " luni, " & CStr(z) & " zile"
End Function

Private Sub btnPaEmit_Click()
    Dim aid As Long, er As Long, ws As Worksheet, d As Date, r As Long, an As Long, tip As String, nl As Long
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pa", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    er = PCboEmp("cboPaAng")
    If er = 0 Then
        PMsg "Pa", "Alege angajatul.", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPaData"), d) Then
        PMsg "Pa", "Data eliberarii nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    tip = Ctl("cboPaTip").Text
    nl = 0
    If Left$(tip, 20) = "Adeverinta de venit " Then
        If Not IsInt(Gt("txtPaLuni")) Then
            PMsg "Pa", "Completeaza numarul de luni.", False
            Exit Sub
        End If
        nl = CLng(Gt("txtPaLuni"))
        If nl < 1 Or nl > 36 Then
            PMsg "Pa", "Numarul de luni trebuie sa fie intre 1 si 36.", False
            Exit Sub
        End If
    End If
    Set ws = DbWb.Worksheets(SH_AD)
    an = Year(d)
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = NewId(ws)
    ws.Cells(r, 2).Value = aid
    ws.Cells(r, 3).Value = NextNo(SH_AD, aid, 4, 3, an, 0, "")
    ws.Cells(r, 4).Value = an
    ws.Cells(r, 5).Value = d
    ws.Cells(r, 5).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 6).Value = CLng(CellD(DbWb.Worksheets(SH_AN), er, 1))
    ws.Cells(r, 7).Value = tip
    ws.Cells(r, 8).Value = Gt("txtPaScop")
    ws.Cells(r, 9).Value = nl
    RefreshPa
    DocAdev aid, r
    PMsg "Pa", "Adeverinta nr. " & CellS(ws, r, 3) & "/" & CellS(ws, r, 4) & " a fost inregistrata si este in foaia TIPAR_ADEVERINTA.", True
End Sub

Private Sub btnPaRe_Click()
    If curPa = 0 Then
        PMsg "Pa", "Alege o adeverinta din lista.", False
        Exit Sub
    End If
    DocAdev SelAsId(), curPa
    PMsg "Pa", "Adeverinta este in foaia TIPAR_ADEVERINTA.", True
End Sub

Private Sub btnPaAn_Click()
    If curPa = 0 Then
        PMsg "Pa", "Alege o adeverinta din lista.", False
        Exit Sub
    End If
    If MsgBox("Anulezi adeverinta selectata?", vbYesNo + vbQuestion, "Anulare") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_AD).Cells(curPa, 10).Value = "DA"
    RefreshPa
    PMsg "Pa", "Adeverinta a fost marcata ca anulata (numarul ramane in registru).", True
End Sub

Private Sub DocAdev(ByVal aid As Long, ByVal ar As Long)
    Dim wa As Worksheet, we As Worksheet, wc As Worksheet, wt As Worksheet, er As Long, r As Long, cr As Long, prev As Object
    Dim nm As String, s As String, tip As String, d As Date, di As Date, df As Date, nl As Long, cui As String
    Dim sv As Worksheet, v As Variant, n As Long, k As Long, j As Long, best As Long, x As Date, bx As Date, used() As Boolean
    Dim tb As Double, tn As Double, tc As Double, tcs As Double, ti As Double, cnt As Long, ok As Boolean
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wa = DbWb.Worksheets(SH_AD)
    Set we = DbWb.Worksheets(SH_AN)
    Set wc = DbWb.Worksheets(SH_CO)
    er = PEmpRow(CLng(CellD(wa, ar, 6)))
    If er = 0 Then
        FastOff
        MsgBox "Angajatul nu mai exista.", vbExclamation
        Exit Sub
    End If
    nm = PEmpNm(er)
    tip = CellS(wa, ar, 7)
    CellDt wa, ar, 5, d
    nl = CLng(CellD(wa, ar, 9))
    cui = CellS(WsA(), AsRowOf(aid), 3)
    cr = PcLastOf(aid, CellS(we, er, 1))
    Set wt = PTipar("TIPAR_ADEVERINTA")
    PDocCols wt
    r = 1
    PLine wt, r, PAsNm(aid), True, 13
    PLine wt, r, AsInfo(aid), False, 9
    r = r + 2
    PLine wt, r, "ADEVERINTA", True, 16
    PLine wt, r, "Nr. " & CellS(wa, ar, 3) & "/" & CellS(wa, ar, 4) & " din " & FmtDt(d), True, 11
    If CellS(wa, ar, 10) <> "" Then PLine wt, r, "ANULATA", True, 12
    r = r + 1
    s = "Prin prezenta se adevereste ca " & PTitlu(CellS(we, er, 5)) & " " & nm
    If CellS(we, er, 5) <> "" Then s = s & ", CNP " & CellS(we, er, 5)
    If Left$(tip, 20) = "Adeverinta de salari" Then
        s = s & ", este angajat(a) al " & PAsNm(aid)
        If cui <> "" Then s = s & " (CUI " & cui & ")"
        s = s & ", cu sediul in " & PAsAdr(aid) & ", "
        If cr > 0 Then
            CellDt wc, cr, 9, di
            s = s & "in baza " & IIf(CellS(wc, cr, 4) = "MANDAT", "contractului de mandat nr. ", "contractului individual de munca nr. ") & CellS(wc, cr, 5) & "/" & CellS(wc, cr, 6) & " din " & Format$(CDate(wc.Cells(cr, 7).Value), "dd.mm.yyyy") & ", incheiat pe durata " & LCase$(CellS(wc, cr, 8)) & ", incepand cu " & FmtDt(di)
        Else
            CellDt we, er, 11, di
            s = s & "incepand cu " & FmtDt(di)
        End If
        s = s & ", in functia de " & CellS(we, er, 10) & ", cu norma de " & CStr(CLng(CellD(we, er, 13))) & " ore pe zi, salariul de baza lunar brut fiind de " & Format$(CellD(we, er, 12), "0.00") & " lei."
        PLine wt, r, s, False, 11
        If CellS(we, er, 16) = "Incetat" Then
            If CellDt(we, er, 17, df) Then PLine wt, r, "Contractul a incetat la data de " & FmtDt(df) & ".", False, 11
        Else
            PLine wt, r, "La data eliberarii prezentei adeverinte, contractul este in derulare.", False, 11
        End If
    ElseIf Left$(tip, 20) = "Adeverinta de vechim" Then
        CellDt we, er, 11, di
        If CellS(we, er, 16) = "Incetat" And CellDt(we, er, 17, df) Then
            s = s & " a fost angajat(a) al " & PAsNm(aid) & " in perioada " & FmtDt(di) & " - " & FmtDt(df)
        Else
            df = d
            s = s & " este angajat(a) al " & PAsNm(aid) & " din data de " & FmtDt(di)
        End If
        s = s & ", in functia de " & CellS(we, er, 10) & ". Vechimea la asociatie este de " & Vechime(di, df) & " (la data de " & FmtDt(df) & ")."
        PLine wt, r, s, False, 11
    Else
        s = s & ", este angajat(a) al " & PAsNm(aid) & " in functia de " & CellS(we, er, 10) & ". Veniturile salariale realizate in ultimele luni calculate sunt:"
        PLine wt, r, s, False, 11
        r = r + 1
        wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Value = Array("Luna", "Brut (lei)", "CAS (lei)", "CASS (lei)", "Impozit (lei)", "Net (lei)")
        wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Font.Bold = True
        wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Interior.Color = RGB(221, 235, 247)
        k = r
        Set sv = DbWb.Worksheets(SH_SP)
        n = LoadBlk(sv, v, 20)
        ReDim used(0 To IIf(n > 1, n, 1))
        For j = 1 To nl
            best = 0
            For cr = 2 To n
                If Not used(cr) Then
                    If VS(v, cr, 1) = CStr(aid) Then
                        If VS(v, cr, 3) = CellS(we, er, 1) Then
                            If VDt(v, cr, 2, x) Then
                                If x <= d Then
                                    If best = 0 Then
                                        best = cr
                                        bx = x
                                    ElseIf x > bx Then
                                        best = cr
                                        bx = x
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next cr
            If best > 0 Then
                used(best) = True
                r = r + 1
                wt.Cells(r, 1).NumberFormat = "@"
                wt.Cells(r, 1).Value = Format$(bx, "mm.yyyy")
                wt.Cells(r, 2).Value = VD(v, best, 9)
                wt.Cells(r, 3).Value = VD(v, best, 12)
                wt.Cells(r, 4).Value = VD(v, best, 13)
                wt.Cells(r, 5).Value = VD(v, best, 16)
                wt.Cells(r, 6).Value = VD(v, best, 17)
                tb = tb + VD(v, best, 9)
                tc = tc + VD(v, best, 12)
                tcs = tcs + VD(v, best, 13)
                ti = ti + VD(v, best, 16)
                tn = tn + VD(v, best, 17)
                cnt = cnt + 1
            End If
        Next j
        r = r + 1
        wt.Cells(r, 1).Value = "TOTAL"
        wt.Cells(r, 2).Value = tb
        wt.Cells(r, 3).Value = tc
        wt.Cells(r, 4).Value = tcs
        wt.Cells(r, 5).Value = ti
        wt.Cells(r, 6).Value = tn
        wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Font.Bold = True
        wt.Range(wt.Cells(k + 1, 2), wt.Cells(r, 6)).NumberFormat = "#,##0"
        wt.Range(wt.Cells(k, 1), wt.Cells(r, 6)).Borders.LineStyle = 1
        r = r + 1
        If cnt < nl Then PLine wt, r, "Pentru lunile nementionate statul de plata nu este calculat in evidenta (" & CStr(cnt) & " din " & CStr(nl) & " luni solicitate).", False, 9
    End If
    s = CellS(wa, ar, 8)
    If s <> "" Then
        r = r + 1
        PLine wt, r, "Prezenta s-a eliberat la cererea salariatului, pentru a-i servi la " & s & ".", False, 11
    End If
    r = r + 2
    PSign wt, r, "PRESEDINTE," & vbLf & RolName(aid, "pres") & vbLf & "Semnatura si stampila: ____________", "ADMINISTRATOR," & vbLf & RolName(aid, "adm") & vbLf & "Semnatura: ____________"
    PSetup wt, False, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea adeverintei: " & Err.Description, vbExclamation
End Sub

' ============================================================
'  Conducere, mandate, procese-verbale si corespondenta
' ============================================================

Private Function RgSheet(ByVal k As Long) As Worksheet
    Dim aid As Long, nm As String
    aid = SelAsId()
    nm = CellS(WsA(), AsRowOf(aid), 2)
    Select Case k
        Case 1
            Set RgSheet = EnsureRegSheet("MANDATE_" & aid, "MANDATE, ATESTAT, CAZIER SI GARANTII - " & nm, _
                Array("Persoana", "Functia (Presedinte / Comitet / Cenzor / Administrator)", "Inceput mandat", "Sfarsit mandat", "Cazier depus la (max 5 zile dupa AG)", "Atestat administrator valabil pana la", "Garantie cenzor (lei)", "Observatii"), _
                Array(30, 28, 14, 14, 16, 18, 14, 30), _
                "Art. 46: mandat maxim 4 ani; cazier in 5 zile de la AG; art. 60: garantie cenzor; art. 64: atestat valabil 4 ani. Din aceste date se calculeaza foaia TERMENE.")
        Case 2
            Set RgSheet = EnsureRegSheet("PV_" & aid, "REGISTRUL UNIC DE PROCESE-VERBALE (AG, comitet executiv, cenzori) - " & nm, _
                Array("Nr.", "Data sedintei", "Organ", "Convocare afisata la", "Prezenta / cvorum (%)", "Ordinea de zi si hotararile adoptate", "Hotarari afisate la", "Semnat de presedinte si cenzori", "Observatii"), _
                Array(6, 13, 20, 14, 14, 70, 13, 16, 24), _
                "Art. 16, 47-49, 55 Legea 196/2018: AG ordinara cel putin o data pe an (primul trimestru); comitetul se intruneste lunar; hotararile se afiseaza in 7 zile.")
        Case Else
            Set RgSheet = EnsureRegSheet("COR_" & aid, "REGISTRUL DE CORESPONDENTA (intrari / iesiri) - " & nm, _
                Array("Nr. inregistrare", "Data", "Sens", "Expeditor / destinatar", "Obiectul", "Rezolvare / raspuns trimis", "Data raspunsului", "Observatii"), _
                Array(14, 12, 10, 30, 40, 40, 14, 30), _
                "Registru intern de intrari si iesiri. Se completeaza din ecranul Conducere, mandate, procese-verbale si corespondenta.")
    End Select
End Function

Private Function RgLast(ByVal ws As Worksheet) As Long
    RgLast = LastRow(ws)
    If RgLast < 4 Then RgLast = 4
End Function

Private Function DtTxt(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim d As Date
    If CellDt(ws, r, c, d) Then
        DtTxt = Format$(d, "dd.mm.yyyy")
    Else
        DtTxt = CellS(ws, r, c)
    End If
End Function

Private Sub PutDt(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal t As String)
    Dim d As Date
    If Trim$(t) = "" Then
        ws.Cells(r, c).ClearContents
    Else
        If ParseDt(t, d) Then
            ws.Cells(r, c).Value = d
            ws.Cells(r, c).NumberFormat = "dd.mm.yyyy"
        End If
    End If
End Sub

Private Function DtBad(ByVal t As String) As Boolean
    Dim d As Date
    If Trim$(t) = "" Then Exit Function
    DtBad = Not ParseDt(t, d)
End Function

Private Sub RgMsg(ByVal nm As String, ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl(nm).ForeColor = RGB(0, 120, 0)
    Else
        Ctl(nm).ForeColor = RGB(160, 0, 0)
    End If
    Ctl(nm).Caption = t
End Sub

Private Sub BuildRg(ByVal pg As Object)
    Dim c As Object, p As Object, i As Long
    Set frRg = FrameOver(pg, "frRg")
    Set c = MkLbl(frRg, "lblRgTitle", "Conducerea asociatiei, procese-verbale si corespondenta", 10, 6, 620, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set btnRgBack = MkBtn(frRg, "btnRgBack", "<< Inapoi la Documente", 640, 3, 184, 22)
    Set btnRgN1 = MkBtn(frRg, "btnRgN1", "1. Conducere si mandate", 10, 30, 190, 26)
    Set btnRgN2 = MkBtn(frRg, "btnRgN2", "2. Procese-verbale si sedinte", 206, 30, 200, 26)
    Set btnRgN3 = MkBtn(frRg, "btnRgN3", "3. Corespondenta", 412, 30, 160, 26)
    Set btnRgN4 = MkBtn(frRg, "btnRgN4", "4. Documente de adus pe functii", 578, 30, 246, 26)

    ' ----- panou 1: conducere si mandate
    Set pnMd = frRg.Controls.Add("Forms.Frame.1", "pnMd", True)
    Set p = pnMd
    p.Left = 0
    p.Top = 62
    p.Width = 832
    p.Height = 350
    p.Caption = ""
    p.BackColor = &H8000000F
    p.SpecialEffect = 0
    p.BorderStyle = 0
    reg.Add p, "pnMd"
    MkLbl p, "lbMd1", "Persoana (nume si prenume)", 10, 4, 300, 12
    MkTxt p, "txtMdPers", 10, 17, 300, 18
    MkLbl p, "lbMd2", "Functia", 320, 4, 200, 12
    Set c = MkCbo(p, "cboMdFunc", 320, 17, 200, 18, False)
    c.AddItem "Presedinte"
    c.AddItem "Membru comitet executiv"
    c.AddItem "Cenzor"
    c.AddItem "Administrator"
    MkLbl p, "lbMd3", "Inceput mandat (zz.ll.aaaa)", 530, 4, 140, 12
    MkTxt p, "txtMdIn", 530, 17, 140, 18
    MkLbl p, "lbMd4", "Sfarsit mandat (zz.ll.aaaa)", 680, 4, 140, 12
    MkTxt p, "txtMdSf", 680, 17, 140, 18
    MkLbl p, "lbMd5", "Cazier judiciar depus la", 10, 44, 150, 12
    MkTxt p, "txtMdCaz", 10, 57, 150, 18
    MkLbl p, "lbMd6", "Atestat administrator valabil pana la", 170, 44, 210, 12
    MkTxt p, "txtMdAt", 170, 57, 150, 18
    MkLbl p, "lbMd7", "Garantie cenzor (lei)", 330, 44, 140, 12
    MkTxt p, "txtMdGar", 330, 57, 130, 18
    MkLbl p, "lbMd8", "Observatii", 470, 44, 350, 12
    MkTxt p, "txtMdObs", 470, 57, 350, 18
    Set btnMdNew = MkBtn(p, "btnMdNew", "Inregistrare noua", 10, 84, 140, 20)
    Set btnMdDel = MkBtn(p, "btnMdDel", "Sterge inregistrarea", 156, 84, 150, 20)
    MkLbl p, "lblMdMsg", "", 316, 87, 504, 14
    Set c = MkLbl(p, "lblMdSum", "", 10, 112, 810, 14)
    c.Font.Bold = True
    ColHead p, "hM", 140, 12, "Persoana", 186
    ColHead p, "hM", 140, 202, "Functia", 146
    ColHead p, "hM", 140, 352, "Inceput mandat", 76
    ColHead p, "hM", 140, 432, "Sfarsit mandat", 76
    ColHead p, "hM", 140, 512, "Atestat valabil pana la", 96
    ColHead p, "hM", 140, 612, "Stare documente", 200
    Set lstMd = p.Controls.Add("Forms.ListBox.1", "lstMd", True)
    lstMd.Left = 10
    lstMd.Top = 154
    lstMd.Width = 812
    lstMd.Height = 186
    lstMd.ColumnCount = 6
    lstMd.ColumnWidths = "190;150;80;80;100;190"
    reg.Add lstMd, "lstMd"

    ' ----- panou 2: procese-verbale
    Set pnPv = frRg.Controls.Add("Forms.Frame.1", "pnPv", True)
    Set p = pnPv
    p.Left = 0
    p.Top = 62
    p.Width = 832
    p.Height = 350
    p.Caption = ""
    p.BackColor = &H8000000F
    p.SpecialEffect = 0
    p.BorderStyle = 0
    reg.Add p, "pnPv"
    MkLbl p, "lbPv1", "Data sedintei", 10, 4, 110, 12
    MkTxt p, "txtPvData", 10, 17, 110, 18
    MkLbl p, "lbPv2", "Organul", 130, 4, 200, 12
    Set c = MkCbo(p, "cboPvOrgan", 130, 17, 200, 18, False)
    c.AddItem "AG ordinara"
    c.AddItem "AG extraordinara"
    c.AddItem "Comitet executiv"
    c.AddItem "Cenzori"
    c.AddItem "Control inopinat"
    MkLbl p, "lbPv3", "Convocare afisata la", 340, 4, 150, 12
    MkTxt p, "txtPvConv", 340, 17, 150, 18
    MkLbl p, "lbPv4", "Prezenta / cvorum (%)", 500, 4, 140, 12
    MkTxt p, "txtPvPrez", 500, 17, 140, 18
    MkLbl p, "lbPv5", "Semnat de presedinte si cenzori", 650, 4, 172, 12
    Set c = MkCbo(p, "cboPvSem", 650, 17, 170, 18, False)
    c.AddItem "Da"
    c.AddItem "Nu"
    MkLbl p, "lbPv6", "Ordinea de zi si hotararile adoptate", 10, 44, 480, 12
    Set c = MkTxt(p, "txtPvOrd", 10, 57, 480, 50)
    c.MultiLine = True
    c.EnterKeyBehavior = True
    c.ScrollBars = 2
    MkLbl p, "lbPv7", "Hotarari afisate la", 500, 44, 150, 12
    MkTxt p, "txtPvHot", 500, 57, 150, 18
    MkLbl p, "lbPv8", "Observatii", 660, 44, 160, 12
    MkTxt p, "txtPvObs", 660, 57, 160, 18
    Set btnPvNew = MkBtn(p, "btnPvNew", "Inregistrare noua", 500, 84, 140, 20)
    Set btnPvDel = MkBtn(p, "btnPvDel", "Sterge inregistrarea", 646, 84, 150, 20)
    Set c = MkLbl(p, "lblPvMsg", "", 10, 112, 810, 14)
    Set c = MkLbl(p, "lblPvAg", "", 10, 126, 810, 14)
    c.Font.Bold = True
    ColHead p, "hP", 156, 12, "Nr.", 34
    ColHead p, "hP", 156, 48, "Data sedintei", 78
    ColHead p, "hP", 156, 128, "Organul", 148
    ColHead p, "hP", 156, 278, "Convocare afisata la", 94
    ColHead p, "hP", 156, 374, "Hotarari afisate la", 98
    ColHead p, "hP", 156, 474, "Semnat", 68
    ColHead p, "hP", 156, 544, "Ordinea de zi si hotararile", 270
    Set lstPv = p.Controls.Add("Forms.ListBox.1", "lstPv", True)
    lstPv.Left = 10
    lstPv.Top = 168
    lstPv.Width = 812
    lstPv.Height = 172
    lstPv.ColumnCount = 7
    lstPv.ColumnWidths = "36;80;150;96;100;70;270"
    reg.Add lstPv, "lstPv"

    ' ----- panou 3: corespondenta
    Set pnCo = frRg.Controls.Add("Forms.Frame.1", "pnCo", True)
    Set p = pnCo
    p.Left = 0
    p.Top = 62
    p.Width = 832
    p.Height = 350
    p.Caption = ""
    p.BackColor = &H8000000F
    p.SpecialEffect = 0
    p.BorderStyle = 0
    reg.Add p, "pnCo"
    MkLbl p, "lbCo1", "Nr. inregistrare (automat)", 10, 4, 130, 12
    Set c = MkTxt(p, "txtCoNr", 10, 17, 130, 18)
    c.Locked = True
    MkLbl p, "lbCo2", "Data", 150, 4, 110, 12
    MkTxt p, "txtCoData", 150, 17, 110, 18
    MkLbl p, "lbCo3", "Sens", 270, 4, 100, 12
    Set c = MkCbo(p, "cboCoSens", 270, 17, 100, 18, False)
    c.AddItem "Intrare"
    c.AddItem "Iesire"
    MkLbl p, "lbCo4", "Expeditor / destinatar", 380, 4, 300, 12
    MkTxt p, "txtCoPart", 380, 17, 290, 18
    MkLbl p, "lbCo5", "Data raspunsului", 680, 4, 140, 12
    MkTxt p, "txtCoDr", 680, 17, 140, 18
    MkLbl p, "lbCo6", "Obiectul", 10, 44, 400, 12
    MkTxt p, "txtCoObj", 10, 57, 400, 18
    MkLbl p, "lbCo7", "Rezolvare / raspuns trimis", 420, 44, 400, 12
    MkTxt p, "txtCoRez", 420, 57, 400, 18
    MkLbl p, "lbCo8", "Observatii", 10, 84, 400, 12
    MkTxt p, "txtCoObs", 10, 97, 810, 18
    Set btnCoNew = MkBtn(p, "btnCoNew", "Inregistrare noua", 10, 124, 140, 20)
    Set btnCoDel = MkBtn(p, "btnCoDel", "Sterge inregistrarea", 156, 124, 150, 20)
    MkLbl p, "lblCoMsg", "", 316, 127, 504, 14
    ColHead p, "hC", 164, 12, "Nr. inregistrare", 56
    ColHead p, "hC", 164, 72, "Data", 76
    ColHead p, "hC", 164, 152, "Sens", 66
    ColHead p, "hC", 164, 222, "Expeditor / destinatar", 186
    ColHead p, "hC", 164, 412, "Obiectul", 216
    ColHead p, "hC", 164, 632, "Data raspunsului", 86
    ColHead p, "hC", 164, 722, "Stare", 96
    Set lstCo = p.Controls.Add("Forms.ListBox.1", "lstCo", True)
    lstCo.Left = 10
    lstCo.Top = 178
    lstCo.Width = 812
    lstCo.Height = 162
    lstCo.ColumnCount = 7
    lstCo.ColumnWidths = "60;80;70;190;220;90;96"
    reg.Add lstCo, "lstCo"

    ' ----- panou 4: documente de adus
    Set pnNt = frRg.Controls.Add("Forms.Frame.1", "pnNt", True)
    Set p = pnNt
    p.Left = 0
    p.Top = 62
    p.Width = 832
    p.Height = 350
    p.Caption = ""
    p.BackColor = &H8000000F
    p.SpecialEffect = 0
    p.BorderStyle = 0
    reg.Add p, "pnNt"
    MkLbl p, "lbNt1", "Functia", 10, 4, 260, 12
    Set cboNtF = MkCbo(p, "cboNtF", 10, 17, 260, 18, False)
    cboNtF.AddItem "Presedinte"
    cboNtF.AddItem "Comitet executiv (membri)"
    cboNtF.AddItem "Cenzor"
    cboNtF.AddItem "Administrator"
    Set c = MkTxt(p, "txtNtText", 10, 44, 812, 296)
    c.MultiLine = True
    c.ScrollBars = 2
    c.Locked = True
    c.WordWrap = True
    c.BackColor = RGB(255, 255, 240)
    frRg.Visible = False
End Sub

Private Sub OpenCond()
    Dim aid As Long
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    RgSheet 2
    RgSheet 3
    SeedMandate RgSheet(1), aid
    Ctl("lblRgTitle").Caption = "Conducerea asociatiei, procese-verbale si corespondenta - " & CellS(WsA(), AsRowOf(aid), 2)
    frDc.Visible = False
    frRg.Visible = True
    frRg.ZOrder 0
    mdSel = 0
    pvSel = 0
    coSel = 0
    RgShow 1
End Sub

Private Sub SeedMandate(ByVal wm As Worksheet, ByVal aid As Long)
    Dim r As Long, v As Variant, k As Long, s As String, p As Long
    If CellS(wm, 5, 1) <> "" Then Exit Sub
    r = 5
    If RolGet(aid, "pres") <> "" Then
        wm.Cells(r, 1).Value = RolGet(aid, "pres")
        wm.Cells(r, 2).Value = "Presedinte"
        r = r + 1
    End If
    v = Split(RolGet(aid, "com"), ";")
    For k = 0 To UBound(v)
        s = Trim$(CStr(v(k)))
        If s <> "" Then
            p = InStr(s, "|")
            If p > 0 Then s = Left$(s, p - 1)
            wm.Cells(r, 1).Value = s
            wm.Cells(r, 2).Value = "Membru comitet executiv"
            r = r + 1
        End If
    Next k
    If RolGet(aid, "cen") <> "" Then
        wm.Cells(r, 1).Value = RolGet(aid, "cen")
        wm.Cells(r, 2).Value = "Cenzor"
        r = r + 1
    End If
    If RolGet(aid, "adm") <> "" Then
        wm.Cells(r, 1).Value = RolGet(aid, "adm")
        wm.Cells(r, 2).Value = "Administrator"
    End If
End Sub

Private Sub RgShow(ByVal k As Long)
    Dim i As Long, c As Object
    rgSub = k
    pnMd.Visible = (k = 1)
    pnPv.Visible = (k = 2)
    pnCo.Visible = (k = 3)
    pnNt.Visible = (k = 4)
    For i = 1 To 4
        Set c = Ctl("btnRgN" & CStr(i))
        If i = k Then
            c.BackColor = RGB(31, 78, 121)
            c.ForeColor = RGB(255, 255, 255)
        Else
            c.BackColor = RGB(217, 217, 217)
            c.ForeColor = RGB(0, 0, 0)
        End If
    Next i
    Select Case k
        Case 1: RgLoadMd
        Case 2: RgLoadPv
        Case 3: RgLoadCo
        Case 4: NtShow
    End Select
    ApplyAsUi
End Sub

Private Sub btnDcCond_Click()
    OpenCond
End Sub

Private Sub btnRgBack_Click()
    frRg.Visible = False
    frDc.Visible = True
    frDc.ZOrder 0
    ApplyAsUi
End Sub

Private Sub btnRgN1_Click()
    RgShow 1
End Sub

Private Sub btnRgN2_Click()
    RgShow 2
End Sub

Private Sub btnRgN3_Click()
    RgShow 3
End Sub

Private Sub btnRgN4_Click()
    RgShow 4
End Sub

Private Sub btnRgSalv_Click()
    Select Case rgSub
        Case 1: SaveMd
        Case 2: SavePv
        Case 3: SaveCo
        Case Else
            Ctl("lbNt1").Caption = "Functia (aceasta pagina este informativa, nu are ce salva)"
    End Select
End Sub

' ---------- mandate ----------

Private Function MdStare(ByVal ws As Worksheet, ByVal r As Long) As String
    Dim d As Date, s As String, fn As String
    fn = CellS(ws, r, 2)
    If CellDt(ws, r, 4, d) Then
        If d < Date Then
            s = "Mandat expirat"
        ElseIf d < Date + 60 Then
            s = "Mandatul expira in curand"
        End If
    End If
    If CellS(ws, r, 5) = "" Then
        If s <> "" Then s = s & "; "
        s = s & "Cazier nedepus"
    End If
    If fn = "Administrator" Then
        If CellDt(ws, r, 6, d) Then
            If d < Date Then
                If s <> "" Then s = s & "; "
                s = s & "ATESTAT EXPIRAT"
            ElseIf d < Date + 90 Then
                If s <> "" Then s = s & "; "
                s = s & "Atestatul expira in curand"
            End If
        Else
            If s <> "" Then s = s & "; "
            s = s & "Atestat lipsa"
        End If
    End If
    If s = "" Then s = "In regula"
    MdStare = s
End Function

Private Sub RgLoadMd()
    Dim ws As Worksheet, r As Long, n As Long, i As Long, bad As Long, st As String
    Set ws = RgSheet(1)
    Ctl("lstMd").Clear
    n = RgLast(ws)
    i = 0
    For r = 5 To n
        If CellS(ws, r, 1) <> "" And i < 300 Then
            Ctl("lstMd").AddItem CellS(ws, r, 1)
            Ctl("lstMd").List(i, 1) = CellS(ws, r, 2)
            Ctl("lstMd").List(i, 2) = DtTxt(ws, r, 3)
            Ctl("lstMd").List(i, 3) = DtTxt(ws, r, 4)
            Ctl("lstMd").List(i, 4) = DtTxt(ws, r, 6)
            st = MdStare(ws, r)
            Ctl("lstMd").List(i, 5) = st
            If st <> "In regula" Then bad = bad + 1
            mdRw(i) = r
            i = i + 1
        End If
    Next r
    If i = 0 Then
        RgMsg "lblMdSum", "Nu este introdusa nicio persoana. Completeaza campurile de sus si apasa Salveaza.", False
    ElseIf bad > 0 Then
        RgMsg "lblMdSum", "ATENTIE: " & bad & " persoane au documente lipsa sau expirate (vezi coloana Stare documente).", False
    Else
        RgMsg "lblMdSum", "Toate persoanele din conducere au documentele in regula.", True
    End If
    MdClear
End Sub

Private Sub MdClear()
    mdSel = 0
    SetT "txtMdPers", ""
    Ctl("cboMdFunc").ListIndex = -1
    SetT "txtMdIn", ""
    SetT "txtMdSf", ""
    SetT "txtMdCaz", ""
    SetT "txtMdAt", ""
    SetT "txtMdGar", ""
    SetT "txtMdObs", ""
End Sub

Private Sub btnMdNew_Click()
    Ctl("lstMd").ListIndex = -1
    MdClear
    RgMsg "lblMdMsg", "Completeaza datele noii persoane si apasa Salveaza.", True
End Sub

Private Sub lstMd_Click()
    Dim i As Long, ws As Worksheet, r As Long, k As Long
    i = Ctl("lstMd").ListIndex
    If i < 0 Then Exit Sub
    r = mdRw(i)
    Set ws = RgSheet(1)
    mdSel = r
    SetT "txtMdPers", CellS(ws, r, 1)
    Ctl("cboMdFunc").ListIndex = -1
    For k = 0 To Ctl("cboMdFunc").ListCount - 1
        If Ctl("cboMdFunc").List(k) = CellS(ws, r, 2) Then Ctl("cboMdFunc").ListIndex = k
    Next k
    SetT "txtMdIn", DtTxt(ws, r, 3)
    SetT "txtMdSf", DtTxt(ws, r, 4)
    SetT "txtMdCaz", DtTxt(ws, r, 5)
    SetT "txtMdAt", DtTxt(ws, r, 6)
    SetT "txtMdGar", CellS(ws, r, 7)
    SetT "txtMdObs", CellS(ws, r, 8)
    RgMsg "lblMdMsg", "Modifica datele si apasa Salveaza.", True
End Sub

Private Sub SaveMd()
    Dim ws As Worksheet, r As Long, fn As String, aid As Long
    If Gt("txtMdPers") = "" Then
        RgMsg "lblMdMsg", "Scrie numele si prenumele persoanei.", False
        Exit Sub
    End If
    If Ctl("cboMdFunc").ListIndex < 0 Then
        RgMsg "lblMdMsg", "Alege functia.", False
        Exit Sub
    End If
    If DtBad(Gt("txtMdIn")) Or DtBad(Gt("txtMdSf")) Or DtBad(Gt("txtMdCaz")) Or DtBad(Gt("txtMdAt")) Then
        RgMsg "lblMdMsg", "Datele trebuie scrise zi.luna.an (ex. 15.03.2027).", False
        Exit Sub
    End If
    If Gt("txtMdGar") <> "" Then
        If Not IsNumeric(Replace(Gt("txtMdGar"), ",", ".")) Then
            RgMsg "lblMdMsg", "Garantia trebuie sa fie o suma (lei).", False
            Exit Sub
        End If
    End If
    aid = SelAsId()
    Set ws = RgSheet(1)
    fn = Ctl("cboMdFunc").Text
    If mdSel > 0 Then
        r = mdSel
    Else
        r = RgLast(ws) + 1
        If r < 5 Then r = 5
    End If
    ws.Cells(r, 1).Value = Gt("txtMdPers")
    ws.Cells(r, 2).Value = fn
    PutDt ws, r, 3, Gt("txtMdIn")
    PutDt ws, r, 4, Gt("txtMdSf")
    PutDt ws, r, 5, Gt("txtMdCaz")
    PutDt ws, r, 6, Gt("txtMdAt")
    If Gt("txtMdGar") = "" Then
        ws.Cells(r, 7).ClearContents
    Else
        ws.Cells(r, 7).Value = CDbl(Replace(Gt("txtMdGar"), ",", "."))
        ws.Cells(r, 7).NumberFormat = "#,##0.00"
    End If
    ws.Cells(r, 8).Value = Gt("txtMdObs")
    SyncLead aid, fn, Gt("txtMdPers")
    SaveData
    RgLoadMd
    RgMsg "lblMdMsg", "Salvat. Conducerea din pasul 3 al tabului Structura a fost actualizata.", True
End Sub

Private Sub SyncLead(ByVal aid As Long, ByVal fn As String, ByVal nm As String)
    Dim cur As String
    Select Case fn
        Case "Presedinte"
            WsA().Cells(AsRowOf(aid), 7).Value = nm
        Case "Administrator"
            SetPut aid, "rol_adm", nm
        Case "Cenzor"
            SetPut aid, "rol_cen", nm
        Case "Membru comitet executiv"
            cur = RolGet(aid, "com")
            If InStr(1, cur, nm, vbTextCompare) = 0 Then
                If cur <> "" Then cur = cur & ";"
                SetPut aid, "rol_com", cur & nm & "|"
            End If
    End Select
    RolLoad aid
    SetT "txtAsPres", CellS(WsA(), AsRowOf(aid), 7)
End Sub

Private Sub btnMdDel_Click()
    Dim ws As Worksheet
    If mdSel = 0 Then
        RgMsg "lblMdMsg", "Alege din lista persoana pe care vrei sa o stergi.", False
        Exit Sub
    End If
    If MsgBox("Stergi definitiv inregistrarea " & Gt("txtMdPers") & "?", vbYesNo + vbExclamation, "Stergere") = vbNo Then Exit Sub
    Set ws = RgSheet(1)
    ws.Rows(mdSel).Delete
    SaveData
    RgLoadMd
    RgMsg "lblMdMsg", "Inregistrarea a fost stearsa.", True
End Sub

' ---------- procese-verbale ----------

Private Function PvWarn(ByVal organ As String, ByVal ds As String, ByVal cv As String, ByVal hf As String) As String
    Dim d As Date, c As Date, h As Date, s As String
    If Not ParseDt(ds, d) Then Exit Function
    If ParseDt(cv, c) Then
        If organ = "AG ordinara" Or organ = "AG extraordinara" Then
            If d - c < 10 And organ = "AG ordinara" Then s = "Convocarea AG se afiseaza cu cel putin 10 zile inainte (art. 47). "
        ElseIf organ = "Comitet executiv" Then
            If d - c < 5 Then s = "Comitetul se convoaca cu cel putin 5 zile inainte (art. 55). "
        End If
    End If
    If ParseDt(hf, h) Then
        If h - d > 7 Then s = s & "Hotararile se afiseaza in 7 zile (art. 49, 57). "
    End If
    PvWarn = s
End Function

Private Sub RgLoadPv()
    Dim ws As Worksheet, r As Long, n As Long, i As Long, d As Date, okAg As Boolean, dAg As Date, nxt As Long
    Set ws = RgSheet(2)
    Ctl("lstPv").Clear
    n = RgLast(ws)
    i = 0
    For r = 5 To n
        If (CellS(ws, r, 2) <> "" Or CellS(ws, r, 3) <> "" Or CellS(ws, r, 6) <> "") And i < 300 Then
            Ctl("lstPv").AddItem CellS(ws, r, 1)
            Ctl("lstPv").List(i, 1) = DtTxt(ws, r, 2)
            Ctl("lstPv").List(i, 2) = CellS(ws, r, 3)
            Ctl("lstPv").List(i, 3) = DtTxt(ws, r, 4)
            Ctl("lstPv").List(i, 4) = DtTxt(ws, r, 7)
            Ctl("lstPv").List(i, 5) = CellS(ws, r, 8)
            Ctl("lstPv").List(i, 6) = Replace(Replace(CellS(ws, r, 6), vbCr, " "), vbLf, " ")
            pvRw(i) = r
            If CellS(ws, r, 3) = "AG ordinara" Then
                If CellDt(ws, r, 2, d) Then
                    If Year(d) = Year(Date) Then
                        okAg = True
                        dAg = d
                    End If
                End If
            End If
            i = i + 1
        End If
    Next r
    If okAg Then
        RgMsg "lblPvAg", "Adunarea generala ordinara din " & Year(Date) & " a fost tinuta la " & Format$(dAg, "dd.mm.yyyy") & ".", True
    ElseIf Date > DateSerial(Year(Date), 3, 31) Then
        RgMsg "lblPvAg", "ATENTIE: adunarea generala ordinara din " & Year(Date) & " nu este inregistrata; termenul legal era 31.03." & Year(Date) & " (art. 47).", False
    Else
        RgMsg "lblPvAg", "Adunarea generala ordinara din " & Year(Date) & " nu este inca inregistrata; termen legal 31.03." & Year(Date) & " (art. 47).", False
    End If
    PvClear
End Sub

Private Sub PvClear()
    pvSel = 0
    SetT "txtPvData", ""
    Ctl("cboPvOrgan").ListIndex = -1
    SetT "txtPvConv", ""
    SetT "txtPvPrez", ""
    Ctl("cboPvSem").ListIndex = -1
    SetT "txtPvOrd", ""
    SetT "txtPvHot", ""
    SetT "txtPvObs", ""
End Sub

Private Sub btnPvNew_Click()
    Ctl("lstPv").ListIndex = -1
    PvClear
    RgMsg "lblPvMsg", "Completeaza datele sedintei si apasa Salveaza.", True
End Sub

Private Sub lstPv_Click()
    Dim i As Long, ws As Worksheet, r As Long, k As Long
    i = Ctl("lstPv").ListIndex
    If i < 0 Then Exit Sub
    r = pvRw(i)
    Set ws = RgSheet(2)
    pvSel = r
    SetT "txtPvData", DtTxt(ws, r, 2)
    Ctl("cboPvOrgan").ListIndex = -1
    For k = 0 To Ctl("cboPvOrgan").ListCount - 1
        If Ctl("cboPvOrgan").List(k) = CellS(ws, r, 3) Then Ctl("cboPvOrgan").ListIndex = k
    Next k
    SetT "txtPvConv", DtTxt(ws, r, 4)
    SetT "txtPvPrez", CellS(ws, r, 5)
    SetT "txtPvOrd", CellS(ws, r, 6)
    SetT "txtPvHot", DtTxt(ws, r, 7)
    Ctl("cboPvSem").ListIndex = -1
    For k = 0 To Ctl("cboPvSem").ListCount - 1
        If Ctl("cboPvSem").List(k) = CellS(ws, r, 8) Then Ctl("cboPvSem").ListIndex = k
    Next k
    SetT "txtPvObs", CellS(ws, r, 9)
    RgMsg "lblPvMsg", PvWarn(Ctl("cboPvOrgan").Text, Gt("txtPvData"), Gt("txtPvConv"), Gt("txtPvHot")), False
End Sub

Private Sub SavePv()
    Dim ws As Worksheet, r As Long, mx As Long, k As Long, w As String
    If DtBad(Gt("txtPvData")) Or Gt("txtPvData") = "" Then
        RgMsg "lblPvMsg", "Scrie data sedintei zi.luna.an (ex. 15.03.2027).", False
        Exit Sub
    End If
    If Ctl("cboPvOrgan").ListIndex < 0 Then
        RgMsg "lblPvMsg", "Alege organul care s-a intrunit.", False
        Exit Sub
    End If
    If DtBad(Gt("txtPvConv")) Or DtBad(Gt("txtPvHot")) Then
        RgMsg "lblPvMsg", "Datele de afisare trebuie scrise zi.luna.an.", False
        Exit Sub
    End If
    If Gt("txtPvPrez") <> "" Then
        If Not IsNumeric(Replace(Gt("txtPvPrez"), ",", ".")) Then
            RgMsg "lblPvMsg", "Prezenta se scrie ca procent (ex. 62).", False
            Exit Sub
        End If
    End If
    If Gt("txtPvOrd") = "" Then
        RgMsg "lblPvMsg", "Scrie ordinea de zi si hotararile adoptate.", False
        Exit Sub
    End If
    Set ws = RgSheet(2)
    If pvSel > 0 Then
        r = pvSel
    Else
        r = RgLast(ws) + 1
        If r < 5 Then r = 5
        For k = 5 To RgLast(ws)
            If IsNumeric(ws.Cells(k, 1).Value) Then
                If CLng(Val(ws.Cells(k, 1).Value)) > mx Then mx = CLng(Val(ws.Cells(k, 1).Value))
            End If
        Next k
        ws.Cells(r, 1).Value = mx + 1
    End If
    PutDt ws, r, 2, Gt("txtPvData")
    ws.Cells(r, 3).Value = Ctl("cboPvOrgan").Text
    PutDt ws, r, 4, Gt("txtPvConv")
    If Gt("txtPvPrez") = "" Then
        ws.Cells(r, 5).ClearContents
    Else
        ws.Cells(r, 5).Value = CDbl(Replace(Gt("txtPvPrez"), ",", "."))
    End If
    ws.Cells(r, 6).Value = Gt("txtPvOrd")
    PutDt ws, r, 7, Gt("txtPvHot")
    If Ctl("cboPvSem").ListIndex >= 0 Then
        ws.Cells(r, 8).Value = Ctl("cboPvSem").Text
    Else
        ws.Cells(r, 8).ClearContents
    End If
    ws.Cells(r, 9).Value = Gt("txtPvObs")
    w = PvWarn(Ctl("cboPvOrgan").Text, Gt("txtPvData"), Gt("txtPvConv"), Gt("txtPvHot"))
    SaveData
    RgLoadPv
    If w = "" Then
        RgMsg "lblPvMsg", "Salvat in registrul unic de procese-verbale.", True
    Else
        RgMsg "lblPvMsg", "Salvat. Atentie: " & w, False
    End If
End Sub

Private Sub btnPvDel_Click()
    Dim ws As Worksheet
    If pvSel = 0 Then
        RgMsg "lblPvMsg", "Alege din lista sedinta pe care vrei sa o stergi.", False
        Exit Sub
    End If
    If MsgBox("Stergi definitiv inregistrarea din " & Gt("txtPvData") & "?", vbYesNo + vbExclamation, "Stergere") = vbNo Then Exit Sub
    Set ws = RgSheet(2)
    ws.Rows(pvSel).Delete
    SaveData
    RgLoadPv
    RgMsg "lblPvMsg", "Inregistrarea a fost stearsa.", True
End Sub

' ---------- corespondenta ----------

Private Sub RgLoadCo()
    Dim ws As Worksheet, r As Long, n As Long, i As Long, d As Date, dd As Date, st As String
    Set ws = RgSheet(3)
    Ctl("lstCo").Clear
    n = RgLast(ws)
    i = 0
    For r = 5 To n
        If CellS(ws, r, 1) <> "" And i < 300 Then
            Ctl("lstCo").AddItem CellS(ws, r, 1)
            Ctl("lstCo").List(i, 1) = DtTxt(ws, r, 2)
            Ctl("lstCo").List(i, 2) = CellS(ws, r, 3)
            Ctl("lstCo").List(i, 3) = CellS(ws, r, 4)
            Ctl("lstCo").List(i, 4) = CellS(ws, r, 5)
            Ctl("lstCo").List(i, 5) = DtTxt(ws, r, 7)
            st = ""
            If CellS(ws, r, 3) = "Intrare" And CellS(ws, r, 7) = "" Then
                If CellDt(ws, r, 2, d) Then
                    If Date - d > 30 Then
                        st = "Fara raspuns > 30 zile"
                    Else
                        st = "De raspuns"
                    End If
                End If
            ElseIf CellS(ws, r, 3) = "Intrare" Then
                st = "Rezolvata"
            End If
            Ctl("lstCo").List(i, 6) = st
            coRw(i) = r
            i = i + 1
        End If
    Next r
    CoClear
End Sub

Private Sub CoClear()
    coSel = 0
    SetT "txtCoNr", ""
    SetT "txtCoData", Format$(Date, "dd.mm.yyyy")
    Ctl("cboCoSens").ListIndex = -1
    SetT "txtCoPart", ""
    SetT "txtCoObj", ""
    SetT "txtCoRez", ""
    SetT "txtCoDr", ""
    SetT "txtCoObs", ""
End Sub

Private Sub btnCoNew_Click()
    Ctl("lstCo").ListIndex = -1
    CoClear
    RgMsg "lblCoMsg", "Completeaza datele si apasa Salveaza. Numarul se da automat.", True
End Sub

Private Sub lstCo_Click()
    Dim i As Long, ws As Worksheet, r As Long, k As Long
    i = Ctl("lstCo").ListIndex
    If i < 0 Then Exit Sub
    r = coRw(i)
    Set ws = RgSheet(3)
    coSel = r
    SetT "txtCoNr", CellS(ws, r, 1)
    SetT "txtCoData", DtTxt(ws, r, 2)
    Ctl("cboCoSens").ListIndex = -1
    For k = 0 To Ctl("cboCoSens").ListCount - 1
        If Ctl("cboCoSens").List(k) = CellS(ws, r, 3) Then Ctl("cboCoSens").ListIndex = k
    Next k
    SetT "txtCoPart", CellS(ws, r, 4)
    SetT "txtCoObj", CellS(ws, r, 5)
    SetT "txtCoRez", CellS(ws, r, 6)
    SetT "txtCoDr", DtTxt(ws, r, 7)
    SetT "txtCoObs", CellS(ws, r, 8)
    RgMsg "lblCoMsg", "Modifica datele si apasa Salveaza.", True
End Sub

Private Sub SaveCo()
    Dim ws As Worksheet, r As Long, d As Date, k As Long, cnt As Long, d2 As Date
    If Not ParseDt(Gt("txtCoData"), d) Then
        RgMsg "lblCoMsg", "Scrie data zi.luna.an (ex. 15.03.2027).", False
        Exit Sub
    End If
    If Ctl("cboCoSens").ListIndex < 0 Then
        RgMsg "lblCoMsg", "Alege daca este intrare sau iesire.", False
        Exit Sub
    End If
    If Gt("txtCoPart") = "" Or Gt("txtCoObj") = "" Then
        RgMsg "lblCoMsg", "Completeaza expeditorul / destinatarul si obiectul.", False
        Exit Sub
    End If
    If DtBad(Gt("txtCoDr")) Then
        RgMsg "lblCoMsg", "Data raspunsului trebuie scrisa zi.luna.an.", False
        Exit Sub
    End If
    Set ws = RgSheet(3)
    If coSel > 0 Then
        r = coSel
    Else
        r = RgLast(ws) + 1
        If r < 5 Then r = 5
        For k = 5 To RgLast(ws)
            If CellDt(ws, k, 2, d2) Then
                If Year(d2) = Year(d) Then cnt = cnt + 1
            End If
        Next k
        ws.Cells(r, 1).NumberFormat = "@"
        ws.Cells(r, 1).Value = CStr(cnt + 1) & "/" & CStr(Year(d))
    End If
    PutDt ws, r, 2, Gt("txtCoData")
    ws.Cells(r, 3).Value = Ctl("cboCoSens").Text
    ws.Cells(r, 4).Value = Gt("txtCoPart")
    ws.Cells(r, 5).Value = Gt("txtCoObj")
    ws.Cells(r, 6).Value = Gt("txtCoRez")
    PutDt ws, r, 7, Gt("txtCoDr")
    ws.Cells(r, 8).Value = Gt("txtCoObs")
    SaveData
    RgLoadCo
    RgMsg "lblCoMsg", "Salvat in registrul de corespondenta.", True
End Sub

Private Sub btnCoDel_Click()
    Dim ws As Worksheet
    If coSel = 0 Then
        RgMsg "lblCoMsg", "Alege din lista inregistrarea pe care vrei sa o stergi.", False
        Exit Sub
    End If
    If MsgBox("Stergi definitiv inregistrarea " & Gt("txtCoNr") & "?", vbYesNo + vbExclamation, "Stergere") = vbNo Then Exit Sub
    Set ws = RgSheet(3)
    ws.Rows(coSel).Delete
    SaveData
    RgLoadCo
    RgMsg "lblCoMsg", "Inregistrarea a fost stearsa.", True
End Sub

' ---------- documente de adus pe functii ----------

Private Sub cboNtF_Change()
    NtShow
End Sub

Private Sub NtShow()
    Dim fn As String, t As String, ws As Worksheet, r As Long, n As Long, key As String, st As String, any1 As Boolean
    fn = Ctl("cboNtF").Text
    If fn = "" Then
        Ctl("cboNtF").ListIndex = 0
        Exit Sub
    End If
    Select Case fn
        Case "Presedinte": key = "Presedinte"
        Case "Comitet executiv (membri)": key = "Membru comitet executiv"
        Case "Cenzor": key = "Cenzor"
        Case Else: key = "Administrator"
    End Select
    t = NtText(fn)
    Set ws = RgSheet(1)
    n = RgLast(ws)
    t = t & vbCrLf & "STAREA LA ZI (din tabelul de mandate):" & vbCrLf
    For r = 5 To n
        If CellS(ws, r, 2) = key And CellS(ws, r, 1) <> "" Then
            any1 = True
            t = t & " - " & CellS(ws, r, 1) & ": mandat " & DtTxt(ws, r, 3) & " - " & DtTxt(ws, r, 4) & "; cazier depus la " & DtTxt(ws, r, 5)
            If key = "Administrator" Then t = t & "; atestat valabil pana la " & DtTxt(ws, r, 6)
            If key = "Cenzor" Then t = t & "; garantie " & CellS(ws, r, 7)
            t = t & "  =>  " & MdStare(ws, r) & vbCrLf
        End If
    Next r
    If Not any1 Then t = t & " - Nicio persoana introdusa pentru aceasta functie (pagina 1, Conducere si mandate)." & vbCrLf
    t = t & vbCrLf & "Notele rezuma Legea 196/2018 si trebuie verificate cu textul in vigoare; nu inlocuiesc consultanta juridica."
    Ctl("txtNtText").Text = t
End Sub

Private Function NtText(ByVal fn As String) As String
    Dim t As String
    Select Case fn
        Case "Presedinte"
            t = "PRESEDINTELE ASOCIATIEI - ce trebuie sa aiba, sa completeze si sa afiseze" & vbCrLf & vbCrLf
            t = t & "A. La alegere (art. 46 si 56):" & vbCrLf
            t = t & " - Cazier judiciar din care sa reiasa ca nu are condamnari definitive pentru infractiuni economico-financiare. Se prezinta la adunarea generala sau comitetului executiv in 5 zile de la adunare, altfel alegerea se anuleaza (art. 46 alin. 8-9)." & vbCrLf
            t = t & " - Capacitate deplina de exercitiu (art. 27); nu este ruda pana la gradul III cu o persoana deja aleasa in conducere (art. 46 alin. 6); nu poate fi si cenzor (art. 46 alin. 5)." & vbCrLf
            t = t & " - Mandat de cel mult 4 ani, reinnoibil (art. 46 alin. 1); alegere cu majoritatea proprietarilor prezenti plus unu (art. 56 alin. 1). Procesul-verbal de alegere se trece in registrul unic de procese-verbale." & vbCrLf & vbCrLf
            t = t & "B. Pe durata mandatului:" & vbCrLf
            t = t & " - Adunarea generala ordinara se tine cel putin o data pe an, in primul trimestru (art. 47 alin. 1); convocarea se afiseaza cu cel putin 10 zile inainte, cu ordinea de zi (art. 47 alin. 4)." & vbCrLf
            t = t & " - Hotararile adunarii generale si ale comitetului se afiseaza in 7 zile (art. 49 alin. 7, art. 57)." & vbCrLf
            t = t & " - Raspunde in 10 zile la contestatiile privind lista de plata (art. 28 alin. 4)." & vbCrLf
            t = t & " - Tine si actualizeaza cartea tehnica si documentele imobilului (art. 57). Poate delega atributii cel mult 90 de zile pe an (art. 56 alin. 1)." & vbCrLf & vbCrLf
            t = t & "C. La incetarea mandatului:" & vbCrLf
            t = t & " - Proces-verbal de predare-primire a documentelor catre succesor (art. 55 alin. 6-7, art. 56 alin. 3)." & vbCrLf
        Case "Comitet executiv (membri)"
            t = "COMITETUL EXECUTIV - ce trebuie sa aiba, sa completeze si sa afiseze" & vbCrLf & vbCrLf
            t = t & "A. Componenta si alegere (art. 46 si 54):" & vbCrLf
            t = t & " - Presedintele plus un numar par de membri, cel mult 4 (art. 54 alin. 2)." & vbCrLf
            t = t & " - Fiecare membru: cazier judiciar fara condamnari definitive economico-financiare, depus in 5 zile de la adunare; capacitate deplina de exercitiu; mandat de cel mult 4 ani; nu este ruda pana la gradul III cu alt ales (art. 46)." & vbCrLf
            t = t & " - Incompatibilitati: administratorul, reprezentantii si rudele lui apropiate si cenzorul nu pot fi membri ai comitetului (art. 54 alin. 5)." & vbCrLf & vbCrLf
            t = t & "B. Pe durata mandatului:" & vbCrLf
            t = t & " - Se intruneste cel putin o data pe luna, cu convocare cu 5 zile inainte (art. 55 alin. 3)." & vbCrLf
            t = t & " - Hotararile se trec in registrul unic de procese-verbale si se afiseaza in 7 zile (art. 55 alin. 4)." & vbCrLf
            t = t & " - Pastreaza arhiva documentelor financiar-contabile si raspunde de ea (art. 55 alin. 1 lit. s)." & vbCrLf
            t = t & " - Primeste de la administrator atestatul si cazierul la angajare (art. 64 alin. 5)." & vbCrLf & vbCrLf
            t = t & "C. La schimbare:" & vbCrLf
            t = t & " - Predare-primire a documentelor cu proces-verbal semnat (art. 55 alin. 6-7)." & vbCrLf
        Case "Cenzor"
            t = "CENZORUL - ce trebuie sa aiba, sa completeze si sa afiseze" & vbCrLf & vbCrLf
            t = t & "A. Conditii si alegere (art. 46, 59, 60):" & vbCrLf
            t = t & " - Cazier judiciar fara condamnari definitive economico-financiare, depus in 5 zile de la adunare (art. 46)." & vbCrLf
            t = t & " - Persoana fizica: studii medii economice sau juridice, cel putin (art. 60 alin. 1). Societate: lucreaza in contabilitate, audit sau consultanta fiscala (art. 60 alin. 2)." & vbCrLf
            t = t & " - Numar impar de cenzori, cel mult 5 (art. 59 alin. 2). Incompatibil cu functia de presedinte sau membru al comitetului (art. 46 alin. 5, art. 54 alin. 5)." & vbCrLf
            t = t & " - Daca nu exista un membru potrivit, comitetul poate angaja un cenzor din afara, pe baza de contract (art. 46 alin. 2)." & vbCrLf
            t = t & " - Garantie de cel putin media lunara a cheltuielilor totale, daca adunarea generala hotaraste asa; se elibereaza dupa descarcare si incetarea contractului (art. 60 alin. 3-4)." & vbCrLf & vbCrLf
            t = t & "B. Pe durata mandatului:" & vbCrLf
            t = t & " - Raport trimestrial catre comitet si anual catre adunarea generala (art. 60 alin. 6, art. 61 lit. d)." & vbCrLf
            t = t & " - Rezultatul controalelor se trece in registrul unic de procese-verbale (art. 61 lit. e)." & vbCrLf
        Case Else
            t = "ADMINISTRATORUL - ce trebuie sa aiba, sa completeze si sa afiseze" & vbCrLf & vbCrLf
            t = t & "A. Acte de angajare (art. 10, 64, 68):" & vbCrLf
            t = t & " - Atestat de administrator, eliberat prin primar (art. 10), valabil 4 ani si reinnoibil (art. 64 alin. 10). Daca expira, este suspendat sau retras, nu mai poate administra (art. 64 alin. 11)." & vbCrLf
            t = t & " - Dosar catre comitet: atestatul si cazierul judiciar fara condamnari definitive economico-financiare (art. 64 alin. 5); la atestare se cere si cazier fiscal (art. 10 alin. 6)." & vbCrLf
            t = t & " - Contract de administrare in scris, cu plata (art. 2 lit. i, art. 64 alin. 4). Atestatul se afiseaza pe panou la data cand contractul produce efecte (art. 64 alin. 8)." & vbCrLf
            t = t & " - Asigurare de raspundere civila profesionala, pe cheltuiala lui, la cererea asociatiei (art. 68). Din garantie se pot retine paguburile cauzate (art. 67 alin. 4)." & vbCrLf & vbCrLf
            t = t & "B. Pe durata contractului:" & vbCrLf
            t = t & " - Contabilitate in partida simpla, separat pentru fiecare asociatie (art. 66). Nu foloseste fonduri fara hotarare scrisa a adunarii generale sau a comitetului (art. 66 alin. 2)." & vbCrLf
            t = t & " - Sumele incasate se depun in contul asociatiei in 24 de ore (art. 67 alin. 2). Chitante si evidente separate pentru fondul de reparatii, fondul de rulment si fondurile speciale (art. 71-73)." & vbCrLf
            t = t & " - Lista lunara de cheltuieli se afiseaza in 5 zile de la ultima factura (art. 66 alin. 1 lit. m); raport semestral catre structura de specialitate (lit. n)." & vbCrLf
            t = t & " - Excedentul sau deficitul se regleaza in 30 de zile de la constatare (art. 74)." & vbCrLf
            t = t & " - La cererea oricarui proprietar da datele si documentele privind contractul si platile (art. 66 alin. 1 lit. k)." & vbCrLf & vbCrLf
            t = t & "C. La incetarea contractului:" & vbCrLf
            t = t & " - In 5 zile preda documentele, bunurile, fondurile si situatia financiara prin proces-verbal vizat de presedinte si cenzor (art. 69); prezinta in 5 zile conturile fondurilor de reparatii si rulment (art. 71 alin. 5)." & vbCrLf
    End Select
    NtText = t
End Function

Private Sub LpMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblLpMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblLpMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblLpMsg").Caption = t
End Sub

Private Sub BuildLp(ByVal pg As Object)
    Dim c As Object, i As Long, mn As Variant
    mn = Array("Ianuarie", "Februarie", "Martie", "Aprilie", "Mai", "Iunie", "Iulie", "August", "Septembrie", "Octombrie", "Noiembrie", "Decembrie")
    Set frLp = FrameOver(pg, "frLp")
    Set c = MkLbl(frLp, "lblLpTitle", "Lista de plata - generarea proprietatilor", 10, 6, 620, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set btnLpBack = MkBtn(frLp, "btnLpBack", "<< Inapoi la proprietari", 640, 3, 184, 22)
    Set c = MkLbl(frLp, "lbLp0", "Din structura asociatiei (blocuri, scari, numar de apartamente, spatii comerciale si garaje) se creeaza proprietatile, inca fara nume, si lista de plata a lunii alese. Dupa generare completezi numele proprietarilor.", 10, 40, 560, 40)
    c.WordWrap = True
    MkLbl frLp, "lbSt1", "Luna cu care incepe lista de plata", 10, 96, 264, 12
    Set c = MkCbo(frLp, "cboLuna", 10, 110, 150, 20, False)
    For i = 0 To 11
        c.AddItem CStr(mn(i))
    Next i
    MkTxt frLp, "txtAn", 168, 110, 70, 20
    Set btnGen = MkBtn(frLp, "btnGen", "Genereaza lista de plata", 10, 144, 264, 30)
    Set c = MkLbl(frLp, "lblStInfo", "Se creeaza proprietatile (fara nume) in foaia APARTAMENTE si foaia LP_<numar> cu lista de plata a lunii alese. Poti adauga oricand alte scari si regenera: proprietatile existente nu se modifica.", 10, 184, 560, 36)
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    Set c = MkLbl(frLp, "lblLpMsg", "", 10, 230, 800, 30)
    c.WordWrap = True
    frLp.Visible = False
End Sub

Private Function HasLedger(ByVal aid As Long) As Boolean
    Dim ws As Worksheet, v As Variant, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_LG)
    n = LastRow(ws)
    If n < 2 Then Exit Function
    v = BlkC(ws, n, 1)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            HasLedger = True
            Exit Function
        End If
    Next r
End Function

Private Sub SoldVis()
    Dim aid As Long, vis As Boolean, k As Variant
    aid = SelAsId()
    vis = True
    If aid <> 0 Then vis = Not HasLedger(aid)
    For Each k In Array("lbX1", "lbRe", "txtRest", "lbPe", "txtPenR", "lbFr", "txtFr", "lbFp", "txtFrep", "lbAl2", "txtAlt", "lbAd2", "txtAltD")
        Ctl(CStr(k)).Visible = vis
    Next k
    Ctl("lbSoldNo").Visible = Not vis
End Sub

Private Sub LpSync()
    Dim aid As Long, ns As Long, i As Long, expd As Long, have As Long, n As Long, r As Long, v As Variant
    Dim d As Date, wsS As Worksheet
    SoldVis
    If lpBusy Then Exit Sub
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    ns = NrSt(aid)
    If ns = 0 Then Exit Sub
    Set wsS = DbWb.Worksheets(SH_S)
    For i = 0 To ns - 1
        expd = expd + CLng(CellD(wsS, stRw(i), 4)) + CLng(CellD(wsS, stRw(i), 5)) + CLng(CellD(wsS, stRw(i), 7))
    Next i
    n = LastRow(WsP())
    If n >= 2 Then
        v = BlkC(WsP(), n, 7)
        For r = 2 To n
            If VS(v, r, 1) = CStr(aid) Then have = have + 1
        Next r
    End If
    If have >= expd Then Exit Sub
    If Not LunaOf(aid, d) Then
        Ctl("cboLuna").ListIndex = Month(Date) - 1
        SetT "txtAn", CStr(Year(Date))
    End If
    LpMsg "", True
    lpBusy = True
    btnGen_Click
    lpBusy = False
    If Ctl("lblLpMsg").Caption <> "" And Ctl("lblLpMsg").ForeColor = RGB(160, 0, 0) Then
        Msg Ctl("lblLpMsg").Caption
        Ctl("lblMsg").ForeColor = RGB(160, 0, 0)
    End If
End Sub

Private Function McInit(ByVal aid As Long, ByVal key As String, ByRef v As Double) As Boolean
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            If CellS(ws, r, 2) & "|" & CellS(ws, r, 3) & "|" & CellS(ws, r, 4) = key Then
                If CellS(ws, r, 6) <> "" Then
                    If IsNumeric(ws.Cells(r, 6).Value) Then
                        v = CDbl(ws.Cells(r, 6).Value)
                        McInit = True
                    End If
                End If
                Exit Function
            End If
        End If
    Next r
End Function

' ============================================================
'  Tab 5: Avizier si lista de plata
' ============================================================

Private Sub BuildAv(ByVal pg As Object)
    Dim c As Object, l As Object, fr As Object
    Set frAv = FrameOver(pg, "frAv")
    Set fr = frAv
    Set c = MkLbl(fr, "lblAvAs", "", 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(fr, "lbAvHint", "Documentele lunare ale asociatiei. Alege luna, bifeaza documentele dorite, apoi Vizualizeaza (previzualizare) sau Tipareste (trimite la imprimanta, dupa confirmare). Contul bancar apare in subsolul fiecarui document.", 10, 24, 810, 28)
    c.ForeColor = RGB(0, 0, 160)
    c.WordWrap = True
    MkLbl fr, "lbAv1", "Luna cheltuielilor (ll.aaaa)", 10, 58, 150, 12
    Set cboAvLuna = MkCbo(fr, "cboAvLuna", 10, 71, 110, 18, False)
    MkLbl fr, "lbAv2", "Raport pe perioada: pana in luna (ll.aaaa, gol = doar luna aleasa)", 550, 58, 280, 12
    MkTxt fr, "txtAvLuna2", 550, 71, 90, 18
    MkChk fr, "chkAvFin", "Cu situatia financiara la sfarsitul perioadei", 650, 71, 176, 18
    Set c = MkLbl(fr, "lblAvStat", "", 140, 58, 400, 30)
    c.Font.Bold = True
    c.WordWrap = True
    ColHead fr, "hV", 104, 10, "Furnizor", 150
    ColHead fr, "hV", 104, 160, "Nr. factura", 80
    ColHead fr, "hV", 104, 240, "Categorie", 130
    ColHead fr, "hV", 104, 370, "Suma (lei)", 70
    ColHead fr, "hV", 104, 440, "Mod de repartizare", 160
    ColHead fr, "hV", 104, 600, "Stare", 220
    Set l = fr.Controls.Add("Forms.ListBox.1", "lstAvF", True)
    l.Left = 10
    l.Top = 118
    l.Width = 816
    l.Height = 92
    l.ColumnCount = 6
    l.ColumnWidths = "150;80;130;70;160;210"
    reg.Add l, "lstAvF"
    Set c = MkLbl(fr, "lbAvD0", "Documente lunare (bifeaza ce vrei sa vizualizezi sau sa tiparesti)", 10, 216, 600, 12)
    c.Font.Bold = True
    Set l = fr.Controls.Add("Forms.ListBox.1", "lstAvD", True)
    l.Left = 10
    l.Top = 230
    l.Width = 816
    l.Height = 108
    l.ColumnCount = 3
    l.ColumnWidths = "330;200;280"
    l.ListStyle = 1
    l.MultiSelect = 1
    reg.Add l, "lstAvD"
    Set c = MkLbl(fr, "lblAvMsg", "", 10, 342, 816, 38)
    c.WordWrap = True
    Set btnAvRep = MkBtn(fr, "btnAvRep", "Repartizeaza luna >>", 10, 384, 190, 26)
    Set btnAvView = MkBtn(fr, "btnAvView", "Vizualizeaza documentele bifate >>", 206, 384, 250, 26)
    Set btnAvOut = MkBtn(fr, "btnAvOut", "Tipareste documentele bifate >>", 462, 384, 250, 26)
    btnAvOut.Font.Bold = True
    fr.Visible = False
End Sub

Private Sub AvGo(ByVal k As Long)
    avSub = k
    frAv.Visible = (k = 2)
    frMj.Visible = (k = 3)
    frCt.Visible = (k = 4)
    frMl.Visible = (k = 5)
    If k = 5 Then
        frMl.ZOrder 0
        MlInit
    ElseIf k = 4 Then
        frCt.ZOrder 0
        CtInit
    ElseIf k = 2 Then
        frAv.ZOrder 0
        RefreshAv
    ElseIf k = 3 Then
        frMj.ZOrder 0
        MjLuniDefault
        MjRefresh
    Else
        RefreshFa
    End If
    RefreshSteps
End Sub

Private Sub btnAvS3_Click()
    AvGo 3
End Sub

Private Sub btnAvS4_Click()
    AvGo 4
End Sub

' ---------------- sub-tab "3. Citire index lunar" (in Avizier) ----------------

Private Sub BuildCt(ByVal pg As Object)
    Dim c As Object, fr As Object
    Set frCt = FrameOver(pg, "frCt")
    Set fr = frCt
    Set c = MkLbl(fr, "lblCtAs", "", 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(fr, "lbCtHint", "Indexurile contoarelor (apa rece, apa calda, contor general, repartitoare) se citesc lunar. Alege luna, apoi deschide foaia de citire pentru a scrie indexurile sau importa citirile dintr-un fisier Excel / CSV primit de la furnizorul de citiri. Dupa citire, mergi la Facturi lunare si repartizeaza luna.", 10, 26, 810, 40)
    c.ForeColor = RGB(0, 0, 160)
    c.WordWrap = True
    MkLbl fr, "lbCtLuna", "Luna cheltuielilor (ll.aaaa)", 10, 80, 150, 12
    MkCbo fr, "cboCtLuna", 10, 93, 110, 18, True
    Set btnFaCt = MkBtn(fr, "btnFaCt", "Citire index lunar >>", 140, 90, 190, 26)
    btnFaCt.Font.Bold = True
    Set btnFaIm = MkBtn(fr, "btnFaIm", "Importa citiri >>", 336, 90, 190, 26)
    btnFaIm.Font.Bold = True
    Set c = MkLbl(fr, "lblCtMsg", "", 10, 130, 816, 60)
    c.WordWrap = True
    fr.Visible = False
End Sub

Private Sub CtInit()
    Dim aid As Long
    aid = SelAsId()
    PFillLuni "cboCtLuna"
    If Trim$(Ctl("cboFaLuna").Text) <> "" Then SelCombo "cboCtLuna", Ctl("cboFaLuna").Text, True
    If aid = 0 Then
        Ctl("lblCtAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia din bara de sus)."
    Else
        Ctl("lblCtAs").Caption = "Asociatia: " & CellS(WsA(), AsRowOf(aid), 2)
    End If
    Ctl("lblCtMsg").Caption = ""
End Sub

' luna aleasa in sub-tabul Citire index lunar o folosesc functiile existente (cboFaLuna)
Private Sub CtLunaSync()
    Dim old As Boolean
    If avSub <> 4 Then Exit Sub
    If Trim$(Ctl("cboCtLuna").Text) = "" Then Exit Sub
    old = busy
    busy = True
    SelCombo "cboFaLuna", Ctl("cboCtLuna").Text, True
    busy = old
End Sub

Private Sub btnAvS1_Click()
    AvGo 1
End Sub

Private Sub btnAvS2_Click()
    AvGo 2
End Sub

Private Sub AvDocFill()
    Dim l As Object, i As Long, t As Variant, z As String
    Set l = Ctl("lstAvD")
    If l.ListCount > 0 Then Exit Sub
    z = "afisare in " & CStr(TermAfis(SelAsId())) & " zile de la ultima factura"
    t = Array("Lista de plata cu nume|art. 66 alin. 1 lit. m, art. 20 alin. 2|" & z, _
              "Lista de plata pentru avizier, fara nume (GDPR)|art. 66 alin. 1 lit. m|" & z, _
              "Centralizatorul facturilor si modul de repartizare|art. 66 alin. 1 lit. m|se afiseaza odata cu lista", _
              "Lista de venituri si cheltuieli a lunii|art. 66 alin. 1 lit. o|afisata lunar la avizier", _
              "Activ-pasiv (balanta lunara)|art. 66 alin. 1 lit. n|lunar; depusa semestrial", _
              "Executia bugetului de venituri si cheltuieli|art. 61 lit. c|verificata lunar de cenzor", _
              "Raport semestrial - venituri din parti comune|art. 70 alin. 2|semestrial (iunie, decembrie)", _
              "Explicatiile listei si fisa de calcul (impartita la, valoare pe unitate)|art. 66 alin. 1 lit. m|se afiseaza odata cu lista", _
              "Venituri si cheltuieli pe perioada (din luna aleasa pana in luna din dreapta)|art. 66 alin. 1 lit. o|la cerere / pentru adunarea generala")
    For i = 0 To 8
        l.AddItem Split(CStr(t(i)), "|")(0)
        l.List(i, 1) = Split(CStr(t(i)), "|")(1)
        l.List(i, 2) = Split(CStr(t(i)), "|")(2)
    Next i
    For i = 0 To 2
        l.Selected(i) = True
    Next i
End Sub

Private Sub AvMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblAvMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblAvMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblAvMsg").Caption = t
End Sub

Private Function AvWarn(ByVal aid As Long) As String
    Dim ws As Worksheet, n As Long, v As Variant, r As Long
    If Not SheetExists("CH_" & aid) Then Exit Function
    Set ws = DbWb.Worksheets("CH_" & aid)
    n = LastRow(ws)
    If n < 1 Then Exit Function
    v = ws.Range(ws.Cells(1, 1), ws.Cells(n, 1)).Value
    For r = 1 To n
        If Left$(CStr(v(r, 1)), 35) = "ATENTIE - cheltuieli nerepartizate:" Then
            AvWarn = CStr(v(r, 1))
            Exit Function
        End If
    Next r
End Function

Private Function AvReason(ByVal warn As String, ByVal cat As String) As String
    Dim p As Variant, k As Long, ln As String, q As Long
    p = Split(warn, vbLf)
    For k = 1 To UBound(p)
        ln = CStr(p(k))
        If Norm(Left$(ln, Len(cat) + 2)) = Norm(cat & " (") Then
            q = InStr(ln, " - ")
            If q > 0 Then AvReason = Mid$(ln, q + 3)
            If AvReason = "" Then AvReason = "nu s-a putut repartiza"
            Exit Function
        End If
    Next k
End Function

Private Sub RefreshAv()
    Dim aid As Long, d As Date, fv As Variant, nf As Long, fn As Collection, r As Long, dd As Date
    Dim warn As String, n As Long, nn As Long, nr As Long, tot As Double, pass As Long, rs As String, md As String
    Dim old As Boolean, cat As String, k As Long, keep As String, fm As String
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lstAvF").Clear
    ReDim avRw(0 To 0)
    If SelAsId() > 0 Then AvDocFill
    If aid = 0 Then
        Ctl("lblAvAs").Caption = "Avizier si lista de plata"
        Ctl("lblAvStat").Caption = "Selecteaza mai intai o asociatie (alege asociatia din bara de sus)."
        busy = old
        Exit Sub
    End If
    Ctl("lblAvAs").Caption = "Avizier si lista de plata - " & CellS(WsA(), AsRowOf(aid), 2)
    If Ctl("cboAvLuna").ListCount = 0 Then
        keep = Ctl("cboFaLuna").Text
        PFillLuni "cboAvLuna"
        If keep <> "" Then SelCombo "cboAvLuna", keep, True
    End If
    If Not ParseMon(Ctl("cboAvLuna").Text, d) Then
        Ctl("lblAvStat").Caption = "Luna invalida (foloseste ll.aaaa, ex. 11.2026)."
        busy = old
        Exit Sub
    End If
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set fn = FzNames()
    warn = AvWarn(aid)
    For pass = 1 To 2
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then
                If VDt(fv, r, 3, dd) Then
                    If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                        cat = VS(fv, r, 8)
                        fm = FondOfMode(EffMode(aid, cat, VS(fv, r, 10)))
                        If fm <> "" Then
                            rs = ""
                        ElseIf VS(fv, r, 12) = "" Then
                            rs = "NEREPARTIZATA - apasa Repartizeaza luna"
                        Else
                            rs = AvReason(warn, cat)
                            If rs <> "" Then rs = "NEREPARTIZATA - " & rs
                        End If
                        If (pass = 1 And rs <> "") Or (pass = 2 And rs = "") Then
                            If rs = "" Then rs = IIf(fm <> "", "Achitata din " & LCase$(fm) & " (nu se repartizeaza)", "Repartizata")
                            Ctl("lstAvF").AddItem FzNm(fn, VS(fv, r, 4))
                            k = Ctl("lstAvF").ListCount - 1
                            Ctl("lstAvF").List(k, 1) = VS(fv, r, 5)
                            Ctl("lstAvF").List(k, 2) = cat
                            Ctl("lstAvF").List(k, 3) = Format$(VD(fv, r, 9), "0.00")
                            Ctl("lstAvF").List(k, 4) = EffMode(aid, cat, VS(fv, r, 10))
                            Ctl("lstAvF").List(k, 5) = rs
                            n = n + 1
                            If pass = 1 Then nn = nn + 1
                            If pass = 2 Then nr = nr + 1
                            If pass = 1 Then tot = tot + VD(fv, r, 9)
                        End If
                    End If
                End If
            End If
        Next r
    Next pass
    If n = 0 Then
        Ctl("lblAvStat").ForeColor = RGB(89, 89, 89)
        Ctl("lblAvStat").Caption = "Nu exista facturi pe luna " & Format$(d, "mm.yyyy") & ". Introdu-le in Avizier > Facturi lunare."
    Else
        Ctl("lblAvStat").Caption = "Facturi: " & n & "   |   Repartizate: " & nr & "   |   Nerepartizate: " & nn & " (" & Format$(tot, "0.00") & " lei)"
        If nn > 0 Then
            Ctl("lblAvStat").ForeColor = RGB(190, 0, 0)
        Else
            Ctl("lblAvStat").ForeColor = RGB(0, 120, 0)
        End If
    End If
    busy = old
End Sub

Private Sub cboAvLuna_Change()
    If busy Then Exit Sub
    RefreshAv
    AvMsg "", True
End Sub

Private Function AvSync(ByRef d As Date) As Boolean
    If SelAsId() = 0 Then
        AvMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Function
    End If
    If Not ParseMon(Ctl("cboAvLuna").Text, d) Then
        AvMsg "Alege luna cheltuielilor (ll.aaaa).", False
        Exit Function
    End If
    SelCombo "cboFaLuna", Format$(d, "mm.yyyy"), True
    AvSync = True
End Function

Private Sub btnAvRep_Click()
    Dim d As Date
    If Not AvSync(d) Then Exit Sub
    FaMsg "", True
    btnFaCh_Click
    RefreshAv
    AvMsg Ctl("lblFaMsg").Caption, (Ctl("lblFaMsg").ForeColor <> RGB(160, 0, 0))
End Sub

Private Sub btnAvView_Click()
    AvRun False
End Sub

Private Sub btnAvOut_Click()
    AvRun True
End Sub

Private Sub AvRun(ByVal doPrint As Boolean)
    Dim d As Date, aid As Long, i As Long, nSel As Long, ws(1 To 9) As Worksheet, lst As Object, nm As String
    Dim names As String, bad As String, ok As Boolean, df As Double, nOk As Long, pr As String, pe As String
    If Not AvSync(d) Then Exit Sub
    aid = SelAsId()
    Set lst = Ctl("lstAvD")
    For i = 0 To lst.ListCount - 1
        If lst.Selected(i) Then nSel = nSel + 1
    Next i
    If nSel = 0 Then
        AvMsg "Bifeaza cel putin un document din lista.", False
        Exit Sub
    End If
    If lst.Selected(0) Or lst.Selected(1) Or lst.Selected(2) Then
        FaMsg "", True
        btnFaCh_Click
        If Not SheetExists("CH_" & aid) Then
            RefreshAv
            AvMsg Ctl("lblFaMsg").Caption, False
            Exit Sub
        End If
    End If
    noPrev = True
    On Error GoTo eh
    For i = 0 To 8
        If lst.Selected(i) Then
            Select Case i
                Case 0: Set ws(1) = DbWb.Worksheets("CH_" & aid)
                Case 1: Set ws(2) = AvizierMake(aid)
                Case 2: Set ws(3) = CentrBuild(aid, d)
                Case 3: Set ws(4) = MakeVenCh(aid, d)
                Case 4
                    df = MakeActivPasiv(aid, d, False, ok)
                    If SheetExists("ACTIVPASIV_" & aid) Then Set ws(5) = DbWb.Worksheets("ACTIVPASIV_" & aid)
                Case 5
                    DoBuget
                    If SheetExists("BUGET_" & aid) Then Set ws(6) = DbWb.Worksheets("BUGET_" & aid)
                Case 6
                    DoSemestrial
                    If SheetExists("RAPORT_SEMESTRIAL_" & aid) Then Set ws(7) = DbWb.Worksheets("RAPORT_SEMESTRIAL_" & aid)
                Case 7: Set ws(8) = ExplicBuild(aid, d)
                Case 8: Set ws(9) = MakeVenChPer(aid, d)
            End Select
            If ws(i + 1) Is Nothing Then bad = bad & lst.List(i, 0) & "; "
        End If
    Next i
    noPrev = False
    On Error GoTo 0
    For i = 1 To 9
        If Not ws(i) Is Nothing Then
            nOk = nOk + 1
            names = names & vbCr & " - " & ws(i).Name
        End If
    Next i
    If nOk = 0 Then
        RefreshAv
        AvMsg "Niciun document nu s-a putut intocmi: " & bad & "(pentru activ-pasiv, deschiderea trebuie validata in Setari contabile).", False
        Exit Sub
    End If
    If doPrint Then
        On Error Resume Next
        pr = Application.ActivePrinter
        On Error GoTo 0
        If MsgBox("Trimit la imprimanta (" & pr & "):" & names, vbYesNo + vbQuestion, "Tiparire documente lunare") = vbNo Then
            RefreshAv
            AvMsg "Tiparire anulata. Documentele sunt intocmite in foile: " & Replace(Mid$(names, 2), vbCr, ""), True
            Exit Sub
        End If
    End If
    RefreshAv
    AvMsg IIf(doPrint, "Trimise la imprimanta: ", "Previzualizate: ") & nOk & " document(e)" & IIf(bad <> "", ". Nu s-au putut intocmi: " & bad, "") & ". Contul bancar este in subsolul paginilor.", (bad = "")
    For i = 1 To 9
        If Not ws(i) Is Nothing Then
            If doPrint Then
                AvOut ws(i)
            Else
                PrintDirect ws(i)
            End If
        End If
    Next i
    Exit Sub
eh:
    noPrev = False
    FastReset
    AvMsg "Eroare la intocmirea documentelor: " & Err.Description, False
End Sub

Private Sub AvOut(ByVal ws As Worksheet)
    BankFooter ws
    On Error Resume Next
    ws.PrintOut Copies:=1
    If Err.Number <> 0 Then
        AvMsg "Tiparirea foii " & ws.Name & " a esuat (" & Err.Description & "). Foaia ramane in registru, tipareste-o din Excel.", False
        Err.Clear
    End If
End Sub

Private Sub BankFooter(ByVal ws As Worksheet)
    Dim aid As Long, ib As String, t As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    ib = FirstIban(aid)
    t = CellS(WsA(), AsRowOf(aid), 2)
    If ib <> "" Then
        t = t & "   |   Cont bancar: " & ib
        If BancaOf(ib) <> "" Then t = t & " (" & BancaOf(ib) & ")"
    End If
    t = Replace(t, "&", "&&")
    On Error Resume Next
    ws.PageSetup.LeftFooter = ""
    ws.PageSetup.CenterFooter = "&8 " & t
    ws.PageSetup.RightFooter = "&8 Pagina &P din &N"
End Sub

Private Function TermAfis(ByVal aid As Long) As Long
    TermAfis = CLng(Val(SetFrom(SetAll(aid), "term_afis", "5")))
    If TermAfis < 1 Then TermAfis = 5
End Function

Private Function TermContest(ByVal aid As Long) As Long
    TermContest = CLng(Val(SetFrom(SetAll(aid), "term_contest", "10")))
    If TermContest < 1 Then TermContest = 10
End Function

Private Function InColl(ByVal c As Collection, ByVal k As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = c(k)
    InColl = (Err.Number = 0)
    Err.Clear
End Function

Private Function MakeVenCh(ByVal aid As Long, ByVal d As Date) As Worksheet
    Dim wt As Worksheet, cv As Variant, nc As Long, fv As Variant, nf As Long, pl As Variant, np As Long, ids As Collection
    Dim r As Long, dd As Date, rw As Long, cNum As Double, cBan As Double, cats() As String, sums() As Double, nCat As Long
    Dim i As Long, k As Long, tI As Double, tC As Double, tP As Double, cat As String, prev As Object
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 19)
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 16) = "" Then
            If VDt(cv, r, 6, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    If Norm(VS(cv, r, 15)) = "numerar" Then
                        cNum = cNum + VD(cv, r, 9)
                    Else
                        cBan = cBan + VD(cv, r, 9)
                    End If
                End If
            End If
        End If
    Next r
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set ids = New Collection
    ReDim cats(0 To nf)
    ReDim sums(0 To nf)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            On Error Resume Next
            ids.Add 1, "k" & VS(fv, r, 1)
            On Error GoTo eh
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    cat = VS(fv, r, 8)
                    k = -1
                    For i = 0 To nCat - 1
                        If cats(i) = cat Then k = i
                    Next i
                    If k < 0 Then
                        k = nCat
                        cats(k) = cat
                        nCat = nCat + 1
                    End If
                    sums(k) = sums(k) + VD(fv, r, 9)
                End If
            End If
        End If
    Next r
    np = LoadBlk(DbWb.Worksheets(SH_PL), pl, 7)
    For r = 2 To np
        If InColl(ids, "k" & VS(pl, r, 2)) Then
            If VDt(pl, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then tP = tP + VD(pl, r, 4)
            End If
        End If
    Next r
    Set wt = DocSheet("VENCH_" & aid, False)
    DocHead wt, aid, "LISTA DE VENITURI SI CHELTUIELI", "Luna " & MonthNameRo(Month(d)) & " " & Year(d) & "   |   intocmita la " & Format$(Date, "dd.mm.yyyy")
    rw = 8
    wt.Cells(rw, 1).Value = "VENITURI (incasari de la proprietari in luna)"
    wt.Cells(rw, 2).Value = "Suma (lei)"
    TblHead wt, rw, 1, 2
    wt.Cells(rw + 1, 1).Value = "Incasari in numerar"
    wt.Cells(rw + 1, 2).Value = cNum
    wt.Cells(rw + 2, 1).Value = "Incasari prin banca"
    wt.Cells(rw + 2, 2).Value = cBan
    wt.Cells(rw + 3, 1).Value = "TOTAL VENITURI"
    wt.Cells(rw + 3, 2).Formula = "=SUM(B" & (rw + 1) & ":B" & (rw + 2) & ")"
    wt.Range(wt.Cells(rw + 3, 1), wt.Cells(rw + 3, 2)).Font.Bold = True
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw + 3, 2)).Borders.LineStyle = 1
    tI = cNum + cBan
    rw = rw + 5
    wt.Cells(rw, 1).Value = "CHELTUIELI (facturi pe luna, pe categorii)"
    wt.Cells(rw, 2).Value = "Suma (lei)"
    TblHead wt, rw, 1, 2
    For i = 0 To nCat - 1
        wt.Cells(rw + 1 + i, 1).Value = cats(i)
        wt.Cells(rw + 1 + i, 2).Value = sums(i)
        tC = tC + sums(i)
    Next i
    If nCat = 0 Then
        wt.Cells(rw + 1, 1).Value = "Nu exista facturi pe aceasta luna"
        k = 1
    Else
        k = nCat
    End If
    wt.Cells(rw + 1 + k, 1).Value = "TOTAL CHELTUIELI FACTURATE"
    wt.Cells(rw + 1 + k, 2).Formula = "=SUM(B" & (rw + 1) & ":B" & (rw + k) & ")"
    wt.Range(wt.Cells(rw + 1 + k, 1), wt.Cells(rw + 1 + k, 2)).Font.Bold = True
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw + 1 + k, 2)).Borders.LineStyle = 1
    rw = rw + k + 3
    wt.Cells(rw, 1).Value = "Plati efectuate in luna catre furnizori (facturi achitate)"
    wt.Cells(rw, 2).Value = tP
    wt.Cells(rw + 1, 1).Value = "Venituri - cheltuieli facturate (diferenta lunii)"
    wt.Cells(rw + 1, 2).Value = Round(tI - tC, 2)
    wt.Range(wt.Cells(rw + 1, 1), wt.Cells(rw + 1, 2)).Font.Bold = True
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw + 1, 2)).Borders.LineStyle = 1
    wt.Range("B9:B" & CStr(rw + 1)).NumberFormat = "#,##0.00"
    wt.Cells(rw + 3, 1).Value = "Incasarile sunt cele din chitantele neanulate ale lunii; cheltuielile sunt facturile cu data din luna aleasa."
    wt.Cells(rw + 3, 1).Font.Italic = True
    wt.Cells(rw + 5, 1).Value = "Administrator: " & RolName(aid, "adm") & "          Presedinte: " & RolName(aid, "pres")
    wt.Columns(1).ColumnWidth = 62
    wt.Columns(2).ColumnWidth = 18
    wt.Range("A1").Select
    prev.Activate
    FastOff
    Set MakeVenCh = wt
    Exit Function
eh:
    FastReset
    AvMsg "Eroare la lista de venituri si cheltuieli: " & Err.Description, False
End Function

'  Venituri si cheltuieli pe o perioada (luna aleasa pana in luna din campul "pana in luna"), cu situatia financiara optionala
Private Function MakeVenChPer(ByVal aid As Long, ByVal d1 As Date) As Worksheet
    Dim d2 As Date, dE As Date, dN As Date, dA As Date, tx As String, nmo As Long, k As Long, i As Long, j As Long, r As Long
    Dim iv As Variant, ni As Long, fv As Variant, nf As Long, pl As Variant, np As Long, cv As Variant, nc As Long, dd As Date
    Dim inc() As Double, fct() As Double, pla() As Double, ids As Collection, idsA As Collection
    Dim cats() As String, csum() As Double, nCat As Long, cat As String, found As Boolean
    Dim wt As Worksheet, rw As Long, r0 As Long, prev As Object, cNum As Double, cBan As Double, fAc As Double, pAc As Double
    Dim pv As Variant, rws() As Long, m As Long, rRest() As Double, rPen() As Double, rTc() As Double, rTp() As Double
    Dim fsr() As Double, sRest As Double, sPen As Double, sFond As Double, tt As Double, withFin As Boolean, hCat As Long, hFin As Long
    tx = Trim$(Gt("txtAvLuna2"))
    If tx = "" Then
        d2 = d1
    ElseIf Not ParseMon(tx, d2) Then
        AvMsg "Luna din campul 'pana in luna' nu este valida (scrie ll.aaaa).", False
        Exit Function
    End If
    d1 = DateSerial(Year(d1), Month(d1), 1)
    d2 = DateSerial(Year(d2), Month(d2), 1)
    If d2 < d1 Then
        AvMsg "Luna 'pana in luna' trebuie sa fie dupa luna aleasa sus.", False
        Exit Function
    End If
    nmo = (Year(d2) - Year(d1)) * 12 + Month(d2) - Month(d1) + 1
    If nmo > 36 Then
        AvMsg "Perioada poate avea cel mult 36 de luni.", False
        Exit Function
    End If
    dN = DateSerial(Year(d2), Month(d2) + 1, 1)
    dE = dN - 1
    dA = dE
    If dA > Date Then dA = Date
    withFin = (Ctl("chkAvFin").Value = True)
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    ReDim inc(0 To nmo - 1, 0 To 4)
    ReDim fct(0 To nmo - 1)
    ReDim pla(0 To nmo - 1)
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For r = 2 To ni
        If VS(iv, r, 2) = CStr(aid) Then
            If VDt(iv, r, 4, dd) Then
                k = (Year(dd) - Year(d1)) * 12 + Month(dd) - Month(d1)
                If k >= 0 And k < nmo Then
                    Select Case Norm(VS(iv, r, 6))
                        Case "intretinere": j = 0
                        Case "fond rulment": j = 1
                        Case "fond reparatii": j = 2
                        Case "penalizari": j = 3
                        Case Else: j = 4
                    End Select
                    inc(k, j) = inc(k, j) + VD(iv, r, 5)
                End If
            End If
        End If
    Next r
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 19)
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 16) = "" Then
            If VDt(cv, r, 6, dd) Then
                If dd >= d1 And dd <= dE Then
                    If Norm(VS(cv, r, 15)) = "numerar" Then cNum = cNum + VD(cv, r, 9) Else cBan = cBan + VD(cv, r, 9)
                End If
            End If
        End If
    Next r
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set ids = New Collection
    Set idsA = New Collection
    ReDim cats(0 To nf)
    ReDim csum(0 To nf)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 3, dd) Then
                If dd < dN Then
                    On Error Resume Next
                    idsA.Add 1, "k" & VS(fv, r, 1)
                    On Error GoTo eh
                    fAc = fAc + VD(fv, r, 9)
                End If
                k = (Year(dd) - Year(d1)) * 12 + Month(dd) - Month(d1)
                If k >= 0 And k < nmo Then
                    fct(k) = fct(k) + VD(fv, r, 9)
                    cat = VS(fv, r, 8)
                    found = False
                    For i = 0 To nCat - 1
                        If cats(i) = cat Then found = True: Exit For
                    Next i
                    If Not found Then
                        i = nCat
                        cats(i) = cat
                        nCat = nCat + 1
                    End If
                    csum(i) = csum(i) + VD(fv, r, 9)
                    On Error Resume Next
                    ids.Add 1, "k" & VS(fv, r, 1)
                    On Error GoTo eh
                End If
            End If
        End If
    Next r
    np = LoadBlk(DbWb.Worksheets(SH_PL), pl, 7)
    For r = 2 To np
        If VDt(pl, r, 3, dd) Then
            If InColl(ids, "k" & VS(pl, r, 2)) Then
                k = (Year(dd) - Year(d1)) * 12 + Month(dd) - Month(d1)
                If k >= 0 And k < nmo Then pla(k) = pla(k) + VD(pl, r, 4)
            End If
            If InColl(idsA, "k" & VS(pl, r, 2)) And dd <= dE Then pAc = pAc + VD(pl, r, 4)
        End If
    Next r
    Set wt = DocSheet("VENCHPER_" & aid, True)
    DocHead wt, aid, "VENITURI SI CHELTUIELI PE PERIOADA", "Perioada: " & MonthNameRo(Month(d1)) & " " & Year(d1) & IIf(nmo > 1, " - " & MonthNameRo(Month(d2)) & " " & Year(d2), "") & "   |   intocmit la " & Format$(Date, "dd.mm.yyyy")
    rw = 8
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 10)).Value = Array("Luna", "Intretinere", "Fond rulment", "Fond reparatii", "Penalizari", "Alte incasari", "TOTAL VENITURI (incasari)", "Cheltuieli facturate", "Plati catre furnizori", "Venituri - cheltuieli facturate")
    TblHead wt, rw, 1, 10
    r0 = rw
    For k = 0 To nmo - 1
        rw = rw + 1
        dd = DateSerial(Year(d1), Month(d1) + k, 1)
        wt.Cells(rw, 1).Value = MonthNameRo(Month(dd)) & " " & Year(dd)
        For j = 0 To 4
            wt.Cells(rw, 2 + j).Value = inc(k, j)
        Next j
        wt.Cells(rw, 7).Formula = "=SUM(B" & rw & ":F" & rw & ")"
        wt.Cells(rw, 8).Value = fct(k)
        wt.Cells(rw, 9).Value = pla(k)
        wt.Cells(rw, 10).Formula = "=G" & rw & "-H" & rw
    Next k
    rw = rw + 1
    wt.Cells(rw, 1).Value = "TOTAL PERIOADA"
    For j = 2 To 10
        wt.Cells(rw, j).Formula = "=SUM(" & wt.Cells(r0 + 1, j).Address(False, False) & ":" & wt.Cells(rw - 1, j).Address(False, False) & ")"
    Next j
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 10)).Font.Bold = True
    wt.Range(wt.Cells(r0 + 1, 2), wt.Cells(rw, 10)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(r0, 1), wt.Cells(rw, 10)).Borders.LineStyle = 1
    rw = rw + 2
    wt.Cells(rw, 1).Value = "CHELTUIELI FACTURATE PE CATEGORII (in perioada)"
    hCat = rw
    wt.Cells(rw, 2).Value = "Suma (lei)"
    TblHead wt, rw, 1, 2
    r0 = rw
    For i = 0 To nCat - 1
        rw = rw + 1
        wt.Cells(rw, 1).Value = cats(i)
        wt.Cells(rw, 2).Value = csum(i)
    Next i
    If nCat = 0 Then
        rw = rw + 1
        wt.Cells(rw, 1).Value = "Nu exista facturi in perioada"
    End If
    rw = rw + 1
    wt.Cells(rw, 1).Value = "TOTAL CHELTUIELI FACTURATE"
    wt.Cells(rw, 2).Formula = "=SUM(B" & (r0 + 1) & ":B" & (rw - 1) & ")"
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 2)).Font.Bold = True
    wt.Range(wt.Cells(r0 + 1, 2), wt.Cells(rw, 2)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(r0, 1), wt.Cells(rw, 2)).Borders.LineStyle = 1
    If withFin Then
        m = SortedApts(aid, pv, rws)
        If m > 0 Then
            CalcRest aid, dN, dA, pv, rws, m, rRest, rPen, rTc, rTp
            FondAptStart aid, pv, rws, m, dN, fsr
            For i = 1 To m
                sRest = sRest + rRest(i)
                sPen = sPen + rPen(i)
                sFond = sFond + fsr(i)
            Next i
        End If
        rw = rw + 2
        wt.Cells(rw, 1).Value = "SITUATIA FINANCIARA la " & Format$(dE, "dd.mm.yyyy")
        hFin = rw
        wt.Cells(rw, 2).Value = "Suma (lei)"
        TblHead wt, rw, 1, 2
        r0 = rw
        wt.Cells(rw + 1, 1).Value = "Incasari de la proprietari in perioada - in numerar"
        wt.Cells(rw + 1, 2).Value = cNum
        wt.Cells(rw + 2, 1).Value = "Incasari de la proprietari in perioada - prin banca"
        wt.Cells(rw + 2, 2).Value = cBan
        wt.Cells(rw + 3, 1).Value = "Datorii catre furnizori (facturi neachitate pana la data raportului)"
        wt.Cells(rw + 3, 2).Value = Round(fAc - pAc, 2)
        wt.Cells(rw + 4, 1).Value = "De incasat de la proprietari - restante intretinere (inclusiv fonduri din lista)"
        wt.Cells(rw + 4, 2).Value = Round(sRest, 2)
        wt.Cells(rw + 5, 1).Value = "De incasat de la proprietari - penalizari calculate pana la " & Format$(dA, "dd.mm.yyyy") & IIf(dA < dE, " (data de azi; scadentele ulterioare nu sunt inca depasite)", "")
        wt.Cells(rw + 5, 2).Value = Round(sPen, 2)
        wt.Cells(rw + 6, 1).Value = "Sold fond de rulment al apartamentelor (informativ)"
        wt.Cells(rw + 6, 2).Value = Round(sFond, 2)
        wt.Range(wt.Cells(r0 + 1, 2), wt.Cells(rw + 6, 2)).NumberFormat = "#,##0.00"
        wt.Range(wt.Cells(r0, 1), wt.Cells(rw + 6, 2)).Borders.LineStyle = 1
        rw = rw + 7
        wt.Cells(rw, 1).Value = "Situatia este calculata din registrele programului (incasari, facturi, plati, liste repartizate); nu inlocuieste balanta contabila (Activ-pasiv)."
        wt.Cells(rw, 1).Font.Italic = True
    End If
    rw = rw + 1
    wt.Cells(rw + 1, 1).Value = "Incasarile sunt cele inregistrate pe chitante neanulate, pe luna incasarii; cheltuielile sunt facturile cu luna din perioada; platile sunt cele ale acestor facturi."
    wt.Cells(rw + 1, 1).Font.Italic = True
    rw = rw + 3
    rw = SignBlock(wt, rw, aid)
    wt.Columns(1).ColumnWidth = 58
    wt.Range(wt.Columns(2), wt.Columns(10)).ColumnWidth = 15
    wt.Rows(8).RowHeight = 30
    wt.Rows(hCat).RowHeight = 15
    If withFin Then wt.Rows(hFin).RowHeight = 15
    wt.Range("A1").Select
    prev.Activate
    FastOff
    Set MakeVenChPer = wt
    Exit Function
eh:
    FastReset
    AvMsg "Eroare la raportul pe perioada: " & Err.Description, False
End Function

' ============================================================
'  Trimitere email (server SMTP): notificari de restanta, lista de plata, calculul facturilor
' ============================================================

Private Sub btnAvS5_Click()
    AvGo 5
End Sub

Private Sub BuildMl(ByVal pg As Object)
    Dim c As Object, fr As Object, l As Object
    Set frMl = FrameOver(pg, "frMl")
    Set fr = frMl
    Set c = MkLbl(fr, "lblMlAs", "", 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(fr, "lbMlHint", "Trimite proprietarilor, prin serverul de email setat mai jos, notificari de restanta, lista de plata a apartamentului sau calculul facturilor (PDF atasat si detaliul in corpul mesajului). Alege tipul, apasa 'Pregateste lista', bifeaza apartamentele, fa o proba la adresa ta, apoi trimite. Parola nu se salveaza.", 10, 22, 810, 30)
    c.ForeColor = RGB(0, 0, 160)
    c.WordWrap = True
    MkLbl fr, "lbMlTip", "Ce trimiti", 10, 56, 200, 12
    MkCbo fr, "cboMlTip", 10, 69, 300, 18, False
    MkLbl fr, "lbMlLuna", "Luna listei (ll.aaaa)", 320, 56, 100, 12
    MkCbo fr, "cboMlLuna", 320, 69, 90, 18, False
    MkLbl fr, "lbMlPL", "Restanta: luni minim", 420, 56, 100, 12
    MkTxt fr, "txtMlPL", 420, 69, 60, 18
    MkLbl fr, "lbMlPS", "Suma minima (lei)", 490, 56, 90, 12
    MkTxt fr, "txtMlPS", 490, 69, 70, 18
    MkLbl fr, "lbMlTm", "Termen plata (zile)", 570, 56, 100, 12
    MkTxt fr, "txtMlTm", 570, 69, 60, 18
    Set c = MkLbl(fr, "lbMlPN", "Pragul se aplica la notificarile de restanta (ambele conditii).", 640, 62, 180, 26)
    c.WordWrap = True
    c.ForeColor = RGB(90, 90, 90)
    MkLbl fr, "lbMlSv", "Server SMTP", 10, 96, 150, 12
    MkTxt fr, "txtMlSrv", 10, 109, 150, 18
    MkLbl fr, "lbMlPt", "Port", 166, 96, 46, 12
    MkTxt fr, "txtMlPort", 166, 109, 46, 18
    MkLbl fr, "lbMlUs", "Utilizator (cont email)", 218, 96, 170, 12
    MkTxt fr, "txtMlUser", 218, 109, 170, 18
    MkLbl fr, "lbMlPw", "Parola (nu se salveaza)", 394, 96, 126, 12
    Set c = MkTxt(fr, "txtMlPar", 394, 109, 120, 18)
    c.PasswordChar = "*"
    MkLbl fr, "lbMlFr", "Adresa expeditor", 520, 96, 170, 12
    MkTxt fr, "txtMlFrom", 520, 109, 170, 18
    MkChk fr, "chkMlSsl", "SSL (port 465)", 698, 109, 118, 18
    MkLbl fr, "lbMlNm", "Nume expeditor", 10, 136, 200, 12
    MkTxt fr, "txtMlNume", 10, 149, 200, 18
    MkLbl fr, "lbMlTs", "Adresa pentru proba", 220, 136, 200, 12
    MkTxt fr, "txtMlTest", 220, 149, 200, 18
    Set btnMlSave = MkBtn(fr, "btnMlSave", "Salveaza setarile (fara parola)", 430, 147, 200, 22)
    ColHead fr, "hMl", 186, 10, "Apartament", 110
    ColHead fr, "hMl", 186, 120, "Proprietar", 170
    ColHead fr, "hMl", 186, 290, "Email", 190
    ColHead fr, "hMl", 186, 480, "Suma (lei)", 80
    ColHead fr, "hMl", 186, 560, "Observatii", 260
    Set l = fr.Controls.Add("Forms.ListBox.1", "lstMl", True)
    l.Left = 10
    l.Top = 200
    l.Width = 816
    l.Height = 140
    l.ColumnCount = 5
    l.ColumnWidths = "110;170;190;80;260"
    l.ListStyle = 1
    l.MultiSelect = 1
    reg.Add l, "lstMl"
    Set c = MkLbl(fr, "lblMlMsg", "", 10, 344, 816, 38)
    c.WordWrap = True
    Set btnMlList = MkBtn(fr, "btnMlList", "Pregateste lista >>", 10, 384, 190, 26)
    Set btnMlTst = MkBtn(fr, "btnMlTst", "Trimite proba la adresa de proba >>", 206, 384, 250, 26)
    Set btnMlSnd = MkBtn(fr, "btnMlSnd", "Trimite mesajele bifate >>", 462, 384, 250, 26)
    btnMlSnd.Font.Bold = True
    fr.Visible = False
End Sub

Private Sub MlMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblMlMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblMlMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblMlMsg").Caption = t
End Sub

Private Function MlTipName(ByVal tip As Long) As String
    Select Case tip
        Case 0: MlTipName = "Notificare restanta"
        Case 1: MlTipName = "Lista de plata"
        Case Else: MlTipName = "Lista de plata + calcul facturi"
    End Select
End Function

Private Sub MlInit()
    Dim aid As Long, sc As Collection, old As Boolean, l As Object
    aid = SelAsId()
    old = busy
    busy = True
    Set l = Ctl("cboMlTip")
    If l.ListCount = 0 Then
        l.AddItem "Notificare de restanta (apartamentele restante)"
        l.AddItem "Lista de plata a apartamentului (PDF + in mesaj)"
        l.AddItem "Lista de plata + calculul facturilor (PDF + in mesaj)"
        l.ListIndex = 0
    End If
    PFillLuni "cboMlLuna"
    If Trim$(Ctl("cboFaLuna").Text) <> "" Then SelCombo "cboMlLuna", Ctl("cboFaLuna").Text, True
    If aid = 0 Then
        Ctl("lblMlAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia din bara de sus)."
    Else
        Ctl("lblMlAs").Caption = "Asociatia: " & CellS(WsA(), AsRowOf(aid), 2)
        Set sc = SetAll(aid)
        SetT "txtMlSrv", SetFrom(sc, "ml_srv", "")
        SetT "txtMlPort", SetFrom(sc, "ml_port", "465")
        SetT "txtMlUser", SetFrom(sc, "ml_user", "")
        SetT "txtMlFrom", SetFrom(sc, "ml_from", "")
        SetT "txtMlNume", SetFrom(sc, "ml_nume", CellS(WsA(), AsRowOf(aid), 2))
        SetT "txtMlTest", SetFrom(sc, "ml_test", "")
        SetT "txtMlPL", SetFrom(sc, "ml_pl", "1")
        SetT "txtMlPS", SetFrom(sc, "ml_ps", "0")
        SetT "txtMlTm", SetFrom(sc, "ml_term", "10")
        Ctl("chkMlSsl").Value = (SetFrom(sc, "ml_ssl", "1") = "1")
    End If
    Ctl("lblMlMsg").Caption = ""
    busy = old
End Sub

Private Function MlSaveSet(ByVal quiet As Boolean) As Boolean
    Dim aid As Long, pl As String, ps As String, tm As String, pt As String
    aid = SelAsId()
    If aid = 0 Then
        MlMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Function
    End If
    pl = Trim$(Gt("txtMlPL"))
    ps = Replace(Trim$(Gt("txtMlPS")), ",", ".")
    tm = Trim$(Gt("txtMlTm"))
    pt = Trim$(Gt("txtMlPort"))
    If Not IsInt(pl) Then
        MlMsg "Luni minim de restanta: scrie un numar intreg (0 = oricate).", False
        Exit Function
    End If
    If Val(ps) < 0 Or (ps <> "" And Not IsNumeric(ps)) Then
        MlMsg "Suma minima: scrie un numar (de exemplu 50).", False
        Exit Function
    End If
    If Not IsInt(tm) Then
        MlMsg "Termen de plata: scrie numarul de zile (de exemplu 10).", False
        Exit Function
    End If
    If pt <> "" And Not IsInt(pt) Then
        MlMsg "Port: scrie un numar (465 pentru SSL).", False
        Exit Function
    End If
    If ps = "" Then ps = "0"
    SetPut aid, "ml_pl", pl
    SetPut aid, "ml_ps", ps
    SetPut aid, "ml_term", tm
    SetPut aid, "ml_srv", Trim$(Gt("txtMlSrv"))
    SetPut aid, "ml_port", pt
    SetPut aid, "ml_user", Trim$(Gt("txtMlUser"))
    SetPut aid, "ml_from", Trim$(Gt("txtMlFrom"))
    SetPut aid, "ml_nume", Trim$(Gt("txtMlNume"))
    SetPut aid, "ml_test", Trim$(Gt("txtMlTest"))
    SetPut aid, "ml_ssl", IIf(Ctl("chkMlSsl").Value, "1", "0")
    If Not quiet Then MlMsg "Setarile de email au fost salvate (parola nu se salveaza).", True
    MlSaveSet = True
End Function

Private Sub btnMlSave_Click()
    MlSaveSet False
End Sub

Private Function MlEmailOk(ByVal e As String) As Boolean
    Dim p As Long
    e = Trim$(e)
    p = InStr(e, "@")
    If p < 2 Then Exit Function
    If InStr(p, e, ".") < p + 2 Then Exit Function
    If InStr(e, " ") > 0 Then Exit Function
    MlEmailOk = True
End Function

Private Sub MlLogEnsure()
    EnsureSheet SH_ML, Array("Data si ora", "Id asoc.", "Cheie apartament", "Apartament", "Email", "Tip", "Luna", "Subiect", "Suma (lei)", "Stare"), _
        Array(17, 8, 16, 26, 30, 28, 10, 50, 12, 50)
End Sub

Private Sub MlLogPut(ByVal aid As Long, ByVal key As String, ByVal apTxt As String, ByVal em As String, ByVal tip As Long, ByVal lk As String, ByVal subj As String, ByVal sm As Double, ByVal st As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_ML)
    r = LastRow(ws) + 1
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 10)).NumberFormat = "@"
    ws.Cells(r, 1).Value = Format$(Now, "dd.mm.yyyy hh:nn")
    ws.Cells(r, 2).Value = CStr(aid)
    ws.Cells(r, 3).Value = key
    ws.Cells(r, 4).Value = apTxt
    ws.Cells(r, 5).Value = em
    ws.Cells(r, 6).Value = MlTipName(tip)
    ws.Cells(r, 7).Value = lk
    ws.Cells(r, 8).Value = subj
    ws.Cells(r, 9).Value = Format$(sm, "0.00")
    ws.Cells(r, 10).Value = st
End Sub

Private Function MlSentOn(ByVal aid As Long, ByVal key As String, ByVal tip As Long, ByVal lk As String) As String
    Dim v As Variant, n As Long, r As Long
    n = LoadBlk(DbWb.Worksheets(SH_ML), v, 10)
    For r = n To 2 Step -1
        If VS(v, r, 2) = CStr(aid) And VS(v, r, 3) = key And VS(v, r, 6) = MlTipName(tip) And VS(v, r, 7) = lk And VS(v, r, 10) = "Trimis" Then
            MlSentOn = Left$(VS(v, r, 1), 10)
            Exit Function
        End If
    Next r
End Function

Private Function MlLunaKey() As String
    If mlTip = 0 Then
        MlLunaKey = Format$(Date, "mm.yyyy")
    Else
        MlLunaKey = Format$(mlD, "mm.yyyy")
    End If
End Function

Private Sub btnMlList_Click()
    Dim aid As Long, tip As Long, d As Date, pv As Variant, rws() As Long, m As Long, i As Long, k As Long, r As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim oT() As String, oD() As Date, oA() As Double, oP() As Double, oFnd() As Double, oPnz() As Double
    Dim nR As Long, luni As Long, sm As Double, pL As Long, pS As Double, lst As Object, em As String, ob As String, sent As String
    Dim wl As Worksheet, cP As Long, j As Long, lk As String, nOk As Long, nNo As Long, nSk As Long, ok As Boolean
    aid = SelAsId()
    If aid = 0 Then
        MlMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    tip = Ctl("cboMlTip").ListIndex
    If tip < 0 Then
        MlMsg "Alege ce trimiti.", False
        Exit Sub
    End If
    If Not MlSaveSet(True) Then Exit Sub
    Ctl("lstMl").Clear
    mlN = 0
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        MlMsg "Asociatia nu are apartamente.", False
        Exit Sub
    End If
    pL = CLng(Val(Gt("txtMlPL")))
    pS = Val(Replace(Gt("txtMlPS"), ",", "."))
    FastOn
    On Error GoTo eh
    MlLogEnsure
    mlTip = tip
    If tip = 0 Then
        CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    Else
        If Not ParseMon(Ctl("cboMlLuna").Text, d) Then
            FastOff
            MlMsg "Alege luna listei (ll.aaaa).", False
            Exit Sub
        End If
        If Not SheetExists("CH_" & aid) Then
            FastOff
            MlMsg "Nu exista lista de plata. Repartizeaza mai intai luna (Facturi lunare).", False
            Exit Sub
        End If
        Set wl = DbWb.Worksheets("CH_" & aid)
        If Left$(CStr(wl.Cells(2, 1).Value) & "          ", Len("Luna: " & MonthNameRo(Month(d)) & " " & Year(d))) <> "Luna: " & MonthNameRo(Month(d)) & " " & Year(d) Then
            FastOff
            MlMsg "Lista de plata existenta este pentru alta luna (" & CStr(wl.Cells(2, 1).Value) & "). Repartizeaza luna " & Format$(d, "mm.yyyy") & " din Facturi lunare.", False
            Exit Sub
        End If
        cP = 0
        For j = 8 To wl.Cells(5, wl.Columns.Count).End(-4159).Column
            If CStr(wl.Cells(5, j).Value) = "TOTAL DE PLATA" Then cP = j
        Next j
        If cP = 0 Then
            FastOff
            MlMsg "Nu gasesc coloana TOTAL DE PLATA in lista. Repartizeaza din nou luna.", False
            Exit Sub
        End If
        mlD = d
    End If
    lk = IIf(tip = 0, Format$(Date, "mm.yyyy"), Format$(d, "mm.yyyy"))
    Set lst = Ctl("lstMl")
    lst.Clear
    mlN = 0
    ReDim mlI(0 To m)
    ReDim mlSum(0 To m)
    For i = 1 To m
        r = rws(i - 1)
        ob = ""
        If tip = 0 Then
            sm = Round(rest(i) + pen(i), 2)
            If sm <= 0.005 Then GoTo nxt
            nR = RestLines(aid, AptKey(pv, r), pv, r, Date, oT, oD, oA, oP, oFnd, oPnz)
            luni = 0
            For k = 1 To nR
                If oA(k) - oP(k) > 0.005 Then luni = luni + 1
            Next k
            If luni < pL Or sm < pS Then
                nSk = nSk + 1
                GoTo nxt
            End If
            ob = luni & IIf(luni = 1, " luna restanta", " luni restante")
        Else
            If IsNumeric(wl.Cells(i + 5, cP).Value) Then sm = CDbl(wl.Cells(i + 5, cP).Value) Else sm = 0
        End If
        em = Trim$(VS(pv, r, 10))
        ok = (InStr(em, "@") > 1 And InStr(em, ".") > 0 And InStr(em, " ") = 0)
        If Not ok Then
            ob = ob & IIf(ob <> "", "; ", "") & "fara email valid (da-i pe hartie)"
            nNo = nNo + 1
        End If
        sent = MlSentOn(aid, AptKey(pv, r), tip, lk)
        If sent <> "" Then
            ob = ob & IIf(ob <> "", "; ", "") & "deja trimis la " & sent
            ok = False
        End If
        mlN = mlN + 1
        mlI(mlN) = i
        mlSum(mlN) = sm
        lst.AddItem VS(pv, r, 3) & " / sc. " & VS(pv, r, 4) & " / ap. " & VS(pv, r, 5)
        lst.List(mlN - 1, 1) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
        lst.List(mlN - 1, 2) = em
        lst.List(mlN - 1, 3) = Format$(sm, "0.00")
        lst.List(mlN - 1, 4) = ob
        lst.Selected(mlN - 1) = ok
        If ok Then nOk = nOk + 1
nxt:
    Next i
    FastOff
    If mlN = 0 Then
        MlMsg IIf(tip = 0, "Niciun apartament nu depaseste pragul de restanta (" & nSk & " sub prag).", "Nu exista apartamente in lista."), True
        Exit Sub
    End If
    MlMsg mlN & " apartamente in lista, " & nOk & " bifate pentru trimitere" & IIf(nNo > 0, "; " & nNo & " fara email valid", "") & IIf(nSk > 0, "; " & nSk & " restante sub prag nu sunt incluse", "") & ". Fa mai intai o proba la adresa ta.", True
    Exit Sub
eh:
    FastReset
    MlMsg "Eroare la pregatirea listei: " & Err.Description, False
End Sub

Private Function MlFm(ByVal x As Double) As String
    MlFm = Format$(x, "0.00")
End Function

Private Function MlSafe(ByVal t As String) As String
    Dim i As Long, c As String, o As String
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        If c Like "[A-Za-z0-9]" Then o = o & c Else o = o & "_"
    Next i
    MlSafe = o
End Function

'  Liniile (cheltuiala, suma) ale unui apartament din lista de plata CH_
Private Function MlRows(ByVal aid As Long, ByVal ai As Long, ByRef hd() As String, ByRef vl() As Double) As Long
    Dim wl As Worksheet, lastC As Long, j As Long, h As String, x As Double, n As Long, lei As Boolean
    Set wl = DbWb.Worksheets("CH_" & aid)
    lastC = wl.Cells(5, wl.Columns.Count).End(-4159).Column
    ReDim hd(1 To lastC)
    ReDim vl(1 To lastC)
    For j = 8 To lastC
        h = CStr(wl.Cells(5, j).Value)
        lei = (Right$(h, 6) = " (lei)" And InStr(h, "informativ") = 0)
        If h = "Total cheltuieli luna" Or h = "Restanta" Or h = "Penalizari" Or h = "TOTAL DE PLATA" Then lei = True
        If lei Then
            x = 0
            If IsNumeric(wl.Cells(ai + 5, j).Value) Then x = CDbl(wl.Cells(ai + 5, j).Value)
            If h = "TOTAL DE PLATA" Or (Abs(x) > 0.004 And Not wl.Columns(j).Hidden) Then
                n = n + 1
                hd(n) = Replace(Replace(h, " - valoare (lei)", ""), " (lei)", "")
                If h = "Restanta" And x < 0 Then hd(n) = "Avans / suma platita in plus"
                vl(n) = x
            End If
        End If
    Next j
    MlRows = n
End Function

Private Function MlExport(ByVal ws As Worksheet, ByVal path As String) As String
    On Error Resume Next
    If Dir(path) <> "" Then Kill path
    ws.ExportAsFixedFormat Type:=0, Filename:=path, Quality:=0, IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False
    If Err.Number <> 0 Then
        MlExport = "PDF nu s-a putut crea (" & Err.Description & ")"
        Err.Clear
    ElseIf Dir(path) = "" Then
        MlExport = "PDF nu s-a putut crea"
    End If
End Function

Private Function MlSmtp(ByVal srv As String, ByVal port As Long, ByVal usr As String, ByVal pw As String, ByVal ssl As Boolean, _
                        ByVal fromA As String, ByVal fromN As String, ByVal toA As String, ByVal subj As String, ByVal body As String, _
                        ByRef files() As String, ByVal nF As Long) As String
    Dim msg As Object, ns As String, i As Long, fso As Object, fd As String, ts As Object
    On Error GoTo eh
    If Trim$(srv) = "" Then
        Set fso = CreateObject("Scripting.FileSystemObject")
        fd = DbWb.Path & "\Email_proba\"
        If Not fso.FolderExists(fd) Then fso.CreateFolder fd
        For i = 1 To nF
            fso.CopyFile files(i), fd & fso.GetFileName(files(i)), True
        Next i
        Set ts = fso.CreateTextFile(fd & "Mesaj_" & Replace(fso.GetBaseName(files(1)), "Ap_", "") & ".txt", True, True)
        ts.Write "Catre: " & toA & vbCrLf & "Subiect: " & subj & vbCrLf & "Atasamente: " & nF & " PDF" & vbCrLf & vbCrLf & body
        ts.Close
        MlSmtp = ""
        Exit Function
    End If
    Set msg = CreateObject("CDO.Message")
    ns = "http://schemas.microsoft.com/cdo/configuration/"
    With msg.Configuration.Fields
        .Item(ns & "sendusing") = 2
        .Item(ns & "smtpserver") = srv
        .Item(ns & "smtpserverport") = port
        .Item(ns & "smtpauthenticate") = 1
        .Item(ns & "sendusername") = usr
        .Item(ns & "sendpassword") = pw
        .Item(ns & "smtpusessl") = ssl
        .Item(ns & "smtpconnectiontimeout") = 40
        .Update
    End With
    If fromN <> "" Then
        msg.From = """" & Replace(fromN, """", "") & """ <" & fromA & ">"
    Else
        msg.From = fromA
    End If
    msg.To = Replace(toA, ";", ",")
    msg.Subject = subj
    msg.TextBody = body
    On Error Resume Next
    msg.BodyPart.Charset = "utf-8"
    msg.TextBodyPart.Charset = "utf-8"
    On Error GoTo eh
    For i = 1 To nF
        msg.AddAttachment files(i)
    Next i
    msg.Send
    Exit Function
eh:
    MlSmtp = Err.Description
End Function

'  Construieste mesajul pentru un apartament (subiect, corp, PDF-uri) si il trimite
Private Function MlSendOne(ByVal aid As Long, ByVal n As Long, ByVal toAddr As String, ByVal isTest As Boolean, ByRef subj As String) As String
    Dim ai As Long, r As Long, ar As Long, sc As Collection, asoc As String, apt As String, nm As String, iban As String, orar As String, adm As String
    Dim body As String, files() As String, nF As Long, wt As Worksheet, tmpD As String, pdf As String, e As String
    Dim hd() As String, vl() As Double, nRw As Long, k As Long, rw As Long, term As Date, zs As Long, tm As Long, tot As Double
    Dim srv As String, usr As String, fromA As String, fromN As String, ssl As Boolean, port As Long, d As Date
    ai = mlI(n)
    r = mlRws(ai - 1)
    ar = AsRowOf(aid)
    Set sc = SetAll(aid)
    asoc = CellS(WsA(), ar, 2)
    apt = "bloc " & VS(mlPv, r, 3) & ", scara " & VS(mlPv, r, 4) & ", ap. " & VS(mlPv, r, 5)
    nm = Trim$(VS(mlPv, r, 6) & " " & VS(mlPv, r, 7))
    iban = FirstIban(aid)
    orar = Trim$(SetFrom(sc, "orar_inc", ""))
    adm = RolName(aid, "adm")
    tm = CLng(Val(SetFrom(sc, "ml_term", "10")))
    zs = CLng(ToD(CellS(WsA(), ar, 15)))
    tmpD = Environ$("TEMP")
    If Right$(tmpD, 1) <> "\" Then tmpD = tmpD & "\"
    pdf = tmpD & "Ap_" & MlSafe(VS(mlPv, r, 3) & "_" & VS(mlPv, r, 4) & "_" & VS(mlPv, r, 5)) & ".pdf"
    ReDim files(1 To 2)
    d = mlD
    Set wt = DocSheet("MAIL_TMP", False)
    wt.Columns(1).ColumnWidth = 24
    If mlTip = 0 Then
        wt.Columns(2).ColumnWidth = 11
        wt.Columns(3).ColumnWidth = 12
        wt.Columns(4).ColumnWidth = 12
        wt.Columns(5).ColumnWidth = 12
        wt.Columns(6).ColumnWidth = 12
        wt.Columns(7).ColumnWidth = 12
        wt.Columns(8).ColumnWidth = 13
        rw = RestPage(wt, 1, aid, mlPv, r, mlRest(ai), mlPen(ai), Date)
        tot = Round(mlRest(ai) + mlPen(ai), 2)
        term = Date + tm
        subj = "Notificare restanta intretinere - " & asoc & " - ap. " & VS(mlPv, r, 5)
        body = "Stimate proprietar " & nm & "," & vbCrLf & vbCrLf & _
               "Va informam ca, la data de " & Format$(Date, "dd.mm.yyyy") & ", apartamentul dumneavoastra (" & apt & ") figureaza in evidenta " & asoc & _
               " cu o restanta de " & MlFm(mlRest(ai)) & " lei la cheltuielile de intretinere, la care se adauga penalizari de " & MlFm(mlPen(ai)) & _
               " lei, in total " & MlFm(tot) & " lei." & vbCrLf & vbCrLf & _
               "Va rugam sa achitati suma pana la data de " & Format$(term, "dd.mm.yyyy") & "."
        body = body & vbCrLf & vbCrLf & "Plata se poate face " & IIf(orar <> "", "la casierie (program: " & orar & ")", "la casieria asociatiei") & IIf(iban <> "", " sau in contul " & iban & ", mentionand blocul, scara si apartamentul", "") & "."
        body = body & vbCrLf & vbCrLf & "Detaliul pe luni este in documentul PDF atasat. Penalizarile se calculeaza potrivit Legii nr. 196/2018 si continua sa creasca pana la achitarea datoriei. Daca ati achitat deja suma, va rugam sa ne transmiteti dovada platii si sa ignorati acest mesaj."
    Else
        nRw = MlRows(aid, ai, hd, vl)
        wt.Columns(1).ColumnWidth = 62
        wt.Columns(2).ColumnWidth = 16
        DocHead wt, aid, "LISTA DE PLATA - " & UCase$(MonthNameRo(Month(d))) & " " & Year(d), "Bloc " & VS(mlPv, r, 3) & ", scara " & VS(mlPv, r, 4) & ", ap. " & VS(mlPv, r, 5) & "  -  " & nm
        wt.Cells(8, 1).Value = "Cheltuiala"
        wt.Cells(8, 2).Value = "Suma (lei)"
        TblHead wt, 8, 1, 2
        body = ""
        For k = 1 To nRw
            wt.Cells(8 + k, 1).Value = hd(k)
            wt.Cells(8 + k, 2).Value = vl(k)
            body = body & "  " & hd(k) & ": " & MlFm(vl(k)) & " lei" & vbCrLf
            If hd(k) = "TOTAL DE PLATA" Then tot = vl(k)
        Next k
        wt.Range(wt.Cells(9, 2), wt.Cells(8 + nRw, 2)).NumberFormat = "#,##0.00"
        wt.Range(wt.Cells(8, 1), wt.Cells(8 + nRw, 2)).Borders.LineStyle = 1
        wt.Range(wt.Cells(8 + nRw, 1), wt.Cells(8 + nRw, 2)).Font.Bold = True
        term = DateSerial(Year(d), Month(d) + 1, 1) + zs
        wt.Cells(10 + nRw, 1).Value = "Termen de plata: " & Format$(term, "dd.mm.yyyy")
        If orar <> "" Then wt.Cells(11 + nRw, 1).Value = "Program incasare: " & orar
        If iban <> "" Then wt.Cells(12 + nRw, 1).Value = "Cont bancar: " & iban
        subj = "Lista de plata " & MonthNameRo(Month(d)) & " " & Year(d) & " - " & asoc & " - ap. " & VS(mlPv, r, 5)
        body = "Stimate proprietar " & nm & "," & vbCrLf & vbCrLf & "Va transmitem lista de plata pentru luna " & MonthNameRo(Month(d)) & " " & Year(d) & ", apartamentul dumneavoastra (" & apt & "):" & vbCrLf & vbCrLf & body
        body = body & vbCrLf & "Termen de plata: " & Format$(term, "dd.mm.yyyy") & "."
        body = body & vbCrLf & "Plata se poate face " & IIf(orar <> "", "la casierie (program: " & orar & ")", "la casieria asociatiei") & IIf(iban <> "", " sau in contul " & iban & ", mentionand blocul, scara si apartamentul", "") & "."
        If mlTip = 2 Then
            body = body & vbCrLf & vbCrLf & "Atasat gasiti si calculul cheltuielilor lunii (suma facturii, impartita la, valoare pe unitate)."
        Else
            body = body & vbCrLf & vbCrLf & "Lista de plata este atasata in format PDF."
        End If
    End If
    e = MlExport(wt, pdf)
    Application.DisplayAlerts = False
    wt.Delete
    Application.DisplayAlerts = True
    If e <> "" Then
        MlSendOne = e
        Exit Function
    End If
    nF = 1
    files(1) = pdf
    If mlTip = 2 And mlExp <> "" Then
        nF = 2
        files(2) = mlExp
    End If
    body = body & vbCrLf & vbCrLf & "Cu stima," & vbCrLf & adm & vbCrLf & asoc
    If isTest Then
        subj = "[PROBA] " & subj
        body = "*** Mesaj de proba, trimis doar catre adresa de proba. Destinatarul real ar fi: " & Trim$(VS(mlPv, r, 10)) & " ***" & vbCrLf & vbCrLf & body
    End If
    srv = Trim$(SetFrom(sc, "ml_srv", ""))
    usr = Trim$(SetFrom(sc, "ml_user", ""))
    fromA = Trim$(SetFrom(sc, "ml_from", ""))
    fromN = Trim$(SetFrom(sc, "ml_nume", ""))
    ssl = (SetFrom(sc, "ml_ssl", "1") = "1")
    port = CLng(Val(SetFrom(sc, "ml_port", "465")))
    MlSendOne = MlSmtp(srv, port, usr, Gt("txtMlPar"), ssl, fromA, fromN, toAddr, subj, body, files, nF)
    On Error Resume Next
    Kill pdf
    On Error GoTo 0
End Function

'  Pregatiri comune trimiterii: date apartamente, restante, calculul facturilor (PDF comun)
Private Function MlCtx(ByVal aid As Long) As Boolean
    Dim tc() As Double, tp() As Double, we As Worksheet, tmpD As String
    mlM = SortedApts(aid, mlPv, mlRws)
    If mlM = 0 Then Exit Function
    If mlTip = 0 Then CalcRest aid, DateSerial(2100, 1, 1), Date, mlPv, mlRws, mlM, mlRest, mlPen, tc, tp
    mlExp = ""
    If mlTip = 2 Then
        Set we = ExplicBuild(aid, mlD)
        If we Is Nothing Then
            MlMsg "Nu exista facturi in luna aleasa, deci nu pot atasa calculul facturilor.", False
            Exit Function
        End If
        tmpD = Environ$("TEMP")
        If Right$(tmpD, 1) <> "\" Then tmpD = tmpD & "\"
        mlExp = tmpD & "Calculul_facturilor_" & Format$(mlD, "mm_yyyy") & ".pdf"
        If MlExport(we, mlExp) <> "" Then
            MlMsg "Nu am putut crea PDF-ul cu calculul facturilor.", False
            mlExp = ""
            Exit Function
        End If
    End If
    MlCtx = True
End Function

Private Function MlCheckCfg(ByVal aid As Long, ByVal prev As Boolean) As Boolean
    Dim sc As Collection
    If Not MlSaveSet(True) Then Exit Function
    Set sc = SetAll(aid)
    If prev And Trim$(SetFrom(sc, "ml_srv", "")) = "" Then
        If mlN = 0 Then
            MlMsg "Pregateste mai intai lista.", False
            Exit Function
        End If
        MlCheckCfg = True
        Exit Function
    End If
    If Trim$(SetFrom(sc, "ml_srv", "")) = "" Or Trim$(SetFrom(sc, "ml_user", "")) = "" Or Not MlEmailOk(SetFrom(sc, "ml_from", "")) Then
        MlMsg "Completeaza serverul SMTP, utilizatorul si adresa expeditorului, apoi salveaza setarile.", False
        Exit Function
    End If
    If Gt("txtMlPar") = "" Then
        MlMsg "Scrie parola contului de email (nu se salveaza; trebuie scrisa la fiecare deschidere a programului).", False
        Exit Function
    End If
    If mlN = 0 Then
        MlMsg "Pregateste mai intai lista.", False
        Exit Function
    End If
    MlCheckCfg = True
End Function

Private Sub btnMlTst_Click()
    Dim aid As Long, lst As Object, n As Long, e As String, subj As String, ta As String, prev As Object
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not MlCheckCfg(aid, True) Then Exit Sub
    ta = Trim$(Gt("txtMlTest"))
    If Trim$(Gt("txtMlSrv")) = "" Then
        ta = "(proba fara server)"
    ElseIf Not MlEmailOk(ta) Then
        MlMsg "Scrie adresa ta de email in campul 'Adresa pentru proba' si salveaza setarile.", False
        Exit Sub
    End If
    Set lst = Ctl("lstMl")
    n = lst.ListIndex + 1
    If n < 1 Then n = 1
    DbWb.Activate
    Set prev = ActiveSheet
    FastOn
    If Not MlCtx(aid) Then
        FastOff
        Exit Sub
    End If
    MlMsg "Trimit proba la " & ta & " ...", True
    e = MlSendOne(aid, n, ta, True, subj)
    FastOff
    prev.Activate
    If e = "" And Trim$(Gt("txtMlSrv")) = "" Then
        MlMsg "Server nesetat: am salvat mesajul (text) si PDF-ul pentru " & lst.List(n - 1, 0) & " in folderul " & DbWb.Path & "\Email_proba\ - verifica-le acolo.", True
    ElseIf e = "" Then
        MlMsg "Proba a fost trimisa la " & ta & " (mesajul pentru " & lst.List(n - 1, 0) & "). Verifica cutia de email, inclusiv Spam.", True
    Else
        MlMsg "Proba a esuat: " & e & ". Verifica server, port (465 cu SSL), utilizator si parola.", False
    End If
End Sub

Private Sub btnMlSnd_Click()
    Dim aid As Long, lst As Object, n As Long, nSel As Long, nOk As Long, nErr As Long, e As String, subj As String, em As String
    Dim pv As Variant, r As Long, key As String, prev As Object, lk As String, ap As String, last As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not MlCheckCfg(aid, False) Then Exit Sub
    Set lst = Ctl("lstMl")
    For n = 0 To lst.ListCount - 1
        If lst.Selected(n) Then nSel = nSel + 1
    Next n
    If nSel = 0 Then
        MlMsg "Bifeaza cel putin un apartament din lista.", False
        Exit Sub
    End If
    If MsgBox("Trimit " & nSel & " mesaje (" & MlTipName(mlTip) & ") de la " & Trim$(Gt("txtMlFrom")) & "?" & vbCr & vbCr & "Mesajele ajung la proprietari si nu pot fi retrase.", vbYesNo + vbQuestion, "Trimitere email") = vbNo Then
        MlMsg "Trimitere anulata.", True
        Exit Sub
    End If
    DbWb.Activate
    Set prev = ActiveSheet
    FastOn
    MlLogEnsure
    If Not MlCtx(aid) Then
        FastOff
        Exit Sub
    End If
    lk = MlLunaKey()
    For n = 1 To mlN
        If lst.Selected(n - 1) Then
            r = mlRws(mlI(n) - 1)
            em = Trim$(lst.List(n - 1, 2))
            key = AptKey(mlPv, r)
            ap = lst.List(n - 1, 0)
            MlMsg "Trimit " & (nOk + nErr + 1) & " din " & nSel & " (" & ap & ") ...", True
            DoEvents
            e = MlSendOne(aid, n, em, False, subj)
            If e = "" Then
                nOk = nOk + 1
                MlLogPut aid, key, ap, em, mlTip, lk, subj, mlSum(n), "Trimis"
                lst.List(n - 1, 4) = "trimis acum"
                lst.Selected(n - 1) = False
            Else
                nErr = nErr + 1
                last = e
                MlLogPut aid, key, ap, em, mlTip, lk, subj, mlSum(n), "Eroare: " & e
                lst.List(n - 1, 4) = "EROARE: " & e
                If nOk = 0 And nErr >= 2 Then Exit For
            End If
            Application.Wait Now + TimeValue("0:00:01")
        End If
    Next n
    FastOff
    prev.Activate
    If nErr = 0 Then
        MlMsg "Trimise: " & nOk & " mesaje. Jurnalul este in foaia " & SH_ML & ".", True
    Else
        MlMsg "Trimise: " & nOk & ", esuate: " & nErr & " (ultima eroare: " & last & "). Cele esuate raman in lista; vezi foaia " & SH_ML & ".", False
    End If
End Sub

' ---------------- sfarsit modul email ----------------

Private Function AvizierMake(ByVal aid As Long) As Worksheet
    Dim wl As Worksheet, wa As Worksheet, nm As String, r As Long, prev As Object
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    nm = "AVIZIER_" & aid
    If SheetExists(nm) Then
        Application.DisplayAlerts = False
        DbWb.Worksheets(nm).Delete
        Application.DisplayAlerts = True
    End If
    Set wl = DbWb.Worksheets("CH_" & aid)
    wl.Copy After:=DbWb.Worksheets(DbWb.Worksheets.Count)
    Set wa = ActiveSheet
    wa.Name = nm
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    On Error GoTo eh
    wa.Columns(5).Delete
    wa.Cells(1, 1).Value = "LISTA DE PLATA (AVIZIER) - " & CellS(WsA(), AsRowOf(aid), 2)
    r = LastRow(wa) + 2
    wa.Cells(r, 1).Value = "Lista este afisata fara numele proprietarilor; apartamentele sunt identificate doar prin bloc, scara si numarul apartamentului."
    wa.Cells(r, 1).Font.Italic = True
    wa.Range("A1").Select
    DbWb.Activate: prev.Activate
    FastOff
    Set AvizierMake = wa
    Exit Function
eh:
    FastReset
    AvMsg "Eroare la lista pentru avizier: " & Err.Description, False
End Function

'  Unitatea de masura a "impartita la" pentru fiecare mod de repartizare
Private Function ExplUnit(ByVal md As String) As String
    Select Case Norm(md)
        Case "consum apa rece", "consum apa calda"
            ExplUnit = "mc"
        Case "consum agent termic"
            ExplUnit = "unitati consum"
        Case "pe persoana"
            ExplUnit = "persoane"
        Case "suprafata utila"
            ExplUnit = "mp"
        Case "pe apartament"
            ExplUnit = "apartamente"
        Case "nr. camere"
            ExplUnit = "camere"
        Case "set (energo-termica)"
            ExplUnit = "seturi"
        Case Else
            ExplUnit = "% cota-parte"
    End Select
End Function

'  Explicatiile listei de plata (impartita la, valoare pe unitate, pe moduri de repartizare) si fisa de calcul (total pe categorie)
Private Function ExplicBuild(ByVal aid As Long, ByVal d As Date) As Worksheet
    Dim pv As Variant, rws() As Long, m As Long, fv As Variant, nf As Long, fn As Collection
    Dim invR() As Long, nInv As Long, r As Long, j As Long, i As Long, g As Long, md As String, amt As Double
    Dim sw As Double, w() As Double, tmp() As Double, warn As String, dd As Date, prev As Object
    Dim wc As Worksheet, nm As String, rw As Long, cat As String, imd() As String, gk() As String, nG As Long, gl As String
    Dim gSum As Double, tAll As Double, tRep As Double, tFond As Double, tLip As Double, nz As Long, okr As Double, nr As Long
    Dim ck() As String, cN() As Long, cS() As Double, cM() As String, nC As Long, c As Long, found As Boolean, firstR As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        FastOff
        Exit Function
    End If
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set fn = FzNames()
    ReDim invR(0 To IIf(nf > 1, nf, 1))
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    invR(nInv) = r
                    nInv = nInv + 1
                End If
            End If
        End If
    Next r
    If nInv = 0 Then
        FastOff
        Exit Function
    End If
    CtPrepare aid, d, m, pv, rws
    ReDim w(1 To m)
    ReDim imd(0 To nInv - 1)
    ReDim gk(0 To nInv)
    ReDim ck(0 To nInv)
    ReDim cN(0 To nInv)
    ReDim cS(0 To nInv)
    ReDim cM(0 To nInv)
    For j = 0 To nInv - 1
        r = invR(j)
        md = EffMode(aid, VS(fv, r, 8), VS(fv, r, 10))
        If FondOfMode(md) <> "" Then imd(j) = "FOND" Else imd(j) = Norm(md)
        found = False
        For g = 0 To nG - 1
            If gk(g) = imd(j) Then found = True: Exit For
        Next g
        If Not found Then
            gk(nG) = imd(j)
            nG = nG + 1
        End If
    Next j
    nm = "EXPLICATII_" & aid
    If SheetExists(nm) Then
        Application.DisplayAlerts = False
        DbWb.Worksheets(nm).Delete
        Application.DisplayAlerts = True
    End If
    Set wc = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
    wc.Name = nm
    wc.Cells(1, 1).Value = "EXPLICATIILE LISTEI DE PLATA SI FISA DE CALCUL - " & CellS(WsA(), AsRowOf(aid), 2)
    wc.Cells(1, 1).Font.Bold = True
    wc.Cells(1, 1).Font.Size = 14
    wc.Cells(2, 1).Value = "Luna: " & MonthNameRo(Month(d)) & " " & Year(d) & "   |   Data tiparirii: " & Format$(Date, "dd.mm.yyyy")
    wc.Cells(2, 1).Font.Bold = True
    OrarPut wc, 2, 10, aid
    wc.Cells(3, 1).Value = "Valoarea pe unitate = suma facturii impartita la totalul pe asociatie al modului de repartizare (acelasi calcul ca pe lista de plata)."
    wc.Cells(3, 1).Font.Italic = True
    rw = 4
    wc.Cells(rw, 1).Value = "1. EXPLICATIILE LISTEI - cheltuieli pe moduri de repartizare"
    wc.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, 10)).Value = Array("Nr.", "Categorie", "Furnizor", "Nr. factura", "Data facturii", "Suma (lei)", "Impartita la", "Unitate", "Valoare pe unitate (lei)", "Observatii")
    TblHead wc, rw, 1, 10
    firstR = rw
    nr = 0
    For g = 0 To nG - 1
        If gk(g) = "FOND" Then
            gl = "ACHITATE DIN FONDURI (nu se repartizeaza pe apartamente)"
        Else
            gl = "REPARTIZATE " & UCase$(gk(g))
            For j = 0 To nInv - 1
                If imd(j) = gk(g) Then
                    gl = "REPARTIZATE " & UCase$(EffMode(aid, VS(fv, invR(j), 8), VS(fv, invR(j), 10)))
                    Exit For
                End If
            Next j
        End If
        rw = rw + 1
        wc.Cells(rw, 1).Value = gl
        wc.Range(wc.Cells(rw, 1), wc.Cells(rw, 10)).Font.Bold = True
        wc.Range(wc.Cells(rw, 1), wc.Cells(rw, 10)).Interior.Color = RGB(221, 235, 247)
        gSum = 0
        For j = 0 To nInv - 1
            If imd(j) = gk(g) Then
                r = invR(j)
                cat = VS(fv, r, 8)
                md = EffMode(aid, cat, VS(fv, r, 10))
                amt = VD(fv, r, 9)
                nr = nr + 1
                rw = rw + 1
                wc.Cells(rw, 1).Value = nr
                wc.Cells(rw, 2).Value = cat
                wc.Cells(rw, 3).Value = FzNm(fn, VS(fv, r, 4))
                wc.Cells(rw, 4).NumberFormat = "@"
                wc.Cells(rw, 4).Value = VS(fv, r, 5)
                If VDt(fv, r, 6, dd) Then wc.Cells(rw, 5).Value = Format$(dd, "dd.mm.yyyy")
                wc.Cells(rw, 6).Value = amt
                okr = 0
                If gk(g) = "FOND" Then
                    wc.Cells(rw, 7).Value = "-"
                    wc.Cells(rw, 10).Value = "Achitata din " & LCase$(FondOfMode(md))
                    tFond = tFond + amt
                ElseIf Norm(md) = "incalzire (pe tip)" Then
                    ReDim tmp(1 To m, 0 To 0)
                    okr = HeatAlloc(amt, m, tmp, 0, warn, cat)
                    wc.Cells(rw, 7).Value = "pe tip de apartament"
                    wc.Cells(rw, 10).Value = "Repartizare pe tip de incalzire (vezi lista de plata)"
                    If okr = 0 Then
                        wc.Cells(rw, 10).Value = "NEREPARTIZATA - date lipsa pentru incalzire"
                        wc.Cells(rw, 10).Font.Color = RGB(190, 0, 0)
                        tLip = tLip + amt
                    Else
                        tRep = tRep + okr
                    End If
                Else
                    sw = 0
                    nz = 0
                    For i = 1 To m
                        w(i) = WOf(i, pv, rws(i - 1), md)
                        sw = sw + w(i)
                        If w(i) <= 0 Then nz = nz + 1
                    Next i
                    If sw > 0 Then
                        wc.Cells(rw, 7).Value = sw
                        wc.Cells(rw, 8).Value = ExplUnit(md)
                        wc.Cells(rw, 9).Value = amt / sw
                        If nz > 0 Then wc.Cells(rw, 10).Value = nz & " apartamente fara valoare (nu primesc din aceasta cheltuiala)"
                        tRep = tRep + amt
                    Else
                        wc.Cells(rw, 7).Value = 0
                        wc.Cells(rw, 8).Value = ExplUnit(md)
                        wc.Cells(rw, 10).Value = "NEREPARTIZATA - date lipsa (" & md & ")"
                        wc.Range(wc.Cells(rw, 1), wc.Cells(rw, 10)).Font.Color = RGB(190, 0, 0)
                        tLip = tLip + amt
                    End If
                End If
                gSum = gSum + amt
                tAll = tAll + amt
                found = False
                For c = 0 To nC - 1
                    If ck(c) = Norm(cat) Then found = True: Exit For
                Next c
                If Not found Then
                    c = nC
                    ck(c) = Norm(cat)
                    cM(c) = cat
                    nC = nC + 1
                End If
                cN(c) = cN(c) + 1
                cS(c) = cS(c) + amt
            End If
        Next j
        rw = rw + 1
        wc.Cells(rw, 2).Value = "Subtotal"
        wc.Cells(rw, 6).Value = gSum
        wc.Range(wc.Cells(rw, 1), wc.Cells(rw, 10)).Font.Bold = True
    Next g
    wc.Range(wc.Cells(firstR + 1, 6), wc.Cells(rw, 6)).NumberFormat = "#,##0.00"
    wc.Range(wc.Cells(firstR + 1, 7), wc.Cells(rw, 7)).NumberFormat = "#,##0.00"
    wc.Range(wc.Cells(firstR + 1, 9), wc.Cells(rw, 9)).NumberFormat = "0.0000"
    wc.Range(wc.Cells(firstR + 1, 7), wc.Cells(rw, 7)).HorizontalAlignment = -4152
    wc.Range(wc.Cells(firstR, 1), wc.Cells(rw, 10)).Borders.LineStyle = 1
    rw = rw + 2
    wc.Cells(rw, 1).Value = "2. FISA DE CALCUL - total pe categorii de cheltuieli"
    wc.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, 10)).Value = Array("Nr.", "Categorie", "", "Nr. facturi", "", "Total (lei)", "Mod de repartizare", "", "", "")
    TblHead wc, rw, 1, 10
    firstR = rw
    For c = 0 To nC - 1
        rw = rw + 1
        wc.Cells(rw, 1).Value = c + 1
        wc.Cells(rw, 2).Value = cM(c)
        wc.Cells(rw, 4).Value = cN(c)
        wc.Cells(rw, 6).Value = cS(c)
        For j = 0 To nInv - 1
            If Norm(VS(fv, invR(j), 8)) = ck(c) Then
                wc.Cells(rw, 7).Value = EffMode(aid, VS(fv, invR(j), 8), VS(fv, invR(j), 10))
                Exit For
            End If
        Next j
    Next c
    rw = rw + 1
    wc.Cells(rw, 2).Value = "TOTAL CHELTUIELI"
    wc.Cells(rw, 6).Value = tAll
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, 10)).Font.Bold = True
    wc.Range(wc.Cells(firstR + 1, 6), wc.Cells(rw, 6)).NumberFormat = "#,##0.00"
    wc.Range(wc.Cells(firstR, 1), wc.Cells(rw, 10)).Borders.LineStyle = 1
    rw = rw + 1
    wc.Cells(rw, 2).Value = "din care repartizat pe apartamente"
    wc.Cells(rw, 6).Value = tRep
    rw = rw + 1
    wc.Cells(rw, 2).Value = "din care achitat din fonduri (nerepartizat)"
    wc.Cells(rw, 6).Value = tFond
    rw = rw + 1
    wc.Cells(rw, 2).Value = "din care nerepartizat - date lipsa"
    wc.Cells(rw, 6).Value = tLip
    wc.Range(wc.Cells(rw - 2, 6), wc.Cells(rw, 6)).NumberFormat = "#,##0.00"
    If tLip > 0.004 Then
        wc.Range(wc.Cells(rw, 2), wc.Cells(rw, 6)).Font.Bold = True
        wc.Range(wc.Cells(rw, 2), wc.Cells(rw, 6)).Font.Color = RGB(190, 0, 0)
    End If
    rw = rw + 2
    rw = SignBlock(wc, rw, aid)
    wc.Columns(1).ColumnWidth = 7
    wc.Columns(2).ColumnWidth = 28
    wc.Columns(3).ColumnWidth = 24
    wc.Columns(4).ColumnWidth = 13
    wc.Columns(5).ColumnWidth = 13
    wc.Columns(6).ColumnWidth = 13
    wc.Columns(7).ColumnWidth = 16
    wc.Columns(8).ColumnWidth = 14
    wc.Columns(9).ColumnWidth = 14
    wc.Columns(10).ColumnWidth = 44
    wc.Range(wc.Cells(5, 10), wc.Cells(rw, 10)).WrapText = True
    On Error Resume Next
    With wc.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .LeftMargin = Application.CentimetersToPoints(1)
        .RightMargin = Application.CentimetersToPoints(1)
        .TopMargin = Application.CentimetersToPoints(1.2)
        .BottomMargin = Application.CentimetersToPoints(1.2)
    End With
    wc.Range("A1").Select
    On Error GoTo eh
    DbWb.Activate: prev.Activate
    FastOff
    Set ExplicBuild = wc
    Exit Function
eh:
    FastReset
    AvMsg "Eroare la explicatiile listei: " & Err.Description, False
End Function

Private Function CentrBuild(ByVal aid As Long, ByVal d As Date) As Worksheet
    Dim pv As Variant, rws() As Long, m As Long, fv As Variant, nf As Long, fn As Collection
    Dim invR() As Long, nInv As Long, r As Long, j As Long, i As Long, md As String, amt As Double, sw As Double
    Dim w() As Double, sumSh As Double, bigI As Long, bigW As Double, mat() As Double, tmp() As Double, warn As String
    Dim wc As Worksheet, nm As String, rw As Long, r0 As Long, dd As Date, prev As Object, tt As Double, tot() As Double
    Dim nm2 As String, rs As String, wch As String, cat As String, lastC As Long, tr As Double, lastI As Date, tx As String, kj() As Long, nK As Long, k As Long, fm As String
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        FastOff
        Exit Function
    End If
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set fn = FzNames()
    ReDim invR(0 To IIf(nf > 1, nf, 1))
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    invR(nInv) = r
                    nInv = nInv + 1
                End If
            End If
        End If
    Next r
    If nInv = 0 Then
        FastOff
        Exit Function
    End If
    CtPrepare aid, d, m, pv, rws
    ReDim mat(1 To m, 0 To nInv - 1)
    ReDim w(1 To m)
    ReDim tot(0 To nInv - 1)
    For j = 0 To nInv - 1
        r = invR(j)
        md = EffMode(aid, VS(fv, r, 8), VS(fv, r, 10))
        amt = VD(fv, r, 9)
        If FondOfMode(md) <> "" Then
            tot(j) = 0
        ElseIf Norm(md) = "incalzire (pe tip)" Then
            ReDim tmp(1 To m, 0 To 0)
            tot(j) = HeatAlloc(amt, m, tmp, 0, warn, VS(fv, r, 8))
            For i = 1 To m
                mat(i, j) = tmp(i, 0)
            Next i
        Else
            sw = 0
            bigI = 1
            bigW = -1
            For i = 1 To m
                w(i) = WOf(i, pv, rws(i - 1), md)
                sw = sw + w(i)
                If w(i) > bigW Then
                    bigW = w(i)
                    bigI = i
                End If
            Next i
            If sw > 0 Then
                sumSh = 0
                For i = 1 To m
                    mat(i, j) = Round(amt * w(i) / sw, 2)
                    sumSh = sumSh + mat(i, j)
                Next i
                mat(bigI, j) = mat(bigI, j) + Round(amt - sumSh, 2)
                tot(j) = amt
            End If
        End If
    Next j
    nm = "CENTR_" & aid
    If SheetExists(nm) Then
        Application.DisplayAlerts = False
        DbWb.Worksheets(nm).Delete
        Application.DisplayAlerts = True
    End If
    Set wc = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
    wc.Name = nm
    wch = AvWarn(aid)
    wc.Cells(1, 1).Value = "CENTRALIZATORUL FACTURILOR LUNII - " & CellS(WsA(), AsRowOf(aid), 2)
    wc.Cells(1, 1).Font.Bold = True
    wc.Cells(1, 1).Font.Size = 14
    wc.Cells(2, 1).Value = "Luna: " & MonthNameRo(Month(d)) & " " & Year(d) & "   |   Data tiparirii: " & Format$(Date, "dd.mm.yyyy")
    wc.Cells(2, 1).Font.Bold = True
    OrarPut wc, 2, 7, aid
    lastI = 0
    For j = 0 To nInv - 1
        If VDt(fv, invR(j), 6, dd) Then
            If dd > lastI Then lastI = dd
        End If
    Next j
    tx = "Termene legale (Legea 196/2018): lista de plata se afiseaza la avizier in cel mult " & TermAfis(aid) & " zile de la primirea ultimei facturi (art. 66 alin. 1 lit. m)"
    If lastI > 0 Then tx = tx & " - ultima factura a lunii: " & Format$(lastI, "dd.mm.yyyy") & ", deci afisare pana la " & Format$(lastI + TermAfis(aid), "dd.mm.yyyy")
    tx = tx & ". Proprietarii pot contesta lista in scris in cel mult " & TermContest(aid) & " zile de la afisare (art. 28 alin. 3)"
    tx = tx & " - la afisare la data de " & Format$(Date, "dd.mm.yyyy") & ", contestatii pana la " & Format$(Date + TermContest(aid), "dd.mm.yyyy") & "."
    wc.Range("A3:G3").Merge
    wc.Cells(3, 1).Value = tx
    wc.Cells(3, 1).WrapText = True
    wc.Cells(3, 1).VerticalAlignment = -4160
    wc.Rows(3).RowHeight = 54
    wc.Range("A4:G4").Value = Array("Nr.", "Furnizor", "Nr. factura", "Categorie", "Suma (lei)", "Mod de repartizare", "Stare")
    wc.Range("A4:G4").Font.Bold = True
    wc.Range("A4:G4").Interior.Color = RGB(31, 78, 121)
    wc.Range("A4:G4").Font.Color = RGB(255, 255, 255)
    rw = 4
    For j = 0 To nInv - 1
        r = invR(j)
        rw = rw + 1
        cat = VS(fv, r, 8)
        fm = FondOfMode(EffMode(aid, cat, VS(fv, r, 10)))
        If fm <> "" Then
            rs = "Achitata din " & LCase$(fm) & " (nu se repartizeaza)"
        Else
            rs = AvReason(wch, cat)
            If rs <> "" Then rs = "NEREPARTIZATA - " & rs Else rs = "Repartizata"
        End If
        wc.Cells(rw, 1).Value = j + 1
        wc.Cells(rw, 2).Value = FzNm(fn, VS(fv, r, 4))
        wc.Cells(rw, 3).NumberFormat = "@"
        wc.Cells(rw, 3).Value = VS(fv, r, 5)
        wc.Cells(rw, 4).Value = cat
        wc.Cells(rw, 5).Value = VD(fv, r, 9)
        wc.Cells(rw, 6).Value = EffMode(aid, cat, VS(fv, r, 10))
        wc.Cells(rw, 7).Value = rs
        tt = tt + VD(fv, r, 9)
        tr = tr + tot(j)
    Next j
    rw = rw + 1
    wc.Cells(rw, 2).Value = "TOTAL"
    wc.Cells(rw, 5).Value = tt
    wc.Cells(rw, 7).Value = "Repartizat: " & Format$(tr, "0.00") & " lei"
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, 7)).Font.Bold = True
    wc.Range(wc.Cells(5, 5), wc.Cells(rw, 5)).NumberFormat = "0.00"
    wc.Range(wc.Cells(4, 1), wc.Cells(rw, 7)).Borders.LineStyle = 1
    rw = rw + 2
    wc.Cells(rw, 1).Value = "REPARTIZAREA PE APARTAMENTE (lei) - fara numele proprietarilor"
    wc.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    r0 = rw
    wc.Cells(rw, 1).Value = "Bloc"
    wc.Cells(rw, 2).Value = "Scara / apartament"
    ReDim kj(0 To nInv)
    nK = 0
    For j = 0 To nInv - 1
        sumSh = 0
        For i = 1 To m
            sumSh = sumSh + Abs(mat(i, j))
        Next i
        If sumSh > 0 Then
            kj(nK) = j
            nK = nK + 1
        End If
    Next j
    lastC = 2 + nK + 1
    For k = 0 To nK - 1
        wc.Cells(rw, 3 + k).Value = "F" & (kj(k) + 1) & " " & VS(fv, invR(kj(k)), 8)
    Next k
    wc.Cells(rw, lastC).Value = "TOTAL"
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, lastC)).Font.Bold = True
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, lastC)).Interior.Color = RGB(31, 78, 121)
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, lastC)).Font.Color = RGB(255, 255, 255)
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, lastC)).WrapText = True
    wc.Rows(rw).RowHeight = 40
    wc.Range(wc.Cells(rw + 1, 1), wc.Cells(rw + m + 1, 2)).NumberFormat = "@"
    For i = 1 To m
        r = rws(i - 1)
        rw = rw + 1
        wc.Cells(rw, 1).Value = VS(pv, r, 3)
        wc.Cells(rw, 2).Value = "Sc. " & VS(pv, r, 4) & " / ap. " & VS(pv, r, 5)
        tt = 0
        For k = 0 To nK - 1
            wc.Cells(rw, 3 + k).Value = mat(i, kj(k))
            tt = tt + mat(i, kj(k))
        Next k
        wc.Cells(rw, lastC).Value = tt
    Next i
    rw = rw + 1
    wc.Cells(rw, 1).Value = "TOTAL"
    For j = 3 To lastC
        wc.Cells(rw, j).Formula = "=SUM(" & wc.Cells(r0 + 1, j).Address(False, False) & ":" & wc.Cells(rw - 1, j).Address(False, False) & ")"
    Next j
    wc.Range(wc.Cells(rw, 1), wc.Cells(rw, lastC)).Font.Bold = True
    wc.Range(wc.Cells(r0 + 1, 3), wc.Cells(rw, lastC)).NumberFormat = "0.00"
    wc.Range(wc.Cells(r0, 1), wc.Cells(rw, lastC)).Borders.LineStyle = 1
    If wch <> "" Then
        rw = rw + 2
        wc.Range(wc.Cells(rw, 1), wc.Cells(rw, IIf(lastC > 7, lastC, 7))).Merge
        wc.Cells(rw, 1).Value = Replace(wch, vbLf, "  |  ")
        wc.Cells(rw, 1).Font.Bold = True
        wc.Cells(rw, 1).Font.Color = RGB(190, 0, 0)
        wc.Cells(rw, 1).WrapText = True
        wc.Cells(rw, 1).VerticalAlignment = -4160
        wc.Rows(rw).RowHeight = 14 * (Len(wch) \ 150 + 2)
    End If
    rw = rw + 2
    rw = SignBlock(wc, rw, aid)
    wc.Columns(1).ColumnWidth = 8
    wc.Columns(2).ColumnWidth = 26
    wc.Columns(3).ColumnWidth = 14
    wc.Columns(4).ColumnWidth = 22
    wc.Columns(5).ColumnWidth = 14
    wc.Columns(6).ColumnWidth = 24
    wc.Columns(7).ColumnWidth = 34
    If lastC > 7 Then wc.Range(wc.Columns(8), wc.Columns(lastC)).ColumnWidth = 14
    On Error Resume Next
    With wc.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .LeftMargin = Application.CentimetersToPoints(1)
        .RightMargin = Application.CentimetersToPoints(1)
        .TopMargin = Application.CentimetersToPoints(1.2)
        .BottomMargin = Application.CentimetersToPoints(1.2)
    End With
    wc.Range("A1").Select
    On Error GoTo eh
    DbWb.Activate: prev.Activate
    FastOff
    Set CentrBuild = wc
    Exit Function
eh:
    FastReset
    AvMsg "Eroare la centralizator: " & Err.Description, False
End Function

' ============================================================
'  Majorari de fonduri (rulment / reparatii): suma fixa pe apartament,
'  dupa numarul de camere, in rate egale (Legea 196/2018 art. 71-73)
' ============================================================

Private Function FondOfMode(ByVal md As String) As String
    Select Case Norm(md)
        Case "din fond de reparatii": FondOfMode = "Fond reparatii"
        Case "din fond de rulment": FondOfMode = "Fond rulment"
    End Select
End Function

' numarul de camere al fiecarui apartament; daca lipseste, se deduce de la apartamentul cu suprafata cea mai apropiata (max. 10 %)
Private Sub RoomsInfer(ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long, ByRef rm() As Long, ByRef inf() As Boolean)
    Dim i As Long, j As Long, a As Double, dd As Double, best As Long, bestD As Double, kn() As Boolean
    ReDim rm(1 To m)
    ReDim inf(1 To m)
    ReDim kn(1 To m)
    For i = 1 To m
        rm(i) = CLng(VD(pv, rws(i - 1), 17))
        kn(i) = (rm(i) >= 1)
    Next i
    For i = 1 To m
        If Not kn(i) And Norm(VS(pv, rws(i - 1), 16)) <> "spatiu comercial" And Norm(VS(pv, rws(i - 1), 16)) <> "garaj / boxa" Then
            a = VD(pv, rws(i - 1), 11)
            If a > 0 Then
                best = 0
                bestD = 0.1
                For j = 1 To m
                    If kn(j) Then
                        dd = Abs(VD(pv, rws(j - 1), 11) - a) / a
                        If dd <= bestD Then
                            bestD = dd
                            best = j
                        End If
                    End If
                Next j
                If best > 0 Then
                    rm(i) = rm(best)
                    inf(i) = True
                End If
            End If
        End If
    Next i
End Sub

Private Function MjCumDue(ByVal t As Double, ByVal k As Long, ByVal nR As Long, ByVal xR As Double) As Double
    If k <= 0 Or t <= 0 Then Exit Function
    If xR > 0 Then
        MjCumDue = xR * k
        If MjCumDue > t Then MjCumDue = t
    Else
        If nR < 1 Then nR = 1
        If k >= nR Then
            MjCumDue = t
        Else
            MjCumDue = Round(t / nR, 2) * k
        End If
    End If
End Function

' calculeaza pentru toate majorarile pornite pana la luna d: suma totala, cuvenit cumulat si incasat, pe apartament
Private Function MjRun(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long, _
                       ByRef mjRow() As Long, ByRef mjT() As Double, ByRef mjDue() As Double, ByRef mjPaid() As Double, ByRef warn As String) As Long
    Dim mv As Variant, nm As Long, r As Long, i As Long, k As Long, kc As Long, s As Date, fond As String, j As Long
    Dim rm() As Long, inf() As Boolean, cv As Variant, nc As Long, idx As Collection, pd As Date
    Dim pRul() As Double, pRep() As Double, sRul As Date, sRep As Date, hasR As Boolean, hasP As Boolean
    Dim nR As Long, xR As Double, dom As String, lst As String, tar As String, tv(1 To 7) As Double, q As Variant, p As Long, n As Long
    Dim t As Double, ok As Boolean, mi As Long, a As Double, kmon As Long, lack As String, nl As Long
    nm = LoadBlk(DbWb.Worksheets(SH_MJ), mv, 13)
    ReDim mjRow(0 To 30)
    For r = 2 To nm
        If VS(mv, r, 2) = CStr(aid) And VS(mv, r, 12) = "" Then
            If VDt(mv, r, 6, s) Then
                If DateSerial(Year(d), Month(d), 1) >= DateSerial(Year(s), Month(s), 1) And kc < 30 Then
                    mjRow(kc) = r
                    kc = kc + 1
                End If
            End If
        End If
    Next r
    MjRun = kc
    If kc = 0 Or m = 0 Then
        MjRun = 0
        Exit Function
    End If
    ReDim mjT(1 To m, 0 To kc - 1)
    ReDim mjDue(1 To m, 0 To kc - 1)
    ReDim mjPaid(1 To m, 0 To kc - 1)
    RoomsInfer m, pv, rws, rm, inf
    For k = 0 To kc - 1
        VDt mv, mjRow(k), 6, s
        s = DateSerial(Year(s), Month(s), 1)
        If VS(mv, mjRow(k), 3) = "Fond rulment" Then
            If Not hasR Or s < sRul Then sRul = s
            hasR = True
        Else
            If Not hasP Or s < sRep Then sRep = s
            hasP = True
        End If
    Next k
    ReDim pRul(1 To m)
    ReDim pRep(1 To m)
    Set idx = New Collection
    For i = 1 To m
        On Error Resume Next
        idx.Add i, AptKey(pv, rws(i - 1))
        On Error GoTo 0
    Next i
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 19)
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 16) = "" Then
            If VDt(cv, r, 6, pd) Then
                If pd <= Date Then
                    i = 0
                    On Error Resume Next
                    i = idx(VS(cv, r, 7))
                    On Error GoTo 0
                    If i > 0 Then
                        If hasR And pd >= sRul Then pRul(i) = pRul(i) + VD(cv, r, 12)
                        If hasP And pd >= sRep Then pRep(i) = pRep(i) + VD(cv, r, 13)
                    End If
                End If
            End If
        End If
    Next r
    For k = 0 To kc - 1
        mi = mjRow(k)
        VDt mv, mi, 6, s
        fond = VS(mv, mi, 3)
        nR = CLng(ToD(VS(mv, mi, 7)))
        xR = ToD(VS(mv, mi, 8))
        dom = VS(mv, mi, 9)
        lst = ";" & VS(mv, mi, 10) & ";"
        tar = VS(mv, mi, 11)
        For j = 1 To 7
            tv(j) = 0
        Next j
        q = Split(tar, ";")
        For j = 0 To UBound(q)
            p = InStr(CStr(q(j)), "=")
            If p > 1 Then
                n = CLng(ToD(Left$(CStr(q(j)), p - 1)))
                If n >= 1 And n <= 7 Then tv(n) = ToD(Mid$(CStr(q(j)), p + 1))
            End If
        Next j
        kmon = (Year(d) - Year(s)) * 12 + Month(d) - Month(s) + 1
        lack = ""
        nl = 0
        For i = 1 To m
            r = rws(i - 1)
            ok = True
            If dom = "scari" Then
                ok = (InStr(lst, ";" & VS(pv, r, 3) & "|" & VS(pv, r, 4) & ";") > 0)
            ElseIf dom = "apartamente" Then
                ok = (InStr(lst, ";" & AptKey(pv, r) & ";") > 0)
            End If
            t = 0
            If ok Then
                If Norm(VS(pv, r, 16)) = "spatiu comercial" Then
                    t = tv(7)
                Else
                    n = rm(i)
                    If n > 6 Then n = 6
                    If n >= 1 Then t = tv(n)
                End If
                If t <= 0 And Norm(VS(pv, r, 16)) <> "garaj / boxa" And Norm(VS(pv, r, 16)) <> "spatiu comercial" Then
                    nl = nl + 1
                    If nl <= 6 Then lack = lack & IIf(lack <> "", ", ", "") & VS(pv, r, 3) & "/" & VS(pv, r, 4) & "/" & VS(pv, r, 5)
                End If
            End If
            mjT(i, k) = t
            mjDue(i, k) = MjCumDue(t, kmon, nR, xR)
            If fond = "Fond rulment" Then
                a = pRul(i)
            Else
                a = pRep(i)
            End If
            If a > t Then a = t
            If a < 0 Then a = 0
            mjPaid(i, k) = a
            If fond = "Fond rulment" Then
                pRul(i) = pRul(i) - a
            Else
                pRep(i) = pRep(i) - a
            End If
        Next i
        If nl > 0 Then warn = warn & vbLf & "Majorare " & VS(mv, mi, 4) & ": " & nl & " apartamente fara suma (camere necompletate si nededucibile din suprafata sau suma lipsa pe tarif): " & lack & IIf(nl > 6, " ...", "")
    Next k
End Function

Private Function MjCatName(ByVal mv As Variant, ByVal mi As Long, ByVal kmon As Long, ByVal maxT As Double) As String
    Dim nR As Long, xR As Double, den As String, kk As Long, nn As Long
    nR = CLng(ToD(VS(mv, mi, 7)))
    xR = ToD(VS(mv, mi, 8))
    If xR > 0 Then
        nn = -Int(-maxT / xR)
    Else
        nn = nR
    End If
    If nn < 1 Then nn = 1
    kk = kmon
    If kk > nn Then kk = nn
    den = Replace(Replace(VS(mv, mi, 4), "|", " "), " - ", "-")
    MjCatName = "Majorare " & LCase$(VS(mv, mi, 3)) & " " & den & " (rata " & kk & "/" & nn & ")"
End Function

Private Sub BuildMj(ByVal pg As Object)
    Dim c As Object, fr As Object, l As Object, i As Long
    Set frMj = FrameOver(pg, "frMj")
    Set fr = frMj
    Set c = MkLbl(fr, "lblMjTitle", "Majorari de fonduri - suma fixa pe apartament, dupa numarul de camere", 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set c = MkLbl(fr, "lbMjHint", "Stabilesti suma pentru fiecare numar de camere existent in asociatie (ex. 1 camera = 100 lei, 2 camere = 200 lei) si, daca exista, pentru spatiile comerciale; plata integrala (numar de rate = 1) sau in rate egale. Rata lunii intra automat in lista de plata, iar plata se face pe chitanta, la Fond rulment / Fond reparatii. Ratele neplatite raman restante si se aduna cu rata urmatoare.", 10, 24, 810, 28)
    c.ForeColor = RGB(0, 0, 160)
    c.WordWrap = True
    MkLbl fr, "lbMj1", "Fond", 10, 56, 230, 12
    Set cboMjFond = MkCbo(fr, "cboMjFond", 10, 68, 230, 18, False)
    cboMjFond.AddItem "Fond rulment"
    cboMjFond.AddItem "Fond reparatii"
    cboMjFond.ListIndex = 0
    MkLbl fr, "lbMj2", "Denumire / scop", 10, 92, 230, 12
    MkTxt fr, "txtMjDen", 10, 104, 230, 18
    MkLbl fr, "lbMj3", "Hotararea adunarii generale (nr. / data)", 10, 128, 230, 12
    MkTxt fr, "txtMjAg", 10, 140, 230, 18
    MkLbl fr, "lbMj4", "Prima luna de plata", 10, 164, 230, 12
    MkCbo fr, "cboMjLuna", 10, 176, 160, 18, False
    MkLbl fr, "lbMj5", "Numar de rate", 260, 56, 100, 12
    MkTxt fr, "txtMjNr", 260, 68, 100, 18
    MkLbl fr, "lbMj5b", "sau suma unei rate (lei)", 372, 56, 118, 12
    MkTxt fr, "txtMjRata", 372, 68, 118, 18
    MkLbl fr, "lbMj7", "Se aplica la", 260, 92, 230, 12
    Set cboMjDom = MkCbo(fr, "cboMjDom", 260, 104, 230, 18, False)
    cboMjDom.AddItem "Toata asociatia"
    cboMjDom.AddItem "Scari alese"
    cboMjDom.AddItem "Apartamente alese"
    cboMjDom.ListIndex = 0
    Set c = MkLbl(fr, "lbMj6", "", 260, 128, 230, 12)
    Set l = fr.Controls.Add("Forms.ListBox.1", "lstMjSc", True)
    l.Left = 260
    l.Top = 140
    l.Width = 230
    l.Height = 56
    l.MultiSelect = 1
    l.ListStyle = 1
    l.Visible = False
    reg.Add l, "lstMjSc"
    Set c = MkLbl(fr, "lbMjT0", "Suma pe apartament, dupa numarul de camere (lei)", 510, 56, 310, 12)
    c.Font.Bold = True
    For i = 1 To 7
        MkLbl fr, "lbMjT" & CStr(i), MjTarName(i), 510, 74 + (i - 1) * 21, 140, 12
        MkTxt fr, "txtMjT" & CStr(i), 650, 71 + (i - 1) * 21, 90, 18
    Next i
    Set c = MkLbl(fr, "lbMj8", "Majorari existente", 10, 204, 600, 12)
    c.Font.Bold = True
    Set l = fr.Controls.Add("Forms.ListBox.1", "lstMj", True)
    l.Left = 10
    l.Top = 218
    l.Width = 816
    l.Height = 96
    l.ColumnCount = 8
    l.ColumnWidths = "90;190;70;80;100;90;90;100"
    reg.Add l, "lstMj"
    Set c = MkLbl(fr, "lblMjMsg", "", 10, 318, 816, 60)
    c.WordWrap = True
    Set btnMjSave = MkBtn(fr, "btnMjSave", "Salveaza majorarea >>", 10, 384, 170, 26)
    Set btnMjCan = MkBtn(fr, "btnMjCan", "Anuleaza majorarea selectata", 186, 384, 200, 26)
    Set btnMjRoom = MkBtn(fr, "btnMjRoom", "Completeaza camerele deduse", 392, 384, 210, 26)
    Set btnMjRep = MkBtn(fr, "btnMjRep", "Situatia majorarilor >>", 608, 384, 200, 26)
    fr.Visible = False
End Sub

Private Function MjTarName(ByVal i As Long) As String
    Select Case i
        Case 1: MjTarName = "1 camera"
        Case 6: MjTarName = "6 camere sau mai multe"
        Case 7: MjTarName = "Spatiu comercial"
        Case Else: MjTarName = CStr(i) & " camere"
    End Select
End Function

Private Function MjLunaText(ByVal d As Date) As String
    MjLunaText = MonRo(Month(d)) & " " & CStr(Year(d))
End Function

' "Noiembrie 2026" sau "11.2026"
Private Function MjParseLuna(ByVal t As String, ByRef d As Date) As Boolean
    Dim p() As String, i As Long, yy As Long
    t = Trim$(t)
    p = Split(t, " ")
    If UBound(p) = 1 Then
        If IsInt(p(1)) Then
            yy = CLng(p(1))
            For i = 1 To 12
                If LCase$(MonRo(i)) = LCase$(p(0)) Then
                    If yy >= 2000 And yy <= 2100 Then
                        d = DateSerial(yy, i, 1)
                        MjParseLuna = True
                    End If
                    Exit Function
                End If
            Next i
        End If
    End If
    MjParseLuna = ParseMon(t, d)
End Function

' lista lunilor; implicit se alege luna pentru care se intocmeste lista de plata (Avizier)
Private Sub MjLuniDefault()
    Dim d As Date, b As Date, i As Long, old As Boolean, c As Object
    old = busy
    busy = True
    Set c = Ctl("cboMjLuna")
    If Not ParseMon(Ctl("cboAvLuna").Text, d) Then
        If Not ParseMon(Ctl("cboFaLuna").Text, d) Then d = DateSerial(Year(Date), Month(Date), 1)
    End If
    b = DateSerial(Year(Date), Month(Date), 1)
    c.Clear
    For i = -6 To 30
        c.AddItem MjLunaText(DateAdd("m", i, b))
    Next i
    SelCombo "cboMjLuna", MjLunaText(d), True
    busy = old
End Sub

' arata doar tarifele pentru ce exista in structura asociatiei (numar de camere, spatii comerciale)
Private Sub MjLayoutTar()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, rm() As Long, inf() As Boolean, cnt(1 To 7) As Long
    Dim i As Long, n As Long, k As Long, tp As String, any1 As Boolean
    aid = SelAsId()
    If aid > 0 Then
        m = SortedApts(aid, pv, rws)
        If m > 0 Then
            RoomsInfer m, pv, rws, rm, inf
            For i = 1 To m
                tp = Norm(VS(pv, rws(i - 1), 16))
                If tp = "spatiu comercial" Then
                    cnt(7) = cnt(7) + 1
                ElseIf tp <> "garaj / boxa" Then
                    n = rm(i)
                    If n > 6 Then n = 6
                    If n >= 1 Then cnt(n) = cnt(n) + 1
                End If
            Next i
        End If
    End If
    For i = 1 To 7
        If cnt(i) > 0 Then
            Ctl("lbMjT" & CStr(i)).Caption = MjTarName(i) & "  (" & cnt(i) & ")"
            Ctl("lbMjT" & CStr(i)).Top = 74 + k * 21
            Ctl("txtMjT" & CStr(i)).Top = 71 + k * 21
            Ctl("lbMjT" & CStr(i)).Visible = True
            Ctl("txtMjT" & CStr(i)).Visible = True
            k = k + 1
            any1 = True
        Else
            Ctl("lbMjT" & CStr(i)).Visible = False
            Ctl("txtMjT" & CStr(i)).Visible = False
            SetT "txtMjT" & CStr(i), ""
        End If
    Next i
    If aid = 0 Then
        Ctl("lbMjT0").Caption = "Selecteaza asociatia pentru a vedea structura"
    ElseIf any1 Then
        Ctl("lbMjT0").Caption = "Suma pe proprietate (lei); (n) = nr. proprietati"
    Else
        Ctl("lbMjT0").Caption = "Completeaza camerele in tabul 3 Proprietari"
    End If
End Sub

Private Sub MjMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblMjMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblMjMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblMjMsg").Caption = t
End Sub

Private Sub MjFillScope()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, k As String, l As Object, dm As Long, seen As String, n As Long, r As Long
    Set l = Ctl("lstMjSc")
    l.Clear
    ReDim mjScK(0 To 0)
    aid = SelAsId()
    dm = Ctl("cboMjDom").ListIndex
    If aid = 0 Or dm <= 0 Then
        l.Visible = False
        Ctl("lbMj6").Caption = ""
        Exit Sub
    End If
    m = SortedApts(aid, pv, rws)
    ReDim mjScK(0 To IIf(m > 0, m, 1))
    For i = 1 To m
        r = rws(i - 1)
        If dm = 1 Then
            k = VS(pv, r, 3) & "|" & VS(pv, r, 4)
            If InStr(";" & seen, ";" & k & ";") = 0 Then
                seen = seen & k & ";"
                l.AddItem "Bloc " & VS(pv, r, 3) & ", scara " & VS(pv, r, 4)
                mjScK(n) = k
                n = n + 1
            End If
        Else
            l.AddItem "Bloc " & VS(pv, r, 3) & ", sc. " & VS(pv, r, 4) & ", ap. " & VS(pv, r, 5) & " - " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
            mjScK(n) = AptKey(pv, r)
            n = n + 1
        End If
    Next i
    Ctl("lbMj6").Caption = IIf(dm = 1, "Alege scarile (bifeaza)", "Alege apartamentele (bifeaza)")
    l.Visible = True
End Sub

Private Sub cboMjDom_Change()
    If busy Then Exit Sub
    MjFillScope
End Sub

Private Sub MjRefresh()
    Dim aid As Long, mv As Variant, nm As Long, r As Long, i As Long, k As Long, pv As Variant, rws() As Long, m As Long
    Dim mjRow() As Long, mjT() As Double, mjDue() As Double, mjPaid() As Double, w As String, nK As Long, sT As Double, sP As Double
    Dim s As Date, nR As Long, xR As Double, l As Object, n As Long
    Set l = Ctl("lstMj")
    l.Clear
    ReDim mjLstRw(0 To 0)
    MjLayoutTar
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Ctl("cboMjDom").ListCount > 0 And Ctl("lstMjSc").ListCount = 0 Then MjFillScope
    m = SortedApts(aid, pv, rws)
    nK = MjRun(aid, DateSerial(2100, 1, 1), m, pv, rws, mjRow, mjT, mjDue, mjPaid, w)
    nm = LoadBlk(DbWb.Worksheets(SH_MJ), mv, 13)
    ReDim mjLstRw(0 To IIf(nm > 1, nm, 1))
    For r = 2 To nm
        If VS(mv, r, 2) = CStr(aid) Then
            l.AddItem VS(mv, r, 3)
            l.List(n, 1) = VS(mv, r, 4)
            If VDt(mv, r, 6, s) Then l.List(n, 2) = Format$(s, "mm.yyyy")
            nR = CLng(ToD(VS(mv, r, 7)))
            xR = ToD(VS(mv, r, 8))
            l.List(n, 3) = IIf(xR > 0, "x " & Format$(xR, "0.00") & " lei", IIf(nR <= 1, "o plata", nR & " rate"))
            l.List(n, 4) = IIf(VS(mv, r, 9) = "scari", "scari alese", IIf(VS(mv, r, 9) = "apartamente", "apartamente alese", "toata asociatia"))
            If VS(mv, r, 12) <> "" Then
                l.List(n, 7) = "ANULATA"
            Else
                sT = 0
                sP = 0
                For k = 0 To nK - 1
                    If mjRow(k) = r Then
                        For i = 1 To m
                            sT = sT + mjT(i, k)
                            sP = sP + mjPaid(i, k)
                        Next i
                    End If
                Next k
                l.List(n, 5) = Format$(sT, "0.00")
                l.List(n, 6) = Format$(sP, "0.00")
                l.List(n, 7) = IIf(sT > 0 And sP >= sT - 0.005, "achitata integral", "in curs")
            End If
            mjLstRw(n) = r
            n = n + 1
        End If
    Next r
    If w <> "" Then MjMsg "ATENTIE:" & Replace(w, vbLf, " "), False
End Sub

Private Sub btnMjSave_Click()
    Dim aid As Long, d As Date, ws As Worksheet, rr As Long, nR As Long, xR As Double, tar As String, i As Long, hasT As Boolean, dm As Long
    Dim lst As String, n As Long, pv As Variant, rws() As Long, m As Long, rm() As Long, inf() As Boolean, miss As Long, sel As Boolean
    aid = SelAsId()
    If aid = 0 Then
        MjMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Trim$(Gt("txtMjDen")) = "" Then
        MjMsg "Completeaza denumirea / scopul majorarii.", False
        Exit Sub
    End If
    If Trim$(Gt("txtMjAg")) = "" Then
        MjMsg "Completeaza hotararea adunarii generale (numar / data): fondurile se stabilesc numai prin hotarare AG (art. 72-73 din Legea 196/2018).", False
        Exit Sub
    End If
    If Not MjParseLuna(Ctl("cboMjLuna").Text, d) Then
        MjMsg "Alege prima luna de plata din lista (ex. Decembrie 2026).", False
        Exit Sub
    End If
    If Gt("txtMjNr") <> "" Then
        If Not IsInt(Gt("txtMjNr")) Then
            MjMsg "Numarul de rate trebuie sa fie un numar intreg.", False
            Exit Sub
        End If
        nR = CLng(Gt("txtMjNr"))
    End If
    If Gt("txtMjRata") <> "" Then
        If Not IsNum(Gt("txtMjRata")) Then
            MjMsg "Suma unei rate trebuie sa fie un numar (ex. 50).", False
            Exit Sub
        End If
        xR = ToD(Gt("txtMjRata"))
    End If
    If nR > 0 And xR > 0 Then
        MjMsg "Alege fie numarul de rate, fie suma unei rate, nu ambele.", False
        Exit Sub
    End If
    If nR < 1 And xR <= 0 Then nR = 1
    If nR > 120 Then
        MjMsg "Numarul de rate este prea mare (maxim 120).", False
        Exit Sub
    End If
    For i = 1 To 7
        If Ctl("txtMjT" & CStr(i)).Visible And Gt("txtMjT" & CStr(i)) <> "" Then
            If Not IsNum(Gt("txtMjT" & CStr(i))) Then
                MjMsg "Sumele pe camere trebuie sa fie numere (ex. 100).", False
                Exit Sub
            End If
            If ToD(Gt("txtMjT" & CStr(i))) > 0 Then
                hasT = True
                tar = tar & IIf(tar <> "", ";", "") & CStr(i) & "=" & Replace(Trim$(Gt("txtMjT" & CStr(i))), ",", ".")
            End If
        End If
    Next i
    If Not hasT Then
        MjMsg "Completeaza suma cel putin pentru un numar de camere.", False
        Exit Sub
    End If
    dm = Ctl("cboMjDom").ListIndex
    If dm > 0 Then
        For i = 0 To Ctl("lstMjSc").ListCount - 1
            If Ctl("lstMjSc").Selected(i) Then
                lst = lst & IIf(lst <> "", ";", "") & mjScK(i)
                sel = True
            End If
        Next i
        If Not sel Then
            MjMsg "Bifeaza cel putin o scara / un apartament din lista.", False
            Exit Sub
        End If
    End If
    m = SortedApts(aid, pv, rws)
    RoomsInfer m, pv, rws, rm, inf
    For i = 1 To m
        If rm(i) < 1 And Norm(VS(pv, rws(i - 1), 16)) <> "garaj / boxa" And Norm(VS(pv, rws(i - 1), 16)) <> "spatiu comercial" Then miss = miss + 1
    Next i
    Set ws = DbWb.Worksheets(SH_MJ)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = NewId(ws)
    ws.Cells(rr, 2).Value = aid
    ws.Cells(rr, 3).Value = Ctl("cboMjFond").Text
    ws.Cells(rr, 4).Value = Trim$(Gt("txtMjDen"))
    ws.Cells(rr, 5).Value = Trim$(Gt("txtMjAg"))
    ws.Cells(rr, 6).Value = DateSerial(Year(d), Month(d), 1)
    ws.Cells(rr, 6).NumberFormat = "mm.yyyy"
    ws.Cells(rr, 7).Value = nR
    ws.Cells(rr, 8).Value = xR
    ws.Cells(rr, 9).Value = IIf(dm = 1, "scari", IIf(dm = 2, "apartamente", "toata"))
    ws.Cells(rr, 10).NumberFormat = "@"
    ws.Cells(rr, 10).Value = lst
    ws.Cells(rr, 11).NumberFormat = "@"
    ws.Cells(rr, 11).Value = tar
    ws.Cells(rr, 13).Value = Now
    ws.Cells(rr, 13).NumberFormat = "dd.mm.yyyy hh:mm"
    SetT "txtMjDen", ""
    SetT "txtMjAg", ""
    MjLuniDefault
    SetT "txtMjNr", ""
    SetT "txtMjRata", ""
    For i = 1 To 7
        SetT "txtMjT" & CStr(i), ""
    Next i
    MjRefresh
    MjMsg "Majorarea a fost salvata. Rata apare in lista de plata din luna " & Format$(d, "mm.yyyy") & " (Avizier > Liste si documente lunare > Repartizeaza luna)." & IIf(miss > 0, " ATENTIE: " & miss & " apartamente nu au numar de camere si nu se pot deduce din suprafata; completeaza-le in tabul 3 Proprietari.", ""), (miss = 0)
End Sub

Private Sub btnMjCan_Click()
    Dim i As Long, r As Long
    i = Ctl("lstMj").ListIndex
    If i < 0 Then
        MjMsg "Alege din lista majorarea pe care vrei s-o anulezi.", False
        Exit Sub
    End If
    r = mjLstRw(i)
    If CellS(DbWb.Worksheets(SH_MJ), r, 12) <> "" Then
        MjMsg "Majorarea este deja anulata.", False
        Exit Sub
    End If
    If MsgBox("Anulezi majorarea '" & CellS(DbWb.Worksheets(SH_MJ), r, 4) & "'? Rata nu va mai aparea in listele urmatoare. Sumele deja incasate raman in registrele de fonduri.", vbYesNo + vbQuestion, "Anulare majorare") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_MJ).Cells(r, 12).Value = "ANULATA"
    MjRefresh
    MjMsg "Majorarea a fost anulata.", True
End Sub

Private Sub btnMjRoom_Click()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, rm() As Long, inf() As Boolean, i As Long, s As String, n As Long
    aid = SelAsId()
    If aid = 0 Then
        MjMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    m = SortedApts(aid, pv, rws)
    RoomsInfer m, pv, rws, rm, inf
    For i = 1 To m
        If inf(i) Then
            n = n + 1
            If n <= 25 Then s = s & vbCr & VS(pv, rws(i - 1), 3) & "/" & VS(pv, rws(i - 1), 4) & "/" & VS(pv, rws(i - 1), 5) & " (" & Format$(VD(pv, rws(i - 1), 11), "0.00") & " mp) - " & rm(i) & " camere"
        End If
    Next i
    If n = 0 Then
        MjMsg "Nu e nimic de dedus: toate apartamentele au numarul de camere completat, sau nu exista apartamente cu suprafata comparabila (toleranta 10 %).", True
        Exit Sub
    End If
    If MsgBox("Numarul de camere se deduce de la apartamentul cu suprafata cea mai apropiata (maxim 10 % diferenta). Scriu aceste valori in tabelul de apartamente?" & vbCr & s & IIf(n > 25, vbCr & "... si inca " & (n - 25), ""), vbYesNo + vbQuestion, "Camere deduse din suprafata") = vbNo Then Exit Sub
    For i = 1 To m
        If inf(i) Then WsP().Cells(rws(i - 1), 17).Value = rm(i)
    Next i
    MjLayoutTar
    MjMsg "Am completat numarul de camere pentru " & n & " apartamente (verifica-le in tabul 3 Proprietari).", True
End Sub

Private Sub btnMjRep_Click()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, mjRow() As Long, mjT() As Double, mjDue() As Double, mjPaid() As Double
    Dim w As String, nK As Long, k As Long, i As Long, rw As Long, wt As Worksheet, mv As Variant, nm As Long, rm() As Long, inf() As Boolean
    Dim r As Long, s As Date, nR As Long, xR As Double, sT As Double, sP As Double, sD As Double, q As Double, kmon As Long, prev As Object
    aid = SelAsId()
    If aid = 0 Then
        MjMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    m = SortedApts(aid, pv, rws)
    nK = MjRun(aid, Date, m, pv, rws, mjRow, mjT, mjDue, mjPaid, w)
    If nK = 0 Then
        MjMsg "Nu exista majorari pornite la data de azi.", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    RoomsInfer m, pv, rws, rm, inf
    nm = LoadBlk(DbWb.Worksheets(SH_MJ), mv, 13)
    Set wt = DocSheet("MAJORARI_" & aid, True)
    DocHead wt, aid, "SITUATIA MAJORARILOR DE FONDURI", "La data de " & Format$(Date, "dd.mm.yyyy")
    rw = 8
    For k = 0 To nK - 1
        r = mjRow(k)
        VDt mv, r, 6, s
        nR = CLng(ToD(VS(mv, r, 7)))
        xR = ToD(VS(mv, r, 8))
        kmon = (Year(Date) - Year(s)) * 12 + Month(Date) - Month(s) + 1
        wt.Cells(rw, 1).Value = VS(mv, r, 3) & " - " & VS(mv, r, 4) & "   |   Hotararea AG: " & VS(mv, r, 5) & "   |   prima luna: " & Format$(s, "mm.yyyy") & "   |   " & IIf(xR > 0, "rata fixa " & Format$(xR, "0.00") & " lei", IIf(nR <= 1, "o singura plata", nR & " rate egale"))
        wt.Cells(rw, 1).Font.Bold = True
        rw = rw + 1
        wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 9)).Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Camere", "Total majorare (lei)", "Cuvenit pana azi (lei)", "Incasat (lei)", "Restant la zi / de plata acum (lei)")
        TblHead wt, rw, 1, 9
        wt.Rows(rw).RowHeight = 32
        sT = 0
        sP = 0
        sD = 0
        For i = 1 To m
            If mjT(i, k) > 0 Then
                rw = rw + 1
                wt.Cells(rw, 1).NumberFormat = "@"
                wt.Cells(rw, 2).NumberFormat = "@"
                wt.Cells(rw, 3).NumberFormat = "@"
                wt.Cells(rw, 1).Value = VS(pv, rws(i - 1), 3)
                wt.Cells(rw, 2).Value = VS(pv, rws(i - 1), 4)
                wt.Cells(rw, 3).Value = VS(pv, rws(i - 1), 5)
                wt.Cells(rw, 4).Value = Trim$(VS(pv, rws(i - 1), 6) & " " & VS(pv, rws(i - 1), 7))
                wt.Cells(rw, 5).Value = IIf(Norm(VS(pv, rws(i - 1), 16)) = "spatiu comercial", "spatiu comercial", IIf(inf(i), rm(i) & " (dedus)", CStr(rm(i))))
                wt.Cells(rw, 6).Value = mjT(i, k)
                wt.Cells(rw, 7).Value = mjDue(i, k)
                wt.Cells(rw, 8).Value = mjPaid(i, k)
                q = Round(mjDue(i, k) - mjPaid(i, k), 2)
                If q < 0 Then q = 0
                wt.Cells(rw, 9).Value = q
                sT = sT + mjT(i, k)
                sP = sP + mjPaid(i, k)
                sD = sD + q
            End If
        Next i
        rw = rw + 1
        wt.Cells(rw, 4).Value = "TOTAL"
        wt.Cells(rw, 6).Value = sT
        wt.Cells(rw, 8).Value = sP
        wt.Cells(rw, 9).Value = sD
        wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 9)).Font.Bold = True
        wt.Range(wt.Cells(10, 6), wt.Cells(rw, 9)).NumberFormat = "#,##0.00"
        rw = rw + 3
    Next k
    If w <> "" Then
        wt.Cells(rw, 1).Value = "ATENTIE:" & Replace(w, vbLf, "  |  ")
        wt.Cells(rw, 1).Font.Bold = True
        wt.Cells(rw, 1).Font.Color = RGB(190, 0, 0)
        rw = rw + 2
    End If
    wt.Cells(rw, 1).Value = "Majorarile se incaseaza pe chitanta, la Fond rulment / Fond reparatii (chitanta nominala separata, art. 71-73 Legea 196/2018). Sumele incasate apar in registrele FOND_RULMENT_" & aid & " si FOND_REPARATII_" & aid & "."
    wt.Cells(rw, 1).Font.Italic = True
    wt.Columns(1).ColumnWidth = 7
    wt.Columns(2).ColumnWidth = 7
    wt.Columns(3).ColumnWidth = 7
    wt.Columns(4).ColumnWidth = 32
    wt.Columns(5).ColumnWidth = 12
    wt.Range(wt.Columns(6), wt.Columns(9)).ColumnWidth = 18
    wt.Range("A1").Select
    prev.Activate
    FastOff
    MjMsg "Situatia majorarilor este in foaia MAJORARI_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    MjMsg "Eroare la situatia majorarilor: " & Err.Description, False
End Sub

' cheltuieli ale fondului platite prin facturi cu modul "Din fond ..." (nu se repartizeaza pe lista)
Private Function FondInvList(ByVal aid As Long, ByVal fund As String, ByRef dts() As Date, ByRef amt() As Double, ByRef ex() As String, ByRef doc() As String) As Long
    Dim fv As Variant, nf As Long, pl As Variant, np As Long, dv As Variant, nd As Long, ix As Collection, r As Long, f As Long, i As Long, n As Long
    Dim pd As Date, dup As Boolean
    ReDim dts(1 To 200)
    ReDim amt(1 To 200)
    ReDim ex(1 To 200)
    ReDim doc(1 To 200)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pl, 7)
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    If nf < 2 Or np < 2 Then Exit Function
    Set ix = New Collection
    For r = 2 To nf
        On Error Resume Next
        ix.Add r, "k" & VS(fv, r, 1)
        On Error GoTo 0
    Next r
    For r = 2 To np
        f = 0
        On Error Resume Next
        f = ix("k" & VS(pl, r, 2))
        On Error GoTo 0
        If f > 0 Then
            If VS(fv, f, 2) = CStr(aid) And FondOfMode(EffMode(aid, VS(fv, f, 8), VS(fv, f, 10))) = fund Then
                dup = False
                For i = 2 To nd
                    If VS(dv, i, 2) = CStr(aid) And VS(dv, i, 19) = "" And VS(dv, i, 13) = VS(fv, f, 1) And VS(dv, i, 15) = fund Then dup = True
                Next i
                If Not dup And InAsOf(pl, r, 3) And n < 200 Then
                    If VDt(pl, r, 3, pd) Then
                        n = n + 1
                        dts(n) = pd
                        amt(n) = VD(pl, r, 4)
                        doc(n) = "Plata factura " & VS(fv, f, 5)
                        ex(n) = "Plata factura " & VS(fv, f, 5) & " (" & VS(fv, f, 8) & ") achitata din fond, nerepartizata pe lista"
                    End If
                End If
            End If
        End If
    Next r
    FondInvList = n
End Function

Private Function FondInvSpent(ByVal aid As Long, ByVal fund As String) As Double
    Dim d() As Date, a() As Double, e() As String, c() As String, n As Long, i As Long
    n = FondInvList(aid, fund, d, a, e, c)
    For i = 1 To n
        FondInvSpent = FondInvSpent + a(i)
    Next i
End Function
