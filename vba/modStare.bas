Attribute VB_Name = "modStare"
Option Explicit
Option Private Module

' ============================================================
'  Starea interna a registrului (variabile, constante, API Windows)
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================


#If VBA7 Then
Public Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Public Declare PtrSafe Function GetWindowLongA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As Long
Public Declare PtrSafe Function SetWindowLongA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare PtrSafe Function DrawMenuBar Lib "user32" (ByVal hWnd As LongPtr) As Long
Public Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Public Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#Else
Public Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Public Declare Function GetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Public Declare Function SetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function DrawMenuBar Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
Public Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
#End If

Public Const SH_A As String = "ASOCIATII"
' Versiunea programului (se afiseaza in formular, dreapta jos, sub "Inchide"). Se mareste la fiecare livrare.
Public Const APP_VER As String = "3.55"
Public Const APP_DATA As String = "28.11.2026"
Public Const SH_P As String = "APARTAMENTE"
Public Const SH_B As String = "BLOCURI"
Public Const SH_S As String = "STRUCTURA"
Public Const SH_I As String = "IBANURI"
Public Const SH_M As String = "CONTOARE"
Public Const SH_O As String = "APOMETRE"
Public Const SH_FZ As String = "FURNIZORI"
Public Const SH_FA As String = "FACTURI"
Public Const SH_PL As String = "PLATI"
Public Const SH_MJ As String = "MAJORARI"
Public Const CAT_NONE As String = "(fara categorie - se alege la repartizare)"
Public Const MD_RES As String = "Restantieri (pondere restanta)"
Public Const CAT_PEN As String = "Penalizari furnizor"
Public Const SC_APS As String = "Apartamente alese (bifeaza mai jos)"
Public Const SH_RP As String = "REPART"
Public Const SH_CT As String = "CITIRI"
Public Const SH_IN As String = "INCASARI"
Public Const SH_LG As String = "INTRETINERE"
Public Const SH_MD As String = "MODIFICARI_LISTE"
Public Const SH_SE As String = "SETARI"
Public Const SH_ML As String = "TRIMITERI_EMAIL"
Public Const SH_CH As String = "CHITANTE"
Public Const SH_DP As String = "DISPOZITII"
Public Const SH_AN As String = "ANGAJATI"
Public Const SH_FU As String = "FUNCTII"
Public Const SH_PO As String = "PONTAJ"
Public Const SH_SB As String = "SARBATORI"
Public Const SH_SP As String = "STATPLATA"
Public Const SH_CO As String = "CONTRACTE"
Public Const SH_AD As String = "ADEVERINTE"
Public Const SH_FR As String = "FOND_REPART"
Public Const SH_SL As String = "SITUATII_SOLDURI"
Public Const SH_DB As String = "DEBITORI"
Public Const SH_DS As String = "DEBITORI_SCOSI"
Public gListDt As Date
' din ultimul CalcRest: datoria cu scadenta depasita (restanta propriu-zisa), pe apartament
Public gRestOvd() As Double

Public wndSet As Boolean
Public inRs As Boolean
Public rsW0 As Double
Public rsH0 As Double
Public rsDW As Double
Public rsDH As Double
Public reg As Collection
Public busy As Boolean
Public asId() As Long
Public asN As Long
Public apRow() As Long
Public apN As Long
Public curAp As Long
Public curAs As Long
Public lstAsRow() As Long
Public stRw() As Long
Public hdN As Long
Public curIb As Long
Public curMc As Long
Public curAo As Long
Public ncFa As Collection
Public curFa As Long
Public curPl As Long
Public curFz As Long
Public faAid As Long
Public faRw() As Long
Public faRwD() As Long
Public plRw() As Long
Public fzRw() As Long
Public rpCat() As String
Public rpN As Long
Public mlI() As Long
Public mlSum() As Double
Public mlN As Long
Public mlTip As Long
Public mlD As Date
Public mlPv As Variant
Public mlRws() As Long
Public mlM As Long
Public mlRest() As Double
Public mlPen() As Double
Public mlCur() As Double
Public mlExp As String
Public mjScK() As String
Public mjLstRw() As Long
Public avSub As Long
Public prSub As Long          ' subtabul activ din 3. Proprietari (1 date, 2 solduri, 3 apometre, 4 import)
Public aoPrIx() As Long       ' apometre: pozitia din lista proprietarilor (alfabetic) -> indexul apartamentului
Public noPrev As Boolean
Public avRw() As Long
Public docTab As Boolean
Public clK() As String
Public clH() As String
Public clG() As String
Public clV() As Long
Public clN As Long
Public clNv As Long
Public inK() As String
Public inN As Long
Public inCur As Long
Public inPlRw() As Long
Public chTyp() As String
Public chDue() As Double
Public chDsc() As String
Public chLbl() As String
Public chN As Long
Public chCur As Long
Public chMT() As String
Public chMU() As Double
Public chNM As Long
Public chPrev() As Boolean
Public dpPr() As Long
Public cxN As Long
Public cxNm(1 To 120) As String
Public cxL(1 To 120) As Single
Public asMode As Long
Public inTabs As Boolean
Public rgSub As Long
Public mdRw(0 To 300) As Long
Public pvRw(0 To 300) As Long
Public coRw(0 To 300) As Long
Public mdSel As Long
Public pvSel As Long
Public coSel As Long
Public tabSt(0 To 3) As Boolean
Public dpPv As Variant
Public ncIn As Collection
Public inHit() As Long
Public inHitN As Long
Public inHitK As Long
Public fzAnafD As Date
Public fpN As Long
Public fpRw() As Long
Public fpSo() As Double
Public fpFz() As String
Public fpSc() As Date
Public acSub As Long
Public rgBal As Double
Public gCasa As Double
Public gBanca As Double
Public gFr As Double
Public gFrep As Double
Public gFpen As Double
Public gSs As Double
Public gDeb As Double
Public gPenC As Double
Public gAsOf As Date
Public gF1 As Double
Public gF2 As Double
Public dpRw() As Long
Public dpFa() As Long
Public rgN As Long
Public rgC() As Boolean
Public rgT() As Boolean
Public rgA() As String
Public gMvLim As Date
Public mvNb As Long
Public mvIb() As String
Public mvLb() As String
Public mvOp() As Double
Public gBk() As Double
Public dpAp() As Double
Public dpApOn As Boolean
Public dpPn As Long
Public dpApCtx As String
Public gAlert As String
Public rgD() As Date
Public rgDoc() As String
Public rgEx() As String
Public rgIn() As Double
Public rgOut() As Double
Public zPrevAll As Boolean
Public cwAR() As Double
Public cwRs() As Double
Public fpPayOn As Boolean
Public cwAC() As Double
Public cwAG() As Double
Public cRdR() As Double
Public cRdC() As Double
Public cTip() As Long
Public cSU() As Double
Public cPDeb As Double
Public cPCol As Double
Public cPCp As Double          ' % din costul /mp al bransatilor platit de cei cu centrala proprie
Public cHeatGap As Double
Public plFaRw() As Long
Public fastDepth As Long
Public calcPrev As Long
Public ncSt As Collection
Public ncPr As Collection
Public ncIp As Collection
Public aoRw() As Long
Public aoB As String
Public aoS As String
Public aoA As String
Public mcRw() As Long
Public ibAuto As String
Public ibRw() As Long
Public anafDate As Date
Public blRw() As Long
Public lpBusy As Boolean
Public ncBase As Collection
Public stView As Long
Public psSub As Long
Public peRw() As Long
Public peN As Long
Public curPe As Long
Public poRw() As Long
Public poN As Long
Public curPo As Long
Public pcRw() As Long
Public pcN As Long
Public curPc As Long
Public paRw() As Long
Public paN As Long
Public curPa As Long

' Readuce toate variabilele la valorile unei instante noi de formular.
' Se apeleaza din UserForm_Initialize (inainte, variabilele erau ale formularului
' si se goleau singure la fiecare Unload).
Public Sub ResetState()
    wndSet = False
    inRs = False
    rsW0 = 0
    rsH0 = 0
    rsDW = 0
    rsDH = 0
    Set reg = Nothing
    busy = False
    Erase asId
    asN = 0
    Erase apRow
    apN = 0
    curAp = 0
    prSub = 1
    curAs = 0
    Erase lstAsRow
    Erase stRw
    hdN = 0
    curIb = 0
    curMc = 0
    curAo = 0
    Set ncFa = Nothing
    curFa = 0
    curPl = 0
    curFz = 0
    faAid = 0
    Erase faRw
    Erase faRwD
    Erase plRw
    Erase fzRw
    Erase rpCat
    rpN = 0
    Erase mlI
    Erase mlSum
    mlN = 0
    mlTip = 0
    mlD = 0
    mlPv = Empty
    Erase mlRws
    mlM = 0
    Erase mlRest
    Erase mlPen
    Erase mlCur
    mlExp = vbNullString
    Erase mjScK
    Erase mjLstRw
    avSub = 0
    noPrev = False
    Erase avRw
    docTab = False
    Erase clK
    Erase clH
    Erase clG
    Erase clV
    clN = 0
    clNv = 0
    Erase inK
    inN = 0
    inCur = 0
    Erase inPlRw
    Erase chTyp
    Erase chDue
    Erase chDsc
    Erase chLbl
    chN = 0
    chCur = 0
    Erase chMT
    Erase chMU
    chNM = 0
    Erase chPrev
    Erase dpPr
    cxN = 0
    Erase cxNm
    Erase cxL
    asMode = 0
    inTabs = False
    rgSub = 0
    Erase mdRw
    Erase pvRw
    Erase coRw
    mdSel = 0
    pvSel = 0
    coSel = 0
    Erase tabSt
    dpPv = Empty
    Set ncIn = Nothing
    Erase inHit
    inHitN = 0
    inHitK = 0
    fzAnafD = 0
    fpN = 0
    Erase fpRw
    Erase fpSo
    Erase fpFz
    Erase fpSc
    acSub = 0
    rgBal = 0
    gCasa = 0
    gBanca = 0
    gFr = 0
    gFrep = 0
    gFpen = 0
    gSs = 0
    gDeb = 0
    gPenC = 0
    gAsOf = 0
    gF1 = 0
    gF2 = 0
    Erase dpRw
    Erase dpFa
    rgN = 0
    Erase rgC
    Erase rgT
    Erase rgA
    gMvLim = 0
    mvNb = 0
    Erase mvIb
    Erase mvLb
    Erase mvOp
    Erase gBk
    Erase dpAp
    dpApOn = False
    dpPn = 0
    dpApCtx = vbNullString
    gAlert = vbNullString
    Erase rgD
    Erase rgDoc
    Erase rgEx
    Erase rgIn
    Erase rgOut
    zPrevAll = False
    Erase cwAR
    Erase cwAC
    Erase cwAG
    Erase cRdR
    Erase cRdC
    Erase cTip
    Erase cSU
    cPDeb = 0
    cPCol = 0
    cHeatGap = 0
    Erase plFaRw
    fastDepth = 0
    calcPrev = 0
    Set ncSt = Nothing
    Set ncPr = Nothing
    Set ncIp = Nothing
    Erase aoRw
    aoB = vbNullString
    aoS = vbNullString
    aoA = vbNullString
    Erase mcRw
    ibAuto = vbNullString
    Erase ibRw
    anafDate = 0
    Erase blRw
    lpBusy = False
    Set ncBase = Nothing
    stView = 0
    psSub = 0
    Erase peRw
    peN = 0
    curPe = 0
    Erase poRw
    poN = 0
    curPo = 0
    Erase pcRw
    pcN = 0
    curPc = 0
    Erase paRw
    paN = 0
    curPa = 0
    TextReset
End Sub
