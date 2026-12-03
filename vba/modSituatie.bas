Attribute VB_Name = "modSituatie"
Option Explicit
Option Private Module

' ============================================================
'  Fereastra "Situatia soldurilor elementelor de activ si de pasiv" (cod 14-6-30/d),
'  din Contabilitate > Registre contabile. Aceeasi fereastra, doua moduri, dupa Ziua:
'   - Ziua = prima zi a lunii de inceput (sau mai devreme): BILANTUL DE DESCHIDERE.
'     Casa si sumele din conturi se scriu in casutele de jos (ASOCIATII col. 21, IBANURI col. 5);
'     "Valideaza si blocheaza" fixeaza deschiderea (setarea open_lock).
'   - orice alta zi: SITUATIA LA ZIUA ALEASA. Casa si conturile vin din registre; in casute
'     se scrie soldul din extrasul de cont, pentru comparare; validarea blocheaza operatiile
'     pana la acea zi (setarea sit_lock, foaia SITUATII_SOLDURI).
'  Clic pe un rand (sau pe Detalii...) arata de unde vine suma.
'  Optiunile (setarile sit_o1, sit_o2) schimba doar in ce rubrici apar unele sume; echilibrul ramane.
' ============================================================

Private Const SP_NB As Long = 6           ' conturi bancare afisate in fereastra
Private Const SP_RH As Single = 26        ' inaltimea unui rand din grila
Private Const SP_GT As Single = 62        ' primul rand din grila
Private Const SP_W As Single = 412        ' latimea unei jumatati (activ / pasiv)

Private spEv As Collection
Private spMode As Long                    ' 1 = bilant de deschidere, 2 = situatia la o zi
Private spD As Date
Private spAid As Long
Private spA() As Double, spP() As Double
Private spE() As String, spT() As String, spV() As Double, spN As Long
Private spDif As Double
Private spBad As String
Private spNb As Long
Private spIb() As String, spLb() As String, spReg() As Double
Private spCasa As Double
Private spSel As String
Private spBusy As Boolean
Private spOk As Boolean

' ---- denumirile rubricilor (formularul 14-6-30/d) ----
Public Function SitLabA() As Variant
    SitLabA = Array("Sold in casa", "Sold conturi la banci", "Sume neachitate de proprietarii din asociatie pentru lista de plata curenta", _
               "Restante existente la data intocmirii acestei situatii", "Debitori, altii decat membrii asociatiei", _
               "Actele de plata pe luna in curs, nerepartizate proprietarilor (facturi de apa, gaze, energie electrica sau termica, reparatii neprevazute, salarii, indemnizatii, prime)", _
               "Acte de plati pentru cheltuielile aferente fondurilor de reparatii, speciale, de penalizari care nu au fost inca scazute din fondurile respective")
End Function

Public Function SitLabP() As Variant
    SitLabP = Array("Sold fond de rulment", "Sold fond de reparatii", "Sold fond sume speciale", _
               "Soldul altor fonduri legal stabilite (de penalizari, de cheltuieli administrative, de recuperari debite etc.)", _
               "Furnizori pentru facturi neachitate (utilitati, servicii, livrari, prestatii, lucrari etc.)", "Creditori diversi")
End Function

' ---- optiunile situatiei (implicit: ambele bifate, ca in formularul oficial) ----
Public Function SitOpt(ByVal aid As Long, ByVal k As Long) As Boolean
    SitOpt = (SetFrom(SetAll(aid), "sit_o" & k, "1") <> "0")
End Function

' ==================================================================================
'  Constructia ferestrei (o data, la deschiderea formularului)
' ==================================================================================
Private Sub SpEvAdd(ByVal o As Object, ByVal kind As String)
    Dim e As clsSitEv
    Set e = New clsSitEv
    Select Case kind
        Case "tb": Set e.tb = o
        Case "lb": Set e.lb = o
        Case "bt": Set e.bt = o
    End Select
    spEv.Add e
End Sub

Private Function SpCmd(ByVal f As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, _
                       ByVal w As Single, ByVal h As Single, ByVal tg As String) As Object
    Dim c As Object
    Set c = MkBtn(f, nm, cap, l, t, w, h)
    c.Tag = tg
    SpEvAdd c, "bt"
    Set SpCmd = c
End Function

' celula din grila: eticheta cu chenar; clic pe ea = detaliile randului
Private Function SpCell(ByVal f As Object, ByVal nm As String, ByVal cap As String, ByVal l As Single, ByVal t As Single, _
                        ByVal w As Single, ByVal h As Single, ByVal back As Long, ByVal tg As String) As Object
    Dim c As Object
    Set c = MkLbl(f, nm, cap, l, t, w, h)
    c.BackStyle = 1
    c.BackColor = back
    c.BorderStyle = 1
    c.BorderColor = RGB(170, 170, 170)
    c.WordWrap = True
    If tg <> "" Then
        c.Tag = tg
        SpEvAdd c, "lb"
    End If
    Set SpCell = c
End Function

Public Sub SpBuild(ByVal host As Object)
    Dim f As Object, c As Object, i As Long, j As Long, p As Long, x As Single, y As Single, k As String, la As Variant, lp As Variant, cap As String
    Set spEv = New Collection
    Set f = host.Controls.Add("Forms.Frame.1", "frSp", True)
    f.Left = 0
    f.Top = 0
    f.Width = 834
    f.Height = 414
    f.Caption = ""
    f.BackColor = RGB(250, 250, 246)
    f.SpecialEffect = 0
    f.BorderStyle = 0
    reg.Add f, "frSp"
    Set c = MkLbl(f, "lbSpT", "Situatia soldurilor elementelor de activ si de pasiv (cod 14-6-30/d)", 4, 3, 470, 18)
    c.Font.Bold = True
    c.Font.Size = 11
    c.ForeColor = RGB(0, 0, 128)
    Set c = MkLbl(f, "lblSpMode", "", 478, 3, 344, 18)
    c.Font.Bold = True
    c.TextAlign = 3
    ' ---- bara: ziua si comenzile ----
    Set c = MkLbl(f, "lbDc2", "Ziua", 4, 29, 26, 12)
    c.Font.Bold = True
    Set c = MkTxt(f, "txtDcSitD", 30, 26, 74, 18)
    SpEvAdd c, "tb"
    SpCmd f, "btnSpGo", "Verifica", 108, 25, 64, 21, "C:GO"
    Set c = SpCmd(f, "btnDcSitVal", "Valideaza si blocheaza", 176, 25, 128, 21, "C:VAL")
    c.Font.Bold = True
    SpCmd f, "btnSpPrint", "Tipareste", 308, 25, 64, 21, "C:PRN"
    SpCmd f, "btnSpMore", "Alte solduri de deschidere", 376, 25, 140, 21, "C:MORE"
    SpCmd f, "btnSpOpt", "Optiuni...", 520, 25, 64, 21, "C:OPT"
    SpCmd f, "btnSpClose", "Inchide", 760, 25, 62, 21, "C:X"
    ' ---- grila: Activ in stanga, Pasiv in dreapta ----
    la = SitLabA()
    lp = SitLabP()
    For p = 0 To 1
        x = 4 + p * SP_W
        k = IIf(p = 0, "A", "P")
        Set c = SpCell(f, "lbSpH" & k & "1", "Nr.", x, 48, 20, 14, RGB(225, 225, 225), "")
        c.Font.Bold = True
        c.TextAlign = 2
        Set c = SpCell(f, "lbSpH" & k & "2", IIf(p = 0, "Element de activ", "Element de pasiv"), x + 20, 48, 262, 14, RGB(225, 225, 225), "")
        c.Font.Bold = True
        Set c = SpCell(f, "lbSpH" & k & "3", "Valori (lei)", x + 282, 48, 70, 14, RGB(225, 225, 225), "")
        c.Font.Bold = True
        c.TextAlign = 3
        Set c = SpCell(f, "lbSpH" & k & "4", "", x + 352, 48, 54, 14, RGB(225, 225, 225), "")
        For i = 1 To 7
            y = SP_GT + (i - 1) * SP_RH
            If p = 1 And i = 7 Then
                SpCell f, "lblSpN" & k & i, "", x, y, 20, SP_RH, RGB(255, 255, 255), ""
                SpCell f, "lblSpE" & k & i, "", x + 20, y, 262, SP_RH, RGB(255, 255, 255), ""
                SpCell f, "lblSpV" & k & i, "", x + 282, y, 70, SP_RH, RGB(232, 232, 232), ""
                SpCell f, "lblSpB" & k & i, "", x + 352, y, 54, SP_RH, RGB(255, 255, 255), ""
            Else
                If p = 0 Then cap = la(i - 1) Else cap = lp(i - 1)
                Set c = SpCell(f, "lblSpN" & k & i, CStr(i), x, y, 20, SP_RH, RGB(255, 255, 255), "D:" & k & i)
                c.TextAlign = 2
                Set c = SpCell(f, "lblSpE" & k & i, cap, x + 20, y, 262, SP_RH, RGB(255, 255, 255), "D:" & k & i)
                c.Font.Size = 7
                c.ControlTipText = cap
                Set c = SpCell(f, "lblSpV" & k & i, "", x + 282, y, 70, SP_RH, RGB(232, 232, 232), "D:" & k & i)
                c.TextAlign = 3
                c.Font.Bold = True
                SpCell f, "lblSpB" & k & i, "", x + 352, y, 54, SP_RH, RGB(255, 255, 255), "D:" & k & i
                Set c = SpCmd(f, "btnSpD" & k & i, "Detalii...", x + 354, y + SP_RH - 18, 50, 16, "D:" & k & i)
                c.Font.Size = 7
            End If
        Next i
        y = SP_GT + 7 * SP_RH
        SpCell f, "lbSpTn" & k, "", x, y, 20, 16, RGB(225, 225, 225), ""
        Set c = SpCell(f, "lbSpTt" & k, IIf(p = 0, "TOTAL PARTEA I (ACTIV)", "TOTAL PARTEA A II-A (PASIV)"), x + 20, y, 262, 16, RGB(225, 225, 225), "")
        c.Font.Bold = True
        Set c = SpCell(f, "lblSpT" & k, "", x + 282, y, 70, 16, RGB(225, 225, 225), "")
        c.Font.Bold = True
        c.TextAlign = 3
        SpCell f, "lbSpTb" & k, "", x + 352, y, 54, 16, RGB(225, 225, 225), ""
    Next p
    Set c = MkLbl(f, "lblSpDif", "", 4, SP_GT + 7 * SP_RH + 19, 818, 13)
    c.Font.Bold = True
    ' ---- casa si conturile bancare ----
    Set c = MkLbl(f, "lbSpMb", "Mijloace banesti", 4, 281, 250, 12)
    c.Font.Bold = True
    SpCmd f, "btnSpSave", "Salveaza casa si conturile", 258, 277, 152, 17, "C:SAVE"
    Set c = SpCell(f, "lblSpH0", "Casa / cont bancar", 4, 296, 172, 13, RGB(225, 225, 225), "")
    c.Font.Bold = True
    Set c = SpCell(f, "lblSpHr", "In registre", 176, 296, 74, 13, RGB(225, 225, 225), "")
    c.Font.Bold = True
    c.TextAlign = 3
    Set c = SpCell(f, "lblSpHv", "Extras de cont", 250, 296, 78, 13, RGB(225, 225, 225), "")
    c.Font.Bold = True
    c.TextAlign = 3
    Set c = SpCell(f, "lblSpHd", "Diferenta", 328, 296, 82, 13, RGB(225, 225, 225), "")
    c.Font.Bold = True
    For j = 0 To SP_NB
        y = 310 + j * 15
        Set c = MkLbl(f, "lblSpCn" & j, IIf(j = 0, "Casa (numerar)", ""), 6, y + 2, 168, 12)
        c.Font.Size = 7
        Set c = MkLbl(f, "lblSpCr" & j, "", 176, y + 2, 72, 12)
        c.TextAlign = 3
        Set c = MkTxt(f, "txtSpCv" & j, 252, y, 74, 14)
        c.Font.Size = 8
        c.TextAlign = 3
        SpEvAdd c, "tb"
        Set c = MkLbl(f, "lblSpCd" & j, "", 332, y + 2, 78, 12)
        c.Font.Size = 7
    Next j
    ' ---- detaliile randului ales, mesaje ----
    Set c = MkLbl(f, "lblSpDetT", "", 416, 281, 406, 12)
    c.Font.Bold = True
    Set c = f.Controls.Add("Forms.ListBox.1", "lstSpDet", True)
    c.Left = 416
    c.Top = 295
    c.Width = 406
    c.Height = 70
    c.ColumnCount = 2
    c.ColumnWidths = "316;72"
    c.Font.Size = 7
    reg.Add c, "lstSpDet"
    Set c = MkLbl(f, "lblSpMsg", "", 416, 368, 406, 32)
    c.WordWrap = True
    c.Font.Bold = True
    Set c = MkLbl(f, "lbDc3", "", 416, 401, 406, 11)
    c.Font.Size = 7
    c.ForeColor = RGB(89, 89, 89)
    SpBuildOpt f
    f.Visible = False
End Sub

' fereastra Optiuni (peste grila)
Private Sub SpBuildOpt(ByVal host As Object)
    Dim f As Object, c As Object
    Set f = host.Controls.Add("Forms.Frame.1", "frSpOpt", True)
    f.Left = 200
    f.Top = 52
    f.Width = 430
    f.Height = 262
    f.Caption = ""
    f.BackColor = RGB(244, 244, 244)
    f.SpecialEffect = 0
    f.BorderStyle = 1
    reg.Add f, "frSpOpt"
    Set c = MkLbl(f, "lbSpO0", "Optiuni generare Situatia soldurilor", 8, 6, 410, 14)
    c.Font.Bold = True
    c.Font.Size = 10
    Set c = MkLbl(f, "lbSpO1", "Utilizare", 8, 26, 410, 12)
    c.Font.Bold = True
    Set c = MkLbl(f, "lbSpO2", TextC("SpBuild_001"), 8, 40, 412, 38)
    c.WordWrap = True
    c.ForeColor = RGB(110, 110, 110)
    Set c = MkLbl(f, "lbSpO3", "Optiuni", 8, 82, 410, 12)
    c.Font.Bold = True
    Set c = MkChk(f, "chkSpO1", TextC("SpBuild_002"), 8, 96, 412, 26)
    c.WordWrap = True
    Set c = MkLbl(f, "lbSpO4", TextC("SpBuild_003"), 26, 124, 394, 36)
    c.WordWrap = True
    c.ForeColor = RGB(110, 110, 110)
    Set c = MkChk(f, "chkSpO2", "Include facturile nerepartizate si neachitate deloc in rubricile 6 activ si 5 pasiv", 8, 164, 412, 26)
    c.WordWrap = True
    Set c = MkLbl(f, "lbSpO5", TextC("SpBuild_004"), 26, 192, 394, 26)
    c.WordWrap = True
    c.ForeColor = RGB(110, 110, 110)
    SpCmd f, "btnSpOptOk", "OK", 252, 230, 80, 22, "C:OPTOK"
    SpCmd f, "btnSpOptX", "Renunta", 338, 230, 80, 22, "C:OPTX"
    f.Visible = False
End Sub

' ==================================================================================
'  Evenimente
' ==================================================================================
Public Sub SpClick(ByVal tg As String)
    If spBusy Then Exit Sub
    Select Case Left$(tg, 2)
        Case "D:"
            SpDet Mid$(tg, 3)
        Case "C:"
            Select Case Mid$(tg, 3)
                Case "GO": SpGo
                Case "VAL": Do_btnDcSitVal_Click
                Case "PRN": SpPrint
                Case "MORE": SpMore
                Case "OPT": SpOptOpen
                Case "OPTOK": SpOptSave
                Case "OPTX": Ctl("frSpOpt").Visible = False
                Case "SAVE": SpSaveOpen False
                Case "X"
                    Ctl("frSpOpt").Visible = False
                    Ctl("frOp").Visible = False
                    Ctl("frSp").Visible = False
            End Select
    End Select
End Sub

' casuta de data: la o data completa (zz.ll.aaaa sau din calendar) situatia se recalculeaza singura;
' casutele de sume: se actualizeaza coloana Diferenta
Public Sub SpTbChange(ByVal nm As String)
    Dim d As Date
    If spBusy Then Exit Sub
    If Not Ctl("frSp").Visible Then Exit Sub
    If nm <> "txtDcSitD" Then
        SpDiffs
        Exit Sub
    End If
    If Len(Gt("txtDcSitD")) < 10 Then Exit Sub
    If Not ParseDt(Gt("txtDcSitD"), d) Then Exit Sub
    If Year(d) < 2000 Then Exit Sub
    If spOk And d = spD And spAid = SelAsId() Then Exit Sub
    SpGo
End Sub

' butonul din Registre contabile (si din Setari contabile): deschide fereastra
Public Sub Do_btnRrSit_Click()
    Dim aid As Long, d As Date
    aid = SelAsId()
    If aid = 0 Then
        RrMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    spBusy = True
    If Not OpLocked(aid) And OpStart(aid) > 0 Then
        SetT "txtDcSitD", Format$(OpStart(aid), "dd.mm.yyyy")
    ElseIf Not ParseDt(Gt("txtDcSitD"), d) Or spAid <> aid Then
        SetT "txtDcSitD", Format$(Date, "dd.mm.yyyy")
    End If
    spBusy = False
    Ctl("frSpOpt").Visible = False
    Ctl("frOp").Visible = False
    Ctl("frSp").Visible = True
    Ctl("frSp").ZOrder 0
    SpGo
End Sub

' apelata dupa modificarea soldurilor de deschidere (Alte solduri, debitori): recalculeaza fereastra
Public Sub OpRefresh()
    On Error Resume Next
    If Ctl("frSp").Visible And spMode = 1 Then SpGo
End Sub

' ==================================================================================
'  Calculul si afisarea
' ==================================================================================
Public Sub SpGo()
    Dim aid As Long, d As Date, dSt As Date, k As Long, oldMode As Long, keep As Boolean, oldV As Collection, prev As Object
    aid = SelAsId()
    spOk = False
    If aid = 0 Then
        SpMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtDcSitD"), d) Then
        SpMsg "Ziua: scrie data situatiei (zz.ll.aaaa) sau alege-o din calendar (dublu clic pe casuta).", False
        Exit Sub
    End If
    oldMode = spMode
    dSt = OpStart(aid)
    If dSt > 0 And d <= dSt Then
        spMode = 1
        d = dSt
    Else
        If d > Date Then
            SpMsg "Data situatiei nu poate fi in viitor.", False
            Exit Sub
        End If
        spMode = 2
    End If
    ' sumele scrise din extrase raman cat timp nu se schimba asociatia, ziua sau modul
    keep = (spAid = aid And spD = d And spMode = oldMode And spMode = 2)
    Set oldV = New Collection
    If keep Then
        On Error Resume Next
        For k = 0 To spNb - 1
            If k < SP_NB Then oldV.Add Gt("txtSpCv" & (k + 1)), spIb(k)
        Next k
        On Error GoTo 0
    End If
    spAid = aid
    spD = d
    spBusy = True
    SetT "txtDcSitD", Format$(d, "dd.mm.yyyy")
    spBusy = False
    SpMsg "Se calculeaza...", True
    DoEvents
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    If spMode = 1 Then
        spDif = SpOpArr(aid, spA, spP, spE, spT, spV, spN)
        spCasa = spA(1)
        spNb = AcctList(aid, spIb, spLb, spReg)
        spBad = SitKeys(aid, spDif, spA(1), True)
    Else
        spDif = SitCalc(aid, d, spA, spP, spE, spT, spV, spN)
        spCasa = gCasa
        spNb = mvNb
        ReDim spIb(0 To spNb)
        ReDim spLb(0 To spNb)
        ReDim spReg(0 To spNb)
        For k = 0 To mvNb - 1
            spIb(k) = mvIb(k)
            spLb(k) = mvLb(k)
            spReg(k) = Round(gBk(k), 2)
        Next k
        spBad = SitKeys(aid, spDif, spA(1), False)
        ' registrele revin la zi (SitCalc le-a calculat la data situatiei)
        BuildRegistre aid
    End If
    DbWb.Activate
    prev.Activate
    FastOff
    spOk = True
    SpPaint keep, oldV
    Exit Sub
eh:
    gAsOf = 0
    FastReset
    SpMsg "Eroare la calculul situatiei: " & Err.Description, False
End Sub

Private Sub SpPaint(ByVal keep As Boolean, ByVal oldV As Collection)
    Dim i As Long, j As Long, k As Long, ta As Double, tp As Double, lk As Boolean, t As String, lkD As Date, extr As String
    For i = 1 To 7
        Ctl("lblSpVA" & i).Caption = Format$(spA(i), "#,##0.00")
        ta = ta + spA(i)
        If i <= 6 Then
            Ctl("lblSpVP" & i).Caption = Format$(spP(i), "#,##0.00")
            tp = tp + spP(i)
        End If
    Next i
    Ctl("lblSpTA").Caption = Format$(ta, "#,##0.00")
    Ctl("lblSpTP").Caption = Format$(tp, "#,##0.00")
    If Abs(spDif) < 0.005 Then
        Ctl("lblSpDif").Caption = "Total partea I = total partea a II-a: corelatia se verifica."
        Ctl("lblSpDif").ForeColor = RGB(0, 110, 0)
    Else
        Ctl("lblSpDif").Caption = "Total partea I difera de total partea a II-a cu " & Format$(spDif, "#,##0.00") & " lei."
        Ctl("lblSpDif").ForeColor = RGB(190, 0, 0)
    End If
    lk = OpLocked(spAid)
    If spMode = 1 Then
        Ctl("lblSpMode").Caption = "BILANT DE DESCHIDERE - inceputul lunii " & LCase$(MonthNameRo(Month(spD))) & " " & Year(spD) & IIf(lk, " (validat)", " (nevalidat)")
        Ctl("lblSpMode").ForeColor = IIf(lk, RGB(0, 110, 0), RGB(190, 90, 0))
        Ctl("lblSpMode").ControlTipText = TextC("BuildPageSt_003")
        Ctl("lbSpMb").Caption = "Mijloace banesti la inceputul lunii de inceput"
        Ctl("lblSpHr").Caption = "Salvat"
        Ctl("lblSpHv").Caption = "Sold initial"
        Ctl("lblSpHd").Caption = ""
        Ctl("btnSpSave").Visible = Not lk
        Ctl("btnSpMore").Visible = True
        Ctl("btnDcSitVal").Enabled = Not lk
    Else
        t = "SITUATIA LA " & Format$(spD, "dd.mm.yyyy")
        If SitLockDate(spAid, lkD) Then
            If spD <= lkD Then t = t & " (perioada validata)"
        End If
        Ctl("lblSpMode").Caption = t
        Ctl("lblSpMode").ForeColor = RGB(0, 0, 128)
        Ctl("lblSpMode").ControlTipText = ""
        Ctl("lbSpMb").Caption = "Mijloace banesti la " & Format$(spD, "dd.mm.yyyy")
        Ctl("lblSpHr").Caption = "In registre"
        Ctl("lblSpHv").Caption = "Extras de cont"
        Ctl("lblSpHd").Caption = "Diferenta"
        Ctl("btnSpSave").Visible = False
        Ctl("btnSpMore").Visible = False
        Ctl("btnDcSitVal").Enabled = True
        If Not keep Then extr = SpExtrSaved(spAid, spD)
    End If
    If spNb > SP_NB Then Ctl("lbSpMb").Caption = Ctl("lbSpMb").Caption & " (primele " & SP_NB & " conturi)"
    spBusy = True
    ' casa
    Ctl("lblSpCr0").Caption = Format$(spCasa, "#,##0.00")
    If spMode = 1 Then
        SetT "txtSpCv0", Format$(spCasa, "0.00")
        Ctl("txtSpCv0").Enabled = Not lk
    Else
        SetT "txtSpCv0", ""
        Ctl("txtSpCv0").Enabled = False
    End If
    ' conturile
    For j = 1 To SP_NB
        k = j - 1
        If k < spNb Then
            Ctl("lblSpCn" & j).Caption = spLb(k)
            Ctl("lblSpCn" & j).ControlTipText = spLb(k)
            Ctl("lblSpCr" & j).Caption = Format$(spReg(k), "#,##0.00")
            If spMode = 1 Then
                SetT "txtSpCv" & j, Format$(spReg(k), "0.00")
                Ctl("txtSpCv" & j).Enabled = Not lk
            Else
                t = ""
                If keep Then
                    On Error Resume Next
                    t = oldV(spIb(k))
                    On Error GoTo 0
                Else
                    t = SpExtrOf(extr, spIb(k))
                End If
                SetT "txtSpCv" & j, t
                Ctl("txtSpCv" & j).Enabled = True
            End If
        End If
        Ctl("lblSpCn" & j).Visible = (k < spNb)
        Ctl("lblSpCr" & j).Visible = (k < spNb)
        Ctl("txtSpCv" & j).Visible = (k < spNb)
        Ctl("lblSpCd" & j).Visible = (k < spNb)
    Next j
    spBusy = False
    SpDiffs
    SpStatus
    If spSel = "" Then spSel = "A1"
    SpDet spSel
    SitLockLbl
End Sub

' coloana Diferenta: extrasul fata de registru (situatia la o zi) sau ce nu este salvat (deschidere)
Private Sub SpDiffs()
    Dim j As Long, k As Long, t As String, df As Double, reg0 As Double, c As Object
    If Not spOk Then Exit Sub
    For j = 0 To SP_NB
        k = j - 1
        If j = 0 Or k < spNb Then
            Set c = Ctl("lblSpCd" & j)
            t = Gt("txtSpCv" & j)
            If j = 0 Then reg0 = spCasa Else reg0 = spReg(k)
            c.Caption = ""
            If spMode = 1 Then
                If t = "" Then t = "0"
                If Not IsNum(t) Then
                    c.Caption = "suma gresita"
                    c.ForeColor = RGB(190, 0, 0)
                ElseIf Abs(ToD(t) - reg0) >= 0.005 Then
                    c.Caption = "nesalvat"
                    c.ForeColor = RGB(190, 90, 0)
                End If
            ElseIf j > 0 Then
                If t = "" Then
                    c.Caption = "scrie extrasul"
                    c.ForeColor = RGB(110, 110, 110)
                ElseIf Not IsNum(t) Then
                    c.Caption = "suma gresita"
                    c.ForeColor = RGB(190, 0, 0)
                Else
                    df = Round(ToD(t) - reg0, 2)
                    If Abs(df) < 0.005 Then
                        c.Caption = "egal"
                        c.ForeColor = RGB(0, 110, 0)
                    Else
                        c.Caption = Format$(df, "+#,##0.00;-#,##0.00")
                        c.ForeColor = RGB(190, 0, 0)
                    End If
                End If
            End If
        End If
    Next j
End Sub

Private Sub SpStatus()
    Dim lk As Boolean
    lk = OpLocked(spAid)
    If spMode = 1 Then
        If lk Then
            SpMsg OpLockText(spAid) & " Soldurile de deschidere nu mai pot fi modificate. Pentru situatia lunara schimba Ziua.", True
        ElseIf Abs(spDif) < 0.005 Then
            SpMsg "Echilibrat. Apasa Valideaza si blocheaza ca sa fixezi deschiderea.", True
        Else
            SpMsg TextC("OpRefresh_001"), False
        End If
    ElseIf spBad = "" Then
        SpMsg "Toate cheile de control se verifica. Scrie soldurile din extrasele de cont si apasa Valideaza si blocheaza.", True
    Else
        SpMsg "Chei de control care nu se verifica: " & Replace(Left$(spBad, Len(spBad) - 2), vbCrLf, " "), False
    End If
End Sub

Private Sub SpMsg(ByVal t As String, ByVal ok As Boolean)
    Ctl("lblSpMsg").Caption = t
    Ctl("lblSpMsg").ControlTipText = Left$(t, 250)
    Ctl("lblSpMsg").ForeColor = IIf(ok, RGB(0, 110, 0), RGB(190, 0, 0))
End Sub

' randul ales: evidentiat in grila; jos apare de unde vine suma
Public Sub SpDet(ByVal k As String)
    Dim i As Long, n As Long, cap As String, v As Double, idx As Long, c As Object
    If Not spOk Then Exit Sub
    If Len(k) < 2 Then Exit Sub
    idx = Val(Mid$(k, 2))
    If Left$(k, 1) = "P" And idx > 6 Then Exit Sub
    If spSel <> "" Then SpHi spSel, False
    spSel = k
    SpHi k, True
    If Left$(k, 1) = "A" Then
        cap = "Activ " & idx & ". " & SitLabA()(idx - 1)
        v = spA(idx)
    Else
        cap = "Pasiv " & idx & ". " & SitLabP()(idx - 1)
        v = spP(idx)
    End If
    If Len(cap) > 60 Then cap = Left$(cap, 57) & "..."
    Ctl("lblSpDetT").Caption = cap & ": " & Format$(v, "#,##0.00") & " lei"
    Set c = Ctl("lstSpDet")
    c.Clear
    For i = 1 To spN
        If spE(i) = k And Abs(spV(i)) > 0.004 Then
            c.AddItem spT(i)
            c.List(n, 1) = Right$(Space$(14) & Format$(spV(i), "#,##0.00"), 14)
            n = n + 1
        End If
    Next i
    If n = 0 Then c.AddItem "(nicio suma)"
End Sub

Private Sub SpHi(ByVal k As String, ByVal on_ As Boolean)
    On Error Resume Next
    Ctl("lblSpN" & k).BackColor = IIf(on_, RGB(196, 214, 238), RGB(255, 255, 255))
    Ctl("lblSpE" & k).BackColor = IIf(on_, RGB(196, 214, 238), RGB(255, 255, 255))
    Ctl("lblSpV" & k).BackColor = IIf(on_, RGB(176, 198, 228), RGB(232, 232, 232))
    Ctl("lblSpB" & k).BackColor = IIf(on_, RGB(196, 214, 238), RGB(255, 255, 255))
End Sub

' ==================================================================================
'  Bilantul de deschidere pe rubricile formularului (din soldurile preluate)
' ==================================================================================
Public Function SpOpArr(ByVal aid As Long, ByRef sA() As Double, ByRef sP() As Double, _
                        ByRef dE() As String, ByRef dT() As String, ByRef dV() As Double, ByRef nDt As Long) As Double
    Dim casa As Double, banca As Double, rest As Double, fr As Double, frep As Double, alte As Double, dif As Double
    Dim v As Variant, n As Long, r As Long, nm As String, x As Double, ib() As String, lb() As String, op() As Double, nb As Long, k As Long, s As Double
    ReDim sA(1 To 7)
    ReDim sP(1 To 6)
    ReDim dE(1 To 3000)
    ReDim dT(1 To 3000)
    ReDim dV(1 To 3000)
    nDt = 0
    dif = OpCalc(aid, casa, banca, rest, fr, frep, alte)
    sA(1) = casa
    SitDet dE, dT, dV, nDt, "A1", "Bani in casa la preluare (casuta Casa de mai jos)", casa
    sA(2) = banca
    nb = AcctList(aid, ib, lb, op)
    For k = 0 To nb - 1
        SitDet dE, dT, dV, nDt, "A2", lb(k) & " - suma la preluare", op(k)
        s = s + op(k)
    Next k
    If Abs(banca - s) > 0.005 Then SitDet dE, dT, dV, nDt, "A2", "Conturi fara IBAN (Setari contabile, punctul 1)", banca - s
    sA(4) = rest
    sP(1) = fr
    sP(2) = frep
    n = LoadBlk(WsP(), v, 29)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            nm = "Ap. " & VS(v, r, 5) & " " & Trim$(VS(v, r, 6) & " " & VS(v, r, 7))
            x = Round(VD(v, r, 19), 2) + Round(VD(v, r, 27), 2)
            SitDet dE, dT, dV, nDt, "A4", nm & " - restanta preluata si datoria lunii curente", x
            x = Round(VD(v, r, 28), 2)
            SitDet dE, dT, dV, nDt, "A4", nm & " - fond de rulment restant", x
            SitDet dE, dT, dV, nDt, "P1", nm & " - fond de rulment restant (de incasat)", x
            x = Round(VD(v, r, 29), 2)
            SitDet dE, dT, dV, nDt, "A4", nm & " - fond de reparatii restant", x
            SitDet dE, dT, dV, nDt, "P2", nm & " - fond de reparatii restant (de incasat)", x
            SitDet dE, dT, dV, nDt, "P1", nm & " - fond de rulment achitat", Round(VD(v, r, 21), 2)
            SitDet dE, dT, dV, nDt, "P2", nm & " - fond de reparatii achitat", Round(VD(v, r, 22), 2)
            SitDet dE, dT, dV, nDt, "P4", nm & " - alte fonduri", Round(VD(v, r, 23), 2)
        End If
    Next r
    sA(5) = gOpDeb
    SitDet dE, dT, dV, nDt, "A5", "Debitori preluati (Alte solduri de deschidere)", gOpDeb
    sP(3) = gOpSs
    SitDet dE, dT, dV, nDt, "P3", "Sume speciale preluate (Alte solduri de deschidere)", gOpSs
    sP(4) = alte + gOpFpen
    SitDet dE, dT, dV, nDt, "P4", "Fond de penalizari preluat (Alte solduri de deschidere)", gOpFpen
    If gOpDif > 0.005 Then
        sP(4) = sP(4) + gOpDif
        SitDet dE, dT, dV, nDt, "P4", "Diferenta la preluare - bani in plus (proces-verbal " & SetFrom(SetAll(aid), "op_difpv", "") & ")", gOpDif
    ElseIf gOpDif < -0.005 Then
        sA(5) = sA(5) - gOpDif
        SitDet dE, dT, dV, nDt, "A5", "Diferenta la preluare - bani lipsa", -gOpDif
    End If
    sP(5) = gOpFurn
    SitDet dE, dT, dV, nDt, "P5", gOpFurnN & " facturi ale furnizorilor neachitate la preluare (luna cheltuielilor inainte de luna de inceput)", gOpFurn
    For k = 1 To 7
        sA(k) = Round(sA(k), 2)
    Next k
    For k = 1 To 6
        sP(k) = Round(sP(k), 2)
    Next k
    SpOpArr = dif
End Function

' ==================================================================================
'  Comenzi
' ==================================================================================
Private Sub SpMore()
    If spMode <> 1 Then Exit Sub
    Do_btnOpMore_Click
End Sub

Private Sub SpPrint()
    Dim ok As Boolean
    If Not spOk Then SpGo
    If Not spOk Then Exit Sub
    SitBuild spAid, spD, True, ok, (spMode = 1)
    If ok Then SpMsg "Situatia este in foaia ACTIVPASIV_" & spAid & " (cu detaliile fiecarei sume, pe paginile urmatoare).", True
End Sub

Private Sub SpOptOpen()
    If SelAsId() = 0 Then Exit Sub
    Ctl("chkSpO1").Value = SitOpt(SelAsId(), 1)
    Ctl("chkSpO2").Value = SitOpt(SelAsId(), 2)
    Ctl("frSpOpt").Visible = True
    Ctl("frSpOpt").ZOrder 0
End Sub

Private Sub SpOptSave()
    Dim aid As Long
    aid = SelAsId()
    Ctl("frSpOpt").Visible = False
    If aid = 0 Then Exit Sub
    SetPut aid, "sit_o1", IIf(Ctl("chkSpO1").Value, "1", "0")
    SetPut aid, "sit_o2", IIf(Ctl("chkSpO2").Value, "1", "0")
    SpGo
End Sub

' randul contului in foaia IBANURI
Private Function SpIbRow(ByVal aid As Long, ByVal ib As String) As Long
    Dim wi As Worksheet, r As Long
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) And UCase$(Replace(CellS(wi, r, 2), " ", "")) = ib Then
            SpIbRow = r
            Exit Function
        End If
    Next r
End Function

' salveaza casa si sumele din conturi (doar bilantul de deschidere nevalidat)
Private Function SpSaveOpen(ByVal quiet As Boolean) As Boolean
    Dim aid As Long, j As Long, k As Long, t As String, r As Long, wi As Worksheet, ar As Long, n As Long
    aid = SelAsId()
    If aid = 0 Or aid <> spAid Or spMode <> 1 Then Exit Function
    If OpLocked(aid) Then
        SpMsg "Deschiderea este validata: casa si sumele din conturi nu mai pot fi modificate.", False
        Exit Function
    End If
    n = spNb
    If n > SP_NB Then n = SP_NB
    For j = 0 To n
        t = Gt("txtSpCv" & j)
        If t <> "" And Not IsNum(t) Then
            SpMsg IIf(j = 0, "Casa", spLb(j - 1)) & ": scrie o suma (numar pozitiv, de exemplu 1250,50; 0 daca nu exista).", False
            Exit Function
        End If
    Next j
    ar = AsRowOf(aid)
    WsA().Cells(ar, 21).Value = ToD(Gt("txtSpCv0"))
    WsA().Cells(ar, 21).NumberFormat = "0.00"
    Set wi = DbWb.Worksheets(SH_I)
    For j = 1 To n
        k = j - 1
        r = SpIbRow(aid, spIb(k))
        If r > 0 Then
            t = Gt("txtSpCv" & j)
            If t = "" Then
                wi.Cells(r, 5).ClearContents
            Else
                wi.Cells(r, 5).Value = ToD(t)
                wi.Cells(r, 5).NumberFormat = "0.00"
            End If
        End If
    Next j
    RebuildIfAny aid
    RefreshIban
    SpSaveOpen = True
    If Not quiet Then
        SpGo
        Ctl("lblSpMsg").Caption = "Salvat. " & Ctl("lblSpMsg").Caption
    End If
End Function

' validarea bilantului de deschidere
Private Sub SpLockOpen()
    Dim aid As Long
    aid = SelAsId()
    If OpLocked(aid) Then
        SpGo
        Exit Sub
    End If
    If Not SpSaveOpen(True) Then Exit Sub
    SpGo
    If Not spOk Then Exit Sub
    If Abs(spDif) >= 0.005 Then
        SpMsg "Nu se poate valida: Activ difera de Pasiv cu " & Format$(spDif, "#,##0.00") & " lei. Corecteaza sumele mai intai (clic pe un rand arata de unde vine suma).", False
        Exit Sub
    End If
    If MsgRo(TextC("Do_btnOpLock_Click_001"), vbYesNo + vbQuestion, "Valideaza deschiderea") = vbNo Then Exit Sub
    SetPut aid, "open_lock", Format$(Date, "dd.mm.yyyy")
    RefreshSt
    SpGo
    SpMsg OpLockText(aid) & " Acum poti intocmi situatia la orice zi: schimba Ziua.", True
End Sub

' ---- validarea situatiei la o zi: dupa validare, operatiile cu data pana la acea zi nu mai pot fi modificate ----
Public Sub Do_btnDcSitVal_Click()
    Dim aid As Long, dSit As Date, ok As Boolean, k As Long, t As String, ex As Double, bad As String, ws As Worksheet, rr As Long, lk As Date, extr As String
    aid = SelAsId()
    If aid = 0 Then
        SpMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    SpGo
    If Not spOk Then Exit Sub
    If spMode = 1 Then
        SpLockOpen
        Exit Sub
    End If
    dSit = spD
    If SitLockDate(aid, lk) Then
        If dSit <= lk Then
            SpMsg "Exista deja o situatie validata la " & Format$(lk, "dd.mm.yyyy") & ". Alege o zi ulterioara.", False
            Exit Sub
        End If
    End If
    If Not OpLocked(aid) Then
        SpMsg "Valideaza intai bilantul de deschidere: scrie in Ziua prima zi a lunii de inceput (" & Format$(OpStart(aid), "dd.mm.yyyy") & ").", False
        Exit Sub
    End If
    bad = spBad
    ' extrasele de cont: soldul fiecarui cont la ziua situatiei
    For k = 0 To spNb - 1
        If k < SP_NB Then
            t = Gt("txtSpCv" & (k + 1))
        Else
            t = InputRo("Soldul din extrasul de cont la " & Format$(dSit, "dd.mm.yyyy") & " pentru:" & vbCrLf & spLb(k) & vbCrLf & vbCrLf & _
                         "Soldul din registru: " & Format$(spReg(k), "0.00") & " lei", "Extras de cont", "")
        End If
        If t = "" Then
            bad = bad & "- " & spLb(k) & ": scrie soldul din extrasul de cont." & vbCrLf
        ElseIf Not IsNum(t) Then
            bad = bad & "- " & spLb(k) & ": soldul din extras nu este o suma." & vbCrLf
        Else
            ex = ToD(t)
            If Abs(ex - spReg(k)) >= 0.005 Then bad = bad & "- " & spLb(k) & ": extrasul (" & Format$(ex, "0.00") & ") difera de registru (" & Format$(spReg(k), "0.00") & ")." & vbCrLf
            extr = extr & spIb(k) & "=" & Format$(ex, "0.00") & ";"
        End If
    Next k
    If bad <> "" Then
        SpMsg "Situatia NU poate fi validata: " & Replace(Left$(bad, Len(bad) - 2), vbCrLf, " "), False
        MsgRo "Situatia la " & Format$(dSit, "dd.mm.yyyy") & " NU poate fi validata:" & vbCrLf & vbCrLf & bad & vbCrLf & _
              "Clic pe un rand din grila arata de unde vine suma.", vbExclamation, "Validare situatie"
        Exit Sub
    End If
    If MsgRo("Situatia soldurilor la " & Format$(dSit, "dd.mm.yyyy") & " este echilibrata: " & Format$(spA(1) + spA(2) + spA(3) + spA(4) + spA(5) + spA(6) + spA(7), "#,##0.00") & " lei." & vbCrLf & vbCrLf & _
              "Dupa validare, chitantele, dispozitiile, platile, facturile si listele cu data pana la " & Format$(dSit, "dd.mm.yyyy") & _
              " NU mai pot fi modificate sau anulate. Validezi?", vbYesNo + vbExclamation, "Validare situatie") = vbNo Then Exit Sub
    Set ws = DbWb.Worksheets(SH_SL)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Value = dSit
    ws.Cells(rr, 2).NumberFormat = "dd.mm.yyyy"
    For k = 1 To 7
        ws.Cells(rr, 2 + k).Value = spA(k)
    Next k
    For k = 1 To 6
        ws.Cells(rr, 9 + k).Value = spP(k)
    Next k
    ws.Cells(rr, 16).Value = Format$(Now, "dd.mm.yyyy hh:nn")
    ws.Cells(rr, 17).Value = extr
    SetPut aid, "sit_lock", Format$(dSit, "dd.mm.yyyy")
    SitBuild aid, dSit, True, ok
    SpGo
    SpMsg "Situatia soldurilor la " & Format$(dSit, "dd.mm.yyyy") & " a fost validata. Operatiile pana la aceasta zi sunt blocate.", True
End Sub

' extrasele salvate la validarea situatiei din ziua d ("IBAN=suma;...")
Private Function SpExtrSaved(ByVal aid As Long, ByVal d As Date) As String
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_SL)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 1) = CStr(aid) Then
            If CellDate(ws, r, 2) = d Then
                SpExtrSaved = CellS(ws, r, 17)
                Exit Function
            End If
        End If
    Next r
End Function

Private Function SpExtrOf(ByVal extr As String, ByVal ib As String) As String
    Dim p As Variant, i As Long
    If extr = "" Then Exit Function
    p = Split(extr, ";")
    For i = 0 To UBound(p)
        If Left$(p(i), Len(ib) + 1) = ib & "=" Then
            SpExtrOf = Mid$(p(i), Len(ib) + 2)
            Exit Function
        End If
    Next i
End Function
