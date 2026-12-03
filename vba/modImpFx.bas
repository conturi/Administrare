Attribute VB_Name = "modImpFx"
Option Explicit
Option Private Module

' ============================================================
'  8. Importuri > "Facturi furnizori": din Excel / CSV (potrivirea coloanelor)
'  sau din fisiere XML e-Factura (UBL 2.1, descarcate din SPV; se pot alege mai multe odata).
'  Furnizorul se gaseste dupa CUI sau denumire; daca lipseste, se adauga in Registru furnizor.
'  Luna cheltuielilor = luna datei facturii. Factura cu acelasi furnizor, numar si data nu se importa a doua oara.
' ============================================================

Private Const FX_NF As Long = 8

Private fxN As Long
Private fxRow() As Long, fxOk() As Boolean, fxSt() As String, fxFid() As Long, fxFzN() As String, fxCui() As String
Private fxNew() As Boolean, fxNr() As String, fxDt() As Date, fxDue() As Date, fxSum() As Double, fxCat() As String, fxObs() As String

Public Function FxFieldName(ByVal k As Long) As String
    Select Case k
        Case 1: FxFieldName = "Furnizor (denumire)"
        Case 2: FxFieldName = "CUI furnizor"
        Case 3: FxFieldName = "Numar factura"
        Case 4: FxFieldName = "Data facturii"
        Case 5: FxFieldName = "Scadenta"
        Case 6: FxFieldName = "Suma de plata (lei)"
        Case 7: FxFieldName = "Categorie cheltuiala"
        Case 8: FxFieldName = "Observatii / descriere"
    End Select
End Function

Public Function FxIsField(ByVal k As Long, ByVal t As String) As Boolean
    Dim tt As String
    tt = Trim$(t)
    Select Case k
        Case 1
            FxIsField = (InStr(t, "furnizor") > 0 Or InStr(t, "emitent") > 0 Or InStr(t, "vanzator") > 0 Or InStr(t, "denumire") > 0 Or InStr(t, "partener") > 0) _
                        And InStr(t, "cui") = 0 And InStr(t, "cif") = 0 And InStr(t, "fiscal") = 0 And Not GiTok(t, "cod")
        Case 2
            FxIsField = GiTok(t, "cui") Or GiTok(t, "cif") Or InStr(t, "cod fiscal") > 0 Or InStr(t, "cod unic") > 0
        Case 3
            FxIsField = (InStr(t, "numar") > 0 Or GiTok(t, "nr") Or InStr(t, "serie") > 0 Or tt = "factura") _
                        And InStr(t, "data") = 0 And InStr(t, "suma") = 0 And InStr(t, "crt") = 0 And InStr(t, "cui") = 0
        Case 4
            FxIsField = GiTok(t, "data") And InStr(t, "scaden") = 0
        Case 5
            FxIsField = InStr(t, "scaden") > 0 Or InStr(t, "termen") > 0
        Case 6
            FxIsField = (InStr(t, "plata") > 0 Or GiTok(t, "total") Or InStr(t, "suma") > 0 Or InStr(t, "valoare") > 0 Or GiTok(t, "lei")) _
                        And InStr(t, "fara tva") = 0 And InStr(t, "scaden") = 0 And InStr(t, "data") = 0 And tt <> "tva"
        Case 7
            FxIsField = InStr(t, "categorie") > 0 Or InStr(t, "cheltuiala") > 0
        Case 8
            FxIsField = InStr(t, "observ") > 0 Or InStr(t, "descriere") > 0 Or InStr(t, "detalii") > 0 Or InStr(t, "explicat") > 0 Or InStr(t, "produs") > 0
    End Select
End Function

' ------------------------------------------------------------
'  Panou
' ------------------------------------------------------------

Public Sub FxOpen()
    Dim aid As Long, old As Boolean, cl As Variant, i As Long
    aid = SelAsId()
    If aid = 0 Then
        IpMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    GiUse "Fx", FX_NF, aid
    old = busy
    busy = True
    Ctl("cboFxCat").Clear
    Ctl("cboFxCat").AddItem "(categoria implicita a furnizorului)"
    cl = CatList()
    For i = 0 To UBound(cl)
        Ctl("cboFxCat").AddItem cl(i)
    Next i
    Ctl("cboFxCat").ListIndex = 0
    If Gt("txtFxZile") = "" Then SetT "txtFxZile", "30"
    busy = old
    Ctl("lblFxTitle").Caption = "Import facturi furnizori - " & CellS(WsA(), AsRowOf(aid), 2)
    If Not GiHas() Then GiMsg "Alege fisierul Excel / CSV sau unul ori mai multe fisiere XML e-Factura (din SPV).", True
    GiStep False
    PageVis ncIp, False
    Ctl("frFx").Visible = True
    Ctl("frFx").ZOrder 0
End Sub

Public Sub Do_btnFxClose_Click()
    Ctl("frFx").Visible = False
    PageVis ncIp, True
    GiRepaint
End Sub

Public Sub Do_btnFxBack_Click()
    GiUse "Fx", FX_NF, SelAsId()
    GiStep False
End Sub

Public Sub Do_btnFxFile_Click()
    Dim f As Variant, i As Long, allX As Boolean
    GiUse "Fx", FX_NF, SelAsId()
    f = OpenFileRo("Facturi Excel / CSV / XML e-Factura (*.xlsx;*.xlsm;*.xls;*.csv;*.xml),*.xlsx;*.xlsm;*.xls;*.csv;*.xml", _
                                    "Alege fisierul cu facturi (la XML poti alege mai multe)", True)
    If Not IsArray(f) Then Exit Sub
    allX = True
    For i = LBound(f) To UBound(f)
        If LCase$(Right$(CStr(f(i)), 4)) <> ".xml" Then allX = False
    Next i
    If allX Then
        FxXmlLoad f
    Else
        GiOpenFile CStr(f(LBound(f)))
    End If
End Sub

Public Sub Do_cboFxSh_Change()
    If busy Then Exit Sub
    GiUse "Fx", FX_NF, SelAsId()
    GiShChange
End Sub

Public Sub Do_btnFxRd_Click()
    GiUse "Fx", FX_NF, SelAsId()
    GiReread
End Sub

' ------------------------------------------------------------
'  Facturi XML e-Factura (UBL): un rand pe fisier
' ------------------------------------------------------------

' fisiere XML descarcate din SPV (modAnaf)
Public Sub FxLoadXmlFiles(ByVal f As Variant, ByVal lbl As String)
    FxXmlLoad f, lbl
End Sub

Private Sub FxXmlLoad(ByVal f As Variant, Optional ByVal lbl As String = "")
    Dim v() As Variant, n As Long, i As Long, k As Long, bad As String, nb As Long, row(1 To 8) As Variant, e As String
    ReDim v(1 To UBound(f) - LBound(f) + 2, 1 To 8)
    For k = 1 To 8
        v(1, k) = FxFieldName(k)
    Next k
    n = 1
    For i = LBound(f) To UBound(f)
        e = FxXmlRow(CStr(f(i)), row)
        If e = "" Then
            n = n + 1
            For k = 1 To 8
                v(n, k) = row(k)
            Next k
        Else
            nb = nb + 1
            If Len(bad) < 300 Then bad = bad & IIf(bad = "", "", "; ") & Mid$(CStr(f(i)), InStrRev(CStr(f(i)), "\") + 1) & " (" & e & ")"
        End If
    Next i
    If n = 1 Then
        GiMsg "Niciun fisier ales nu este factura e-Factura: " & bad, False
        Exit Sub
    End If
    If lbl = "" Then lbl = CStr(n - 1) & " facturi XML"
    GiSetTable v, n, 8, lbl & IIf(nb > 0, " (" & CStr(nb) & " fisiere sarite: " & bad & ")", "")
    GiMsg CStr(n - 1) & " facturi citite din XML. Apasa Previzualizeaza." & IIf(nb > 0, " Fisiere sarite: " & CStr(nb) & ".", ""), True
End Sub

' citeste o factura UBL (Invoice sau CreditNote); intoarce "" sau motivul pentru care fisierul e sarit
Private Function FxXmlRow(ByVal path As String, ByRef row() As Variant) As String
    Dim d As Object, rt As String, sp As String, x As String, s As String, nl As Object, i As Long
    On Error GoTo eh
    Set d = CreateObject("MSXML2.DOMDocument.6.0")
    d.async = False
    d.validateOnParse = False
    d.resolveExternals = False
    If Not d.Load(path) Then
        FxXmlRow = "nu se poate citi"
        Exit Function
    End If
    d.setProperty "SelectionLanguage", "XPath"
    rt = d.documentElement.baseName
    If rt <> "Invoice" And rt <> "CreditNote" Then
        FxXmlRow = "nu este factura"
        Exit Function
    End If
    sp = "//*[local-name()='AccountingSupplierParty']"
    row(1) = FxNode(d, sp & "//*[local-name()='PartyLegalEntity']/*[local-name()='RegistrationName']")
    If row(1) = "" Then row(1) = FxNode(d, sp & "//*[local-name()='PartyName']/*[local-name()='Name']")
    x = FxNode(d, sp & "//*[local-name()='PartyTaxScheme']/*[local-name()='CompanyID']")
    If x = "" Then x = FxNode(d, sp & "//*[local-name()='PartyLegalEntity']/*[local-name()='CompanyID']")
    row(2) = x
    row(3) = FxNode(d, "/*/*[local-name()='ID']")
    row(4) = FxNode(d, "/*/*[local-name()='IssueDate']")
    x = FxNode(d, "/*/*[local-name()='DueDate']")
    If x = "" Then x = FxNode(d, "//*[local-name()='PaymentMeans']/*[local-name()='PaymentDueDate']")
    row(5) = x
    x = FxNode(d, "//*[local-name()='LegalMonetaryTotal']/*[local-name()='PayableAmount']")
    If x = "" Then x = FxNode(d, "//*[local-name()='LegalMonetaryTotal']/*[local-name()='TaxInclusiveAmount']")
    If x = "" Then
        FxXmlRow = "fara total de plata"
        Exit Function
    End If
    row(6) = Val(x) * IIf(rt = "CreditNote", -1, 1)
    row(7) = ""
    Set nl = d.SelectNodes("//*[local-name()='InvoiceLine' or local-name()='CreditNoteLine']/*[local-name()='Item']/*[local-name()='Name']")
    For i = 0 To nl.Length - 1
        If Len(s) < 120 Then s = s & IIf(s = "", "", "; ") & Trim$(nl.Item(i).Text)
    Next i
    If s = "" Then s = FxNode(d, "/*/*[local-name()='Note']")
    If Len(s) > 120 Then s = Left$(s, 117) & "..."
    row(8) = IIf(rt = "CreditNote", "Nota de credit. ", "") & s
    Exit Function
eh:
    FxXmlRow = "eroare: " & Err.Description
End Function

Private Function FxNode(ByVal d As Object, ByVal xp As String) As String
    Dim n As Object
    Set n = d.SelectSingleNode(xp)
    If Not n Is Nothing Then FxNode = Trim$(n.Text)
End Function

' ------------------------------------------------------------
'  Analiza (comuna pentru previzualizare si import)
' ------------------------------------------------------------

Private Function FxFzByCui(ByRef zv As Variant, ByVal nz As Long, ByVal cui As String) As Long
    Dim r As Long
    If cui = "" Then Exit Function
    For r = 2 To nz
        If CuiClean(VS(zv, r, 3)) = cui Then
            FxFzByCui = CLng(VD(zv, r, 1))
            Exit Function
        End If
    Next r
End Function

Private Function FxFzName(ByRef zv As Variant, ByVal nz As Long, ByVal fid As Long, ByRef defCat As String) As String
    Dim r As Long
    For r = 2 To nz
        If CLng(VD(zv, r, 1)) = fid Then
            FxFzName = VS(zv, r, 2)
            defCat = VS(zv, r, 8)
            Exit Function
        End If
    Next r
End Function

Private Function FxAnalyze(ByVal aid As Long) As Boolean
    Dim r As Long, n As Long, e As String, s As String, x As Double, st As Long, zile As Long, catDef As String
    Dim zv As Variant, nz As Long, fv As Variant, nf As Long, i As Long, dc As String, cl As Variant, j As Long, seen As String, ky As String
    GiReadMap
    If GiMapC(1) = 0 And GiMapC(2) = 0 Then
        GiMsg "Alege coloana cu furnizorul (denumire sau CUI).", False
        Exit Function
    End If
    If GiMapC(3) = 0 Or GiMapC(4) = 0 Or GiMapC(6) = 0 Then
        GiMsg "Alege coloanele cu numarul facturii, data facturii si suma de plata.", False
        Exit Function
    End If
    zile = 30
    If IsInt(Gt("txtFxZile")) Then zile = CLng(Gt("txtFxZile"))
    catDef = Ctl("cboFxCat").Text
    cl = CatList()
    nz = LoadBlk(DbWb.Worksheets(SH_FZ), zv, 9)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 11)
    ReDim fxRow(1 To GiNR()): ReDim fxOk(1 To GiNR()): ReDim fxSt(1 To GiNR()): ReDim fxFid(1 To GiNR()): ReDim fxFzN(1 To GiNR())
    ReDim fxCui(1 To GiNR()): ReDim fxNew(1 To GiNR()): ReDim fxNr(1 To GiNR()): ReDim fxDt(1 To GiNR()): ReDim fxDue(1 To GiNR())
    ReDim fxSum(1 To GiNR()): ReDim fxCat(1 To GiNR()): ReDim fxObs(1 To GiNR())
    seen = "|"
    For r = GiHr() + 1 To GiNR()
        If GiF(r, 1) = "" And GiF(r, 2) = "" And GiF(r, 3) = "" Then GoTo nxt
        If Left$(Norm(GiF(r, 1)), 5) = "total" Or Left$(Norm(GiF(r, 3)), 5) = "total" Then GoTo nxt
        n = n + 1
        fxRow(n) = r
        e = ""
        ' furnizorul
        fxCui(n) = CuiClean(GiF(r, 2))
        fxFid(n) = FxFzByCui(zv, nz, fxCui(n))
        If fxFid(n) = 0 And GiF(r, 1) <> "" Then fxFid(n) = FzIdOf(GiF(r, 1), False)
        dc = ""
        If fxFid(n) > 0 Then
            fxFzN(n) = FxFzName(zv, nz, fxFid(n), dc)
        ElseIf GiF(r, 1) <> "" Then
            fxFzN(n) = GiF(r, 1)
            fxNew(n) = True
        Else
            e = FxAdd(e, "furnizor lipsa (CUI " & fxCui(n) & " necunoscut, fara denumire)")
        End If
        ' numarul, data, scadenta
        fxNr(n) = GiF(r, 3)
        If fxNr(n) = "" Then e = FxAdd(e, "numar lipsa")
        s = GiF(r, 4)
        If Not GiParseDt(s, fxDt(n)) Then
            e = FxAdd(e, IIf(s = "", "data lipsa", "data neinteleasa: " & s))
        Else
            If fxDt(n) > Date Then e = FxAdd(e, "data in viitor")
            If PerLockMsg(aid, fxDt(n)) <> "" Then e = FxAdd(e, "perioada blocata")
        End If
        s = GiF(r, 5)
        If s <> "" Then
            If Not GiParseDt(s, fxDue(n)) Then e = FxAdd(e, "scadenta neinteleasa: " & s)
        ElseIf fxDt(n) > 0 Then
            fxDue(n) = fxDt(n) + zile
        End If
        ' suma
        st = GiNum(r, GiMapC(6), x)
        If st <> 1 Then
            e = FxAdd(e, IIf(st = 0, "suma lipsa", "suma nu este numar"))
        ElseIf Abs(x) < 0.005 Then
            e = FxAdd(e, "suma zero")
        End If
        fxSum(n) = Round(x, 2)
        ' categoria
        s = GiF(r, 7)
        fxCat(n) = ""
        If s <> "" Then
            For j = 0 To UBound(cl)
                If Norm(CStr(cl(j))) = Norm(s) Then fxCat(n) = CStr(cl(j))
            Next j
            If fxCat(n) = "" Then e = FxAdd(e, "categorie necunoscuta: " & s)
        ElseIf Ctl("cboFxCat").ListIndex > 0 Then
            fxCat(n) = catDef
        Else
            fxCat(n) = CatTxt(dc)
        End If
        If fxCat(n) <> "" Then
            If FondOfMode(EffMode(aid, fxCat(n), "")) <> "" Then e = FxAdd(e, "categorie platita din fond - introdu factura manual")
        End If
        fxObs(n) = GiF(r, 8)
        ' dubluri: acelasi furnizor, numar si data
        If fxNr(n) <> "" And fxDt(n) > 0 Then
            ky = IIf(fxFid(n) > 0, "F" & fxFid(n), "N" & Norm(fxFzN(n))) & "#" & Norm(fxNr(n)) & "#" & Format$(fxDt(n), "yyyymmdd")
            If InStr(seen, "|" & ky & "|") > 0 Then e = FxAdd(e, "factura repetata in fisier")
            seen = seen & ky & "|"
            If fxFid(n) > 0 Then
                For i = 2 To nf
                    If VS(fv, i, 2) = CStr(aid) And VS(fv, i, 4) = CStr(fxFid(n)) And Norm(VS(fv, i, 5)) = Norm(fxNr(n)) Then
                        If IsDate(fv(i, 6)) Then
                            If CDate(fv(i, 6)) = fxDt(n) Then
                                e = FxAdd(e, "factura exista deja")
                                Exit For
                            End If
                        End If
                    End If
                Next i
            End If
        End If
        fxSt(n) = e
        fxOk(n) = (e = "")
nxt:
    Next r
    fxN = n
    If n = 0 Then
        GiMsg "Nu am gasit randuri cu facturi sub titluri. Verifica randul cu titluri si coloanele.", False
        Exit Function
    End If
    FxAnalyze = True
End Function

Private Function FxAdd(ByVal e As String, ByVal t As String) As String
    If e = "" Then FxAdd = t Else FxAdd = e & "; " & t
End Function

Public Sub Do_btnFxPrev_Click()
    Dim aid As Long, i As Long, a() As Variant, nOk As Long, nBad As Long, nNew As Long, sm As Double
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    GiUse "Fx", FX_NF, aid
    If Not GiHas() Then
        GiMsg "Alege mai intai fisierul.", False
        Exit Sub
    End If
    If Not FxAnalyze(aid) Then Exit Sub
    GiSaveMap
    ReDim a(0 To fxN - 1, 0 To 8)
    For i = 1 To fxN
        a(i - 1, 0) = fxRow(i)
        a(i - 1, 1) = fxFzN(i) & IIf(fxNew(i), " (NOU)", "")
        a(i - 1, 2) = fxNr(i)
        a(i - 1, 3) = IIf(fxDt(i) > 0, Format$(fxDt(i), "dd.mm.yyyy"), "")
        a(i - 1, 4) = IIf(fxDue(i) > 0, Format$(fxDue(i), "dd.mm.yyyy"), "")
        a(i - 1, 5) = Format$(fxSum(i), "0.00")
        a(i - 1, 6) = IIf(fxCat(i) = "", "(fara categorie)", fxCat(i))
        a(i - 1, 7) = fxObs(i)
        If fxOk(i) Then
            a(i - 1, 8) = "se importa"
            nOk = nOk + 1
            sm = sm + fxSum(i)
            If fxNew(i) Then nNew = nNew + 1
        Else
            a(i - 1, 8) = fxSt(i)
            nBad = nBad + 1
        End If
    Next i
    Ctl("lstFx").Clear
    Ctl("lstFx").List = a
    Ctl("lblFxSum").Caption = CStr(fxN) & " randuri: " & CStr(nOk) & " facturi de importat (" & Format$(sm, "#,##0.00") & " lei)" & _
        IIf(nBad > 0, ", " & CStr(nBad) & " cu probleme (nu se importa; vezi coloana Stare)", "") & "."
    Ctl("lblFxSum").ForeColor = IIf(nBad > 0, RGB(160, 0, 0), RGB(0, 120, 0))
    Ctl("lblFxNote").Caption = "Luna cheltuielilor este luna datei facturii. Furnizorii marcati NOU se adauga in Registru furnizor (cu CUI-ul din fisier)." & _
        " Modul de repartizare se alege in Avizier > Facturi in curs de distribuire > Mod repartizare."
    Ctl("btnFxGo").Enabled = (nOk > 0)
    GiStep True
End Sub

Public Sub Do_btnFxGo_Click()
    Dim aid As Long, i As Long, j As Long, n As Long, nBad As Long, nNew As Long, sm As Double, fid As Long, bad As String, done As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    GiUse "Fx", FX_NF, aid
    If Not GiHas() Then Exit Sub
    If Not FxAnalyze(aid) Then
        GiStep False
        Exit Sub
    End If
    For i = 1 To fxN
        If fxOk(i) Then
            n = n + 1
            sm = sm + fxSum(i)
        Else
            nBad = nBad + 1
        End If
    Next i
    If n = 0 Then Exit Sub
    If MsgRo("Import " & CStr(n) & " facturi (" & Format$(sm, "#,##0.00") & " lei) in " & CellS(WsA(), AsRowOf(aid), 2) & "?" & _
              IIf(nBad > 0, vbCrLf & CStr(nBad) & " randuri cu probleme nu se importa.", ""), vbQuestion + vbYesNo, "Import facturi") <> vbYes Then Exit Sub
    FastOn
    On Error GoTo eh
    For i = 1 To fxN
        If fxOk(i) Then
            fid = fxFid(i)
            If fid = 0 Then
                fid = FzIdOf(fxFzN(i), True)
                FzFillNew fid, fxCui(i), fxCat(i)
                nNew = nNew + 1
                ' urmatoarele facturi ale aceluiasi furnizor nou il gasesc deja in registru
                For j = i + 1 To fxN
                    If fxNew(j) And Norm(fxFzN(j)) = Norm(fxFzN(i)) Then fxFid(j) = fid
                Next j
            End If
            FaSaveRow 0, aid, DateSerial(Year(fxDt(i)), Month(fxDt(i)), 1), fid, fxNr(i), fxDt(i), fxDue(i), fxCat(i), fxSum(i), fxObs(i)
            done = done + 1
        End If
    Next i
    FastOff
    GoTo fin
eh:
    bad = Err.Description
    FastReset
fin:
    AutoReg
    Ctl("frFx").Visible = False
    PageVis ncIp, True
    GiRepaint
    If bad <> "" Then
        IpMsg "Importul s-a oprit dupa " & CStr(done) & " facturi (eroare: " & bad & ").", False
    Else
        IpMsg "Import facturi: " & CStr(done) & " facturi (" & Format$(sm, "#,##0.00") & " lei)" & IIf(nNew > 0, "; " & CStr(nNew) & " furnizori noi adaugati in Registru furnizor", "") & _
              IIf(nBad > 0, "; " & CStr(nBad) & " randuri cu probleme nu s-au importat", "") & ". Le vezi in Contabilitate > Facturi / Bon fiscal.", True
    End If
End Sub
