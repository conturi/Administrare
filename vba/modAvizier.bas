Attribute VB_Name = "modAvizier"
Option Explicit
Option Private Module

' ============================================================
'  Avizier, citiri, email, majorari fonduri
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

Public Function HasLedger(ByVal aid As Long) As Boolean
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

Public Sub SoldVis()
    Dim aid As Long, vis As Boolean, k As Variant
    aid = SelAsId()
    vis = True
    If aid <> 0 Then vis = Not HasLedger(aid)
    ' soldurile de inceput (subtabul Preluare solduri) se blocheaza dupa generarea primei luni
    For Each k In Array("txtRest", "txtPenR", "txtFr", "txtFrep", "txtAlt", "txtAltD", "txtLunaC", "txtFrR", "txtFrepR", "btnSoSalv", "cboSoLuna")
        Ctl(CStr(k)).Enabled = vis
    Next k
    Ctl("lbSoldNo").Visible = Not vis
End Sub

Public Sub LpSync()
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
    Do_btnGen_Click
    lpBusy = False
    If Ctl("lblLpMsg").Caption <> "" And Ctl("lblLpMsg").ForeColor = RGB(160, 0, 0) Then
        Msg Ctl("lblLpMsg").Caption
        Ctl("lblMsg").ForeColor = RGB(160, 0, 0)
    End If
End Sub

Public Function McInit(ByVal aid As Long, ByVal key As String, ByRef v As Double) As Boolean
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

Public Sub CtInit()
    Dim aid As Long
    aid = SelAsId()
    PFillLuni "cboCtLuna"
    If Trim$(Ctl("cboFaLuna").Text) <> "" Then SelCombo "cboCtLuna", Ctl("cboFaLuna").Text, True
    If aid = 0 Then
        Ctl("lblCtAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia in tabul 1. Asociatie)."
    Else
        Ctl("lblCtAs").Caption = "Asociatia: " & CellS(WsA(), AsRowOf(aid), 2)
    End If
    Ctl("lblCtMsg").Caption = ""
    CiHide
    CtgFill
End Sub


' luna aleasa in sub-tabul Citire index lunar o folosesc functiile existente (cboFaLuna)
' luna cheltuielilor se alege doar in Facturi in curs de distribuire (cboFaLuna);
' in Liste si documente, Citire index si Trimitere email apare doar ca informare
Public Sub AvLunaSync()
    Dim t As String, nm As Variant, old As Boolean
    t = Trim$(Ctl("cboFaLuna").Text)
    old = busy
    busy = True
    For Each nm In Array("cboAvLuna", "cboCtLuna", "cboMlLuna")
        If t <> "" Then
            If Ctl(nm).ListCount = 0 Then PFillLuni CStr(nm)
            SelCombo CStr(nm), t, True
        End If
    Next nm
    busy = old
    For Each nm In Array("lblAvLunaI", "lblCtLunaI", "lblMlLunaI")
        If t = "" Then
            Ctl(nm).Caption = " nealeasa"
        Else
            Ctl(nm).Caption = " " & t
        End If
    Next nm
End Sub

Public Sub CtLunaSync()
    Dim old As Boolean
    If avSub <> 4 Then Exit Sub
    If Trim$(Ctl("cboCtLuna").Text) = "" Then Exit Sub
    old = busy
    busy = True
    SelCombo "cboFaLuna", Ctl("cboCtLuna").Text, True
    busy = old
End Sub

Public Sub AvDocFill()
    Dim l As Object, i As Long, t As Variant, z As String
    Set l = Ctl("lstAvD")
    If l.ListCount > 0 Then Exit Sub
    z = "afisare in " & CStr(TermAfis(SelAsId())) & " zile de la ultima factura"
    t = Array("Lista de plata cu nume|art. 66 alin. 1 lit. m, art. 20 alin. 2|" & z, _
              "Lista de plata pentru avizier, fara nume (GDPR)|art. 66 alin. 1 lit. m|" & z, _
              "Centralizatorul facturilor si modul de repartizare|art. 66 alin. 1 lit. m|se afiseaza odata cu lista", _
              "Lista de venituri si cheltuieli a lunii|art. 66 alin. 1 lit. o|afisata lunar la avizier", _
              "Situatia soldurilor activ / pasiv (cod 14-6-30/d)|art. 66 alin. 1 lit. n|lunar; depusa semestrial", _
              "Buget anual si executie|art. 61 lit. c|verificata lunar de cenzor", _
              "Raport semestrial venituri / cheltuieli|art. 70 alin. 2|semestrial (iunie, decembrie)", _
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

Public Sub AvMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblAvMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblAvMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblAvMsg").Caption = t
End Sub

Public Function AvWarn(ByVal aid As Long) As String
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

Public Function AvReason(ByVal warn As String, ByVal cat As String) As String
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

Public Sub RefreshAv()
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
        Ctl("lblAvStat").Caption = "Selecteaza mai intai o asociatie (alege asociatia in tabul 1. Asociatie)."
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
        Ctl("lblAvStat").Caption = "Luna invalida (alege din lista, de exemplu Noiembrie 2026)."
        busy = old
        Exit Sub
    End If
    nf = FaSplitLoad(fv)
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
                            rs = "NEREPARTIZATA - Facturi in curs de distribuire > Intocmeste Lista de Plata"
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
        Ctl("lblAvStat").Caption = "Nu exista facturi pe luna " & LunaTxt(d) & ". Introdu-le in Contabilitate > Facturi / Bon fiscal."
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

Public Sub Do_cboAvLuna_Change()
    If busy Then Exit Sub
    RefreshAv
    AvMsg "", True
End Sub

Public Function AvSync(ByRef d As Date) As Boolean
    If SelAsId() = 0 Then
        AvMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Function
    End If
    If Not ParseMon(Ctl("cboAvLuna").Text, d) Then
        AvMsg "Alege luna cheltuielilor in Avizier > Facturi in curs de distribuire.", False
        Exit Function
    End If
    SelCombo "cboFaLuna", LunaTxt(d), True
    AvSync = True
End Function

Public Sub AvOut(ByVal ws As Worksheet)
    BankFooter ws
    On Error Resume Next
    PrintBW ws
    ws.PrintOut Copies:=1
    If Err.Number <> 0 Then
        AvMsg "Tiparirea foii " & ws.Name & " a esuat (" & Err.Description & "). Foaia ramane in registru, tipareste-o din Excel.", False
        Err.Clear
    End If
End Sub

Public Sub BankFooter(ByVal ws As Worksheet)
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

Public Function TermAfis(ByVal aid As Long) As Long
    TermAfis = CLng(Val(SetFrom(SetAll(aid), "term_afis", "5")))
    If TermAfis < 1 Then TermAfis = 5
End Function

Public Function TermContest(ByVal aid As Long) As Long
    TermContest = CLng(Val(SetFrom(SetAll(aid), "term_contest", "10")))
    If TermContest < 1 Then TermContest = 10
End Function

Public Function InColl(ByVal c As Collection, ByVal k As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = c(k)
    InColl = (Err.Number = 0)
    Err.Clear
End Function

Public Function MakeVenCh(ByVal aid As Long, ByVal d As Date) As Worksheet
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
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
    wt.Cells(rw + 3, 1).Value = TextC("MakeVenCh_001")
    wt.Cells(rw + 3, 1).Font.Italic = True
    wt.Columns(1).ColumnWidth = 62
    wt.Columns(2).ColumnWidth = 18
    SignBlock wt, rw + 5, aid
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
Public Function MakeVenChPer(ByVal aid As Long, ByVal d1 As Date) As Worksheet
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
        AvMsg "Luna din campul 'pana in luna' nu este valida (scrie de exemplu Noiembrie 2026).", False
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
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
        wt.Cells(rw + 4, 1).Value = TextC("MakeVenChPer_001")
        wt.Cells(rw + 4, 2).Value = Round(sRest, 2)
        wt.Cells(rw + 5, 1).Value = "De incasat de la proprietari - penalizari calculate pana la " & Format$(dA, "dd.mm.yyyy") & IIf(dA < dE, " (data de azi; scadentele ulterioare nu sunt inca depasite)", "")
        wt.Cells(rw + 5, 2).Value = Round(sPen, 2)
        wt.Cells(rw + 6, 1).Value = "Sold fond de rulment al apartamentelor (informativ)"
        wt.Cells(rw + 6, 2).Value = Round(sFond, 2)
        wt.Range(wt.Cells(r0 + 1, 2), wt.Cells(rw + 6, 2)).NumberFormat = "#,##0.00"
        wt.Range(wt.Cells(r0, 1), wt.Cells(rw + 6, 2)).Borders.LineStyle = 1
        rw = rw + 7
        wt.Cells(rw, 1).Value = TextC("MakeVenChPer_002")
        wt.Cells(rw, 1).Font.Italic = True
    End If
    rw = rw + 1
    wt.Cells(rw + 1, 1).Value = TextC("MakeVenChPer_003")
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

Public Sub MlMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblMlMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblMlMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblMlMsg").Caption = t
End Sub

Public Function MlTipName(ByVal tip As Long) As String
    Select Case tip
        Case 0: MlTipName = "Notificare restanta"
        Case 1: MlTipName = "Lista de plata"
        Case Else: MlTipName = "Lista de plata + calcul facturi"
    End Select
End Function

Public Sub MlInit()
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
        Ctl("lblMlAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia in tabul 1. Asociatie)."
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

Public Function MlSaveSet(ByVal quiet As Boolean) As Boolean
    Dim aid As Long, pl As String, ps As String, tm As String, pt As String
    aid = SelAsId()
    If aid = 0 Then
        MlMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Function
    End If
    pl = Trim$(Gt("txtMlPL"))
    ps = NumNorm(Gt("txtMlPS"))
    tm = Trim$(Gt("txtMlTm"))
    pt = Trim$(Gt("txtMlPort"))
    If Not IsInt(pl) Then
        MlMsg "Luni minim de restanta: scrie un numar intreg (0 = oricate).", False
        Exit Function
    End If
    If ps <> "" And Not IsNum(ps) Then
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

Public Sub Do_btnMlSave_Click()
    MlSaveSet False
End Sub

Public Function MlEmailOk(ByVal e As String) As Boolean
    Dim p As Long
    e = Trim$(e)
    p = InStr(e, "@")
    If p < 2 Then Exit Function
    If InStr(p, e, ".") < p + 2 Then Exit Function
    If InStr(e, " ") > 0 Then Exit Function
    MlEmailOk = True
End Function

Public Sub MlLogEnsure()
    EnsureSheet SH_ML, Array("Data si ora", "Id asoc.", "Cheie apartament", "Apartament", "Email", "Tip", "Luna", "Subiect", "Suma (lei)", "Stare"), _
        Array(17, 8, 16, 26, 30, 28, 10, 50, 12, 50)
End Sub

Public Sub MlLogPut(ByVal aid As Long, ByVal key As String, ByVal apTxt As String, ByVal em As String, ByVal tip As Long, ByVal lk As String, ByVal subj As String, ByVal sm As Double, ByVal st As String)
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

Public Function MlSentOn(ByVal aid As Long, ByVal key As String, ByVal tip As Long, ByVal lk As String) As String
    Dim v As Variant, n As Long, r As Long
    n = LoadBlk(DbWb.Worksheets(SH_ML), v, 10)
    For r = n To 2 Step -1
        If VS(v, r, 2) = CStr(aid) And VS(v, r, 3) = key And VS(v, r, 6) = MlTipName(tip) And VS(v, r, 7) = lk And VS(v, r, 10) = "Trimis" Then
            MlSentOn = Left$(VS(v, r, 1), 10)
            Exit Function
        End If
    Next r
End Function

Public Function MlLunaKey() As String
    If mlTip = 0 Then
        MlLunaKey = Format$(Date, "mm.yyyy")
    Else
        MlLunaKey = Format$(mlD, "mm.yyyy")
    End If
End Function

Public Sub Do_btnMlList_Click()
    Dim aid As Long, tip As Long, d As Date, pv As Variant, rws() As Long, m As Long, i As Long, k As Long, r As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double, ovd() As Double
    Dim oT() As String, oD() As Date, oA() As Double, oP() As Double, oFnd() As Double, oPnz() As Double
    Dim nR As Long, luni As Long, sm As Double, pL As Long, pS As Double, lst As Object, em As String, ob As String, sent As String
    Dim wl As Worksheet, cP As Long, j As Long, lk As String, nOk As Long, nNo As Long, nSk As Long, ok As Boolean
    aid = SelAsId()
    If aid = 0 Then
        MlMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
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
    pS = ToD(Gt("txtMlPS"))
    FastOn
    On Error GoTo eh
    MlLogEnsure
    mlTip = tip
    If tip = 0 Then
        CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
        ovd = gRestOvd
    Else
        If Not ParseMon(Ctl("cboMlLuna").Text, d) Then
            FastOff
            MlMsg "Alege luna cheltuielilor in Avizier > Facturi in curs de distribuire.", False
            Exit Sub
        End If
        If Not SheetExists("CH_" & aid) Then
            FastOff
            MlMsg "Nu exista lista de plata. Repartizeaza mai intai luna (Facturi in curs de distribuire).", False
            Exit Sub
        End If
        Set wl = DbWb.Worksheets("CH_" & aid)
        If Left$(CStr(wl.Cells(2, 1).Value) & "          ", Len("Luna: " & MonthNameRo(Month(d)) & " " & Year(d))) <> "Luna: " & MonthNameRo(Month(d)) & " " & Year(d) Then
            FastOff
            MlMsg "Lista de plata existenta este pentru alta luna (" & CStr(wl.Cells(2, 1).Value) & "). Intocmeste lista de plata pe " & LunaTxt(d) & " din Facturi in curs de distribuire.", False
            Exit Sub
        End If
        cP = 0
        For j = 8 To wl.Cells(5, wl.Columns.Count).End(-4159).Column
            If CStr(wl.Cells(5, j).Value) = "TOTAL DE PLATA" Then cP = j
        Next j
        If cP = 0 Then
            FastOff
            MlMsg "Nu gasesc coloana TOTAL DE PLATA in lista. Intocmeste din nou lista de plata.", False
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
            sm = Round(ovd(i) + pen(i), 2)
            If sm <= 0.005 Then GoTo nxt
            nR = RestLines(aid, AptKey(pv, r), pv, r, Date, oT, oD, oA, oP, oFnd, oPnz)
            luni = 0
            For k = 1 To nR
                If oA(k) - oP(k) > 0.005 And oD(k) < Date Then luni = luni + 1
            Next k
            If luni < pL Or sm < pS Then
                nSk = nSk + 1
                GoTo nxt
            End If
            ob = luni & IIf(luni = 1, " luna restanta", " luni restante")
        Else
            ' garajele legate de un apartament nu au rand in lista (suma lor e pe randul apartamentului)
            k = ChRowOf(wl, VS(pv, r, 3), VS(pv, r, 4), VS(pv, r, 5))
            If k = 0 Then GoTo nxt
            If IsNumeric(wl.Cells(k, cP).Value) Then sm = CDbl(wl.Cells(k, cP).Value) Else sm = 0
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
        lst.AddItem VS(pv, r, 3) & " / scara " & VS(pv, r, 4) & " / apartament " & VS(pv, r, 5)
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

' randul unei proprietati in lista de plata CH_ (bloc, scara, apartament in coloanele 2-4); 0 daca nu are rand
Public Function ChRowOf(ByVal wl As Worksheet, ByVal bl As String, ByVal sc As String, ByVal ap As String) As Long
    Dim r As Long
    r = 6
    Do While CStr(wl.Cells(r, 1).Value) <> "" And CStr(wl.Cells(r, 5).Value) <> "TOTAL"
        If Norm(CStr(wl.Cells(r, 2).Value)) = Norm(bl) And Norm(CStr(wl.Cells(r, 3).Value)) = Norm(sc) And Norm(CStr(wl.Cells(r, 4).Value)) = Norm(ap) Then
            ChRowOf = r
            Exit Function
        End If
        r = r + 1
        If r > 5000 Then Exit Function
    Loop
End Function

Public Function MlFm(ByVal x As Double) As String
    MlFm = Format$(x, "0.00")
End Function

Public Function MlSafe(ByVal t As String) As String
    Dim i As Long, c As String, o As String
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        If c Like "[A-Za-z0-9]" Then o = o & c Else o = o & "_"
    Next i
    MlSafe = o
End Function

'  Liniile (cheltuiala, suma) ale unui apartament din lista de plata CH_
Public Function MlRows(ByVal aid As Long, ByVal ai As Long, ByRef hd() As String, ByRef vl() As Double) As Long
    Dim wl As Worksheet, lastC As Long, j As Long, h As String, x As Double, n As Long, lei As Boolean, rr As Long
    Set wl = DbWb.Worksheets("CH_" & aid)
    rr = ChRowOf(wl, VS(mlPv, mlRws(ai - 1), 3), VS(mlPv, mlRws(ai - 1), 4), VS(mlPv, mlRws(ai - 1), 5))
    lastC = wl.Cells(5, wl.Columns.Count).End(-4159).Column
    ReDim hd(1 To lastC)
    ReDim vl(1 To lastC)
    For j = 8 To lastC
        h = CStr(wl.Cells(5, j).Value)
        lei = (Right$(h, 6) = " (lei)" And InStr(h, "informativ") = 0)
        If h = "Total cheltuieli luna" Or h = "Restanta" Or h = "Penalizari" Or h = "TOTAL DE PLATA" Then lei = True
        If lei Then
            x = 0
            If rr > 0 Then
                If IsNumeric(wl.Cells(rr, j).Value) Then x = CDbl(wl.Cells(rr, j).Value)
            End If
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

Public Function MlExport(ByVal ws As Worksheet, ByVal path As String) As String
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

Public Function MlSmtp(ByVal srv As String, ByVal port As Long, ByVal usr As String, ByVal pw As String, ByVal ssl As Boolean, _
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
Public Function MlSendOne(ByVal aid As Long, ByVal n As Long, ByVal toAddr As String, ByVal isTest As Boolean, ByRef subj As String) As String
    Dim ai As Long, r As Long, ar As Long, sc As Collection, asoc As String, apt As String, nm As String, iban As String, orar As String, adm As String
    Dim body As String, files() As String, nF As Long, wt As Worksheet, tmpD As String, pdf As String, e As String
    Dim hd() As String, vl() As Double, nRw As Long, k As Long, rw As Long, term As Date, zs As Long, tm As Long, tot As Double
    Dim srv As String, usr As String, fromA As String, fromN As String, ssl As Boolean, port As Long, d As Date
    ai = mlI(n)
    r = mlRws(ai - 1)
    ar = AsRowOf(aid)
    Set sc = SetAll(aid)
    asoc = CellS(WsA(), ar, 2)
    apt = "bloc " & VS(mlPv, r, 3) & ", scara " & VS(mlPv, r, 4) & ", apartamentul " & VS(mlPv, r, 5)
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
        subj = "Notificare restanta intretinere - " & asoc & " - apartamentul " & VS(mlPv, r, 5)
        body = "Stimate proprietar " & nm & "," & vbCrLf & vbCrLf & _
               "Va informam ca, la data de " & Format$(Date, "dd.mm.yyyy") & ", apartamentul dumneavoastra (" & apt & ") figureaza in evidenta " & asoc & _
               " cu o restanta de " & MlFm(mlRest(ai)) & " lei la cheltuielile de intretinere, la care se adauga penalizari de " & MlFm(mlPen(ai)) & _
               " lei, in total " & MlFm(tot) & " lei." & _
               IIf(mlCur(ai) > 0.005, vbCrLf & vbCrLf & "Pe langa aceasta, lista de plata curenta, inca in termen, este de " & MlFm(mlCur(ai)) & " lei; totalul datorat este " & MlFm(tot + mlCur(ai)) & " lei.", "") & vbCrLf & vbCrLf & _
               "Va rugam sa achitati suma pana la data de " & Format$(term, "dd.mm.yyyy") & "."
        body = body & vbCrLf & vbCrLf & "Plata se poate face " & IIf(orar <> "", "la casierie (program: " & orar & ")", "la casieria asociatiei") & IIf(iban <> "", " sau in contul " & iban & ", mentionand blocul, scara si apartamentul", "") & "."
        body = body & vbCrLf & vbCrLf & TextC("MlSendOne_001")
    Else
        nRw = MlRows(aid, ai, hd, vl)
        wt.Columns(1).ColumnWidth = 62
        wt.Columns(2).ColumnWidth = 16
        DocHead wt, aid, "LISTA DE PLATA - " & UCase$(MonthNameRo(Month(d))) & " " & Year(d), "Bloc " & VS(mlPv, r, 3) & ", scara " & VS(mlPv, r, 4) & ", apartamentul " & VS(mlPv, r, 5) & "  -  " & nm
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
        term = ListDue(aid, d, zs)
        wt.Cells(10 + nRw, 1).Value = "Termen de plata: " & Format$(term, "dd.mm.yyyy")
        If orar <> "" Then wt.Cells(11 + nRw, 1).Value = "Program incasare: " & orar
        If iban <> "" Then wt.Cells(12 + nRw, 1).Value = "Cont bancar: " & iban
        subj = "Lista de plata " & MonthNameRo(Month(d)) & " " & Year(d) & " - " & asoc & " - apartamentul " & VS(mlPv, r, 5)
        body = "Stimate proprietar " & nm & "," & vbCrLf & vbCrLf & "Va transmitem lista de plata pentru luna " & MonthNameRo(Month(d)) & " " & Year(d) & ", apartamentul dumneavoastra (" & apt & "):" & vbCrLf & vbCrLf & body
        body = body & vbCrLf & "Termen de plata: " & Format$(term, "dd.mm.yyyy") & "."
        body = body & vbCrLf & "Plata se poate face " & IIf(orar <> "", "la casierie (program: " & orar & ")", "la casieria asociatiei") & IIf(iban <> "", " sau in contul " & iban & ", mentionand blocul, scara si apartamentul", "") & "."
        If mlTip = 2 Then
            body = body & vbCrLf & vbCrLf & TextC("MlSendOne_002")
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
        body = TextC("MlSendOne_003") & Trim$(VS(mlPv, r, 10)) & " ***" & vbCrLf & vbCrLf & body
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
Public Function MlCtx(ByVal aid As Long) As Boolean
    Dim tc() As Double, tp() As Double, we As Worksheet, tmpD As String, q As Long
    mlM = SortedApts(aid, mlPv, mlRws)
    If mlM = 0 Then Exit Function
    If mlTip = 0 Then
        CalcRest aid, DateSerial(2100, 1, 1), Date, mlPv, mlRws, mlM, mlRest, mlPen, tc, tp
        ' restanta = doar scadenta depasita; lista curenta se mentioneaza separat
        ReDim mlCur(1 To mlM)
        For q = 1 To mlM
            mlCur(q) = mlRest(q) - gRestOvd(q)
            If mlCur(q) < 0 Then mlCur(q) = 0
            mlRest(q) = gRestOvd(q)
        Next q
    End If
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

Public Function MlCheckCfg(ByVal aid As Long, ByVal prev As Boolean) As Boolean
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
        MlMsg TextC("MlCheckCfg_001"), False
        Exit Function
    End If
    If Gt("txtMlPar") = "" Then
        MlMsg TextC("MlCheckCfg_002"), False
        Exit Function
    End If
    If mlN = 0 Then
        MlMsg "Pregateste mai intai lista.", False
        Exit Function
    End If
    MlCheckCfg = True
End Function

Public Sub Do_btnMlTst_Click()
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

Public Sub Do_btnMlSnd_Click()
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
    If MsgRo("Trimit " & nSel & " mesaje (" & MlTipName(mlTip) & ") de la " & Trim$(Gt("txtMlFrom")) & "?" & vbCr & vbCr & "Mesajele ajung la proprietari si nu pot fi retrase.", vbYesNo + vbQuestion, "Trimitere email") = vbNo Then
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

Public Function AvizierMake(ByVal aid As Long) As Worksheet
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
    ' textul facturilor (sub "FACTURILE LUNII") sta in coloana 5, a proprietarului: il mutam o coloana la dreapta
    ' ca sa ramana in pagina dupa ce coloana numelor se sterge
    For r = 1 To LastRow(wa)
        If CellS(wa, r, 1) = "FACTURILE LUNII" Then Exit For
    Next r
    For r = r + 1 To LastRow(wa)
        If CellS(wa, r, 5) <> "" And CellS(wa, r, 6) = "" Then
            wa.Cells(r, 6).Value = wa.Cells(r, 5).Value
            wa.Cells(r, 6).Font.Bold = wa.Cells(r, 5).Font.Bold
            wa.Cells(r, 6).Interior.Color = wa.Cells(r, 5).Interior.Color
        End If
    Next r
    wa.Columns(5).Delete
    wa.Cells(1, 1).Value = "LISTA DE PLATA (AVIZIER) - " & CellS(WsA(), AsRowOf(aid), 2)
    r = LastRow(wa) + 2
    wa.Cells(r, 1).Value = TextC("AvizierMake_001")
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
Public Function ExplUnit(ByVal md As String) As String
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
        Case Norm(MD_RES)
            ExplUnit = "lei restanta"
        Case Norm(MD_GAR)
            ExplUnit = "lei (suma fiecarui garaj)"
        Case Else
            ExplUnit = "% cota-parte"
    End Select
End Function

'  Explicatiile listei de plata (impartita la, valoare pe unitate, pe moduri de repartizare) si fisa de calcul (total pe categorie)
Public Function ExplicBuild(ByVal aid As Long, ByVal d As Date) As Worksheet
    Dim pv As Variant, rws() As Long, m As Long, fv As Variant, nf As Long, fn As Collection
    Dim invR() As Long, nInv As Long, r As Long, j As Long, i As Long, g As Long, md As String, amt As Double
    Dim sw As Double, w() As Double, tmp() As Double, warn As String, dd As Date, prev As Object
    Dim wc As Worksheet, nm As String, rw As Long, cat As String, imd() As String, gk() As String, nG As Long, gl As String
    Dim gSum As Double, tAll As Double, tRep As Double, tFond As Double, tLip As Double, nz As Long, okr As Double, nr As Long
    Dim ck() As String, cN() As Long, cS() As Double, cM() As String, nC As Long, c As Long, found As Boolean, firstR As Long
    Dim nIv As Long, ivN() As String, ivV() As Double, ivS() As Double, q As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        FastOff
        Exit Function
    End If
    nf = FaSplitLoad(fv)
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
    nIv = IvLoad(aid, d, m, pv, rws, ivN, ivV, ivS)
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
        If IvFind(VS(fv, r, 8), nIv, ivN) >= 0 Then imd(j) = "IMPORT"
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
    wc.Cells(3, 1).Value = TextC("ExplicBuild_001")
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
        ElseIf gk(g) = "IMPORT" Then
            gl = "VALORI IMPORTATE PE APARTAMENT (din fisierul firmei de citire, in locul repartizarii facturii)"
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
                If gk(g) = "IMPORT" Then
                    q = IvFind(cat, nIv, ivN)
                    wc.Cells(rw, 7).Value = "pe apartament"
                    wc.Cells(rw, 10).Value = "Valori importate pe apartament: total " & Format$(ivS(q), "0.00") & " lei"
                    tRep = tRep + amt
                ElseIf gk(g) = "FOND" Then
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
                        w(i) = WOf(i, pv, rws(i - 1), md, VS(fv, r, 13))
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

Public Function CentrBuild(ByVal aid As Long, ByVal d As Date) As Worksheet
    Dim pv As Variant, rws() As Long, m As Long, fv As Variant, nf As Long, fn As Collection
    Dim invR() As Long, nInv As Long, r As Long, j As Long, i As Long, md As String, amt As Double, sw As Double
    Dim w() As Double, sumSh As Double, bigI As Long, bigW As Double, mat() As Double, tmp() As Double, warn As String
    Dim wc As Worksheet, nm As String, rw As Long, r0 As Long, dd As Date, prev As Object, tt As Double, tot() As Double
    Dim nm2 As String, rs As String, wch As String, cat As String, lastC As Long, tr As Double, lastI As Date, tx As String, kj() As Long, nK As Long, k As Long, fm As String
    Dim nIv As Long, ivN() As String, ivV() As Double, ivS() As Double, ivDone() As Boolean, q As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        FastOff
        Exit Function
    End If
    nf = FaSplitLoad(fv)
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
    nIv = IvLoad(aid, d, m, pv, rws, ivN, ivV, ivS)
    ReDim ivDone(0 To 10)
    ReDim mat(1 To m, 0 To nInv - 1)
    ReDim w(1 To m)
    ReDim tot(0 To nInv - 1)
    For j = 0 To nInv - 1
        r = invR(j)
        md = EffMode(aid, VS(fv, r, 8), VS(fv, r, 10))
        amt = VD(fv, r, 9)
        q = IvFind(VS(fv, r, 8), nIv, ivN)
        If q >= 0 Then
            tot(j) = 0
            If Not ivDone(q) Then
                For i = 1 To m
                    mat(i, j) = Round(ivV(i, q), 2)
                Next i
                tot(j) = ivS(q)
                ivDone(q) = True
            End If
        ElseIf FondOfMode(md) <> "" Then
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
                w(i) = WOf(i, pv, rws(i - 1), md, VS(fv, r, 13))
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
    tx = TextC("CentrBuild_001") & TermAfis(aid) & " zile de la primirea ultimei facturi (art. 66 alin. 1 lit. m)"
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
        If IvFind(cat, nIv, ivN) >= 0 Then
            wc.Cells(rw, 6).Value = "Valori importate pe apartament"
        Else
            wc.Cells(rw, 6).Value = EffMode(aid, cat, VS(fv, r, 10))
        End If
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
        wc.Cells(rw, 2).Value = "Scara " & VS(pv, r, 4) & " / apartament " & VS(pv, r, 5)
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

Public Function FondOfMode(ByVal md As String) As String
    Select Case Norm(md)
        Case "din fond de reparatii": FondOfMode = "Fond reparatii"
        Case "din fond de rulment": FondOfMode = "Fond rulment"
        Case "din fond de penalizari": FondOfMode = "Fond penalizari"
    End Select
End Function

' numarul de camere al fiecarui apartament; daca lipseste, se deduce de la apartamentul cu suprafata cea mai apropiata (max. 10 %)
Public Sub RoomsInfer(ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long, ByRef rm() As Long, ByRef inf() As Boolean)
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

Public Function MjCumDue(ByVal t As Double, ByVal k As Long, ByVal nR As Long, ByVal xR As Double) As Double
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
Public Function MjRun(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long, _
                       ByRef mjRow() As Long, ByRef mjT() As Double, ByRef mjDue() As Double, ByRef mjPaid() As Double, ByRef warn As String, _
                       Optional ByVal forList As Boolean = False) As Long
    Dim mv As Variant, nm As Long, r As Long, i As Long, k As Long, kc As Long, s As Date, fond As String, j As Long
    Dim rm() As Long, inf() As Boolean, cv As Variant, nc As Long, idx As Collection, pd As Date
    Dim pRul() As Double, pRep() As Double, sRul As Date, sRep As Date, hasR As Boolean, hasP As Boolean
    Dim nR As Long, xR As Double, dom As String, lst As String, tar As String, tv(1 To 7) As Double, q As Variant, p As Long, n As Long
    Dim t As Double, ok As Boolean, mi As Long, a As Double, kmon As Long, lack As String, nl As Long
    Dim tRul() As Double, tRep() As Double, bRul() As Double, bRep() As Double, oU As Double
    Dim lv As Variant, nlg As Long, dd As Date, dE As Date, hasL As Boolean
    ' rata unei luni devine datorie abia cand lista lunii este emisa: in afara repartizarii,
    ' ratele se numara pana la ultima lista emisa pana la data d
    If forList Then
        dE = DateSerial(Year(d), Month(d), 1)
        hasL = True
    Else
        nlg = LoadBlk(DbWb.Worksheets(SH_LG), lv, 2)
        For r = 2 To nlg
            If VS(lv, r, 1) = CStr(aid) Then
                If VDt(lv, r, 2, dd) Then
                    dd = DateSerial(Year(dd), Month(dd), 1)
                    If ListIssue(aid, dd) <= d And (Not hasL Or dd > dE) Then
                        dE = dd
                        hasL = True
                    End If
                End If
            End If
        Next r
    End If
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
    ReDim tRul(1 To m)
    ReDim tRep(1 To m)
    ReDim bRul(1 To m)
    ReDim bRep(1 To m)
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
                        tRul(i) = tRul(i) + VD(cv, r, 12)
                        tRep(i) = tRep(i) + VD(cv, r, 13)
                        If Not hasR Or pd < sRul Then bRul(i) = bRul(i) + VD(cv, r, 12)
                        If Not hasP Or pd < sRep Then bRep(i) = bRep(i) + VD(cv, r, 13)
                    End If
                End If
            End If
        End If
    Next r
    ' fondurile restante preluate la inceput sunt cele mai vechi datorii: platile la fond le acopera intai pe ele
    For i = 1 To m
        oU = VD(pv, rws(i - 1), 28)
        If oU > tRul(i) Then oU = tRul(i)
        oU = oU - bRul(i)
        If oU > 0 Then pRul(i) = pRul(i) - oU
        If pRul(i) < 0 Then pRul(i) = 0
        oU = VD(pv, rws(i - 1), 29)
        If oU > tRep(i) Then oU = tRep(i)
        oU = oU - bRep(i)
        If oU > 0 Then pRep(i) = pRep(i) - oU
        If pRep(i) < 0 Then pRep(i) = 0
    Next i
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
        If hasL Then kmon = (Year(dE) - Year(s)) * 12 + Month(dE) - Month(s) + 1 Else kmon = 0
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
        If nl > 0 Then warn = warn & vbLf & "Majorare " & VS(mv, mi, 4) & ": " & nl & TextC("MjRun_001") & lack & IIf(nl > 6, " ...", "")
    Next k
End Function

Public Function MjCatName(ByVal mv As Variant, ByVal mi As Long, ByVal kmon As Long, ByVal maxT As Double) As String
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

Public Function MjTarName(ByVal i As Long) As String
    Select Case i
        Case 1: MjTarName = "1 camera"
        Case 6: MjTarName = "6 camere sau mai multe"
        Case 7: MjTarName = "Spatiu comercial"
        Case Else: MjTarName = CStr(i) & " camere"
    End Select
End Function

Public Function MjLunaText(ByVal d As Date) As String
    MjLunaText = MonRo(Month(d)) & " " & CStr(Year(d))
End Function

' "Noiembrie 2026" sau "11.2026"
Public Function MjParseLuna(ByVal t As String, ByRef d As Date) As Boolean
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
Public Sub MjLuniDefault()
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
Public Sub MjLayoutTar()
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
        Ctl("lbMjT0").Caption = "Suma pe proprietate (lei); (n) = numarul de proprietati"
    Else
        Ctl("lbMjT0").Caption = "Completeaza camerele in tabul 3 Proprietari"
    End If
End Sub

Public Sub MjMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblMjMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblMjMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblMjMsg").Caption = t
End Sub

Public Sub MjFillScope()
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
            l.AddItem "Bloc " & VS(pv, r, 3) & ", scara " & VS(pv, r, 4) & ", apartament " & VS(pv, r, 5) & " - " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
            mjScK(n) = AptKey(pv, r)
            n = n + 1
        End If
    Next i
    Ctl("lbMj6").Caption = IIf(dm = 1, "Alege scarile (bifeaza)", "Alege apartamentele (bifeaza)")
    l.Visible = True
End Sub

Public Sub Do_cboMjDom_Change()
    If busy Then Exit Sub
    MjFillScope
End Sub

Public Sub MjRefresh()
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
            If VDt(mv, r, 6, s) Then l.List(n, 2) = LunaTxt(s)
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

Public Sub Do_btnMjSave_Click()
    Dim aid As Long, d As Date, ws As Worksheet, rr As Long, nR As Long, xR As Double, tar As String, i As Long, hasT As Boolean, dm As Long
    Dim lst As String, n As Long, pv As Variant, rws() As Long, m As Long, rm() As Long, inf() As Boolean, miss As Long, sel As Boolean
    aid = SelAsId()
    If aid = 0 Then
        MjMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Trim$(Gt("txtMjDen")) = "" Then
        MjMsg "Completeaza denumirea / scopul majorarii.", False
        Exit Sub
    End If
    If Trim$(Gt("txtMjAg")) = "" Then
        MjMsg TextC("Do_btnMjSave_Click_001"), False
        Exit Sub
    End If
    If Not MjParseLuna(Ctl("cboMjLuna").Text, d) Then
        MjMsg "Alege prima luna de plata din lista (de exemplu Decembrie 2026).", False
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
            MjMsg "Suma unei rate trebuie sa fie un numar (de exemplu 50).", False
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
                MjMsg "Sumele pe camere trebuie sa fie numere (de exemplu 100).", False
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
    ws.Cells(rr, 6).NumberFormat = "[$-418]mmmm yyyy"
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
    MjMsg "Majorarea a fost salvata. Rata apare in lista de plata din luna " & LunaTxt(d) & " (Avizier > Facturi in curs de distribuire > Intocmeste Lista de Plata)." & IIf(miss > 0, " ATENTIE: " & miss & TextC("Do_btnMjSave_Click_002"), ""), (miss = 0)
End Sub

Public Sub Do_btnMjCan_Click()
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
    If MsgRo("Anulezi majorarea '" & CellS(DbWb.Worksheets(SH_MJ), r, 4) & TextC("Do_btnMjCan_Click_001"), vbYesNo + vbQuestion, "Anulare majorare") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_MJ).Cells(r, 12).Value = "ANULATA"
    MjRefresh
    MjMsg "Majorarea a fost anulata.", True
End Sub

Public Sub Do_btnMjRoom_Click()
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
        MjMsg TextC("Do_btnMjRoom_Click_001"), True
        Exit Sub
    End If
    If MsgRo(TextC("Do_btnMjRoom_Click_002") & vbCr & s & IIf(n > 25, vbCr & "... si inca " & (n - 25), ""), vbYesNo + vbQuestion, "Camere deduse din suprafata") = vbNo Then Exit Sub
    For i = 1 To m
        If inf(i) Then WsP().Cells(rws(i - 1), 17).Value = rm(i)
    Next i
    MjLayoutTar
    MjMsg "Am completat numarul de camere pentru " & n & " apartamente (verifica-le in tabul 3 Proprietari).", True
End Sub

Public Sub Do_btnMjRep_Click()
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
        wt.Cells(rw, 1).Value = VS(mv, r, 3) & " - " & VS(mv, r, 4) & "   |   Hotararea AG: " & VS(mv, r, 5) & "   |   prima luna: " & LunaTxt(s) & "   |   " & IIf(xR > 0, "rata fixa " & Format$(xR, "0.00") & " lei", IIf(nR <= 1, "o singura plata", nR & " rate egale"))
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
    wt.Cells(rw, 1).Value = TextC("Do_btnMjRep_Click_001") & aid & " si FOND_REPARATII_" & aid & "."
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
Public Function FondInvList(ByVal aid As Long, ByVal fund As String, ByRef dts() As Date, ByRef amt() As Double, ByRef ex() As String, ByRef doc() As String, ByRef pid() As String) As Long
    Dim fv As Variant, nf As Long, pl As Variant, np As Long, dv As Variant, nd As Long, ix As Collection, r As Long, f As Long, i As Long, n As Long
    Dim pd As Date, dup As Boolean
    ReDim dts(1 To 200)
    ReDim amt(1 To 200)
    ReDim ex(1 To 200)
    ReDim doc(1 To 200)
    ReDim pid(1 To 200)
    Dim cumP() As Double, part As Double, pFund As String
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 14)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pl, 7)
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    If nf < 2 Or np < 2 Then Exit Function
    ReDim cumP(0 To nf)
    pFund = FondOfMode(EffMode(aid, CAT_PEN, ""))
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
                        pid(n) = VS(pl, r, 1)
                        ex(n) = "Plata factura " & VS(fv, f, 5) & " (" & VS(fv, f, 8) & ") achitata din fond, nerepartizata pe lista"
                    End If
                End If
            ElseIf VS(fv, f, 2) = CStr(aid) And pFund = fund And FaPenV(fv, f) > 0 And FondOfMode(EffMode(aid, VS(fv, f, 8), VS(fv, f, 10))) = "" Then
                ' penalitatile din factura, achitate din fond: platile acopera intai penalitatile
                part = FaPenV(fv, f) - cumP(f)
                If part > VD(pl, r, 4) Then part = VD(pl, r, 4)
                cumP(f) = cumP(f) + VD(pl, r, 4)
                If part > 0.005 And InAsOf(pl, r, 3) And n < 200 Then
                    If VDt(pl, r, 3, pd) Then
                        n = n + 1
                        dts(n) = pd
                        amt(n) = Round(part, 2)
                        doc(n) = "Plata factura " & VS(fv, f, 5)
                        pid(n) = VS(pl, r, 1)
                        ex(n) = "Penalitati din factura " & VS(fv, f, 5) & " achitate din fond, nerepartizate pe lista"
                    End If
                End If
            End If
        End If
    Next r
    FondInvList = n
End Function

Public Function FondInvSpent(ByVal aid As Long, ByVal fund As String) As Double
    Dim d() As Date, a() As Double, e() As String, c() As String, n As Long, i As Long, p() As String
    n = FondInvList(aid, fund, d, a, e, c, p)
    For i = 1 To n
        FondInvSpent = FondInvSpent + a(i)
    Next i
End Function


' ============================================================
'  Avizier > Citire index lunar: cate un tab pentru fiecare contor general (RAJA, RADET etc.)
'  Index anterior / index nou dupa care factureaza furnizorul -> consum contor general,
'  comparat cu suma consumurilor apartamentelor din zona contorului (apa rece / apa calda).
'  Se pastreaza in CITIRI ca Id ap. = -2: col.4 consum, col.5 index nou, col.6 cheie, col.7 index anterior.
' ============================================================

Private Function CtgList(ByVal aid As Long, ByRef gKey() As String, ByRef gLbl() As String, ByRef gTip() As String, _
                         ByRef gZone() As String, ByRef gUm() As String) As Long
    Dim ws As Worksheet, n As Long, r As Long, k As Long
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    ReDim gKey(0 To n + 1): ReDim gLbl(0 To n + 1): ReDim gTip(0 To n + 1): ReDim gZone(0 To n + 1): ReDim gUm(0 To n + 1)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            k = k + 1
            gTip(k) = CellS(ws, r, 2)
            gZone(k) = CellS(ws, r, 3)
            gUm(k) = CellS(ws, r, 5)
            If gUm(k) = "" Then gUm(k) = "mc"
            gKey(k) = CellS(ws, r, 2) & "|" & CellS(ws, r, 3) & "|" & CellS(ws, r, 4)
            gLbl(k) = CellS(ws, r, 2) & " - " & CellS(ws, r, 3)
            If CellS(ws, r, 4) <> "" Then gLbl(k) = gLbl(k) & " (" & CellS(ws, r, 4) & ")"
        End If
    Next r
    CtgList = k
End Function

Private Function CtgIsWater(ByVal tip As String) As Long
    Select Case Norm(tip)
        Case "apa rece": CtgIsWater = 4
        Case "apa calda": CtgIsWater = 5
    End Select
End Function

' umple taburile (TabStrip) cu contoarele asociatiei si arata contorul ales
Public Sub CtgFill()
    Dim aid As Long, n As Long, i As Long, ts As Object, keep As Long, c As Variant, nt As Long
    Dim gKey() As String, gLbl() As String, gTip() As String, gZone() As String, gUm() As String
    aid = SelAsId()
    Set ts = Ctl("tsCt")
    keep = ts.Value
    Dim oldB As Boolean
    oldB = busy
    busy = True
    ts.Tabs.Clear
    If aid > 0 Then n = CtgList(aid, gKey, gLbl, gTip, gZone, gUm)
    For i = 1 To n
        ts.Tabs.Add "t" & i, "  " & gLbl(i) & "    "
    Next i
    nt = n
    If GarHasCt(aid) Then
        ts.Tabs.Add "tGa", "  Contoare garaje    "
        nt = n + 1
    End If
    If nt > 0 Then
        If keep < 0 Or keep > nt - 1 Then keep = 0
        ts.Value = keep
    End If
    busy = oldB
    ts.Visible = (nt > 0)
    If nt = 0 Then
        CtgMeterVis False
        Ctl("frCtGa").Visible = False
        Ctl("lblCtMeter").Caption = "Asociatia nu are contoare generale. Se adauga in 2. Structura > Contoare generale."
        Exit Sub
    End If
    CtgShow
End Sub

Private Sub CtgMeterVis(ByVal on1 As Boolean)
    Dim c As Variant
    For Each c In Array("lbCtIA", "txtCtIdxA", "lbCtIN", "txtCtIdxN", "btnCtGSave", "lblCtRes", "lstCtH", "lbCtH")
        Ctl(CStr(c)).Visible = on1
    Next c
    For Each c In Ctl("tsCt").Parent.Controls
        If Left$(c.Name, 3) = "hCt" Then c.Visible = on1
    Next c
End Sub

Private Function CtgDate(ByRef d As Date) As Boolean
    CtgDate = ParseMon(Ctl("cboCtLuna").Text, d)
End Function

' citirea contorului k in luna d: index anterior / nou / consum (din CITIRI)
Private Sub CtgRead(ByRef cv As Variant, ByVal nc As Long, ByVal aid As Long, ByVal key As String, ByVal d As Date, _
                    ByRef iA As Double, ByRef hA As Boolean, ByRef iNou As Double, ByRef hN As Boolean, ByRef cs As Double, ByRef hC As Boolean)
    Dim r As Long, dd As Date, best As Date, hB As Boolean, mS As Date, prv As Double, ini As Double
    hA = False: hN = False: hC = False
    iA = 0: iNou = 0: cs = 0
    mS = DateSerial(Year(d), Month(d), 1)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VS(cv, r, 3) = "-2" And VS(cv, r, 6) = key Then
            If VDt(cv, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    If VS(cv, r, 5) <> "" Then
                        iNou = VD(cv, r, 5)
                        hN = True
                    End If
                    If VS(cv, r, 7) <> "" Then
                        iA = VD(cv, r, 7)
                        hA = True
                    End If
                    If VS(cv, r, 4) <> "" Then
                        cs = VD(cv, r, 4)
                        hC = True
                    End If
                ElseIf dd < mS And VS(cv, r, 5) <> "" Then
                    If Not hB Or dd >= best Then
                        best = dd
                        hB = True
                        prv = VD(cv, r, 5)
                    End If
                End If
            End If
        End If
    Next r
    If Not hA Then
        If hB Then
            iA = prv
            hA = True
        ElseIf McInit(aid, key, ini) Then
            iA = ini
            hA = True
        End If
    End If
End Sub

' suma consumurilor apartamentelor din zona contorului, in luna d (col = 4 apa rece, 5 apa calda)
Private Function CtgAptSum(ByRef cv As Variant, ByVal nc As Long, ByVal aid As Long, ByVal zone As String, ByVal col As Long, _
                           ByVal d As Date, ByRef cnt As Long) As Double
    Dim r As Long, dd As Date, p() As String
    cnt = 0
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) Then
            If VD(cv, r, 3) > 0 Then
                If VDt(cv, r, 2, dd) Then
                    If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                        p = Split(VS(cv, r, 6), "|")
                        If UBound(p) >= 1 Then
                            If ZoneHas(zone, p(0), p(1)) And VS(cv, r, col) <> "" Then
                                CtgAptSum = CtgAptSum + VD(cv, r, col)
                                cnt = cnt + 1
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next r
End Function

Public Sub CtgShow()
    Dim aid As Long, d As Date, k As Long, n As Long, cv As Variant, nc As Long, wcol As Long
    Dim gKey() As String, gLbl() As String, gTip() As String, gZone() As String, gUm() As String
    Dim iA As Double, hA As Boolean, iNou As Double, hN As Boolean, cs As Double, hC As Boolean, sa As Double, cnt As Long
    Dim s As String, i As Long, b As Date, l As Object, m As Long, dd As Date, um As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    n = CtgList(aid, gKey, gLbl, gTip, gZone, gUm)
    k = Ctl("tsCt").Value + 1
    If k = n + 1 And Ctl("tsCt").Tabs.Count = n + 1 Then
        ' tabul Contoare garaje
        CtgMeterVis False
        Ctl("lblCtMeter").Caption = "Contoarele garajelor (energie electrica): fiecare garaj plateste kWh x pretul pe kWh din factura de curent"
        Ctl("frCtGa").Visible = True
        Ctl("frCtGa").ZOrder 0
        CtGaShow
        Exit Sub
    End If
    Ctl("frCtGa").Visible = False
    If n = 0 Then Exit Sub
    CtgMeterVis True
    If k < 1 Or k > n Then k = 1
    um = gUm(k)
    Ctl("lblCtMeter").Caption = "Contor general: " & gLbl(k) & "   |   unitate de masura: " & um
    If Not CtgDate(d) Then
        Ctl("lblCtRes").Caption = "Alege luna cheltuielilor in Avizier > Facturi in curs de distribuire."
        Exit Sub
    End If
    CtImport aid, d
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    CtgRead cv, nc, aid, gKey(k), d, iA, hA, iNou, hN, cs, hC
    Dim oldB As Boolean
    oldB = busy
    busy = True
    If hA Then SetT "txtCtIdxA", NumTxt(iA, "0.000") Else SetT "txtCtIdxA", ""
    If hN Then SetT "txtCtIdxN", NumTxt(iNou, "0.000") Else SetT "txtCtIdxN", ""
    busy = oldB
    wcol = CtgIsWater(gTip(k))
    s = LunaTxt(d) & ":  "
    If hC Then
        s = s & "consum contor general " & Format$(cs, "0.000") & " " & um
    Else
        s = s & "consum contor general - (scrie indexul nou)"
    End If
    If wcol > 0 Then
        sa = CtgAptSum(cv, nc, aid, gZone(k), wcol, d, cnt)
        s = s & "   |   suma apartamentelor din zona: " & Format$(sa, "0.000") & " " & um & " (" & cnt & " apartamente citite)"
        If hC Then
            s = s & vbLf & "DIFERENTA de repartizat: " & Format$(cs - sa, "0.000") & " " & um
            If cs > 0 Then s = s & "  (" & Format$((cs - sa) / cs * 100, "0.0") & "% din consumul contorului)"
        End If
    Else
        s = s & vbLf & "Pentru acest tip de contor nu exista consumuri pe apartamente de comparat."
    End If
    Ctl("lblCtRes").Caption = s
    ' istoricul contorului: ultimele 12 luni
    Set l = Ctl("lstCtH")
    l.Clear
    b = DateSerial(Year(d), Month(d), 1)
    For i = 0 To 11
        dd = DateAdd("m", -i, b)
        CtgRead cv, nc, aid, gKey(k), dd, iA, hA, iNou, hN, cs, hC
        If hN Or hC Then
            l.AddItem LunaTxt(dd)
            If hA Then l.List(m, 1) = Format$(iA, "0.000")
            If hN Then l.List(m, 2) = Format$(iNou, "0.000")
            If hC Then l.List(m, 3) = Format$(cs, "0.000")
            If wcol > 0 Then
                sa = CtgAptSum(cv, nc, aid, gZone(k), wcol, dd, cnt)
                l.List(m, 4) = Format$(sa, "0.000")
                If hC Then
                    l.List(m, 5) = Format$(cs - sa, "0.000")
                    If cs > 0 Then l.List(m, 6) = Format$((cs - sa) / cs * 100, "0.0") & "%"
                End If
            End If
            m = m + 1
        End If
    Next i
End Sub

Public Sub Do_tsCt_Change()
    If busy Then Exit Sub
    CtgShow
End Sub

Public Sub Do_cboCtLuna_Change()
    If busy Then Exit Sub
    CtLunaSync
    CtgShow
End Sub

Public Sub Do_btnCtGSave_Click()
    Dim aid As Long, d As Date, k As Long, n As Long, wc As Worksheet, cv As Variant, nc As Long, r As Long, dd As Date
    Dim gKey() As String, gLbl() As String, gTip() As String, gZone() As String, gUm() As String
    Dim iA As Double, iNou As Double, cs As Double, out() As Variant, no As Long, c As Long, hasA As Boolean
    Dim wg As Worksheet, rg As Long, mg As Date
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not CtgDate(d) Then
        CtMsg "Alege luna cheltuielilor in Avizier > Facturi in curs de distribuire.", False
        Exit Sub
    End If
    n = CtgList(aid, gKey, gLbl, gTip, gZone, gUm)
    k = Ctl("tsCt").Value + 1
    If k < 1 Or k > n Then Exit Sub
    If Not IsNum(Gt("txtCtIdxN")) Then
        CtMsg "Scrie indexul nou al contorului (de exemplu 1234.567 sau 1234,567).", False
        FocusC "txtCtIdxN"
        Exit Sub
    End If
    iNou = ToD(Gt("txtCtIdxN"))
    If Gt("txtCtIdxA") <> "" Then
        If Not IsNum(Gt("txtCtIdxA")) Then
            CtMsg "Indexul anterior nu este un numar.", False
            FocusC "txtCtIdxA"
            Exit Sub
        End If
        iA = ToD(Gt("txtCtIdxA"))
        hasA = True
        If iNou < iA Then
            CtMsg "Indexul nou (" & Format$(iNou, "0.000") & ") este mai mic decat indexul anterior (" & Format$(iA, "0.000") & "). Verifica citirea.", False
            Exit Sub
        End If
        cs = Round(iNou - iA, 3)
    End If
    CtImport aid, d
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    ReDim out(1 To nc + 1, 1 To 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VS(cv, r, 3) = "-2" And VS(cv, r, 6) = gKey(k) And VDt(cv, r, 2, dd) Then
            If Year(dd) = Year(d) And Month(dd) = Month(d) Then GoTo nxt
        End If
        no = no + 1
        For c = 1 To 7
            out(no, c) = cv(r, c)
        Next c
nxt:
    Next r
    no = no + 1
    out(no, 1) = aid: out(no, 2) = DateSerial(Year(d), Month(d), 1): out(no, 3) = -2
    If hasA Then
        out(no, 4) = cs
        out(no, 7) = iA
    End If
    out(no, 5) = iNou
    out(no, 6) = gKey(k)
    If nc >= 2 Then wc.Range(wc.Cells(2, 1), wc.Cells(nc, 7)).ClearContents
    wc.Range("A2").Resize(no, 7).Value = out
    wc.Range(wc.Cells(2, 2), wc.Cells(no + 1, 2)).NumberFormat = "[$-418]mmmm yyyy"
    ' daca foaia de citire CT_ este pentru aceeasi luna, scrie si acolo indexul (ca sa nu se piarda la reimport)
    If SheetExists("CT_" & aid) Then
        Set wg = DbWb.Worksheets("CT_" & aid)
        If ParseMon(CStr(wg.Cells(2, 2).Value), mg) Then
            If Year(mg) = Year(d) And Month(mg) = Month(d) Then
                For rg = 12 To 12 + n + 2
                    If CStr(wg.Cells(rg, 10).Value) = "G" And CStr(wg.Cells(rg, 11).Value) = gKey(k) Then
                        If hasA Then wg.Cells(rg, 2).Value = iA
                        wg.Cells(rg, 3).Value = iNou
                        wg.Cells(rg, 5).Formula = "=IF(OR(C" & rg & "="""",B" & rg & "=""""),"""",C" & rg & "-B" & rg & ")"
                    End If
                Next rg
            End If
        End If
    End If
    CtgShow
    CtMsg "Indexul contorului " & gLbl(k) & " pe " & LunaTxt(d) & " a fost salvat.", True
End Sub

Private Sub CtMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblCtMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblCtMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblCtMsg").Caption = t
End Sub
