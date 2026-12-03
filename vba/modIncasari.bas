Attribute VB_Name = "modIncasari"
Option Explicit
Option Private Module

' ============================================================
'  Coloane lista, incasari, restante, penalizari, chitante, dispozitii
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

' ------------------------------------------------------------
'  Coloane lista de cheltuieli (definitii, aplicare, panou)
' ------------------------------------------------------------

Public Function ColDefs(ByVal aid As Long, ByVal d As Date, ByRef k() As String, ByRef h() As String) As Long
    Dim pv As Variant, rws() As Long, m As Long, fv As Variant, invR() As Long, nInv As Long, totInv As Double, cats() As String, nc As Long
    Dim nIv As Long, ivN() As String, ivV() As Double, ivS() As Double, ncInv As Long, nMj As Long, mjRow() As Long, mjT() As Double
    Dim mjDue() As Double, mjPaid() As Double, mjWarn As String, mjCi() As Long, nShown As Long, ci As Long, n As Long, cf() As String
    m = SortedApts(aid, pv, rws)
    If m > 0 Then nc = ListCats(aid, d, m, pv, rws, fv, invR, nInv, totInv, cats, nIv, ivN, ivV, ivS, ncInv, nMj, mjRow, mjT, mjDue, mjPaid, mjWarn, mjCi, nShown)
    ReDim k(1 To 8 + nc * 6 + 16)
    ReDim h(1 To 8 + nc * 6 + 16)
    ReDim cf(1 To 8 + nc * 6 + 16)
    ColBase n, k, h, cf
    For ci = 0 To nc - 1
        ColCat cats(ci), CatCk(aid, cats(ci), fv, invR, nInv), n, k, h, cf
    Next ci
    ColTail n, k, h, cf
    ColDefs = n
End Function

'  Categoriile listei de plata a lunii, in ordinea coloanelor: facturile lunii, valorile importate pe apartament
'  fara factura (Avizier > Citire index lunar > Importa citiri), apoi majorarile de fonduri cu sume de incasat.
'  Folosita de lista de plata si de panoul Coloane lista, ca sa arate aceleasi coloane.
Public Function ListCats(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long, _
                         ByRef fv As Variant, ByRef invR() As Long, ByRef nInv As Long, ByRef totInv As Double, ByRef cats() As String, _
                         ByRef nIv As Long, ByRef ivN() As String, ByRef ivV() As Double, ByRef ivS() As Double, ByRef ncInv As Long, _
                         ByRef nMj As Long, ByRef mjRow() As Long, ByRef mjT() As Double, ByRef mjDue() As Double, ByRef mjPaid() As Double, _
                         ByRef mjWarn As String, ByRef mjCi() As Long, ByRef nShown As Long) As Long
    Dim nf As Long, r As Long, dd As Date, ds As Date, nc As Long, ci As Long, q As Long, i As Long, j As Long
    Dim anyM As Boolean, mmx As Double, mvv As Variant
    nf = FaSplitLoad(fv)
    ReDim invR(0 To IIf(nf > 1, nf, 1))
    ReDim cats(0 To 61)
    ReDim mjCi(0 To 30)
    nInv = 0: totInv = 0: nShown = 0
    ' doar facturile repartizate (Facturi repartizate); cele din Facturi de repartizat nu intra in lista
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And FaDone(fv, r) Then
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
    nIv = IvLoad(aid, d, m, pv, rws, ivN, ivV, ivS)
    For q = 0 To nIv - 1
        For ci = 0 To nc - 1
            If Norm(cats(ci)) = Norm(ivN(q)) Then Exit For
        Next ci
        If ci >= nc And nc <= 60 Then
            cats(nc) = ivN(q)
            nc = nc + 1
        End If
    Next q
    ncInv = nc
    nMj = MjRun(aid, d, m, pv, rws, mjRow, mjT, mjDue, mjPaid, mjWarn, True)
    For j = 0 To nMj - 1
        anyM = False
        mmx = 0
        For i = 1 To m
            If Round(mjDue(i, j) - mjPaid(i, j), 2) > 0 Then anyM = True
            If mjT(i, j) > mmx Then mmx = mjT(i, j)
        Next i
        If anyM And nc <= 60 And nShown <= 30 Then
            LoadBlk DbWb.Worksheets(SH_MJ), mvv, 13
            VDt mvv, mjRow(j), 6, ds
            cats(nc) = MjCatName(mvv, mjRow(j), (Year(d) - Year(ds)) * 12 + Month(d) - Month(ds) + 1, mmx)
            mjCi(nShown) = j
            nShown = nShown + 1
            nc = nc + 1
        End If
    Next j
    ListCats = nc
End Function

'  Tipul coloanelor unei categorii, dupa modul de repartizare al facturilor ei din luna:
'  1 apa rece, 2 apa calda, 3 agent termic, 4 incalzire pe tip, 0 doar valoarea
Public Function CatCk(ByVal aid As Long, ByVal cat As String, ByRef fv As Variant, ByRef invR() As Long, ByVal nInv As Long) As Long
    Dim j As Long
    For j = 0 To nInv - 1
        If Norm(VS(fv, invR(j), 8)) = Norm(cat) Then
            Select Case Norm(EffMode(aid, cat, VS(fv, invR(j), 10)))
                Case "consum apa rece"
                    CatCk = 1
                Case "consum apa calda"
                    CatCk = 2
                Case "consum agent termic"
                    CatCk = 3
                Case "incalzire (pe tip)"
                    CatCk = 4
            End Select
            Exit Function
        End If
    Next j
End Function

Public Sub ColAdd(ByRef n As Long, ByRef k() As String, ByRef h() As String, ByRef cf() As String, ByVal key As String, ByVal hdr As String, ByVal fmt As String)
    n = n + 1
    k(n) = key
    h(n) = hdr
    cf(n) = fmt
End Sub

'  Coloanele fixe de la inceputul listei
Public Sub ColBase(ByRef n As Long, ByRef k() As String, ByRef h() As String, ByRef cf() As String)
    ColAdd n, k, h, cf, "nr", "Nr.", ""
    ColAdd n, k, h, cf, "bloc", "Bloc", "@"
    ColAdd n, k, h, cf, "scara", "Scara", "@"
    ColAdd n, k, h, cf, "ap", "Apartament", "@"
    ColAdd n, k, h, cf, "prop", "Proprietar", "@"
    ColAdd n, k, h, cf, "pers", "Persoane", "0"
    ColAdd n, k, h, cf, "cota", "Cota parte (%)", "0.0000"
End Sub

'  Coloanele unei categorii (cheie, antet, format); intoarce cate coloane are. Valoarea in lei este mereu ultima.
Public Function ColCat(ByVal cat As String, ByVal ck As Long, ByRef n As Long, ByRef k() As String, ByRef h() As String, ByRef cf() As String) As Long
    Dim c As String, n0 As Long
    n0 = n
    c = "c|" & Norm(cat) & "|"
    Select Case ck
        Case 1, 2
            ColAdd n, k, h, cf, c & "idxv", cat & " - index vechi apometre", "@"
            ColAdd n, k, h, cf, c & "idxn", cat & " - index nou apometre", "@"
            ColAdd n, k, h, cf, c & "citit", cat & " - citit apometre (mc)", "0.000"
            ColAdd n, k, h, cf, c & "dif", cat & " - diferenta repartizata (mc)", "0.000"
            ColAdd n, k, h, cf, c & "tot", cat & " - total (mc)", "0.000"
            ColAdd n, k, h, cf, c & "val", cat & " - valoare (lei)", ""
        Case 3
            ColAdd n, k, h, cf, c & "tot", cat & " - total (mc)", "0.000"
            ColAdd n, k, h, cf, c & "val", cat & " - valoare (lei)", ""
        Case 4
            ColAdd n, k, h, cf, c & "set", cat & " - SET / suprafata (mp)", ""
            ColAdd n, k, h, cf, c & "tip", cat & " - tip incalzire", "@"
            ColAdd n, k, h, cf, c & "val", cat & " - valoare (lei)", ""
        Case Else
            ColAdd n, k, h, cf, c & "val", cat & " (lei)", ""
    End Select
    ColCat = n - n0
End Function

'  Coloanele de la sfarsitul listei: totaluri (cu fondurile restante preluate) si fondurile (informativ)
Public Sub ColTail(ByRef n As Long, ByRef k() As String, ByRef h() As String, ByRef cf() As String)
    ColAdd n, k, h, cf, "gar", "Cheltuieli garaj / boxe (lei)", ""
    ColAdd n, k, h, cf, "total", "Total cheltuieli luna", ""
    ColAdd n, k, h, cf, "rest", "Restanta", ""
    ColAdd n, k, h, cf, "pen", "Penalizari", ""
    ColAdd n, k, h, cf, "fpr", "Fonduri restante preluate (lei)", ""
    ColAdd n, k, h, cf, "plata", "TOTAL DE PLATA", ""
    ColAdd n, k, h, cf, "sfr", "Fond rulment achitat la inceput de luna (informativ, lei)", ""
    ColAdd n, k, h, cf, "nfr", "Fond rulment neachitat (informativ, lei)", ""
    ColAdd n, k, h, cf, "srp", "Fond reparatii achitat la inceput de luna (informativ, lei)", ""
    ColAdd n, k, h, cf, "nrp", "Fond reparatii neachitat (informativ, lei)", ""
End Sub

'  Vizibilitatea implicita a unei coloane (cand nu a fost bifata / debifata in Coloane lista):
'  coloanele adaugate in versiunea 3.12 (indexe apometre, fonduri) sunt ascunse pana le bifezi.
Public Function ColVisDef(ByVal key As String) As String
    Dim t As String
    t = Mid$(key, InStrRev(key, "|") + 1)
    If key = "srp" Or key = "nfr" Or key = "nrp" Or t = "idxv" Or t = "idxn" Then ColVisDef = "0" Else ColVisDef = "1"
End Function

Public Function IsValKey(ByVal s As String) As Boolean
    IsValKey = (Left$(s, 2) = "c|" And Right$(s, 4) = "|val")
End Function

Public Sub ApplyCfg(ByVal wl As Worksheet, ByVal aid As Long, ByRef lastC As Long, ByRef kk() As String, ByVal rwTot As Long)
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
            If SetFrom(sc, "cl_vis|" & kv, ColVisDef(kv)) = "0" Then wl.Columns(j).Hidden = True
            If IsValKey(kv) Then
                If SetFrom(sc, "cl_grp|" & kv, "") <> "" Then wl.Columns(j).Hidden = True
            End If
        End If
    Next j
End Sub

Public Sub Do_btnFaCl_Click()
    Dim aid As Long, d As Date, sc As Collection, i As Long, hh() As String, old As Boolean, g As String, nv As Long
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna (de exemplu Noiembrie 2026) - coloanele depind de facturile lunii.", False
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
            Ctl("lstCl").Selected(i - 1) = (SetFrom(sc, "cl_vis|" & clK(i), ColVisDef(clK(i))) <> "0")
        End If
    Next i
    clNv = nv
    If nv > 0 Then Ctl("cboClCol").ListIndex = 0
    SetT "txtClGrp", ""
    Ctl("lblClMsg").Caption = ""
    Ctl("chkClScara").Value = (SetFrom(sc, "lista_scara", "0") = "1")
    busy = old
    PageVis ncFa, False
    Ctl("frCl").Visible = True
    Ctl("frCl").ZOrder 0
End Sub

Public Sub Do_btnClSetG_Click()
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

Public Sub Do_btnClClrG_Click()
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

Public Sub Do_btnClAll_Click()
    Dim i As Long
    For i = 0 To clN - 1
        Ctl("lstCl").Selected(i) = True
    Next i
End Sub

Public Sub Do_btnClNone_Click()
    Dim i As Long
    For i = 1 To clN
        If clK(i) = "nr" Or clK(i) = "prop" Or clK(i) = "total" Or clK(i) = "plata" Then
            Ctl("lstCl").Selected(i - 1) = True
        Else
            Ctl("lstCl").Selected(i - 1) = False
        End If
    Next i
End Sub

Public Sub Do_btnClClose_Click()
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
    Ctl("frCl").Visible = False
    PageVis ncFa, True
    FaMsg "Coloanele au fost salvate. Apasa 'Intocmeste Lista de Plata' ca sa se aplice pe lista.", True
End Sub

' ------------------------------------------------------------
'  Pagina 5: Incasari, restante, penalizari
' ------------------------------------------------------------


Public Sub InMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblInMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblInMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblInMsg").Caption = t
    On Error Resume Next
    Ctl("lblDcMsg").Caption = t
    Ctl("lblDcMsg").ForeColor = Ctl("lblInMsg").ForeColor
    Ctl("lblRrMsg").Caption = t
    Ctl("lblRrMsg").ForeColor = Ctl("lblInMsg").ForeColor
    Ctl("lblSpMsg").Caption = t
    Ctl("lblSpMsg").ForeColor = Ctl("lblInMsg").ForeColor
    On Error GoTo 0
End Sub

Public Sub RefreshIn()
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
        Ctl("lblInAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia in tabul 1. Asociatie)."
        busy = old
        Exit Sub
    End If
    ar = AsRowOf(aid)
    Ctl("lblInAs").Caption = "Asociatia: " & CellS(WsA(), ar, 2)
    If Gt("txtInData") = "" Then SetT "txtInData", Format$(Date, "dd.mm.yyyy")
    AcctFill "cboInMod", aid, "Numerar"
    FmtLoad
    Ctl("lblInNote").Caption = "Penalizare: " & CellS(WsA(), ar, 17) & " % / zi, perioada de gratie " & CellS(WsA(), ar, 16) & " zile, scadenta " & CellS(WsA(), ar, 15) & TextC("RefreshIn_001")
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        busy = old
        Exit Sub
    End If
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pen, tc, tp
    ReDim inK(0 To m - 1)
    Dim nI As Long
    For i = 1 To m
        r = rws(i - 1)
        ' garajul legat de un apartament se plateste pe apartament: apare aici doar daca mai are sold vechi
        If IsGaraj(pv, r) And VS(pv, r, 30) <> "" And Abs(rest(i)) + Abs(pen(i)) < 0.005 Then GoTo nxtI
        inK(nI) = AptKey(pv, r)
        Ctl("lstInAp").AddItem VS(pv, r, 3)
        Ctl("lstInAp").List(nI, 1) = VS(pv, r, 4)
        Ctl("lstInAp").List(nI, 2) = VS(pv, r, 5)
        Ctl("lstInAp").List(nI, 3) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
        Ctl("lstInAp").List(nI, 4) = Format$(rest(i), "0.00")
        Ctl("lstInAp").List(nI, 5) = Format$(pen(i), "0.00")
        Ctl("lstInAp").List(nI, 6) = Format$(rest(i) + pen(i), "0.00")
        nI = nI + 1
nxtI:
    Next i
    m = nI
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

Public Sub InSelInfo()
    Dim i As Long
    i = inCur
    If i < 0 Or i >= inN Then Exit Sub
    Ctl("lblInAp").Caption = "Bloc " & Ctl("lstInAp").List(i, 0) & " / scara " & Ctl("lstInAp").List(i, 1) & " / apartament " & Ctl("lstInAp").List(i, 2) & " - " & Ctl("lstInAp").List(i, 3)
    If ToD(CStr(Ctl("lstInAp").List(i, 4))) < -0.005 Then
        Ctl("lblInSold").Caption = "Avans cote intretinere: " & Format$(-ToD(CStr(Ctl("lstInAp").List(i, 4))), "0.00") & " lei   |   Penalizari: " & Ctl("lstInAp").List(i, 5) & " lei"
    Else
        Ctl("lblInSold").Caption = "Restanta: " & Ctl("lstInAp").List(i, 4) & " lei   |   Penalizari: " & Ctl("lstInAp").List(i, 5) & " lei   |   TOTAL: " & Ctl("lstInAp").List(i, 6) & " lei"
    End If
    RefreshInPl
End Sub

Public Sub InFindBuild()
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

Public Sub InShowHit()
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

Public Sub Do_txtInCauta_Change()
    If busy Then Exit Sub
    InFindBuild
    InShowHit
End Sub

Public Sub Do_btnInCaNxt_Click()
    If inHitN = 0 Then InFindBuild
    If inHitN = 0 Then
        InShowHit
        Exit Sub
    End If
    inHitK = inHitK + 1
    If inHitK >= inHitN Then inHitK = 0
    InShowHit
End Sub

Public Sub Do_lstInAp_Click()
    If busy Then Exit Sub
    inCur = Ctl("lstInAp").ListIndex
    InSelInfo
    InMsg "", True
End Sub

Public Sub Do_btnInRap_Click()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, j As Long, t As Long, r As Long, wr As Worksheet, prev As Object, nm As String
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double, arr() As Variant, rw As Long, n As Long
    Dim ord() As Long, tot() As Double, nLn() As Long, oldL() As String, k As Long, nR As Long
    Dim oT() As String, oD() As Date, oA() As Double, oP() As Double, oFnd() As Double, oPnz() As Double, ovd() As Double, cur As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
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
    ovd = gRestOvd
    ReDim ord(1 To m)
    ReDim tot(1 To m)
    ReDim nLn(1 To m)
    ReDim oldL(1 To m)
    ' restantier = are datorii cu scadenta depasita (sau penalizari); lista curenta, inca nescadenta, apare separat
    For i = 1 To m
        tot(i) = ovd(i) + pen(i)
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
                If (Left$(oT(k), 11) = "Intretinere" Or oT(k) = "Restanta preluata") And oD(k) < Date Then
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
    wr.Cells(2, 1).Value = "Situatia la data de " & Format$(Date, "dd.mm.yyyy") & "  |  penalizare " & CellS(WsA(), AsRowOf(aid), 17) & " % / zi, gratie " & CellS(WsA(), AsRowOf(aid), 16) & " zile  |  ordonata descrescator dupa restanta + penalizari"
    wr.Range("A4:K4").Value = Array("Nr.", "Bloc", "Scara", "Ap.", "Proprietar", "Luni restante", "Cea mai veche restanta", "Restanta (scadenta depasita)", "Penalizari", "Lista curenta (nescadenta)", "Total datorat")
    TblHead wr, 4, 1, 11
    ReDim arr(1 To n, 1 To 11)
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
        arr(j, 8) = ovd(i)
        arr(j, 9) = pen(i)
        cur = rest(i) - ovd(i)
        If cur < 0 Then cur = 0
        arr(j, 10) = cur
        arr(j, 11) = ovd(i) + pen(i) + cur
    Next j
    wr.Range("A5").Resize(n, 11).Value = arr
    rw = n + 5
    wr.Cells(rw, 5).Value = "TOTAL (" & CStr(n) & " din " & CStr(m) & " apartamente)"
    For i = 8 To 11
        wr.Cells(rw, i).Formula = "=SUM(" & wr.Cells(5, i).Address(False, False) & ":" & wr.Cells(rw - 1, i).Address(False, False) & ")"
    Next i
    wr.Range(wr.Cells(5, 8), wr.Cells(rw, 11)).NumberFormat = "#,##0.00"
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 11)).Font.Bold = True
    wr.Range(wr.Cells(4, 1), wr.Cells(rw, 11)).Borders.LineStyle = 1
    wr.Columns(1).ColumnWidth = 5
    wr.Columns(2).ColumnWidth = 7
    wr.Columns(3).ColumnWidth = 7
    wr.Columns(4).ColumnWidth = 7
    wr.Columns(5).ColumnWidth = 30
    wr.Columns(6).ColumnWidth = 9
    wr.Columns(7).ColumnWidth = 24
    wr.Range(wr.Columns(8), wr.Columns(11)).ColumnWidth = 14
    wr.Range("H4:K4").WrapText = True
    wr.Rows(4).RowHeight = 48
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
Public Function RestLines(ByVal aid As Long, ByVal key As String, ByRef pv As Variant, ByVal r As Long, ByVal asOf As Date, _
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
Public Function RestPage(ByVal wt As Worksheet, ByVal rw As Long, ByVal aid As Long, ByRef pv As Variant, ByVal r As Long, ByVal restV As Double, ByVal penV As Double, ByVal asOf As Date) As Long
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
    wt.Cells(rw + 4, 1).Value = "Bloc " & VS(pv, r, 3) & ", scara " & VS(pv, r, 4) & ", apartament " & VS(pv, r, 5) & "  -  " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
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

Public Sub DoCentRest()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, k As Long, r As Long, ar As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim oT() As String, oD() As Date, oA() As Double, oP() As Double, oFnd() As Double, oPnz() As Double, nR As Long
    Dim wt As Worksheet, rw As Long, r1 As Long, nN As Long, sU As Double, sPn As Double, sF As Double, sA As Double, sP As Double, dif As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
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
Public Function SubPos(ByVal k As Long) As Long
    Select Case k
        Case 8: SubPos = 0
        Case 7: SubPos = 1
        Case 2: SubPos = 2
        Case 3: SubPos = 3
        Case 6: SubPos = 5
        Case 4: SubPos = 4
    End Select
End Function

Public Sub AcctHide()
    On Error Resume Next
    Ctl("frDp").Visible = False
    Ctl("frDc").Visible = False
    Ctl("frCs").Visible = False
    Ctl("frFp").Visible = False
    Ctl("frRg").Visible = False
    Ctl("frFz").Visible = False
    Ctl("frPl").Visible = False
    Ctl("frRr").Visible = False
    Ctl("frDpAp").Visible = False
    Ctl("frDbt").Visible = False
    Ctl("frIh").Visible = False
    PageVis ncIn, True
    On Error GoTo 0
End Sub

Public Sub StyleBtns()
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

Public Sub Do_btnInchide_Click()
    SaveData
    QuitExcel
    Unload frmProprietari
End Sub

' ============================================================
'  Chitante, dispozitii, registre de casa / banca / fonduri
' ============================================================

Public Function W99(ByVal n As Long, ByVal fem As Boolean) As String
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

Public Function W999(ByVal n As Long, ByVal fem As Boolean) As String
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

Public Function NrLitere(ByVal n As Long) As String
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

Public Function SumaLitere(ByVal x As Double) As String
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

Public Function NextNo(ByVal wsn As String, ByVal aid As Long, ByVal cAn As Long, ByVal cNr As Long, ByVal an As Long, ByVal cTip As Long, ByVal tip As String) As Long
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

' ============================================================
'  Seria si numerotarea chitantelor (Setari contabile, sectiunea 6)
'  SH_CH col 20 = seria, col 21 = perioada numerotarii (anul, sau 0 = fara resetare anuala).
'  Chitantele vechi (fara coloanele 20-21): seria CH, numerotare pe an.
' ============================================================

Public Function ChSerie(ByVal aid As Long) As String
    ChSerie = UCase$(Trim$(SetFrom(SetAll(aid), "ch_serie", "CH")))
    If ChSerie = "" Then ChSerie = "CH"
End Function

Public Function ChStart(ByVal aid As Long) As Long
    Dim t As String
    t = SetFrom(SetAll(aid), "ch_start", "1")
    If IsInt(t) Then ChStart = CLng(t)
    If ChStart < 1 Then ChStart = 1
End Function

Public Function ChReset(ByVal aid As Long) As Boolean
    ChReset = (SetFrom(SetAll(aid), "ch_reset", "1") <> "0")
End Function

Public Function ChRowSer(ByRef v As Variant, ByVal r As Long) As String
    ChRowSer = VS(v, r, 20)
    If ChRowSer = "" Then ChRowSer = "CH"
End Function

Public Function ChRowSeg(ByRef v As Variant, ByVal r As Long) As Long
    If VS(v, r, 21) = "" Then ChRowSeg = CLng(VD(v, r, 5)) Else ChRowSeg = CLng(VD(v, r, 21))
End Function

Public Sub ChColsEnsure()
    Dim ws As Worksheet
    Set ws = DbWb.Worksheets(SH_CH)
    If CellS(ws, 1, 20) = "" Then
        ws.Cells(1, 20).Value = "Serie"
        ws.Cells(1, 21).Value = "Perioada numerotarii (an; 0 = continua)"
        ws.Range(ws.Cells(1, 20), ws.Cells(1, 21)).Font.Bold = True
    End If
End Sub

' Urmatorul numar din seria curenta: cel mai mare numar folosit in aceeasi serie si perioada + 1,
' dar nu mai mic decat primul numar din setari (chitantier nou).
Public Function ChNext(ByVal aid As Long, ByVal an As Long, ByRef ser As String, ByRef seg As Long, ByRef nrc As String) As Long
    Dim v As Variant, n As Long, r As Long, mx As Long
    ser = ChSerie(aid)
    If ChReset(aid) Then seg = an Else seg = 0
    n = LoadBlk(DbWb.Worksheets(SH_CH), v, 21)
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) And VS(v, r, 3) = "CH" Then
            If ChRowSer(v, r) = ser And ChRowSeg(v, r) = seg Then
                If CLng(VD(v, r, 4)) > mx Then mx = CLng(VD(v, r, 4))
            End If
        End If
    Next r
    ChNext = mx + 1
    If ChNext < ChStart(aid) Then ChNext = ChStart(aid)
    nrc = ser & " " & CStr(ChNext)
    If seg > 0 Then nrc = nrc & "/" & CStr(an)
End Function

Public Sub ChSerLoad(ByVal aid As Long)
    SetT "txtChSer", ChSerie(aid)
    SetT "txtChNr0", CStr(ChStart(aid))
    Ctl("chkChRes").Value = ChReset(aid)
    ChSerInfo aid
End Sub

Public Sub ChSerInfo(ByVal aid As Long)
    Dim ser As String, seg As Long, nrc As String
    On Error Resume Next
    ChNext aid, Year(Date), ser, seg, nrc
    Ctl("lblChSerInf").Caption = "Urmatoarea chitanta: " & nrc
End Sub

Public Sub Do_btnChSer_Click()
    Dim aid As Long, s As String, t As String, k As Long, ch As String
    aid = SelAsId()
    If aid = 0 Then
        StMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    s = UCase$(Trim$(Gt("txtChSer")))
    If s = "" Or Len(s) > 12 Then
        StMsg "Seria chitantelor: intre 1 si 12 caractere (litere si cifre).", False
        Exit Sub
    End If
    For k = 1 To Len(s)
        ch = Mid$(s, k, 1)
        If Not (ch Like "[A-Z]" Or ch Like "[0-9]" Or ch = "-") Then
            StMsg "Seria chitantelor poate contine doar litere (fara diacritice), cifre si cratima.", False
            Exit Sub
        End If
    Next k
    t = Trim$(Gt("txtChNr0"))
    If Not IsInt(t) Then
        StMsg "Primul numar al chitantelor trebuie sa fie un numar intreg (de exemplu 1).", False
        Exit Sub
    End If
    If CLng(t) < 1 Then
        StMsg "Primul numar al chitantelor trebuie sa fie cel putin 1.", False
        Exit Sub
    End If
    SetPut aid, "ch_serie", s
    SetPut aid, "ch_start", CStr(CLng(t))
    SetPut aid, "ch_reset", IIf(Ctl("chkChRes").Value, "1", "0")
    ChSerLoad aid
    StMsg "Seria chitantelor salvata. " & Ctl("lblChSerInf").Caption & IIf(Ctl("chkChRes").Value, " (numerotarea reincepe de la " & CLng(t) & " in fiecare an).", " (numerotarea continua de la un an la altul).") , True
End Sub

Public Sub AutoReg()
    Dim aid As Long
    On Error Resume Next
    aid = SelAsId()
    Application.ScreenUpdating = False
    If aid > 0 Then BuildRegistre aid
    Application.ScreenUpdating = True
    On Error GoTo 0
End Sub

Public Function AsInfo(ByVal aid As Long) As String
    Dim ar As Long, s As String
    ar = AsRowOf(aid)
    s = CellS(WsA(), ar, 4)
    If CellS(WsA(), ar, 5) <> "" Then s = s & ", " & CellS(WsA(), ar, 5)
    If CellS(WsA(), ar, 3) <> "" Then s = "CUI " & CellS(WsA(), ar, 3) & "  |  " & s
    AsInfo = s
End Function

Public Sub RefreshInPl()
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

Public Function InAmt(ByVal nm As String, ByRef bad As Boolean) As Double
    If Gt(nm) = "" Then Exit Function
    If Not IsNum(Gt(nm)) Then
        bad = True
        Exit Function
    End If
    InAmt = ToD(Gt(nm))
    If InAmt < 0 Then bad = True
End Function

' lunile de intretinere neachitate (dupa alocarea platilor anterioare pe cea mai veche datorie), in ordinea scadentei
Public Function InMonthsDue(ByVal aid As Long, ByVal key As String, ByRef mT() As String, ByRef mU() As Double) As Long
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
        cA(nC) = CurDebt(aid, pv, r, ds, cD(nC), cT(nC))
        If cA(nC) > 0 Then nC = nC + 1
    End If
    nl = LoadBlk(DbWb.Worksheets(SH_LG), lv, 5)
    For i = 2 To nl
        If VS(lv, i, 1) = CStr(aid) And VS(lv, i, 3) = key Then
            If VDt(lv, i, 2, dd) And nC < 400 Then
                lbl = "Intretinere " & MonRo(Month(dd)) & " " & CStr(Year(dd))
                dd = ListDue(aid, dd, zs)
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

'  Cat a mai ramas de incasat din fondul restant preluat la inceput (col. 28 rulment / 29 reparatii):
'  platile la fond din chitante (neanulate, pana azi) acopera intai restantul preluat.
Public Function FondOpenDue(ByVal aid As Long, ByVal key As String, ByVal openAmt As Double, ByVal colCh As Long) As Double
    Dim cv As Variant, nc As Long, r As Long, pd As Date, paid As Double
    If openAmt <= 0.005 Then Exit Function
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 19)
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 7) = key And VS(cv, r, 16) = "" Then
            If VDt(cv, r, 6, pd) Then
                If pd <= Date Then paid = paid + VD(cv, r, colCh)
            End If
        End If
    Next r
    FondOpenDue = Round(openAmt - paid, 2)
    If FondOpenDue < 0 Then FondOpenDue = 0
End Function

' ---------------- Incasare dinamica: datoriile apartamentului din lista de plata ----------------

Public Sub ChAddRow(ByVal l As Object, ByVal ty As String, ByVal ds As String, ByVal lb As String, ByVal due As Double, ByVal kind As String)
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

Public Sub ChMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblChMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblChMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblChMsg").Caption = t
End Sub

Public Sub ChLoad()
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
    If inCur >= 0 And inCur < m Then
        q = FondOpenDue(aid, key, VD(pv, rws(inCur), 28), 12)
        If q > 0.005 Then ChAddRow l, "R", "Fond de rulment restant (preluat la inceput)", "Fond de rulment restant preluat", q, "Fond rulment"
        q = FondOpenDue(aid, key, VD(pv, rws(inCur), 29), 13)
        If q > 0.005 Then ChAddRow l, "P", "Fond de reparatii restant (preluat la inceput)", "Fond de reparatii restant preluat", q, "Fond reparatii"
    End If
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
    Ctl("lblChInfo").Caption = "Data chitantei: " & IIf(Gt("txtInData") = "", Format$(Date, "dd.mm.yyyy"), Gt("txtInData")) & "   |   Modalitate: " & Ctl("cboInMod").Text & TextC("ChLoad_001")
    ChMsg "", True
    ChSyncPrev
    ChSummary
    busy = old
End Sub

' aloca suma bifata: lunile mai vechi se bifeaza impreuna cu cele mai noi, iar sumele implicite sunt datoriile
Public Sub ChCascade(ByVal i As Long)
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

Public Function ChCompute(ByRef aI As Double, ByRef aR As Double, ByRef aP As Double, ByRef aZ As Double, _
                           ByRef av As Double, ByRef dt As String, ByRef er As String) As Boolean
    Dim l As Object, i As Long, a As Double, lastI As Long, prim As Double, sRows As Double, s As String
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
    s = ChAlloc(chMT, chMU, chNM, aI, av)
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

' imparte suma de intretinere pe lunile datorate (cea mai veche prima); intoarce randurile pentru "Reprezentand"
' si in av ce ramane (avans cote intretinere)
Public Function ChAlloc(ByRef mT() As String, ByRef mU() As Double, ByVal nM As Long, ByVal aI As Double, ByRef av As Double) As String
    Dim i As Long, rmn As Double, take As Double, s As String
    av = 0
    rmn = aI
    For i = 0 To nM - 1
        If rmn > 0.005 Then
            take = mU(i)
            If take > rmn Then take = rmn
            s = s & mT(i) & ": " & Format$(take, "0.00") & " lei"
            If take < mU(i) - 0.005 Then s = s & " (plata partiala, ramas " & Format$(mU(i) - take, "0.00") & " lei)"
            s = s & vbLf
            rmn = rmn - take
        End If
    Next i
    If rmn > 0.005 Then av = Round(rmn, 2)
    ChAlloc = s
End Function

' "Reprezentand" pentru o incasare fara lista de bifat (import): intretinerea pe lunile datorate, apoi fondurile si penalizarile
Public Function ChDetailFor(ByVal aid As Long, ByVal key As String, ByVal aI As Double, ByVal aR As Double, ByVal aP As Double, _
                            ByVal aZ As Double, ByRef av As Double) As String
    Dim mT() As String, mU() As Double, nM As Long, s As String
    nM = InMonthsDue(aid, key, mT, mU)
    s = ChAlloc(mT, mU, nM, aI, av)
    If aR > 0.005 Then s = s & "Fond de rulment: " & Format$(aR, "0.00") & " lei" & vbLf
    If aP > 0.005 Then s = s & "Fond de reparatii: " & Format$(aP, "0.00") & " lei" & vbLf
    If aZ > 0.005 Then s = s & "Penalizari de intarziere: " & Format$(aZ, "0.00") & " lei" & vbLf
    If av > 0 Then s = s & "Avans cote intretinere: " & Format$(av, "0.00") & " lei" & vbLf
    If Len(s) > 0 Then s = Left$(s, Len(s) - 1)
    ChDetailFor = s
End Function

' scrie chitanta (sau incasarea prin banca) si incasarile ei pe tipuri; intoarce randul din foaia CHITANTE
Public Function ChSave(ByVal aid As Long, ByVal key As String, ByVal pl As String, ByVal dt As Date, ByVal mo As String, _
                       ByVal nr As Long, ByVal nrc As String, ByVal ser As String, ByVal seg As Long, _
                       ByVal aI As Double, ByVal aR As Double, ByVal aP As Double, ByVal aZ As Double, _
                       ByVal det As String, ByVal obs As String) As Long
    Dim ws As Worksheet, wi As Worksheet, rr As Long, tot As Double, k As Long, tp As Variant, am As Variant, sm As Double
    tot = Round(aI + aR + aP + aZ, 2)
    Set ws = DbWb.Worksheets(SH_CH)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = NewId(ws)
    ws.Cells(rr, 2).Value = aid
    ws.Cells(rr, 3).Value = IIf(IsCashTxt(mo), "CH", "BANCA")
    ws.Cells(rr, 4).Value = nr
    ws.Cells(rr, 5).Value = Year(dt)
    ws.Cells(rr, 6).Value = dt
    ws.Cells(rr, 6).NumberFormat = "dd.mm.yyyy"
    ws.Cells(rr, 7).NumberFormat = "@"
    ws.Cells(rr, 7).Value = key
    ws.Cells(rr, 8).Value = pl
    ws.Cells(rr, 9).Value = tot
    ws.Cells(rr, 10).Value = SumaLitere(tot)
    ws.Cells(rr, 11).Value = aI
    ws.Cells(rr, 12).Value = aR
    ws.Cells(rr, 13).Value = aP
    ws.Cells(rr, 14).Value = aZ
    ws.Cells(rr, 15).Value = mo
    ws.Cells(rr, 17).Value = obs
    ws.Cells(rr, 18).Value = nrc
    ws.Cells(rr, 19).Value = det
    If IsCashTxt(mo) Then
        ws.Cells(rr, 20).Value = ser
        ws.Cells(rr, 21).Value = seg
    End If
    ws.Range(ws.Cells(rr, 9), ws.Cells(rr, 9)).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 11), ws.Cells(rr, 14)).NumberFormat = "0.00"
    ChSave = rr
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
            wi.Cells(rr, 3).Value = key
            wi.Cells(rr, 4).Value = dt
            wi.Cells(rr, 4).NumberFormat = "dd.mm.yyyy"
            wi.Cells(rr, 5).Value = sm
            wi.Cells(rr, 5).NumberFormat = "0.00"
            wi.Cells(rr, 6).Value = CStr(tp(k))
            wi.Cells(rr, 7).Value = nrc
            wi.Cells(rr, 8).Value = mo
            wi.Cells(rr, 9).Value = obs
        End If
    Next k
End Function

Public Sub ChSummary()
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
Public Sub ChSyncPrev()
    Dim j As Long, l As Object
    Set l = Ctl("lstChDat")
    For j = 0 To chN - 1
        chPrev(j) = l.Selected(j)
    Next j
End Sub

Public Function ChChanged() As Long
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

Public Sub ChProcess()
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

Public Sub Do_lstChDat_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ChProcess
End Sub

Public Sub Do_lstChDat_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ChProcess
End Sub

Public Sub Do_txtChSuma_Change()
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

Public Sub Do_txtChPrim_Change()
    If busy Then Exit Sub
    ChSummary
End Sub

Public Sub Do_btnChAll_Click()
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

Public Sub Do_btnChNone_Click()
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

Public Sub Do_btnChBack_Click()
    Ctl("frCh").Visible = False
    PageVis ncIn, True
    RefreshIn
End Sub

Public Sub Do_btnInAdd_Click()
    If SelAsId() = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If inCur < 0 Or inCur >= inN Then
        InMsg "Alege mai intai apartamentul din lista din dreapta.", False
        Exit Sub
    End If
    ChLoad
    PageVis ncIn, False
    Ctl("frCh").Visible = True
    Ctl("frCh").ZOrder 0
End Sub

Public Sub Do_btnInDel_Click()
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
    If PerLockMsg(SelAsId(), CellDate(ws, inPlRw(i), 6)) <> "" Then
        InMsg PerLockMsg(SelAsId(), CellDate(ws, inPlRw(i), 6)), False
        Exit Sub
    End If
    If MsgRo("Anulezi chitanta " & nrc & "? Numarul ei ramane in registru, marcat ANULATA.", vbYesNo + vbQuestion, "Anulare chitanta") = vbNo Then Exit Sub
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

Public Sub PrintHead(ByVal wt As Worksheet, ByVal aid As Long, ByVal titlu As String, ByVal nr As String, ByVal dt As String, Optional ByVal c0 As Long = 1)
    wt.Cells(1, c0).Value = CellS(WsA(), AsRowOf(aid), 2)
    wt.Cells(1, c0).Font.Bold = True
    wt.Cells(1, c0).Font.Size = 14
    wt.Cells(2, c0).Value = AsInfo(aid)
    wt.Cells(2, c0).Font.Size = 9
    If CellS(WsA(), AsRowOf(aid), 10) <> "" Then wt.Cells(3, c0).Value = "IBAN: " & CellS(WsA(), AsRowOf(aid), 10)
    wt.Cells(3, c0).Font.Size = 9
    wt.Cells(5, c0).Value = titlu & " Nr. " & nr
    wt.Cells(5, c0).Font.Bold = True
    wt.Cells(5, c0).Font.Size = 16
    wt.Cells(6, c0).Value = "Data: " & dt
End Sub

Public Sub Do_btnInTip_Click()
    Dim i As Long, r As Long
    If inCur < 0 Then
        InMsg "Alege apartamentul si chitanta de tiparit.", False
        Exit Sub
    End If
    i = Ctl("lstInPl").ListIndex
    If i < 0 Then
        InMsg "Alege din lista de jos chitanta de tiparit.", False
        Exit Sub
    End If
    r = inPlRw(i)
    If CellS(DbWb.Worksheets(SH_CH), r, 3) = "BANCA" Then
        InMsg "Incasarea prin banca nu are chitanta; documentul ei este " & CellS(DbWb.Worksheets(SH_CH), r, 18) & ".", False
        Exit Sub
    End If
    InMsg ChPrint(r, SelAsId()), True
End Sub

' Pregateste foaia TIPAR_CHITANTA pentru chitanta din randul r (SH_CH) si deschide previzualizarea.
' Formatul "3 exemplare pe A4" pune aceeasi chitanta de 3 ori, una langa alta, pe A4 orizontal.
Public Function ChPrint(ByVal r As Long, ByVal aid As Long) As String
    Dim ws As Worksheet, wt As Worksheet, mm As Double, k As Long, c0 As Long, nx As Long, lr As Long, rr As Long
    mm = FmtMm(False)
    FastOn
    On Error GoTo eh
    Set ws = DbWb.Worksheets(SH_CH)
    DbWb.Activate
    If SheetExists("TIPAR_CHITANTA") Then
        Set wt = DbWb.Worksheets("TIPAR_CHITANTA")
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = "TIPAR_CHITANTA"
    End If
    wt.Cells.Clear
    wt.Cells.UnMerge
    wt.Rows.RowHeight = wt.StandardHeight
    wt.Columns.ColumnWidth = wt.StandardWidth
    If mm >= 297 Then nx = 3 Else nx = 1
    For k = 1 To nx
        c0 = 1 + (k - 1) * 5
        lr = ChBuild(wt, ws, r, aid, c0, (nx > 1))
        If nx > 1 Then wt.Cells(4, c0 + 2).Value = "Exemplarul " & CStr(k)
    Next k
    If nx > 1 Then
        ChRowFit wt, lr
        For k = 1 To nx - 1
            c0 = 1 + (k - 1) * 5
            wt.Columns(c0 + 3).ColumnWidth = 2
            wt.Columns(c0 + 4).ColumnWidth = 2
            For rr = 1 To lr
                With wt.Cells(rr, c0 + 3).Borders(10)
                    .LineStyle = -4115
                    .Weight = 2
                    .Color = RGB(150, 150, 150)
                End With
            Next rr
        Next k
    End If
    On Error Resume Next
    With wt.PageSetup
        If nx > 1 Then
            .PaperSize = 9
            .Orientation = 2
            .LeftMargin = Application.InchesToPoints(0.3)
            .RightMargin = Application.InchesToPoints(0.3)
            .TopMargin = Application.InchesToPoints(0.4)
            .BottomMargin = Application.InchesToPoints(0.5)
        Else
            If mm >= 148 Then .PaperSize = IIf(mm >= 200, 9, 11)
            .Orientation = IIf(mm >= 200, 1, 2)
        End If
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
    On Error GoTo eh
    If mm < 148 Then ThermalFit wt, mm
    DbWb.Activate: wt.Activate
    wt.Range("A1").Select
    FastOff
    ChPrint = "Chitanta (" & FmtName(False) & ") este in foaia TIPAR_CHITANTA" & PrTail(PrintDirect(wt)) & "."
    Exit Function
eh:
    FastReset
    ChPrint = "Eroare la tiparire: " & Err.Description
End Function

' Scrie o chitanta incepand cu coloana c0; ingust = varianta pentru 3 exemplare pe A4. Intoarce ultimul rand.
Private Function ChBuild(ByVal wt As Worksheet, ByVal ws As Worksheet, ByVal r As Long, ByVal aid As Long, ByVal c0 As Long, ByVal ingust As Boolean) As Long
    Dim rw As Long, s As String, dl() As String, k As Long, c2 As Long, x As Variant
    c2 = c0 + 2
    If ingust Then
        wt.Columns(c0).ColumnWidth = 24
        wt.Columns(c0 + 1).ColumnWidth = 9
        wt.Columns(c2).ColumnWidth = 12
    Else
        wt.Columns(c0).ColumnWidth = 34
        wt.Columns(c0 + 1).ColumnWidth = 24
        wt.Columns(c2).ColumnWidth = 24
    End If
    PrintHead wt, aid, "CHITANTA", CellS(ws, r, 18), DtTxt(ws, r, 6), c0
    If ingust Then wt.Cells(5, c0).Font.Size = 13
    If CellS(ws, r, 16) <> "" Then
        wt.Cells(6, c2).Value = "ANULATA"
        wt.Cells(6, c2).Font.Bold = True
        wt.Cells(6, c2).Font.Color = RGB(190, 0, 0)
    End If
    wt.Cells(8, c0).Value = "Am primit de la: " & CellS(ws, r, 8)
    wt.Cells(9, c0).Value = "Bloc " & Replace(Replace(CellS(ws, r, 7), "|", ", scara ", 1, 1), "|", ", apartamentul ", 1, 1)
    wt.Cells(11, c0).Value = "Suma de: " & Format$(CellD(ws, r, 9), "0.00") & " lei"
    wt.Cells(11, c0).Font.Bold = True
    wt.Cells(11, c0).Font.Size = IIf(ingust, 12, 13)
    wt.Cells(12, c0).Value = "adica: " & CellS(ws, r, 10)
    rw = 14
    wt.Cells(rw, c0).Value = "Reprezentand:"
    wt.Cells(rw, c0).Font.Bold = True
    If CellS(ws, r, 19) <> "" Then
        dl = Split(CellS(ws, r, 19), vbLf)
        For k = 0 To UBound(dl)
            rw = rw + 1
            wt.Range(wt.Cells(rw, c0), wt.Cells(rw, c2)).Merge
            wt.Cells(rw, c0).Value = "  - " & dl(k)
            If Left$(dl(k), 22) = "Avans cote intretinere" Then wt.Cells(rw, c0).Font.Bold = True
            wt.Cells(rw, c0).WrapText = True
            wt.Cells(rw, c0).VerticalAlignment = -4160
            If Not ingust And Len(dl(k)) > 62 Then wt.Rows(rw).RowHeight = 28
        Next k
    Else
        For Each x In Array(Array(11, "  Cota de intretinere"), Array(12, "  Fond de rulment"), Array(13, "  Fond de reparatii"), Array(14, "  Penalizari de intarziere"))
            If CellD(ws, r, CLng(x(0))) > 0 Then
                rw = rw + 1
                wt.Cells(rw, c0).Value = CStr(x(1))
                wt.Cells(rw, c2).Value = ws.Cells(r, CLng(x(0))).Value
                wt.Cells(rw, c2).NumberFormat = "0.00"
            End If
        Next x
    End If
    s = CellS(ws, r, 17)
    If s <> "" Then wt.Cells(rw + 1, c0).Value = "Observatii: " & s
    wt.Cells(rw + 3, c0).Value = "Modalitate: " & CellS(ws, r, 15)
    wt.Cells(rw + 5, c0).Value = "Administrator / casier: " & RolName(aid, "adm")
    If ingust Then
        wt.Cells(rw + 7, c0).Value = "Semnatura si stampila: ____________"
        ChBuild = rw + 7
        ChWrap wt, c0, Array(1, 2, 3, 5, 8, 9, 11, 12, rw + 1, rw + 3, rw + 5, rw + 7)
    Else
        wt.Cells(rw + 5, c2).Value = "Semnatura si stampila"
        ChBuild = rw + 5
    End If
End Function

' Varianta ingusta: randurile de text ocupa toata latimea chitantei, cu trecere pe randul urmator.
Private Sub ChWrap(ByVal wt As Worksheet, ByVal c0 As Long, ByVal rws As Variant)
    Dim x As Variant
    For Each x In rws
        If CStr(wt.Cells(CLng(x), c0).Value) <> "" Then
            wt.Range(wt.Cells(CLng(x), c0), wt.Cells(CLng(x), c0 + 2)).Merge
            wt.Cells(CLng(x), c0).WrapText = True
            wt.Cells(CLng(x), c0).VerticalAlignment = -4160
        End If
    Next x
End Sub

' Inaltimea randurilor cu text unit (dupa lungimea textului din primul exemplar, latime 45 caractere).
Private Sub ChRowFit(ByVal wt As Worksheet, ByVal lr As Long)
    Dim rr As Long, n As Long, fs As Double, cap As Long
    For rr = 1 To lr
        If wt.Cells(rr, 1).MergeCells And CStr(wt.Cells(rr, 1).Value) <> "" Then
            fs = wt.Cells(rr, 1).Font.Size
            cap = Int(45 * 11 / fs)
            n = -Int(-Len(CStr(wt.Cells(rr, 1).Value)) / cap)
            If n < 1 Then n = 1
            wt.Rows(rr).RowHeight = n * fs * 1.32 + 2
        End If
    Next rr
End Sub

Public Sub DpMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblDpMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblDpMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblDpMsg").Caption = t
End Sub

Public Sub RefreshDp()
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
    DpFaFill (Ctl("cboDpTip").Text = "Restituire de la furnizor")
    Ctl("cboDpPers").Clear
    Ctl("cboDpPers").AddItem "(alta persoana / firma)"
    np = SortedApts(aid, dpPv, dpPr)
    dpPn = np
    dpApOn = False
    AcctFill "cboDpMod", aid, "Numerar"
    AcctFill "cboDpCont2", aid, ""
    For r = 1 To np
        Ctl("cboDpPers").AddItem "Bloc " & VS(dpPv, dpPr(r - 1), 3) & " / scara " & VS(dpPv, dpPr(r - 1), 4) & " / apartament " & VS(dpPv, dpPr(r - 1), 5) & " - " & Trim$(VS(dpPv, dpPr(r - 1), 6) & " " & VS(dpPv, dpPr(r - 1), 7))
    Next r
    Ctl("cboDpPers").ListIndex = 0
    If Gt("txtDpData") = "" Then SetT "txtDpData", Format$(Date, "dd.mm.yyyy")
    busy = old
End Sub

' facturile din lista dispozitiei: cu sold de plata (neg = False) sau achitate peste suma facturii,
' inclusiv notele de credit, adica bani de primit inapoi de la furnizor (neg = True)
Public Sub DpFaFill(ByVal neg As Boolean)
    Dim aid As Long, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double, fn As Collection, r As Long, n As Long, sd As Double, old As Boolean
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("cboDpFa").Clear
    ReDim dpFa(0 To 0)
    Ctl("cboDpFa").AddItem "(fara factura)"
    Ctl("cboDpFa").ListIndex = 0
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 Then
        paid = PaidArr(fv, nf, pv, np)
        Set fn = FzNames()
        ReDim dpFa(0 To nf)
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then
                sd = Round(VD(fv, r, 9) - paid(r), 2)
                If (Not neg And sd > 0.005) Or (neg And sd < -0.005) Then
                    n = n + 1
                    dpFa(n) = r
                    Ctl("cboDpFa").AddItem VS(fv, r, 5) & " | " & FzNm(fn, VS(fv, r, 4)) & " | " & VS(fv, r, 8) & IIf(neg, " | de primit inapoi " & Format$(-sd, "0.00"), " | sold " & Format$(sd, "0.00"))
                End If
            End If
        Next r
    End If
    Ctl("lbDp7").Caption = IIf(neg, "Factura / nota de credit cu bani de primit inapoi", "Factura de achitat (doar la plata)")
    busy = old
End Sub

' avansul (suma platita in plus) al apartamentului cu indexul i din lista dispozitiei
Public Function AvansOf(ByVal aid As Long, ByVal i As Long) As Double
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    If i < 1 Or i > dpPn Then Exit Function
    CalcRest aid, DateSerial(2100, 1, 1), Date, dpPv, dpPr, dpPn, rest, pen, tc, tp
    If rest(i) < -0.005 Then AvansOf = Round(-rest(i), 2)
End Function

Public Sub Do_cboDpPers_Change()
    Dim i As Long, r As Long, av As Double
    If busy Then Exit Sub
    DpFondUi
    i = Ctl("cboDpPers").ListIndex
    If i <= 0 Then Exit Sub
    r = dpPr(i - 1)
    If Ctl("cboDpTip").Text = "Restituire avans proprietar" Then
        av = AvansOf(SelAsId(), i)
        SetT "txtDpSuma", Format$(av, "0.00")
        SetT "txtDpExp", "Restituire avans intretinere"
        DpMsg IIf(av > 0, "Avans de restituit: " & Format$(av, "0.00") & " lei.", "Apartamentul nu are avans de restituit."), (av > 0)
    End If
    SetT "txtDpBen", Trim$(VS(dpPv, r, 6) & " " & VS(dpPv, r, 7))
    SetT "txtDpCui", VS(dpPv, r, 8)
    busy = True
    Ctl("cboDpCal").Text = "Proprietar - bloc " & VS(dpPv, r, 3) & ", scara " & VS(dpPv, r, 4) & ", apartament " & VS(dpPv, r, 5)
    busy = False
End Sub

Public Sub Do_btnInDsp_Click()
    If SelAsId() = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    RefreshDp
    DpFondUi
    DpMsg "", True
    PageVis ncIn, False
    Ctl("frDp").Visible = True
    Ctl("frDp").ZOrder 0
End Sub

Public Sub Do_btnDpClose_Click()
    Ctl("frDp").Visible = False
    PageVis ncIn, True
    RefreshIn
End Sub

Public Sub Do_cboDpTip_Change()
    Dim tp As String, trf As Boolean, i As Long, dbt As Boolean
    If busy Then Exit Sub
    tp = Ctl("cboDpTip").Text
    trf = (tp = "Transfer intre conturi")
    dbt = (tp = "Recuperare de la debitor")
    If (tp = "Restituire de la furnizor") <> (InStr(Ctl("lbDp7").Caption, "inapoi") > 0) Then DpFaFill (tp = "Restituire de la furnizor")
    If tp = "Restituire avans proprietar" Then
        busy = True
        Ctl("cboDpFa").ListIndex = 0
        Ctl("cboDpFond").ListIndex = 0
        Ctl("cboDpCal").Text = "Proprietar"
        busy = False
        DpMsg "Alege proprietarul din lista: suma propusa este avansul lui.", True
    ElseIf tp = "Restituire de la furnizor" Then
        busy = True
        Ctl("cboDpFond").ListIndex = 0
        Ctl("cboDpCal").Text = "Furnizor"
        busy = False
        DpMsg "Alege factura sau nota de credit pentru care furnizorul da banii inapoi.", True
    End If
    Ctl("lbDp7").Visible = Not trf And Not dbt
    Ctl("cboDpFa").Visible = Not trf And Not dbt
    Ctl("lbDpK").Visible = trf
    Ctl("cboDpCont2").Visible = trf
    Ctl("lbDpD").Visible = dbt
    Ctl("cboDpDbt").Visible = dbt
    If dbt Then
        busy = True
        Ctl("cboDpFa").ListIndex = 0
        Ctl("cboDpFond").ListIndex = 0
        DpDbtFill SelAsId()
        busy = False
        DpMsg "Alege debitorul: suma propusa este ce mai are de dat. Banii intra in casa sau in contul ales si scad debitorul.", True
    End If
    If tp = "Incasare" Then
        busy = True
        Ctl("cboDpFa").ListIndex = 0
        Ctl("cboDpFond").ListIndex = 0
        busy = False
    ElseIf tp = "Depunere in banca" Or tp = "Ridicare din banca" Or trf Then
        busy = True
        Ctl("cboDpFa").ListIndex = 0
        Ctl("cboDpFond").ListIndex = 0
        ' operatiile cu banca se fac pe un cont, nu in numerar
        If IsCashTxt(Ctl("cboDpMod").Text) And Ctl("cboDpMod").ListCount > 1 Then Ctl("cboDpMod").ListIndex = 1
        SetT "txtDpBen", Ctl("cboDpMod").Text
        If trf Then
            For i = 0 To Ctl("cboDpCont2").ListCount - 1
                If Ctl("cboDpCont2").List(i) <> Ctl("cboDpMod").Text Then
                    Ctl("cboDpCont2").ListIndex = i
                    Exit For
                End If
            Next i
        End If
        If tp = "Depunere in banca" Then
            SetT "txtDpExp", "Depunere numerar in contul asociatiei (art. 67 alin. 2 Legea 196/2018)"
        ElseIf trf Then
            SetT "txtDpExp", "Transfer intre conturile asociatiei"
        Else
            SetT "txtDpExp", TextC("Do_cboDpTip_Change_001")
        End If
        busy = False
    End If
    DpFondUi
End Sub

' butonul "Apartamentele care platesc" apare doar la plata din fondul de rulment / reparatii fara proprietar ales;
' destinatia se alege doar la fondul de penalizari
Public Sub DpFondUi()
    Dim fd As String, pl As Boolean
    fd = Ctl("cboDpFond").Text
    pl = (Ctl("cboDpTip").Text = "Plata")
    Ctl("lbDp9").Visible = (fd = "Fond penalizari")
    Ctl("cboDpDest").Visible = (fd = "Fond penalizari")
    Ctl("btnDpAp").Visible = pl And (fd = "Fond rulment" Or fd = "Fond reparatii") And Ctl("cboDpPers").ListIndex <= 0
    If Not Ctl("btnDpAp").Visible Then Ctl("frDpAp").Visible = False
End Sub

Public Sub Do_cboDpFond_Change()
    If busy Then Exit Sub
    DpFondUi
End Sub

' ---- apartamentele care suporta o plata din fond ----
Public Sub Do_btnDpAp_Click()
    Dim i As Long, r As Long, old As Boolean, c As Object, bl As Collection, sc As Collection, kb As String, ks As String
    old = busy
    busy = True
    Set c = Ctl("lstDpAp")
    c.Clear
    For i = 1 To dpPn
        r = dpPr(i - 1)
        c.AddItem VS(dpPv, r, 3)
        c.List(i - 1, 1) = VS(dpPv, r, 4)
        c.List(i - 1, 2) = VS(dpPv, r, 5)
        c.List(i - 1, 3) = Trim$(VS(dpPv, r, 6) & " " & VS(dpPv, r, 7))
        c.List(i - 1, 4) = Format$(VD(dpPv, r, 14), "0.0000")
        If dpApOn Then
            c.Selected(i - 1) = (dpAp(i) > 0)
        Else
            c.Selected(i - 1) = True
        End If
    Next i
    Set c = Ctl("cboDpApFil")
    c.Clear
    c.AddItem "(alege o grupa de apartamente)"
    c.AddItem "Toate apartamentele"
    Set bl = New Collection
    Set sc = New Collection
    On Error Resume Next
    For i = 1 To dpPn
        r = dpPr(i - 1)
        kb = "Bloc " & VS(dpPv, r, 3)
        ks = kb & " / Scara " & VS(dpPv, r, 4)
        bl.Add kb, kb
        sc.Add ks, ks
    Next i
    On Error GoTo 0
    For i = 1 To bl.Count
        c.AddItem bl(i)
    Next i
    If sc.Count > bl.Count Then
        For i = 1 To sc.Count
            c.AddItem sc(i)
        Next i
    End If
    c.ListIndex = 0
    busy = old
    DpApCalc
    Ctl("frDpAp").Visible = True
    Ctl("frDpAp").ZOrder 0
End Sub

Public Sub DpApMark(ByVal v As Boolean)
    Dim i As Long, old As Boolean
    old = busy
    busy = True
    For i = 0 To Ctl("lstDpAp").ListCount - 1
        Ctl("lstDpAp").Selected(i) = v
    Next i
    busy = old
    DpApCalc
End Sub

Public Sub Do_cboDpApFil_Change()
    Dim i As Long, r As Long, t As String, old As Boolean, kb As String, ks As String
    If busy Then Exit Sub
    t = Ctl("cboDpApFil").Text
    If Ctl("cboDpApFil").ListIndex <= 0 Then Exit Sub
    old = busy
    busy = True
    For i = 1 To dpPn
        r = dpPr(i - 1)
        kb = "Bloc " & VS(dpPv, r, 3)
        ks = kb & " / Scara " & VS(dpPv, r, 4)
        Ctl("lstDpAp").Selected(i - 1) = (t = "Toate apartamentele" Or t = kb Or t = ks)
    Next i
    busy = old
    DpApCalc
End Sub

' imparte suma dispozitiei pe apartamentele bifate, dupa cota parte (la cota zero: in parti egale)
Public Function DpApShares(ByVal sm As Double, ByRef sel() As Boolean, ByRef sh() As Double) As Long
    Dim i As Long, tc As Double, n As Long, lastI As Long, acc As Double
    ReDim sh(1 To IIf(dpPn > 0, dpPn, 1))
    For i = 1 To dpPn
        If sel(i) Then
            n = n + 1
            tc = tc + VD(dpPv, dpPr(i - 1), 14)
            lastI = i
        End If
    Next i
    If n = 0 Then Exit Function
    For i = 1 To dpPn
        If sel(i) Then
            If tc > 0 Then
                sh(i) = Round(sm * VD(dpPv, dpPr(i - 1), 14) / tc, 2)
            Else
                sh(i) = Round(sm / n, 2)
            End If
            acc = acc + sh(i)
        End If
    Next i
    sh(lastI) = Round(sh(lastI) + sm - acc, 2)
    DpApShares = n
End Function

Public Sub DpApCalc()
    Dim i As Long, sel() As Boolean, sh() As Double, n As Long, sm As Double, old As Boolean
    If busy Then Exit Sub
    If dpPn = 0 Then Exit Sub
    ReDim sel(1 To dpPn)
    For i = 1 To dpPn
        sel(i) = Ctl("lstDpAp").Selected(i - 1)
    Next i
    If dpApCtx = "FP" Then
        sm = FpFundAmt()
    ElseIf IsNum(Gt("txtDpSuma")) Then
        sm = ToD(Gt("txtDpSuma"))
    End If
    n = DpApShares(sm, sel, sh)
    old = busy
    busy = True
    For i = 1 To dpPn
        Ctl("lstDpAp").List(i - 1, 5) = IIf(sel(i), Format$(sh(i), "0.00"), "")
    Next i
    busy = old
    Ctl("lblDpApTot").Caption = "Bifate: " & CStr(n) & " din " & CStr(dpPn) & " apartamente. Suma de " & Format$(sm, "0.00") & " lei se imparte dupa cota parte." & _
        IIf(sm = 0, " Scrie intai suma dispozitiei ca sa vezi impartirea.", "")
End Sub

Public Sub Do_btnDpApOk_Click()
    Dim i As Long, n As Long
    ReDim dpAp(1 To IIf(dpPn > 0, dpPn, 1))
    For i = 1 To dpPn
        If Ctl("lstDpAp").Selected(i - 1) Then
            dpAp(i) = 1
            n = n + 1
        End If
    Next i
    If n = 0 Then
        Ctl("lblDpApTot").Caption = "Bifeaza cel putin un apartament (sau alege Toate apartamentele)."
        Exit Sub
    End If
    dpApOn = True
    Ctl("frDpAp").Visible = False
    If dpApCtx = "FP" Then
        FpMsg "Plata facturilor din fond va fi suportata de " & CStr(n) & " apartamente, dupa cota parte.", True
    Else
        DpMsg "Plata din fond va fi suportata de " & CStr(n) & " apartamente, dupa cota parte.", True
    End If
End Sub

' cat a suportat fiecare apartament din platile din fondul de rulment / reparatii, pana la data registrelor:
' dispozitii de plata din fond (fara proprietar ales) si platile facturilor cu mod "din fond".
' Impartirea aleasa se citeste din FOND_REPART (Id dispozitie, sau "P" + Id plata factura);
' fara impartire salvata, plata se imparte la toate apartamentele dupa cota parte.
Public Function FondShareMap(ByVal aid As Long, ByVal fund As String) As Collection
    Dim sv As Variant, ns As Long, dv As Variant, nd As Long, r As Long, k As String, res As Collection, spl As Collection
    Dim apv As Variant, rws() As Long, m As Long, tc As Double, i As Long, cur As Double, acc As Double
    Dim srcId() As String, srcAm() As Double, nSrc As Long, j As Long, has As Boolean, sh As Double
    Dim iD() As Date, iA() As Double, iE() As String, iC() As String, iP() As String, nIv As Long
    Set res = New Collection
    Set FondShareMap = res
    If fund <> "Fond rulment" And fund <> "Fond reparatii" Then Exit Function
    m = SortedApts(aid, apv, rws)
    If m = 0 Then Exit Function
    ReDim srcId(1 To 400)
    ReDim srcAm(1 To 400)
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For r = 2 To nd
        If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" And VS(dv, r, 3) = "Plata" And VS(dv, r, 15) = fund And VS(dv, r, 24) = "" And InAsOf(dv, r, 7) And nSrc < 400 Then
            nSrc = nSrc + 1
            srcId(nSrc) = VS(dv, r, 1)
            srcAm(nSrc) = VD(dv, r, 10)
        End If
    Next r
    nIv = FondInvList(aid, fund, iD, iA, iE, iC, iP)
    For i = 1 To nIv
        If nSrc < 400 Then
            nSrc = nSrc + 1
            srcId(nSrc) = "P" & iP(i)
            srcAm(nSrc) = iA(i)
        End If
    Next i
    If nSrc = 0 Then Exit Function
    ' impartirile salvate, grupate pe sursa
    Set spl = New Collection
    If SheetExists(SH_FR) Then
        ns = LoadBlk(DbWb.Worksheets(SH_FR), sv, 5)
        On Error Resume Next
        For r = 2 To ns
            If VS(sv, r, 2) = CStr(aid) And VS(sv, r, 3) = fund Then spl.Add 1, "s" & VS(sv, r, 1)
        Next r
        On Error GoTo 0
    End If
    For i = 1 To m
        tc = tc + VD(apv, rws(i - 1), 14)
    Next i
    On Error Resume Next
    For j = 1 To nSrc
        has = False
        has = (spl("s" & srcId(j)) = 1)
        Err.Clear
        If has Then
            For r = 2 To ns
                If VS(sv, r, 2) = CStr(aid) And VS(sv, r, 3) = fund And VS(sv, r, 1) = srcId(j) Then
                    k = "k" & VS(sv, r, 4)
                    cur = 0
                    cur = res(k)
                    res.Remove k
                    Err.Clear
                    res.Add cur + VD(sv, r, 5), k
                End If
            Next r
        Else
            acc = 0
            For i = 1 To m
                If tc > 0 Then sh = Round(srcAm(j) * VD(apv, rws(i - 1), 14) / tc, 2) Else sh = Round(srcAm(j) / m, 2)
                If i = m Then sh = Round(srcAm(j) - acc, 2)
                acc = acc + sh
                k = "k" & AptKey(apv, rws(i - 1))
                cur = 0
                cur = res(k)
                res.Remove k
                Err.Clear
                res.Add cur + sh, k
            Next i
        End If
    Next j
    On Error GoTo 0
End Function

' scrie in FOND_REPART partea fiecarui apartament bifat in panoul "Apartamentele care platesc" (dpAp)
Public Sub FondSplitWrite(ByVal srcId As String, ByVal aid As Long, ByVal fd As String, ByVal sm As Double)
    Dim apSel() As Boolean, apSh() As Double, i As Long, rr As Long, wr As Worksheet
    If dpPn = 0 Then Exit Sub
    ReDim apSel(1 To dpPn)
    For i = 1 To dpPn
        apSel(i) = (dpAp(i) > 0)
    Next i
    If DpApShares(sm, apSel, apSh) = 0 Then Exit Sub
    Set wr = DbWb.Worksheets(SH_FR)
    For i = 1 To dpPn
        If apSel(i) Then
            rr = LastRow(wr) + 1
            wr.Cells(rr, 1).NumberFormat = "@"
            wr.Cells(rr, 1).Value = srcId
            wr.Cells(rr, 2).Value = aid
            wr.Cells(rr, 3).Value = fd
            wr.Cells(rr, 4).NumberFormat = "@"
            wr.Cells(rr, 4).Value = AptKey(dpPv, dpPr(i - 1))
            wr.Cells(rr, 5).Value = apSh(i)
            wr.Cells(rr, 5).NumberFormat = "0.00"
        End If
    Next i
End Sub

Public Function MapVal(ByVal c As Collection, ByVal k As String) As Double
    On Error Resume Next
    MapVal = c("k" & k)
    On Error GoTo 0
End Function

Public Sub Do_cboDpFa_Change()
    Dim fv As Variant, nf As Long, i As Long, r As Long, fn As Collection, pv As Variant, np As Long, paid() As Double
    If busy Then Exit Sub
    i = Ctl("cboDpFa").ListIndex
    If i <= 0 Then Exit Sub
    r = dpFa(i)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    paid = PaidArr(fv, nf, pv, np)
    Set fn = FzNames()
    SetT "txtDpBen", FzNm(fn, VS(fv, r, 4))
    Ctl("cboDpCal").Text = "Furnizor"
    If Ctl("cboDpTip").Text = "Restituire de la furnizor" Then
        SetT "txtDpSuma", Format$(paid(r) - VD(fv, r, 9), "0.00")
        SetT "txtDpExp", "Restituire de la furnizor pentru factura " & VS(fv, r, 5) & " - " & VS(fv, r, 8)
        Exit Sub
    End If
    SetT "txtDpSuma", Format$(VD(fv, r, 9) - paid(r), "0.00")
    SetT "txtDpExp", "Plata factura " & VS(fv, r, 5) & " - " & VS(fv, r, 8)
    busy = True
    Ctl("cboDpTip").Text = "Plata"
    busy = False
End Sub

Public Function FondAptOk(ByVal aid As Long, ByVal tip As String, ByVal fd As String, ByVal sm As Double) As Boolean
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
    av = av - MapVal(FondShareMap(aid, fd), k)
    If sm > av + 0.005 Then
        DpMsg "Restituirea depaseste suma pe care apartamentul o are in " & LCase$(fd) & ": " & Format$(av, "0.00") & " lei disponibili.", False
        FondAptOk = False
    End If
End Function

Public Sub Do_btnDpAdd_Click()
    Dim aid As Long, dt As Date, sm As Double, tip As String, mo As String, fd As String, ds As String, nr As Long, an As Long, nrc As String
    Dim ws As Worksheet, rr As Long, fi As Long, wp As Worksheet, pv As Variant, rws() As Long, m As Long, cons As Double, chel As Double
    Dim iv As Variant, ni As Long, r As Long, dv As Variant, nd As Long, ar As Long, sold As Double, fv As Variant, nf As Long, tr As String
    Dim av As Double, apSel() As Boolean, apSh() As Double, idDp As Long, i As Long, wr As Worksheet, rs As String, pdA() As Double, dbId As Long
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
    If PerLockMsg(aid, dt) <> "" Then
        DpMsg PerLockMsg(aid, dt), False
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
    rs = ""
    If tip = "Restituire avans proprietar" Then
        rs = "Restituire avans"
        tip = "Plata"
        fd = "(fara fond)"
        If Ctl("cboDpPers").ListIndex <= 0 Then
            DpMsg "Alege proprietarul caruia ii restitui avansul.", False
            Exit Sub
        End If
        av = AvansOf(aid, Ctl("cboDpPers").ListIndex)
        If sm > av + 0.005 Then
            DpMsg "Suma depaseste avansul apartamentului: " & Format$(av, "0.00") & " lei.", False
            Exit Sub
        End If
    ElseIf tip = "Restituire de la furnizor" Then
        rs = "Restituire furnizor"
        tip = "Incasare"
        fd = "(fara fond)"
        If Ctl("cboDpFa").ListIndex <= 0 Then
            DpMsg "Alege factura sau nota de credit pentru care primesti banii inapoi.", False
            Exit Sub
        End If
        nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
        ni = LoadBlk(DbWb.Worksheets(SH_PL), iv, 7)
        pdA = PaidArr(fv, nf, iv, ni)
        sold = Round(pdA(dpFa(Ctl("cboDpFa").ListIndex)) - VD(fv, dpFa(Ctl("cboDpFa").ListIndex), 9), 2)
        If sm > sold + 0.005 Then
            DpMsg "Suma depaseste ce ai de primit inapoi pe factura aleasa: " & Format$(sold, "0.00") & " lei.", False
            Exit Sub
        End If
    ElseIf tip = "Recuperare de la debitor" Then
        ' banii recuperati scad debitorul (Activ), nu sunt venit si nici datorie
        rs = "Recuperare debitor"
        tip = "Incasare"
        fd = "(fara fond)"
        dbId = DpDbtCheck(aid, dt, sm)
        If dbId = 0 Then Exit Sub
    End If
    If tip = "Depunere in banca" Then
        tr = "Depunere"
        tip = "Plata"
    ElseIf tip = "Ridicare din banca" Then
        tr = "Ridicare"
        tip = "Incasare"
    ElseIf tip = "Transfer intre conturi" Then
        tr = "Transfer"
        tip = "Plata"
    End If
    If tr <> "" Then
        fd = "(fara fond)"
        If IsCashTxt(mo) Then
            DpMsg "La depunere, ridicare sau transfer alege contul bancar in campul Numerar / cont.", False
            Exit Sub
        End If
        mvNb = AcctList(aid, mvIb, mvLb, mvOp)
        If tr = "Transfer" Then
            If Ctl("cboDpCont2").Text = "" Or AcctPick(Ctl("cboDpCont2").Text) = AcctPick(mo) Then
                DpMsg "Alege un cont in care se transfera, diferit de contul din care pleaca banii.", False
                Exit Sub
            End If
        End If
        av = SrcAvail(aid, dt, IIf(tr = "Depunere", "Numerar", mo))
        If sm > av + 0.005 Then
            DpMsg "Sold insuficient in " & IIf(tr = "Depunere", "casa", mo) & ": " & Format$(av, "0.00") & " lei disponibili.", False
            Exit Sub
        End If
    ElseIf tip = "Plata" Then
        ' ca la plata facturilor: nu se plateste mai mult decat este in casa / in cont
        av = SrcAvail(aid, dt, mo)
        If sm > av + 0.005 Then
            DpMsg "Sold insuficient in " & IIf(IsCashTxt(mo), "casa", mo) & ": " & Format$(av, "0.00") & " lei disponibili la data platii.", False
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
            DpMsg TextC("Do_btnDpAdd_Click_001"), False
            Exit Sub
        End If
        cons = OpVal(aid, "op_fpen")
        ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
        For r = 2 To ni
            If VS(iv, r, 2) = CStr(aid) And Norm(VS(iv, r, 6)) = "penalizari" Then cons = cons + VD(iv, r, 5)
        Next r
        nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
        For r = 2 To nd
            If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" And VS(dv, r, 15) = "Fond penalizari" Then chel = chel + VD(dv, r, 10)
        Next r
        chel = chel + DbtOff(aid, 0, DateSerial(2099, 12, 31), "Fond penalizari") + FondInvSpent(aid, "Fond penalizari")
        If sm > cons - chel + 0.005 Then
            DpMsg "Sold insuficient in fondul de penalizari: " & Format$(cons - chel, "0.00") & " lei disponibili.", False
            Exit Sub
        End If
    Else
        ds = ""
    End If
    If Not FondAptOk(aid, tip, fd, sm) Then Exit Sub
    fi = Ctl("cboDpFa").ListIndex
    If (tip = "Incasare" And rs = "") Or tr <> "" Or rs = "Restituire avans" Or rs = "Recuperare debitor" Then fi = 0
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
    idDp = NewId(ws)
    ws.Cells(rr, 1).Value = idDp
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
    If rs <> "" Then
        ws.Cells(1, 23).Value = "Transfer casa-banca"
        ws.Cells(rr, 23).Value = rs
    End If
    If rs = "Recuperare debitor" Then
        ws.Cells(1, 26).Value = "Debitor (id)"
        ws.Cells(rr, 26).Value = dbId
    End If
    If rs = "Restituire avans" Then
        ' plata inapoi a avansului: incasare negativa la intretinere, ca avansul sa scada
        Set wr = DbWb.Worksheets(SH_IN)
        i = LastRow(wr) + 1
        wr.Cells(i, 1).Value = NewId(wr)
        wr.Cells(i, 2).Value = aid
        wr.Cells(i, 3).NumberFormat = "@"
        wr.Cells(i, 3).Value = AptKey(dpPv, dpPr(Ctl("cboDpPers").ListIndex - 1))
        wr.Cells(i, 4).Value = dt
        wr.Cells(i, 4).NumberFormat = "dd.mm.yyyy"
        wr.Cells(i, 5).Value = -sm
        wr.Cells(i, 5).NumberFormat = "0.00"
        wr.Cells(i, 6).Value = "Intretinere"
        wr.Cells(i, 7).Value = nrc
        wr.Cells(i, 8).Value = IIf(IsCashTxt(mo), "Numerar", mo)
        wr.Cells(i, 9).Value = "Restituire avans"
    End If
    If tr = "Transfer" Then
        ws.Cells(1, 25).Value = "Cont destinatie (transfer)"
        ws.Cells(rr, 25).Value = Ctl("cboDpCont2").Text
    End If
    ' plata din fondul de rulment / reparatii: partea fiecarui apartament (foaia FOND_REPART)
    If tip = "Plata" And tr = "" And rs = "" And (fd = "Fond rulment" Or fd = "Fond reparatii") And Ctl("cboDpPers").ListIndex <= 0 And dpApOn And dpApCtx = "DP" Then
        FondSplitWrite CStr(idDp), aid, fd, sm
    End If
    If fi > 0 Then
        Set wp = DbWb.Worksheets(SH_PL)
        rr = LastRow(wp) + 1
        wp.Cells(rr, 1).Value = NewId(wp)
        wp.Cells(rr, 2).Value = DbWb.Worksheets(SH_FA).Cells(dpFa(fi), 1).Value
        wp.Cells(rr, 3).Value = dt
        wp.Cells(rr, 3).NumberFormat = "dd.mm.yyyy"
        wp.Cells(rr, 4).Value = IIf(rs = "Restituire furnizor", -sm, sm)
        wp.Cells(rr, 4).NumberFormat = "0.00"
        If IsCashTxt(mo) Then
            wp.Cells(rr, 5).Value = "Casa"
        Else
            wp.Cells(rr, 5).Value = mo
        End If
        wp.Cells(rr, 6).Value = nrc
        wp.Cells(rr, 7).Value = IIf(rs = "Restituire furnizor", "Restituire de la furnizor", "Dispozitie de plata")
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
    Do_cboDpTip_Change
    AutoReg
    DpMsg "Dispozitia " & nrc & " a fost emisa si inregistrata in registre." & IIf(gAlert <> "", " ATENTIE: " & Replace(gAlert, vbLf, " "), ""), (gAlert = "")
End Sub

Public Sub Do_btnDpAn_Click()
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
    If PerLockMsg(SelAsId(), CellDate(ws, dpRw(i), 7)) <> "" Then
        DpMsg PerLockMsg(SelAsId(), CellDate(ws, dpRw(i), 7)), False
        Exit Sub
    End If
    If MsgRo("Anulezi dispozitia " & nrc & "? Numarul ei ramane in registru, marcat ANULATA.", vbYesNo + vbQuestion, "Anulare dispozitie") = vbNo Then Exit Sub
    ws.Cells(dpRw(i), 19).Value = "Da"
    Set wp = DbWb.Worksheets(SH_PL)
    For r = LastRow(wp) To 2 Step -1
        If CellS(wp, r, 6) = nrc Then wp.Rows(r).Delete
    Next r
    Set wp = DbWb.Worksheets(SH_IN)
    For r = LastRow(wp) To 2 Step -1
        If CellS(wp, r, 2) = CStr(SelAsId()) And CellS(wp, r, 7) = nrc Then wp.Rows(r).Delete
    Next r
    RefreshDp
    AutoReg
    DpMsg "Dispozitia " & nrc & " a fost anulata.", True
End Sub

Public Sub Do_btnDpTip_Click()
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
    wt.Cells(5, 1).Value = "nr. " & CellS(ws, r, 20) & "  din data " & DtTxt(ws, r, 7)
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
    wt.Cells(20, 1).Value = "Actul de identitate (seria, numarul) / CNP / CUI:"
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

' ---------------- Registre contabile (casa / banca / fonduri) ----------------

Public Function AsOfD() As Date
    If gAsOf = 0 Then
        AsOfD = Date
    Else
        AsOfD = gAsOf
    End If
End Function

Public Function InAsOf(ByRef v As Variant, ByVal r As Long, ByVal c As Long) As Boolean
    Dim d As Date
    If VDt(v, r, c, d) Then InAsOf = (d <= AsOfD())
End Function

' acct = "" pentru casa, altfel IBAN-ul contului bancar
Public Sub RgAdd(ByVal acct As String, ByVal dt As Date, ByVal doc As String, ByVal ex As String, ByVal inn As Double, ByVal outt As Double, Optional ByVal tr As Boolean = False)
    If dt > gMvLim Then Exit Sub
    If rgN >= UBound(rgD) Then Exit Sub
    rgN = rgN + 1
    rgC(rgN) = (acct = "")
    rgA(rgN) = acct
    rgT(rgN) = tr
    rgD(rgN) = dt
    rgDoc(rgN) = doc
    rgEx(rgN) = ex
    rgIn(rgN) = inn
    rgOut(rgN) = outt
End Sub

Public Sub RgWrite(ByVal nm As String, ByVal titlu As String, ByVal aid As Long, ByVal acct As String, ByVal opening As Double)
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
        If rgA(i) = acct Then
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

Public Sub FondSheet(ByVal aid As Long, ByVal nm As String, ByVal titlu As String, ByVal incTip As String, ByVal dpFond As String, ByVal opCol As Long, ByRef apv As Variant, ByRef rws() As Long, ByVal m As Long, ByRef pen() As Double)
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
    Dim fsh As Collection
    Set fsh = FondShareMap(aid, dpFond)
    If incTip = "penalizari" Then
        ws.Range("A4:H4").Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Sold la inceput", "Incasat", "Total", "Penalizari calculate de incasat")
    Else
        ws.Range("A4:I4").Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Sold la inceput", "Incasat", "Restituit / cheltuit din fond", "Sold fond apartament", "Restant preluat ramas de incasat")
    End If
    Dim lc As String: lc = "H"
    If incTip <> "penalizari" And opCol > 0 Then lc = "I"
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
            ptot = MapVal(fsh, k)
            For ii = 2 To nd
                If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 3) = "Plata" And VS(dv, ii, 15) = dpFond And VS(dv, ii, 24) = k And InAsOf(dv, ii, 7) Then ptot = ptot + VD(dv, ii, 10)
            Next ii
            ws.Cells(rw, 7).Value = ptot
            ws.Cells(rw, 8).Formula = "=E" & rw & "+F" & rw & "-G" & rw
            If lc = "I" Then ws.Cells(rw, 9).Value = FondOpenDue(aid, k, VD(apv, r, opCol + 7), opCol - 9)
        End If
        sd = sd + op
    Next i
    rw = 5 + m
    ws.Cells(rw, 4).Value = "TOTAL"
    For j = 5 To IIf(lc = "I", 9, 8)
        ws.Cells(rw, j).Formula = "=SUM(" & ws.Cells(5, j).Address(False, False) & ":" & ws.Cells(rw - 1, j).Address(False, False) & ")"
    Next j
    ws.Range(ws.Cells(rw, 1), ws.Cells(rw, IIf(lc = "I", 9, 8))).Font.Bold = True
    ws.Range(ws.Cells(5, 5), ws.Cells(rw, IIf(lc = "I", 9, 8))).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(4, 1), ws.Cells(rw, IIf(lc = "I", 9, 8))).Borders.LineStyle = 1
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
    Dim iD() As Date, iA() As Double, iE() As String, iC() As String, nIv As Long, iP() As String
    If opCol > 0 Or dpFond = "Fond penalizari" Then
        nIv = FondInvList(aid, dpFond, iD, iA, iE, iC, iP)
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
    ws.Range(ws.Columns(5), ws.Columns(9)).ColumnWidth = 15
    On Error Resume Next
    With ws.PageSetup
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    On Error GoTo 0
End Sub

Public Function CashAlerts(Optional ByVal aid As Long = 0) As String
    Dim i As Long, lim As Date, pend As Double, dep As Double, mk As Collection, k As String, s As String, v As Double, mm As Variant
    Dim keys() As String, vals() As Double, n As Long, j As Long, found As Boolean, cashLim As Double
    lim = AsOfD() - 1
    ' soldul casei la sfarsitul zilei de ieri: nu se poate depune mai mult decat este in casa
    If aid = 0 Then aid = SelAsId()
    If aid > 0 And AsRowOf(aid) > 0 Then cashLim = CellD(WsA(), AsRowOf(aid), 21)
    ReDim keys(1 To 120)
    ReDim vals(1 To 120)
    For i = 1 To rgN
        If rgC(i) Then
            If rgD(i) <= lim Then cashLim = cashLim + rgIn(i) - rgOut(i)
            If rgT(i) Then
                dep = dep + rgOut(i)
            Else
                If rgIn(i) <> 0 And rgD(i) <= lim Then pend = pend + rgIn(i)
                If rgOut(i) <> 0 Then
                    k = LunaTxt(rgD(i))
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
    v = pend - dep
    If v > cashLim Then v = cashLim
    If v > 0.005 Then s = s & "Incasari in numerar nedepuse in cont in 24 de ore: " & Format$(v, "0.00") & " lei (art. 67 alin. 2)." & vbLf
    For j = 1 To n
        If vals(j) > 1000.005 Then s = s & "Plati in numerar peste 1.000 lei in " & keys(j) & ": " & Format$(vals(j), "0.00") & " lei (art. 67 alin. 5, doar cu aprobarea AG)." & vbLf
    Next j
    If Right$(s, 1) = vbLf Then s = Left$(s, Len(s) - 1)
    CashAlerts = s
End Function

Public Sub SsSheet(ByVal aid As Long)
    Dim ws As Worksheet, dv As Variant, nd As Long, ii As Long, n As Long, xd As Date, i As Long, j As Long, t As Long, rw As Long
    Dim fDt(0 To 3000) As Date, fDoc(0 To 3000) As String, fEx(0 To 3000) As String, fIn(0 To 3000) As Double, fOut(0 To 3000) As Double, o() As Long
    Dim bal As Double, tIn As Double, tOu As Double, nm As String, sv As Variant, ns As Long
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
    ws.Cells(2, 1).Value = TextC("SsSheet_001") & Format$(AsOfD(), "dd.mm.yyyy")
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
    ' debitori scosi din evidenta pe seama sumelor speciale
    If SheetExists(SH_DS) Then
        ns = LoadBlk(DbWb.Worksheets(SH_DS), sv, 8)
        For ii = 2 To ns
            If VS(sv, ii, 2) = CStr(aid) And VS(sv, ii, 8) = "" And VS(sv, ii, 7) = "Sume speciale" And InAsOf(sv, ii, 4) Then
                If VDt(sv, ii, 4, xd) And n < 3000 Then
                    n = n + 1
                    fDt(n) = xd
                    fDoc(n) = VS(sv, ii, 6)
                    fEx(n) = "Debitor scos din evidenta (hotararea adunarii generale)"
                    fOut(n) = VD(sv, ii, 5)
                End If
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
    ws.Range("A4:G4").Value = Array("Nr.", "Data", "Document", "Operatiune", "Incasat de la terti (lei)", "Platit pentru lucrari (lei)", "Sold (lei)")
    ws.Range("A4:G4").Font.Bold = True
    ws.Range("A4:G4").Interior.Color = RGB(31, 78, 121)
    ws.Range("A4:G4").Font.Color = RGB(255, 255, 255)
    ws.Range("A4:G4").WrapText = True
    ws.Rows(4).RowHeight = 32
    rw = 4
    bal = OpVal(aid, "op_ss")
    If Abs(bal) > 0.005 Then
        rw = rw + 1
        ws.Cells(rw, 4).Value = "Sold preluat la deschidere (Setari contabile, punctul 4)"
        ws.Cells(rw, 7).Value = Round(bal, 2)
    End If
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
    ws.Cells(rw + 2, 1).Value = TextC("SsSheet_002")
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


' ---- conturile bancare ale asociatiei (foaia IBANURI: asociatie, IBAN, banca, -, sold initial) ----
Public Function AcctList(ByVal aid As Long, ByRef ib() As String, ByRef lb() As String, ByRef op() As Double) As Long
    Dim wi As Worksheet, r As Long, n As Long, nr As Long
    Set wi = DbWb.Worksheets(SH_I)
    nr = LastRow(wi)
    ReDim ib(0 To nr)
    ReDim lb(0 To nr)
    ReDim op(0 To nr)
    For r = 2 To nr
        If CellS(wi, r, 1) = CStr(aid) And CellS(wi, r, 2) <> "" Then
            ib(n) = UCase$(Replace(CellS(wi, r, 2), " ", ""))
            If LCase$(Left$(CellS(wi, r, 3), 5)) = "banca" Then
                lb(n) = Trim$(CellS(wi, r, 3)) & " " & ib(n)
            Else
                lb(n) = Trim$("Banca " & CellS(wi, r, 3)) & " " & ib(n)
            End If
            op(n) = CellD(wi, r, 5)
            n = n + 1
        End If
    Next r
    AcctList = n
End Function

' umple o lista de modalitati: (cashTxt, daca e dat) + fiecare cont bancar al asociatiei
Public Sub AcctFill(ByVal cn As String, ByVal aid As Long, ByVal cashTxt As String)
    Dim ib() As String, lb() As String, op() As Double, n As Long, k As Long, c As Object, prv As String
    Set c = Ctl(cn)
    prv = c.Text
    c.Clear
    If cashTxt <> "" Then c.AddItem cashTxt
    n = AcctList(aid, ib, lb, op)
    For k = 0 To n - 1
        c.AddItem lb(k)
    Next k
    If n = 0 Then c.AddItem "Banca"
    c.ListIndex = 0
    For k = 0 To c.ListCount - 1
        If c.List(k) = prv Then c.ListIndex = k
    Next k
End Sub

Public Function IsCashTxt(ByVal txt As String) As Boolean
    Dim t As String
    t = Norm(Trim$(txt))
    IsCashTxt = (t = "numerar" Or t = "casa")
End Function

' contul unei operatii dupa textul modalitatii / sursei: "" = casa; IBAN = contul gasit in text;
' textele vechi fara IBAN (Banca, Banca (OP), Card) merg pe primul cont. Cere AcctList incarcat in mvIb.
Public Function AcctPick(ByVal txt As String) As String
    If IsCashTxt(txt) Then Exit Function
    AcctPick = AcctBank(txt)
End Function

Public Function AcctBank(ByVal txt As String) As String
    Dim k As Long, t As String
    t = UCase$(Replace(txt, " ", ""))
    For k = 0 To mvNb - 1
        If InStr(t, mvIb(k)) > 0 Then
            AcctBank = mvIb(k)
            Exit Function
        End If
    Next k
    If mvNb > 0 Then AcctBank = mvIb(0) Else AcctBank = "-"
End Function

' foile de lucru ale registrelor (CASA_, BANCA_, FOND_..., SUME_SPECIALE_) raman ascunse;
' registrele de tiparit se fac din Contabilitate > Registre contabile (foile TIPAR_...)
Public Sub RgHide(ByVal aid As Long)
    Dim nm As Variant, k As Long
    On Error Resume Next
    For Each nm In Array("CASA_", "FOND_RULMENT_", "FOND_REPARATII_", "FOND_PENALIZARI_", "SUME_SPECIALE_")
        If SheetExists(nm & aid) Then DbWb.Worksheets(nm & aid).Visible = 0
    Next nm
    For k = 0 To 20
        If SheetExists(BankSheet(aid, k)) Then DbWb.Worksheets(BankSheet(aid, k)).Visible = 0
    Next k
End Sub

Public Function BankSheet(ByVal aid As Long, ByVal k As Long) As String
    BankSheet = "BANCA_" & aid & IIf(k > 0, "_" & CStr(k + 1), "")
End Function

' soldul casei si al bancii (toate conturile sau doar contul acct) la data asOf
Public Sub AcctBal(ByVal aid As Long, ByVal asOf As Date, ByRef casa As Double, ByRef banca As Double, Optional ByVal acct As String = "*")
    Dim i As Long, k As Long
    MovLoad aid, asOf
    casa = CellD(WsA(), AsRowOf(aid), 21)
    banca = 0
    For k = 0 To mvNb - 1
        If acct = "*" Or acct = mvIb(k) Then banca = banca + mvOp(k)
    Next k
    For i = 1 To rgN
        If rgA(i) = "" Then
            casa = casa + rgIn(i) - rgOut(i)
        ElseIf acct = "*" Or rgA(i) = acct Then
            banca = banca + rgIn(i) - rgOut(i)
        End If
    Next i
    casa = Round(casa, 2)
    banca = Round(banca, 2)
End Sub

' disponibil pentru o plata din sursa src (Numerar / Casa / un cont) la data d:
' minimul dintre soldul la acea data si soldul dupa toate miscarile inregistrate
Public Function SrcAvail(ByVal aid As Long, ByVal d As Date, ByVal src As String) As Double
    Dim c1 As Double, b1 As Double, c2 As Double, b2 As Double, ac As String
    mvNb = AcctList(aid, mvIb, mvLb, mvOp)
    ac = AcctPick(src)
    AcctBal aid, d, c1, b1, IIf(ac = "", "*", ac)
    AcctBal aid, DateSerial(2099, 12, 31), c2, b2, IIf(ac = "", "*", ac)
    If ac = "" Then
        SrcAvail = IIf(c2 < c1, c2, c1)
    Else
        SrcAvail = IIf(b2 < b1, b2, b1)
    End If
End Function

'  Toate miscarile de bani ale asociatiei pana la data lim (chitante, dispozitii, plati facturi),
'  fiecare cu contul ei ("" = casa, IBAN = cont bancar). Folosita de registre si de verificarea soldului.
Public Sub MovLoad(ByVal aid As Long, ByVal lim As Date)
    Dim cv As Variant, nc As Long, dv As Variant, nd As Long, pv As Variant, np As Long, fv As Variant, nf As Long
    Dim r As Long, dd As Date, fn As Collection, fa As Collection, fr As Long
    ReDim rgC(0 To 3000)
    ReDim rgT(0 To 3000)
    ReDim rgD(0 To 3000)
    ReDim rgDoc(0 To 3000)
    ReDim rgEx(0 To 3000)
    ReDim rgIn(0 To 3000)
    ReDim rgOut(0 To 3000)
    ReDim rgA(0 To 3000)
    rgN = 0
    gMvLim = lim
    mvNb = AcctList(aid, mvIb, mvLb, mvOp)
    Set fn = FzNames()
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 19)
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 16) = "" Then
            If VDt(cv, r, 6, dd) Then RgAdd AcctPick(VS(cv, r, 15)), dd, VS(cv, r, 18), "Incasare de la " & VS(cv, r, 8) & " (ap. " & Replace(VS(cv, r, 7), "|", "/") & ")" & IIf(VS(cv, r, 19) <> "", " - reprezentand: " & Replace(VS(cv, r, 19), vbLf, "; "), ""), VD(cv, r, 9), 0
        End If
    Next r
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 27)
    For r = 2 To nd
        If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" Then
            If VDt(dv, r, 7, dd) Then
                If VS(dv, r, 23) = "Depunere" Then
                    RgAdd "", dd, VS(dv, r, 20), "Depunere numerar in banca - " & VS(dv, r, 12), 0, VD(dv, r, 10), True
                    RgAdd AcctBank(VS(dv, r, 14)), dd, VS(dv, r, 20), "Depunere numerar din casa - " & VS(dv, r, 12), VD(dv, r, 10), 0, True
                ElseIf VS(dv, r, 23) = "Ridicare" Then
                    RgAdd AcctBank(VS(dv, r, 14)), dd, VS(dv, r, 20), "Ridicare numerar din banca - " & VS(dv, r, 12), 0, VD(dv, r, 10), True
                    RgAdd "", dd, VS(dv, r, 20), "Ridicare numerar din banca in casa - " & VS(dv, r, 12), VD(dv, r, 10), 0, True
                ElseIf VS(dv, r, 23) = "Transfer" Then
                    RgAdd AcctBank(VS(dv, r, 14)), dd, VS(dv, r, 20), "Transfer catre " & VS(dv, r, 25) & " - " & VS(dv, r, 12), 0, VD(dv, r, 10), True
                    RgAdd AcctBank(VS(dv, r, 25)), dd, VS(dv, r, 20), "Transfer din " & VS(dv, r, 14) & " - " & VS(dv, r, 12), VD(dv, r, 10), 0, True
                ElseIf VS(dv, r, 3) = "Incasare" And VS(dv, r, 13) = "" Then
                    RgAdd AcctPick(VS(dv, r, 14)), dd, VS(dv, r, 20), IIf(VS(dv, r, 15) = "Sume speciale", "Incasare sume speciale (parti comune) de la ", "Incasare de la ") & VS(dv, r, 8) & " - " & VS(dv, r, 12), VD(dv, r, 10), 0
                ElseIf VS(dv, r, 13) = "" Then
                    RgAdd AcctPick(VS(dv, r, 14)), dd, VS(dv, r, 20), "Plata catre " & VS(dv, r, 8) & " - " & VS(dv, r, 12) & IIf(VS(dv, r, 15) <> "", " [" & VS(dv, r, 15) & "]", ""), 0, VD(dv, r, 10)
                End If
            End If
        End If
    Next r
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
                    If VD(pv, r, 4) < 0 Then
                        RgAdd AcctPick(VS(pv, r, 5)), dd, VS(pv, r, 6), "Restituire de la furnizor " & FzNm(fn, VS(fv, fr, 4)) & " pentru factura " & VS(fv, fr, 5) & " (" & VS(fv, fr, 8) & ")", -VD(pv, r, 4), 0
                    Else
                        RgAdd AcctPick(VS(pv, r, 5)), dd, VS(pv, r, 6), "Plata factura " & VS(fv, fr, 5) & " - " & FzNm(fn, VS(fv, fr, 4)) & " (" & VS(fv, fr, 8) & ")", 0, VD(pv, r, 4)
                    End If
                End If
            End If
        Next r
        On Error GoTo 0
    End If
End Sub

Public Sub BuildRegistre(ByVal aid As Long)
    Dim cv As Variant, nc As Long, dv As Variant, nd As Long, pv As Variant, np As Long, fv As Variant, nf As Long
    Dim r As Long, dd As Date, i As Long, fn As Collection, fa As Collection, fr As Long, ar As Long, op1 As Double, op2 As Double
    Dim wi As Worksheet, ii As Long, ci As Variant, ni As Long, prev As Object, iv As Variant
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double, rws() As Long, apv As Variant, m As Long, k As Long
    Dim wf As Worksheet, rw As Long, a1 As Double, a2 As Double, a3 As Double, tot1 As Double, tot2 As Double, tot3 As Double, cons As Double, chel As Double
    Dim ini1 As Double, ini2 As Double, tPen As Double, ex1 As Double, ex2 As Double, cs As Double
    ar = AsRowOf(aid)
    MovLoad aid, AsOfD()
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 27)
    op1 = CellD(WsA(), ar, 21)
    DbWb.Activate
    Set prev = ActiveSheet
    RgWrite "CASA_" & aid, "REGISTRU DE PLATI SI INCASARI - CASA", aid, "", op1
    gCasa = rgBal
    gAlert = CashAlerts(aid)
    DbWb.Worksheets("CASA_" & aid).Cells(3, 1).Value = IIf(gAlert <> "", "ATENTIE (art. 67 Legea 196/2018): " & Replace(gAlert, vbLf, " | "), "")
    DbWb.Worksheets("CASA_" & aid).Cells(3, 1).Font.Color = RGB(190, 0, 0)
    DbWb.Worksheets("CASA_" & aid).Cells(3, 1).Font.Bold = True
    ' cate un registru pe fiecare cont bancar al asociatiei (foaia IBANURI): BANCA_<id>, BANCA_<id>_2, ...
    gBanca = 0
    ReDim gBk(0 To IIf(mvNb > 0, mvNb, 1))
    If mvNb = 0 Then
        RgWrite "BANCA_" & aid, "REGISTRU DE PLATI SI INCASARI - BANCA", aid, "-", 0
        gBanca = rgBal
    Else
        For k = 0 To mvNb - 1
            RgWrite BankSheet(aid, k), "REGISTRU DE PLATI SI INCASARI - " & UCase$(mvLb(k)), aid, mvIb(k), mvOp(k)
            gBk(k) = rgBal
            gBanca = gBanca + rgBal
        Next k
    End If
    Application.DisplayAlerts = False
    For k = IIf(mvNb > 1, mvNb, 1) To 20
        If SheetExists(BankSheet(aid, k)) Then DbWb.Worksheets(BankSheet(aid, k)).Delete
    Next k
    Application.DisplayAlerts = True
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
        ex1 = ex1 + FondInvSpent(aid, "Fond rulment") + DbtOffFund(aid, "Fond rulment")
        ex2 = ex2 + FondInvSpent(aid, "Fond reparatii") + DbtOffFund(aid, "Fond reparatii")
        chel = chel + DbtOffFund(aid, "Fond penalizari") + FondInvSpent(aid, "Fond penalizari")
        cons = cons + OpVal(aid, "op_fpen")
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
        wf.Cells(rw + 7, 1).Value = "Fond penalizari: constituit (sold preluat la deschidere + penalizari incasate)"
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
    Application.DisplayAlerts = False
    wf.Delete
    If SheetExists("JURNAL_" & aid) Then DbWb.Worksheets("JURNAL_" & aid).Delete
    Application.DisplayAlerts = True
    RgHide aid
    DbWb.Activate
    On Error Resume Next
    prev.Activate
    On Error GoTo 0
End Sub

Public Sub RrMsg(ByVal t As String, ByVal ok As Boolean)
    InMsg t, ok
    Ctl("lblRrMsg").ForeColor = IIf(ok, RGB(0, 120, 0), RGB(160, 0, 0))
    Ctl("lblRrMsg").Caption = t
End Sub

Public Sub Do_btnRrGo_Click()
    Do_btnInReg_Click
End Sub

Public Sub Do_btnInReg_Click()
    Dim aid As Long, pm As String
    aid = SelAsId()
    If aid = 0 Then
        RrMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    BuildRegistre aid
    RrFill aid
    FastOff
    RrMsg IIf(gAlert <> "", "ATENTIE: " & Replace(gAlert, vbLf, " ") & "  ", "") & "Registrele au fost actualizate. Apasa registrul dorit; in fereastra lui alegi perioada si, unde se aplica, apartamentul sau contul bancar.", True
    Exit Sub
eh:
    FastReset
    RrMsg "Eroare la registre: " & Err.Description, False
End Sub
