Attribute VB_Name = "modGaraje"
Option Explicit
' ============================================================
'  Cheltuieli Garaj / Boxa: curentul folosit de garaje (din factura de energie electrica) si facturile puse pe categoria Garaj / Boxa
'  Modul (cum plateste curentul) se alege pe categoria Garaj / Boxa in Mod repartizare, acelasi pentru toate garajele.
'  Setari (foaia SETARI): "gar_sf" = suma fixa pe garaj, "gar_hot" = hotararea adunarii generale, "gar_pct" = procentul din factura
'  Citiri contoare garaje (foaia CITIRI): Id = -5, col. 4 consum (kWh), col. 5 index nou, col. 6 cheia, col. 7 index anterior
'  Partea garajelor devine in FaSplitLoad un rand separat (categoria CAT_GAR, modul MD_GAR);
'  col. 13 a randului = "Garaje:cheie=suma;cheie=suma" (suma fiecarui garaj), citita de WOf.
' ============================================================

Public Const CAT_EEL As String = "Energie electrica spatii comune"
Public Const CAT_GAR As String = "Garaj / Boxa"
Public Const MD_GAR As String = "Pe garaje / boxe"
Public Const GM_NU As String = "Nu foloseste curent"
Public Const GM_CT As String = "Contor separat"
Public Const GM_SF As String = "Suma fixa"
Public Const GM_PR As String = "Procent din factura"

Private gIss As Collection      ' "aid|aaaall" -> problemele lunii
Private gAmt As Collection      ' "aid|aaaall|cheie" -> suma garajului
Private gPrc As Collection      ' "aid|aaaall" -> text pret pe kWh

Public Function GarModes() As Variant
    GarModes = Array(GM_NU, GM_CT, GM_SF, GM_PR)
End Function

Public Function IsGaraj(ByRef pv As Variant, ByVal r As Long) As Boolean
    IsGaraj = (Norm(VS(pv, r, 16)) = "garaj / boxa")
End Function

Public Function GarKeyTxt(ByVal k As String) As String
    GarKeyTxt = Replace(k, "|", "/")
End Function

Private Function YM(ByVal d As Date) As String
    YM = Format$(d, "yyyymm")
End Function

Private Function NumS(ByVal x As Double) As String
    NumS = Replace(Format$(x, "0.00"), ",", ".")
End Function

Private Sub CAdd(ByVal c As Collection, ByVal k As String, ByVal v As Variant)
    On Error Resume Next
    c.Remove k
    On Error GoTo 0
    c.Add v, k
End Sub

Private Function CGet(ByVal c As Collection, ByVal k As String, ByVal def As Variant) As Variant
    CGet = def
    If c Is Nothing Then Exit Function
    On Error Resume Next
    CGet = c(k)
    On Error GoTo 0
End Function

' cum platesc garajele curentul: modul categoriei Garaj / Boxa (Mod repartizare), implicit Nu foloseste curent
Public Function GarMode(ByVal aid As Long) As String
    Dim m As String, src As String, i As Long
    m = ModeOf(aid, CAT_GAR, src)
    GarMode = GM_NU
    For i = 0 To UBound(GarModes())
        If Norm(GarModes()(i)) = Norm(m) Then GarMode = GarModes()(i)
    Next i
End Function

Public Function GarSf(ByVal c As Collection) As Double
    GarSf = Val(SetFrom(c, "gar_sf", "0"))
End Function

Public Function GarPct(ByVal c As Collection) As Double
    GarPct = Val(SetFrom(c, "gar_pct", "0"))
End Function

' consumul (kWh) citit la garaj in luna d
Private Function GarKwh(ByRef cv As Variant, ByVal nc As Long, ByVal aid As Long, ByVal key As String, ByVal d As Date, ByRef has As Boolean) As Double
    Dim r As Long, dd As Date
    has = False
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VS(cv, r, 3) = "-5" And VS(cv, r, 6) = key Then
            If VDt(cv, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    If VS(cv, r, 4) <> "" Then
                        GarKwh = VD(cv, r, 4)
                        has = True
                    ElseIf VS(cv, r, 5) <> "" And VS(cv, r, 7) <> "" Then
                        GarKwh = VD(cv, r, 5) - VD(cv, r, 7)
                        has = True
                    End If
                End If
            End If
        End If
    Next r
End Function

' consumul contoarelor generale de energie electrica din zona facturii, in luna d
Private Function GenKwh(ByRef cv As Variant, ByVal nc As Long, ByRef mv As Variant, ByVal nm As Long, ByVal aid As Long, _
                        ByVal sc As String, ByVal d As Date, ByRef has As Boolean) As Double
    Dim r As Long, q As Long, k As String, dd As Date, pass As Long, hit As Boolean, s As String, x As Double
    has = False
    s = Norm(Trim$(sc))
    If s = "toata asociatia" Or Left$(s, 12) = "apartamente:" Then s = ""
    For pass = 1 To 2
        For r = 2 To nm
            If VS(mv, r, 1) = CStr(aid) And Norm(VS(mv, r, 2)) = "energie electrica" Then
                If pass = 2 Or s = "" Or InStr(1, Norm(VS(mv, r, 3)), s) > 0 Then
                    hit = True
                    k = VS(mv, r, 2) & "|" & VS(mv, r, 3) & "|" & VS(mv, r, 4)
                    For q = 2 To nc
                        If VS(cv, q, 1) = CStr(aid) And VS(cv, q, 3) = "-2" And VS(cv, q, 6) = k Then
                            If VDt(cv, q, 2, dd) Then
                                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                                    x = 0
                                    If VS(cv, q, 4) <> "" Then
                                        x = VD(cv, q, 4)
                                    ElseIf VS(cv, q, 5) <> "" And VS(cv, q, 7) <> "" Then
                                        x = VD(cv, q, 5) - VD(cv, q, 7)
                                    End If
                                    If x > 0 Then
                                        GenKwh = GenKwh + x
                                        has = True
                                    End If
                                End If
                            End If
                        End If
                    Next q
                End If
            End If
        Next r
        If hit Then Exit For
    Next pass
End Function

Private Sub IssAdd(ByVal k As String, ByVal t As String)
    Dim s As String
    s = CGet(gIss, k, "")
    If InStr(s, t) > 0 Then Exit Sub
    CAdd gIss, k, s & IIf(s = "", "", "; ") & t
End Sub

' imparte partea garajelor din facturile de energie electrica (randurile 2..t din o); adauga randurile noi la sfarsit.
' Facturile aceleiasi asociatii, luni si zone formeaza un grup: pretul pe kWh si procentul se calculeaza pe totalul grupului,
' iar partea garajelor se imparte pe facturile grupului proportional cu suma lor.
Public Sub GarSplit(ByRef o() As Variant, ByRef t As Long)
    Dim pv As Variant, np As Long, cv As Variant, nc As Long, mv As Variant, nm As Long
    Dim sets As Collection, setsAid As String, gDone As Collection, n0 As Long, r As Long, p As Long, c As Long, j As Long
    Dim aid As Long, d As Date, dd As Date, sc As String, a As Double, key As String, md As String, sf As Double, hot As String
    Dim kw As Double, hk As Boolean, kg As Double, hg As Boolean, gotG As Boolean, x As Double, g As Double
    Dim pk() As String, npc As Long, pct As Double, ek As String, gk As String, bad As Boolean, each1 As Double, i As Long, part As Double
    Dim gr() As Long, ng As Long, gKey() As String, gAmt1() As Double, nk As Long, f As Double, y As Double, enc As String, gi As Double, accK() As Double, gm As String
    Set gIss = New Collection
    Set gAmt = New Collection
    Set gPrc = New Collection
    n0 = t
    For r = 2 To n0
        If Norm(VS(o, r, 8)) = Norm(CAT_EEL) And CStr(o(r, 16)) = CStr(r) Then Exit For
    Next r
    If r > n0 Then Exit Sub
    np = LoadBlk(WsP(), pv, 26)
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    nm = LoadBlk(DbWb.Worksheets(SH_M), mv, 5)
    Set gDone = New Collection
    ReDim gr(0 To n0)
    For r = 2 To n0
        If Norm(VS(o, r, 8)) = Norm(CAT_EEL) And CStr(o(r, 16)) = CStr(r) And VDt(o, r, 3, d) Then
            aid = CLng(VD(o, r, 2))
            sc = VS(o, r, 13)
            ek = aid & "|" & YM(d)
            gk = ek & "|" & Norm(sc)
            If CGet(gDone, gk, "") = "" Then
                gDone.Add "1", gk
                ' facturile grupului
                ng = 0: a = 0
                For j = r To n0
                    If Norm(VS(o, j, 8)) = Norm(CAT_EEL) And CStr(o(j, 16)) = CStr(j) And VS(o, j, 2) = CStr(aid) And Norm(VS(o, j, 13)) = Norm(sc) Then
                        If VDt(o, j, 3, dd) Then
                            If YM(dd) = YM(d) Then
                                gr(ng) = j
                                ng = ng + 1
                                a = a + VD(o, j, 9)
                            End If
                        End If
                    End If
                Next j
                If setsAid <> CStr(aid) Then
                    Set sets = SetAll(aid)
                    setsAid = CStr(aid)
                    gm = GarMode(aid)
                    sf = GarSf(sets)
                End If
                ' garajele nu folosesc curentul asociatiei: factura se imparte normal
                If gm = GM_NU Then GoTo nxtGrp
                If gm = GM_SF And sf <= 0 Then IssAdd ek, "suma fixa pe garaj nu este setata (Avizier > Setari lista de plata > Cheltuieli Garaj / Boxa)"
                ReDim pk(0 To np)
                ReDim gKey(0 To np)
                ReDim gAmt1(0 To np)
                nk = 0: npc = 0: g = 0: bad = False: gotG = False
                For p = 2 To np
                    If VS(pv, p, 1) = CStr(aid) Then
                        If IsGaraj(pv, p) Then
                            If InScope(sc, pv, p) Then
                                key = AptKey(pv, p)
                                If CGet(gAmt, ek & "|" & key, "") = "" Then
                                    x = -1
                                    Select Case gm
                                        Case GM_CT
                                            kw = GarKwh(cv, nc, aid, key, d, hk)
                                            If Not hk Then
                                                IssAdd ek, "garajul " & GarKeyTxt(key) & " nu are indexul pe " & LunaTxt(d) & " (Citire index lunar > Contoare garaje)"
                                                bad = True
                                            Else
                                                If Not gotG Then
                                                    kg = GenKwh(cv, nc, mv, nm, aid, sc, d, hg)
                                                    gotG = True
                                                    If hg Then CAdd gPrc, ek, Format$(a / kg, "0.0000") & " lei / kWh (" & Format$(a, "0.00") & " lei / " & FmtQ(kg) & " kWh)"
                                                End If
                                                If Not hg Then
                                                    IssAdd ek, "lipseste consumul contorului general de energie electrica pe " & LunaTxt(d) & " (Citire index lunar)"
                                                    bad = True
                                                Else
                                                    x = Round(kw * a / kg, 2)
                                                End If
                                            End If
                                        Case GM_SF
                                            x = Round(sf, 2)
                                        Case GM_PR
                                            pk(npc) = key
                                            npc = npc + 1
                                    End Select
                                    If x > 0 Then
                                        gKey(nk) = key: gAmt1(nk) = x: nk = nk + 1
                                        g = g + x
                                    End If
                                End If
                            End If
                        End If
                    End If
                Next p
                If npc > 0 Then
                    pct = GarPct(sets)
                    If pct <= 0 Then
                        IssAdd ek, "procentul din factura pentru garaje nu este setat (Avizier > Setari lista de plata > Cheltuieli Garaj / Boxa)"
                        bad = True
                    Else
                        part = Round(a * pct / 100, 2)
                        each1 = Round(part / npc, 2)
                        For i = 0 To npc - 1
                            x = each1
                            If i = npc - 1 Then x = Round(part - each1 * (npc - 1), 2)
                            gKey(nk) = pk(i): gAmt1(nk) = x: nk = nk + 1
                            g = g + x
                        Next i
                    End If
                End If
                g = Round(g, 2)
                If g > a + 0.005 Then
                    IssAdd ek, "partea garajelor (" & Format$(g, "0.00") & " lei) depaseste factura de curent (" & Format$(a, "0.00") & " lei) - verifica indexurile si sumele fixe ale garajelor"
                    bad = True
                End If
                If Not bad And g > 0 And a > 0 Then
                    For i = 0 To nk - 1
                        CAdd gAmt, ek & "|" & gKey(i), gAmt1(i)
                    Next i
                    ' partea garajelor, pe fiecare factura a grupului, proportional cu suma ei (ultima ia restul)
                    ReDim accK(0 To nk)
                    For j = 0 To ng - 1
                        f = VD(o, gr(j), 9) / a
                        enc = "": gi = 0
                        For i = 0 To nk - 1
                            If j = ng - 1 Then
                                y = Round(gAmt1(i) - accK(i), 2)
                            Else
                                y = Round(gAmt1(i) * f, 2)
                            End If
                            accK(i) = accK(i) + y
                            If y > 0 Then
                                enc = enc & IIf(enc = "", "", ";") & gKey(i) & "=" & NumS(y)
                                gi = gi + y
                            End If
                        Next i
                        gi = Round(gi, 2)
                        If gi > 0 Then
                            t = t + 1
                            For c = 1 To 16
                                o(t, c) = o(gr(j), c)
                            Next c
                            o(gr(j), 9) = Round(VD(o, gr(j), 9) - gi, 2)
                            o(t, 1) = VS(o, gr(j), 1) & "G"
                            o(t, 8) = CAT_GAR
                            o(t, 9) = gi
                            o(t, 10) = MD_GAR
                            o(t, 13) = "Garaje:" & enc
                            o(t, 14) = ""
                            o(t, 16) = gr(j)
                        End If
                    Next j
                End If
            End If
        End If
nxtGrp:
    Next r
End Sub

' facturile puse direct pe categoria Garaj / Boxa (de exemplu reparatii): se impart in mod egal
' la garajele din zona facturii (Se aplica la); col. 13 devine "Garaje:cheie=suma;..." ca la partea de curent
Public Sub GarDirect(ByRef o() As Variant, ByVal t As Long)
    Dim pv As Variant, np As Long, r As Long, p As Long, aid As Long, d As Date, sc As String, ek As String
    Dim ks() As String, nk As Long, i As Long, a As Double, each1 As Double, x As Double, enc As String
    For r = 2 To t
        If Norm(VS(o, r, 8)) = Norm(CAT_GAR) And CStr(o(r, 16)) = CStr(r) And VDt(o, r, 3, d) Then
            If np = 0 Then np = LoadBlk(WsP(), pv, 26)
            aid = CLng(VD(o, r, 2))
            sc = VS(o, r, 13)
            ek = aid & "|" & YM(d)
            ReDim ks(0 To np)
            nk = 0
            For p = 2 To np
                If VS(pv, p, 1) = CStr(aid) Then
                    If IsGaraj(pv, p) And InScope(sc, pv, p) Then
                        ks(nk) = AptKey(pv, p)
                        nk = nk + 1
                    End If
                End If
            Next p
            a = VD(o, r, 9)
            If nk = 0 Then
                IssAdd ek, "factura " & VS(o, r, 5) & " are categoria Garaj / Boxa, dar nu exista garaje / boxe la care se aplica"
            ElseIf a > 0 Then
                each1 = Round(a / nk, 2)
                enc = ""
                For i = 0 To nk - 1
                    x = each1
                    If i = nk - 1 Then x = Round(a - each1 * (nk - 1), 2)
                    enc = enc & IIf(enc = "", "", ";") & ks(i) & "=" & NumS(x)
                Next i
                o(r, 13) = "Garaje:" & enc
            End If
        End If
    Next r
End Sub

Public Function FmtQ(ByVal x As Double) As String
    If x = Int(x) Then
        FmtQ = Format$(x, "0")
    Else
        FmtQ = Format$(x, "0.###")
    End If
End Function

' ponderea apartamentului la randul garajelor: suma lui din "Garaje:..."
Public Function GarW(ByVal sc As String, ByVal key As String) As Double
    Dim p() As String, i As Long, q As Long
    p = Split(Mid$(sc, 8), ";")
    For i = 0 To UBound(p)
        q = InStrRev(p(i), "=")
        If q > 0 Then
            If Left$(p(i), q - 1) = key Then
                GarW = Val(Mid$(p(i), q + 1))
                Exit Function
            End If
        End If
    Next i
End Function

Public Function GarScopeTxt(ByVal sc As String) As String
    If Left$(sc, 7) = "Garaje:" Then
        GarScopeTxt = "Garajele (" & (UBound(Split(Mid$(sc, 8), ";")) + 1) & ")"
    ElseIf sc = "" Then
        GarScopeTxt = "Toata asociatia"
    Else
        GarScopeTxt = sc
    End If
End Function

' problemele lunii (garaje fara index, lipsa contor general, partea garajelor peste factura)
Public Function GarIssue(ByVal aid As Long, ByVal d As Date) As String
    Dim fv As Variant
    FaSplitLoad fv
    GarIssue = CGet(gIss, aid & "|" & YM(d), "")
End Function

' ------------------------------------------------------------
'  Setari lista de plata > Cheltuieli Garaj / Boxa
' ------------------------------------------------------------

Public Sub GarSummary()
    Dim aid As Long, pv As Variant, np As Long, r As Long, nG As Long
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblSlGa").Caption = ""
        Exit Sub
    End If
    np = LoadBlk(WsP(), pv, 26)
    For r = 2 To np
        If VS(pv, r, 1) = CStr(aid) And IsGaraj(pv, r) Then nG = nG + 1
    Next r
    Ctl("lblSlGa").Caption = IIf(nG = 0, "Asociatia nu are garaje / boxe.", nG & " garaje / boxe.") & _
        " Cum platesc curentul: " & GarMode(aid) & " (se alege in Facturi in curs de distribuire > Mod repartizare, la categoria Garaj / Boxa)."
End Sub

Public Sub GarSlLoad(ByVal aid As Long)
    Dim sets As Collection
    Set sets = SetAll(aid)
    SetT "txtGaSum", IIf(GarSf(sets) > 0, FmtQ(GarSf(sets)), "")
    SetT "txtGaHot", SetFrom(sets, "gar_hot", "")
    SetT "txtGaPct", IIf(GarPct(sets) > 0, FmtQ(GarPct(sets)), "")
    GarSummary
End Sub

' verificarea campurilor Cheltuieli Garaj / Boxa ("" = corecte)
Public Function GarSlCheck() As String
    If Gt("txtGaSum") <> "" Then
        If Not IsNum(Gt("txtGaSum")) Then
            GarSlCheck = "Suma fixa pe garaj nu este un numar."
        ElseIf ToD(Gt("txtGaSum")) < 0 Then
            GarSlCheck = "Suma fixa pe garaj nu poate fi negativa."
        End If
    End If
    If GarSlCheck <> "" Then Exit Function
    If Gt("txtGaPct") <> "" Then
        If Not IsNum(Gt("txtGaPct")) Then
            GarSlCheck = "Procentul din factura pentru garaje nu este un numar."
        ElseIf ToD(Gt("txtGaPct")) < 0 Or ToD(Gt("txtGaPct")) > 100 Then
            GarSlCheck = "Procentul din factura pentru garaje trebuie sa fie intre 0 si 100."
        End If
    End If
End Function

Public Sub GarSlSave(ByVal aid As Long)
    SetPut aid, "gar_sf", NumS(ToD(Gt("txtGaSum")))
    SetPut aid, "gar_hot", Trim$(Gt("txtGaHot"))
    SetPut aid, "gar_pct", NumS(ToD(Gt("txtGaPct")))
    GarSummary
End Sub

' ------------------------------------------------------------
'  Citire index lunar > Contoare garaje
' ------------------------------------------------------------

Public Function GarHasCt(ByVal aid As Long) As Boolean
    Dim pv As Variant, np As Long, r As Long
    If aid = 0 Then Exit Function
    If GarMode(aid) <> GM_CT Then Exit Function
    np = LoadBlk(WsP(), pv, 26)
    For r = 2 To np
        If VS(pv, r, 1) = CStr(aid) And IsGaraj(pv, r) Then
            GarHasCt = True
            Exit Function
        End If
    Next r
End Function

Private Sub CtGaMsg(ByVal t As String, ByVal ok As Boolean)
    Ctl("lblCtMsg").ForeColor = IIf(ok, RGB(0, 120, 0), RGB(160, 0, 0))
    Ctl("lblCtMsg").Caption = t
End Sub

' indexul anterior / nou al garajului in luna d
Private Sub GaRead(ByRef cv As Variant, ByVal nc As Long, ByVal aid As Long, ByVal key As String, ByVal d As Date, _
                   ByRef iA As Double, ByRef hA As Boolean, ByRef iNw As Double, ByRef hN As Boolean)
    Dim r As Long, dd As Date, best As Date, hB As Boolean, prv As Double, mS As Date
    hA = False: hN = False: iA = 0: iNw = 0
    mS = DateSerial(Year(d), Month(d), 1)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VS(cv, r, 3) = "-5" And VS(cv, r, 6) = key Then
            If VDt(cv, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    If VS(cv, r, 5) <> "" Then iNw = VD(cv, r, 5): hN = True
                    If VS(cv, r, 7) <> "" Then iA = VD(cv, r, 7): hA = True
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
    If Not hA And hB Then
        iA = prv
        hA = True
    End If
End Sub

Public Sub CtGaShow()
    Dim aid As Long, d As Date, pv As Variant, rws() As Long, m As Long, i As Long, r As Long, sets As Collection
    Dim md As String, sf As Double, hot As String, cv As Variant, nc As Long, l As Object, cb As Object, n As Long, keep As String
    Dim iA As Double, hA As Boolean, iNw As Double, hN As Boolean, ek As String, tk As Double, tl As Double, x As Variant, s As String, old As Boolean
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not ParseMon(Ctl("cboCtLuna").Text, d) Then
        Ctl("lblCtGaRes").Caption = "Alege luna cheltuielilor in Avizier > Facturi in curs de distribuire."
        Exit Sub
    End If
    s = GarIssue(aid, d)
    ek = aid & "|" & YM(d)
    md = GarMode(aid)
    m = SortedApts(aid, pv, rws)
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    Set l = Ctl("lstCtGa")
    Set cb = Ctl("cboCtGa")
    keep = cb.Text
    old = busy
    busy = True
    l.Clear
    cb.Clear
    For i = 1 To m
        r = rws(i - 1)
        If IsGaraj(pv, r) Then
            If md = GM_CT Then
                GaRead cv, nc, aid, AptKey(pv, r), d, iA, hA, iNw, hN
                cb.AddItem GarKeyTxt(AptKey(pv, r)) & " - " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
                cb.List(cb.ListCount - 1, 1) = AptKey(pv, r)
                l.AddItem GarKeyTxt(AptKey(pv, r))
                l.List(n, 1) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
                If hA Then l.List(n, 2) = FmtQ(iA)
                If hN Then l.List(n, 3) = FmtQ(iNw)
                If hA And hN Then
                    l.List(n, 4) = FmtQ(iNw - iA)
                    tk = tk + iNw - iA
                End If
                x = CGet(gAmt, ek & "|" & AptKey(pv, r), Empty)
                If Not IsEmpty(x) Then
                    l.List(n, 5) = Format$(x, "0.00")
                    tl = tl + x
                End If
                n = n + 1
            End If
        End If
    Next i
    If cb.ListCount > 0 Then
        cb.ListIndex = 0
        For i = 0 To cb.ListCount - 1
            If cb.List(i) = keep Then cb.ListIndex = i
        Next i
    End If
    busy = old
    CtGaLoadSel
    Ctl("lblCtGaRes").Caption = LunaTxt(d) & ":  " & n & " garaje cu contor, " & FmtQ(tk) & " kWh, " & Format$(tl, "0.00") & " lei" & _
        IIf(CGet(gPrc, ek, "") <> "", "   |   pret: " & CGet(gPrc, ek, ""), "   |   pretul pe kWh se calculeaza dupa ce introduci factura de curent si indexul contorului general") & _
        IIf(s <> "", vbLf & "ATENTIE: " & s, "")
    Ctl("lblCtGaRes").ForeColor = IIf(s <> "", RGB(160, 0, 0), RGB(0, 0, 0))
End Sub

Private Sub CtGaLoadSel()
    Dim aid As Long, d As Date, cv As Variant, nc As Long, iA As Double, hA As Boolean, iNw As Double, hN As Boolean, cb As Object, old As Boolean
    Set cb = Ctl("cboCtGa")
    aid = SelAsId()
    old = busy
    busy = True
    SetT "txtCtGaA", ""
    SetT "txtCtGaN", ""
    busy = old
    If cb.ListIndex < 0 Or aid = 0 Then Exit Sub
    If Not ParseMon(Ctl("cboCtLuna").Text, d) Then Exit Sub
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    GaRead cv, nc, aid, CStr(cb.List(cb.ListIndex, 1)), d, iA, hA, iNw, hN
    busy = True
    If hA Then SetT "txtCtGaA", FmtQ(iA)
    If hN Then SetT "txtCtGaN", FmtQ(iNw)
    busy = old
End Sub

Public Sub Do_cboCtGa_Change()
    If busy Then Exit Sub
    CtGaLoadSel
End Sub

Public Sub Do_lstCtGa_Click()
    Dim i As Long
    If busy Then Exit Sub
    i = Ctl("lstCtGa").ListIndex
    If i < 0 Or i >= Ctl("cboCtGa").ListCount Then Exit Sub
    Ctl("cboCtGa").ListIndex = i
End Sub

Public Sub Do_btnCtGaSave_Click()
    Dim aid As Long, d As Date, cb As Object, key As String, iA As Double, iNw As Double, hasA As Boolean
    Dim wc As Worksheet, cv As Variant, nc As Long, out() As Variant, no As Long, r As Long, c As Long, dd As Date
    aid = SelAsId()
    Set cb = Ctl("cboCtGa")
    If aid = 0 Or cb.ListIndex < 0 Then
        CtGaMsg "Alege garajul.", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboCtLuna").Text, d) Then
        CtGaMsg "Alege luna cheltuielilor in Avizier > Facturi in curs de distribuire.", False
        Exit Sub
    End If
    key = CStr(cb.List(cb.ListIndex, 1))
    If Not IsNum(Gt("txtCtGaN")) Then
        CtGaMsg "Scrie indexul nou al contorului garajului (de exemplu 1278 sau 1278,5).", False
        FocusC "txtCtGaN"
        Exit Sub
    End If
    iNw = ToD(Gt("txtCtGaN"))
    If Gt("txtCtGaA") = "" Then
        CtGaMsg "Scrie indexul anterior (la prima citire a garajului se scrie de mana).", False
        FocusC "txtCtGaA"
        Exit Sub
    End If
    If Not IsNum(Gt("txtCtGaA")) Then
        CtGaMsg "Indexul anterior nu este un numar.", False
        Exit Sub
    End If
    iA = ToD(Gt("txtCtGaA"))
    If iNw < iA Then
        CtGaMsg "Indexul nou (" & FmtQ(iNw) & ") este mai mic decat indexul anterior (" & FmtQ(iA) & "). Verifica citirea.", False
        Exit Sub
    End If
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    ReDim out(1 To nc + 1, 1 To 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VS(cv, r, 3) = "-5" And VS(cv, r, 6) = key And VDt(cv, r, 2, dd) Then
            If Year(dd) = Year(d) And Month(dd) = Month(d) Then GoTo nxt
        End If
        no = no + 1
        For c = 1 To 7
            out(no, c) = cv(r, c)
        Next c
nxt:
    Next r
    no = no + 1
    out(no, 1) = aid: out(no, 2) = DateSerial(Year(d), Month(d), 1): out(no, 3) = -5
    out(no, 4) = Round(iNw - iA, 3)
    out(no, 5) = iNw
    out(no, 6) = key
    out(no, 7) = iA
    If nc >= 2 Then wc.Range(wc.Cells(2, 1), wc.Cells(nc, 7)).ClearContents
    wc.Range("A2").Resize(no, 7).Value = out
    wc.Range(wc.Cells(2, 2), wc.Cells(no + 1, 2)).NumberFormat = "[$-418]mmmm yyyy"
    CtGaShow
    CtGaMsg "Indexul garajului " & GarKeyTxt(key) & " pe " & LunaTxt(d) & " a fost salvat (" & FmtQ(iNw - iA) & " kWh).", True
End Sub
