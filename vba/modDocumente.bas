Attribute VB_Name = "modDocumente"
Option Explicit
Option Private Module
Private daMode As String      ' fereastra de alegere a apartamentului (DaOpen)
Private daIdx() As Long

' soldurile de deschidere la nivelul asociatiei (completate de OpCalc)
Public gSitBad As String         ' cheile de control care nu trec la ultima situatie a soldurilor
Public gOpFurn As Double, gOpFurnN As Long, gOpSs As Double, gOpFpen As Double, gOpDeb As Double, gOpDif As Double

' ============================================================
'  Documente, registre, rapoarte contabile
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

' ============================================================
'  Documente: fisa apartament, situatia soldurilor (deschisa din Registre contabile), notificari,
'  lista avizier anonima
' ============================================================

Public Function FindAptIdx(ByVal aid As Long, ByVal key As String, ByRef pv As Variant, ByRef rws() As Long, ByRef m As Long) As Long
    Dim i As Long
    m = SortedApts(aid, pv, rws)
    For i = 1 To m
        If AptKey(pv, rws(i - 1)) = key Then
            FindAptIdx = i
            Exit Function
        End If
    Next i
End Function

Public Function DocSheet(ByVal nm As String, ByVal land As Boolean) As Worksheet
    Dim wt As Worksheet
    If SheetExists(nm) Then
        Set wt = DbWb.Worksheets(nm)
        wt.ResetAllPageBreaks
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = nm
    End If
    wt.Cells.Clear
    wt.Cells.Delete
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

Public Sub DocHead(ByVal wt As Worksheet, ByVal aid As Long, ByVal titlu As String, ByVal sub1 As String)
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

Public Sub TblHead(ByVal wt As Worksheet, ByVal rw As Long, ByVal c1 As Long, ByVal c2 As Long)
    With wt.Range(wt.Cells(rw, c1), wt.Cells(rw, c2))
        .Font.Bold = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .WrapText = True
        .HorizontalAlignment = -4108
    End With
End Sub

' ---------------- Fisa apartament ----------------

Public Function PenFrIn(ByVal aid As Long) As Boolean
    PenFrIn = (SetFrom(SetAll(aid), "pen_fr", "1") <> "0")
End Function

'  Regula penalizarilor, in UN singur loc: plafon (% din datorie) si oprire (zile penalizate)
Public Function PenCapPct(ByVal aid As Long) As Double
    Dim v As String
    v = SetFrom(SetAll(aid), "pen_cap", "100")
    If IsNum(v) Then PenCapPct = ToD(v)
    If PenCapPct <= 0 Or PenCapPct > 100 Then PenCapPct = 100
End Function

Public Function PenStopD(ByVal aid As Long) As Long
    Dim v As String
    v = SetFrom(SetAll(aid), "pen_stop", "0")
    If IsNum(v) Then PenStopD = CLng(ToD(v))
    If PenStopD < 0 Then PenStopD = 0
End Function

'  zile penalizate = zilele de intarziere (dupa gratie), limitate la oprire daca este setata
Public Function PenDays(ByVal late As Long, ByVal stopD As Long) As Long
    If late <= 0 Then
        PenDays = 0
    ElseIf stopD > 0 And late > stopD Then
        PenDays = stopD
    Else
        PenDays = late
    End If
End Function

Public Function PenRuleTxt(ByVal aid As Long) As String
    Dim c As Double, z As Long
    c = PenCapPct(aid)
    z = PenStopD(aid)
    If c < 99.999 Then PenRuleTxt = PenRuleTxt & " Plafon: penalizarea unei datorii nu depaseste " & Format$(c, "0.##") & " % din ea."
    If z > 0 Then PenRuleTxt = PenRuleTxt & " Oprire: penalizarea nu mai creste dupa " & CStr(z) & " zile penalizate."
End Function

' Datoria lunii curente preluata la inceput (total cheltuieli din ultima lista de dinainte de program).
' Este lista lunii dinaintea lunii de inceput: scadenta = 1 a lunii de inceput + zilele de scadenta.
Public Function CurDebt(ByVal aid As Long, ByRef pv As Variant, ByVal r As Long, ByVal ds As Date, ByRef dc As Date, ByRef lbl As String) As Double
    Dim zs As Long, pm As Date
    CurDebt = Round(VD(pv, r, 27), 2)
    If CurDebt <= 0.005 Then
        CurDebt = 0
        Exit Function
    End If
    zs = CLng(ToD(CellS(WsA(), AsRowOf(aid), 15)))
    pm = DateSerial(Year(ds), Month(ds) - 1, 1)
    dc = DateSerial(Year(ds), Month(ds), 1) + zs
    lbl = "Intretinere " & MonRo(Month(pm)) & " " & CStr(Year(pm))
End Function

' lista datoriilor lunare ale unui apartament (cronologic): restanta preluata + luna curenta preluata + luni din evidenta
Public Function PenCharges(ByVal aid As Long, ByVal key As String, ByRef pv As Variant, ByVal r As Long, ByRef cD() As Date, ByRef cA() As Double, _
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
Public Sub PenDetail(ByVal wt As Worksheet, ByRef rw As Long, ByVal aid As Long, ByVal key As String, ByRef pv As Variant, ByVal r As Long, ByVal asOf As Date)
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
            wt.Cells(rw, 8).Value = "maximum " & Format$(bs * capP, "0.00") & " lei"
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

Public Sub DoFisa()
    Dim aid As Long, key As String, pv As Variant, rws() As Long, m As Long, ix As Long, r As Long, ar As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim wt As Worksheet, rw As Long, lv As Variant, nl As Long, iv As Variant, ni As Long
    Dim cD() As Date, cA() As Double, cT() As String, nC As Long, i As Long, t As Long, dd As Date, ds As Date, hasDs As Boolean, zs As Long
    Dim payI As Double, rmn As Double, take As Double, a1 As Double, a2 As Double, a3 As Double, totC As Double, tsc As String
    Dim totP As Double, chv As Variant, nch As Long, lastNr As String, dtx As String, j As Long
    Dim oiR() As Long, nOi As Long, qq As Long, jj As Long, dA As Date, dB As Date, fdR As Double, fdP As Double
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
        cA(nC) = CurDebt(aid, pv, r, ds, cD(nC), cT(nC))
        If cA(nC) > 0 Then nC = nC + 1
    End If
    nl = LoadBlk(DbWb.Worksheets(SH_LG), lv, 5)
    For i = 2 To nl
        If VS(lv, i, 1) = CStr(aid) And VS(lv, i, 3) = key Then
            If VDt(lv, i, 2, dd) And nC < 400 Then
                tsc = "Intretinere " & MonRo(Month(dd)) & " " & CStr(Year(dd))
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
    wt.Cells(10, 1).Value = "Numar persoane:"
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
    wt.Cells(rw, 1).Value = "Fonduri restante preluate (rulment + reparatii)"
    fdR = FondOpenDue(aid, key, VD(pv, r, 28), 12)
    fdP = FondOpenDue(aid, key, VD(pv, r, 29), 13)
    wt.Cells(rw, 3).Value = fdR + fdP
    rw = rw + 1
    wt.Cells(rw, 1).Value = "TOTAL DE PLATA"
    wt.Cells(rw, 3).Formula = "=C" & (rw - 3) & "+C" & (rw - 2) & "+C" & (rw - 1)
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 3)).Font.Bold = True
    wt.Range(wt.Cells(rw - 3, 3), wt.Cells(rw, 3)).NumberFormat = "#,##0.00"
    rw = rw + 2
    wt.Cells(rw, 1).Value = "FONDURI"
    wt.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 5)).Value = Array("Fond", "La inceput", "Incasat", "Total", "Restant preluat ramas de incasat")
    TblHead wt, rw, 1, 5
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Fond de rulment"
    wt.Cells(rw, 2).Value = VD(pv, r, 21)
    wt.Cells(rw, 3).Value = a1
    wt.Cells(rw, 4).Formula = "=B" & rw & "+C" & rw
    wt.Cells(rw, 5).Value = fdR
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Fond de reparatii"
    wt.Cells(rw, 2).Value = VD(pv, r, 22)
    wt.Cells(rw, 3).Value = a2
    wt.Cells(rw, 4).Formula = "=B" & rw & "+C" & rw
    wt.Cells(rw, 5).Value = fdP
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Penalizari incasate"
    wt.Cells(rw, 2).Value = VD(pv, r, 20)
    wt.Cells(rw, 3).Value = a3
    wt.Cells(rw, 4).Formula = "=B" & rw & "+C" & rw
    wt.Range(wt.Cells(rw - 2, 2), wt.Cells(rw, 5)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(rw - 3, 1), wt.Cells(rw, 5)).Borders.LineStyle = 1
    rw = rw + 3
    SignBlock wt, rw, aid
    DbWb.Activate: wt.Activate
    FastOff
    InMsg "Fisa apartamentului este in foaia FISA_AP (A4)" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la fisa: " & Err.Description, False
End Sub

' ---------------- Fisa apometre: istoricul indexurilor fiecarui apometru al apartamentului ----------------
' APOMETRE: col. 2-4 bloc / scara / ap, 5 apometru, 6 tip, 7 serie, 9 index initial, 10 id; CITIRI (Id ap. = -4):
' col. 2 luna, 4 index nou, 5 index vechi, 6 "M<id>", 7 consum
Public Sub DoFisaApo()
    Dim aid As Long, key As String, pv As Variant, rws() As Long, m As Long, ix As Long, r As Long
    Dim wo As Worksheet, ov As Variant, no As Long, o As Long, cv As Variant, nc As Long, q As Long, i As Long, j As Long
    Dim wt As Worksheet, rw As Long, h0 As Long, nM As Long, mk As String, dd As Date
    Dim mD() As Date, mN() As Double, mV() As Variant, mC() As Variant, n As Long, prevN As Variant
    Dim tD As Date, tN As Double, tV As Variant, tC As Variant
    aid = SelAsId()
    If aid = 0 Or inCur < 0 Or inCur >= inN Then
        InMsg "Alege mai intai apartamentul.", False
        Exit Sub
    End If
    key = inK(inCur)
    ix = FindAptIdx(aid, key, pv, rws, m)
    If ix = 0 Then Exit Sub
    r = rws(ix - 1)
    AoEnsureIds
    Set wo = DbWb.Worksheets(SH_O)
    no = LastRow(wo)
    If no >= 2 Then ov = wo.Range(wo.Cells(1, 1), wo.Cells(no, 10)).Value
    For o = 2 To no
        If CStr(ov(o, 1)) = CStr(aid) And CStr(ov(o, 2)) = VS(pv, r, 3) And CStr(ov(o, 3)) = VS(pv, r, 4) And CStr(ov(o, 4)) = VS(pv, r, 5) Then nM = nM + 1
    Next o
    If nM = 0 Then
        InMsg "Apartamentul " & GarKeyTxt(key) & " nu are apometre inregistrate (Structura > Apometre).", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    Set wt = DocSheet("FISA_APOMETRE", False)
    DocHead wt, aid, "FISA APOMETRE", "Bloc " & VS(pv, r, 3) & ", Scara " & VS(pv, r, 4) & ", Apartament " & VS(pv, r, 5) & "  -  situatia la " & Format$(Date, "dd.mm.yyyy")
    wt.Columns(1).ColumnWidth = 22
    wt.Range(wt.Columns(2), wt.Columns(4)).ColumnWidth = 16
    wt.Cells(8, 1).Value = "Proprietar:"
    wt.Cells(8, 2).Value = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
    wt.Cells(8, 1).Font.Bold = True
    rw = 10
    ReDim mD(0 To nc): ReDim mN(0 To nc): ReDim mV(0 To nc): ReDim mC(0 To nc)
    For o = 2 To no
        If CStr(ov(o, 1)) = CStr(aid) And CStr(ov(o, 2)) = VS(pv, r, 3) And CStr(ov(o, 3)) = VS(pv, r, 4) And CStr(ov(o, 4)) = VS(pv, r, 5) Then
            mk = "M" & CStr(ov(o, 10))
            ' citirile apometrului, in ordinea lunilor
            n = 0
            For q = 2 To nc
                If VS(cv, q, 1) = CStr(aid) And VS(cv, q, 3) = "-4" And VS(cv, q, 6) = mk And VS(cv, q, 4) <> "" Then
                    If VDt(cv, q, 2, dd) Then
                        tD = DateSerial(Year(dd), Month(dd), 1): tN = VD(cv, q, 4): tV = cv(q, 5): tC = cv(q, 7)
                        j = n
                        Do While j > 0
                            If mD(j - 1) <= tD Then Exit Do
                            mD(j) = mD(j - 1): mN(j) = mN(j - 1): mV(j) = mV(j - 1): mC(j) = mC(j - 1)
                            j = j - 1
                        Loop
                        mD(j) = tD: mN(j) = tN: mV(j) = tV: mC(j) = tC
                        n = n + 1
                    End If
                End If
            Next q
            wt.Cells(rw, 1).Value = "Apometru: " & Trim$(CStr(ov(o, 5))) & "  -  " & CStr(ov(o, 6)) & IIf(Trim$(CStr(ov(o, 7))) <> "", "  -  serie " & CStr(ov(o, 7)), "")
            wt.Cells(rw, 1).Font.Bold = True
            rw = rw + 1
            h0 = rw
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 4)).Value = Array("Luna", "Index vechi", "Index nou", "Consum (mc)")
            TblHead wt, rw, 1, 4
            ' index vechi: cel scris la citire, altfel indexul nou al lunii anterioare (prima luna: indexul initial)
            prevN = IIf(Trim$(CStr(ov(o, 9))) <> "", ToD(CStr(ov(o, 9))), Empty)
            For i = 0 To n - 1
                rw = rw + 1
                wt.Cells(rw, 1).Value = MonRo(Month(mD(i))) & " " & Year(mD(i))
                If Trim$(CStr(mV(i))) <> "" Then prevN = ToD(CStr(mV(i)))
                If Not IsEmpty(prevN) Then wt.Cells(rw, 2).Value = prevN
                wt.Cells(rw, 3).Value = mN(i)
                If Trim$(CStr(mC(i))) <> "" Then
                    wt.Cells(rw, 4).Value = ToD(CStr(mC(i)))
                ElseIf Not IsEmpty(prevN) Then
                    wt.Cells(rw, 4).Value = Round(mN(i) - prevN, 3)
                End If
                prevN = mN(i)
            Next i
            If n = 0 Then
                rw = rw + 1
                wt.Cells(rw, 1).Value = "(nu exista citiri)"
            Else
                rw = rw + 1
                wt.Cells(rw, 1).Value = "TOTAL CONSUM"
                wt.Cells(rw, 4).Formula = "=SUM(D" & (h0 + 1) & ":D" & (rw - 1) & ")"
                wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 4)).Font.Bold = True
            End If
            wt.Range(wt.Cells(h0 + 1, 2), wt.Cells(rw, 4)).NumberFormat = "0.000"
            wt.Range(wt.Cells(h0, 1), wt.Cells(rw, 4)).Borders.LineStyle = 1
            rw = rw + 2
        End If
    Next o
    SignBlock wt, rw, aid
    DbWb.Activate: wt.Activate
    FastOff
    InMsg "Fisa apometre este in foaia FISA_APOMETRE (A4)" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la fisa apometre: " & Err.Description, False
End Sub

' ---------------- Situatia soldurilor ----------------

Public Sub DoSolduri()
    Dim aid As Long, dSit As Date, ok As Boolean, df As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Gt("txtDcSitD") = "" Then
        dSit = Date
    ElseIf Not ParseDt(Gt("txtDcSitD"), dSit) Then
        InMsg "Data situatiei: foloseste formatul zz.ll.aaaa.", False
        Exit Sub
    End If
    df = SitBuild(aid, dSit, True, ok)
    If ok Then InMsg "Situatia soldurilor la " & Format$(dSit, "dd.mm.yyyy") & " este in foaia ACTIVPASIV_" & aid & IIf(gSitBad = "", " (toate cheile de control se verifica).", IIf(UBound(Split(gSitBad, vbCrLf)) = 1, " (o cheie de control nu se verifica", " (" & CStr(UBound(Split(gSitBad, vbCrLf))) & " chei de control nu se verifica") & " - vezi mesajul si detaliile din foaie)."), (gSitBad = "")
End Sub

' ---------------- Notificari de restanta ----------------

Public Sub PutPar(ByVal wt As Worksheet, ByVal rw As Long, ByVal t As String)
    Dim n As Long
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 8)).Merge
    wt.Cells(rw, 1).Value = t
    wt.Cells(rw, 1).WrapText = True
    wt.Cells(rw, 1).VerticalAlignment = -4160
    n = (Len(t) + 94) \ 95
    If n < 1 Then n = 1
    wt.Rows(rw).RowHeight = 14 * n + 3
End Sub

Public Function NotifBlock(ByVal wt As Worksheet, ByVal rw As Long, ByVal aid As Long, ByVal pv As Variant, ByVal r As Long, ByVal rest As Double, ByVal pen As Double, ByVal zile As Long, ByVal nrN As Long, Optional ByVal cur As Double = 0) As Long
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
    PutPar wt, rw + 9, TextC("NotifBlock_001") & Format$(Date, "dd.mm.yyyy") & TextC("NotifBlock_002")
    wt.Cells(rw + 10, 1).Value = "   - restanta la cotele de intretinere si contributii (scadenta depasita):  " & Format$(rest, "#,##0.00") & " lei"
    wt.Cells(rw + 11, 1).Value = "   - penalizari de intarziere calculate:  " & Format$(pen, "#,##0.00") & " lei  (" & CellS(WsA(), ar, 17) & " % / zi, dupa o perioada de gratie de " & CellS(WsA(), ar, 16) & " zile)" & PenRuleTxt(aid)
    wt.Cells(rw + 12, 1).Value = "   - lista de plata curenta, inca in termen (nu este restanta):  " & Format$(cur, "#,##0.00") & " lei"
    wt.Cells(rw + 13, 1).Value = "   TOTAL DATORAT:  " & Format$(rest + pen + cur, "#,##0.00") & " lei  (din care restanta si penalizari: " & Format$(rest + pen, "#,##0.00") & " lei)"
    wt.Cells(rw + 13, 1).Font.Bold = True
    q = rw + 15
    If pen > 0.005 Then
        PenDetail wt, q, aid, VS(pv, r, 3) & "|" & VS(pv, r, 4) & "|" & VS(pv, r, 5), pv, r, Date
        q = q + 2
    End If
    PutPar wt, q + 0, TextC("NotifBlock_003")
    PutPar wt, q + 1, "Va rugam sa achitati suma de mai sus in termen de " & CStr(zile) & TextC("NotifBlock_004")
    PutPar wt, q + 2, TextC("NotifBlock_005")
    PutPar wt, q + 3, TextC("NotifBlock_006")
    wt.Cells(q + 5, 1).Value = "Administrator: " & RolName(aid, "adm")
    wt.Cells(q + 6, 1).Value = "Semnatura si stampila: ____________________"
    wt.Cells(q + 7, 1).Value = TextC("NotifBlock_007")
    wt.Cells(q + 7, 1).Font.Size = 8
    NotifBlock = q + 10
End Function

Public Sub DoNotif(ByVal allAp As Boolean)
    Dim aid As Long, key As String, pv As Variant, rws() As Long, m As Long, ix As Long, r As Long, i As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim wt As Worksheet, rw As Long, nN As Long, zile As Long, okN As Boolean, nr0 As Long, nk As String, ovd() As Double, cur As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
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
    ovd = gRestOvd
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
    ' numerotare continua pe an (nu reincepe de la 1 la fiecare tiparire)
    nk = "notif_nr_" & Year(Date)
    nr0 = CLng(Val(SetFrom(SetAll(aid), nk, "0")))
    For i = 1 To m
        r = rws(i - 1)
        ' se notifica doar restanta (scadenta depasita) si penalizarile; lista curenta se mentioneaza in total
        okN = (ovd(i) + pen(i) > 0.005)
        If Not allAp Then okN = okN And (AptKey(pv, r) = inK(inCur))
        If okN Then
            nN = nN + 1
            If nN > 1 Then wt.HPageBreaks.Add Before:=wt.Cells(rw, 1)
            cur = rest(i) - ovd(i)
            If cur < 0 Then cur = 0
            rw = NotifBlock(wt, rw, aid, pv, r, ovd(i), pen(i), zile, nr0 + nN, cur)
        End If
    Next i
    If nN > 0 Then SetPut aid, nk, CStr(nr0 + nN)
    If nN = 0 Then
        FastOff
        InMsg IIf(allAp, "Nu exista apartamente cu restante sau penalizari de notificat.", "Apartamentul ales nu are restante sau penalizari; notificarea nu se emite."), False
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

Public Sub DocOpen()
    If SelAsId() = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    Ctl("lblDcAp").Caption = ""
    Ctl("frDa").Visible = False
    PageVis ncIn, False
    Ctl("frDc").Visible = True
    Ctl("frDc").ZOrder 0
End Sub

' ------------------------------------------------------------
'  Fereastra de alegere a apartamentului: fiecare document are fereastra lui
'  (fisa, notificare, notificari pentru toti restantierii, adeverinta)
' ------------------------------------------------------------
Private Sub DaMsg(ByVal t As String)
    Ctl("lblDaMsg").ForeColor = RGB(160, 0, 0)
    Ctl("lblDaMsg").Caption = t
End Sub

Public Sub DaOpen(ByVal md As String)
    Dim aid As Long, f As Object, oneAp As Boolean, notif As Boolean, z As String, old As Boolean
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblDcMsg").Caption = "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie)."
        Exit Sub
    End If
    daMode = md
    If inN <= 0 Then RefreshIn
    oneAp = (md <> "notifall")
    notif = (md = "notif" Or md = "notifall")
    Select Case md
        Case "fisa"
            Ctl("lblDaTit").Caption = "Fisa apartamentului - alege apartamentul"
            Ctl("btnDaOk").Caption = "Previzualizeaza fisa"
        Case "notif"
            Ctl("lblDaTit").Caption = "Notificare de restanta - alege apartamentul"
            Ctl("btnDaOk").Caption = "Previzualizeaza notificarea"
        Case "notifall"
            Ctl("lblDaTit").Caption = "Notificari pentru toti restantierii (o pagina pe apartament)"
            Ctl("btnDaOk").Caption = "Previzualizeaza notificarile"
        Case "adev"
            Ctl("lblDaTit").Caption = "Adeverinta lipsa datorii (art. 33) - alege apartamentul"
            Ctl("btnDaOk").Caption = "Previzualizeaza adeverinta"
        Case "apo"
            Ctl("lblDaTit").Caption = "Fisa apometre - alege apartamentul"
            Ctl("btnDaOk").Caption = "Previzualizeaza fisa"
    End Select
    Set f = Ctl("frDa")
    Ctl("lbDaQ").Visible = oneAp
    Ctl("txtDaQ").Visible = oneAp
    Ctl("lstDa").Visible = oneAp
    Dim c As Object
    For Each c In f.Controls
        If Left$(c.Name, 3) = "hDa" Then c.Visible = oneAp
    Next c
    Ctl("lbDaZ").Visible = notif
    Ctl("txtDaZ").Visible = notif
    If oneAp Then
        Ctl("lbDaZ").Top = 238: Ctl("txtDaZ").Top = 251
        Ctl("btnDaOk").Top = 246: Ctl("btnDaX").Top = 246
        Ctl("lblDaMsg").Top = 278
        f.Height = 316
    Else
        Ctl("lbDaZ").Top = 30: Ctl("txtDaZ").Top = 43
        Ctl("btnDaOk").Top = 38: Ctl("btnDaX").Top = 38
        Ctl("lblDaMsg").Top = 70
        f.Height = 106
    End If
    If notif Then
        z = SetFrom(SetAll(aid), "notif_zile", "")
        If z = "" Then z = Gt("txtDcZile")
        If z = "" Then z = "10"
        SetT "txtDaZ", z
    End If
    old = busy
    busy = True
    SetT "txtDaQ", ""
    busy = old
    DaFill
    DaMsg ""
    f.Visible = True
    f.ZOrder 0
    On Error Resume Next
    If oneAp Then Ctl("txtDaQ").SetFocus Else Ctl("txtDaZ").SetFocus
    On Error GoTo 0
End Sub

' lista apartamentelor, filtrata dupa numar sau nume (aceeasi ordine ca in Incasari)
Public Sub DaFill()
    Dim q As String, i As Long, n As Long, l As Object, src As Object, ok As Boolean, one As Long
    Set l = Ctl("lstDa")
    Set src = Ctl("lstInAp")
    l.Clear
    If inN <= 0 Then Exit Sub
    ReDim daIdx(0 To inN - 1)
    q = Norm(Trim$(Gt("txtDaQ")))
    For i = 0 To inN - 1
        If q = "" Then
            ok = True
        Else
            ok = (Norm(CStr(src.List(i, 2))) = q) Or (Left$(Norm(CStr(src.List(i, 2))), Len(q)) = q) _
                 Or (InStr(1, Norm(CStr(src.List(i, 3))), q) > 0)
        End If
        If ok Then
            l.AddItem src.List(i, 0)
            l.List(n, 1) = src.List(i, 1)
            l.List(n, 2) = src.List(i, 2)
            l.List(n, 3) = src.List(i, 3)
            l.List(n, 4) = src.List(i, 4)
            daIdx(n) = i
            If i = inCur Then one = n + 1
            n = n + 1
        End If
    Next i
    If n = 1 Then
        l.ListIndex = 0
    ElseIf one > 0 And q = "" Then
        l.ListIndex = one - 1
    End If
End Sub

Public Sub Do_txtDaQ_Change()
    If busy Then Exit Sub
    DaFill
End Sub

Public Sub Do_btnDaX_Click()
    Ctl("frDa").Visible = False
End Sub

Public Sub Do_btnDaOk_Click()
    Dim i As Long, z As String, aid As Long
    aid = SelAsId()
    If daMode = "notif" Or daMode = "notifall" Then
        z = Gt("txtDaZ")
        If z = "" Then z = "10"
        If Not IsNum(z) Then
            DaMsg "Termenul de plata trebuie sa fie un numar de zile (de exemplu 10)."
            Exit Sub
        End If
        If ToD(z) < 1 Or ToD(z) > 365 Then
            DaMsg "Termenul de plata trebuie sa fie intre 1 si 365 de zile."
            Exit Sub
        End If
        z = CStr(CLng(ToD(z)))
        SetT "txtDcZile", z
        SetPut aid, "notif_zile", z
    End If
    If daMode <> "notifall" Then
        i = Ctl("lstDa").ListIndex
        If i < 0 Then
            DaMsg "Alege apartamentul din lista (scrie numele sau numarul apartamentului in casuta de cautare)."
            Exit Sub
        End If
        ' apartamentul ales devine apartamentul selectat (ca in Incasari)
        Ctl("lstInAp").ListIndex = daIdx(i)
        inCur = daIdx(i)
        InSelInfo
    End If
    Ctl("frDa").Visible = False
    Select Case daMode
        Case "fisa": Do_btnDcFisa_Click
        Case "notif": Do_btnDcNot_Click
        Case "notifall": Do_btnDcNotAll_Click
        Case "adev": Do_btnDcAdev_Click
        Case "apo"
            DcBack
            DoFisaApo
    End Select
End Sub

Public Sub DcBack()
    If docTab Then Exit Sub
    Ctl("frDc").Visible = False
    PageVis ncIn, True
End Sub

Public Sub Do_btnDcFisa_Click()
    DcBack
    DoFisa
End Sub

Public Sub Do_btnDcNot_Click()
    DcBack
    DoNotif False
End Sub

Public Sub Do_btnDcNotAll_Click()
    DcBack
    DoNotif True
End Sub

' ============================================================
'  Legea 196/2018 + OMFP 3103/2017: jurnal, creante, adeverinta,
'  rapoarte, termene, buget, inventar, predare-primire, registre AG
' ============================================================

Public Sub DoCreante()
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
    wt.Cells(2, 1).Value = "Situatie la " & Format$(Date, "dd.mm.yyyy") & TextC("DoCreante_001") & Format$(sal, "0") & " lei - modifica in SETARI, cheia sal_min)."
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
    wt.Cells(rw, 1).Value = TextC("DoCreante_002")
    wt.Cells(rw, 1).Font.Bold = True
    For i = 1 To m
        If rest(i) < -0.005 Then
            r = rws(i - 1)
            rw = rw + 1
            wt.Cells(rw, 1).Value = "Bloc " & VS(pv, r, 3) & ", scara " & VS(pv, r, 4) & ", apartament " & VS(pv, r, 5) & " - " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7)) & ": " & Format$(-rest(i), "0.00") & " lei"
            nEx = nEx + 1
        End If
    Next i
    If nEx = 0 Then
        rw = rw + 1
        wt.Cells(rw, 1).Value = "Nu exista excedente."
    End If
    wt.Cells(rw + 2, 1).Value = TextC("DoCreante_003")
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

Public Sub DoAdev()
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
    PLine wt, rw, TextC("DoAdev_001"), False, 10
    rw = rw + 3
    rw = SignBlock(wt, rw, aid)
    PLine wt, rw, "Stampila asociatiei", False, 10
    FastOff
    InMsg "Adeverinta este in foaia ADEVERINTA_DATORII" & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la adeverinta: " & Err.Description, False
End Sub

Public Sub DoSemestrial()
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
    PLine wt, rw, TextC("DoSemestrial_001"), False, 9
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
    SignBlock wt, rw + 11, aid, True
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

Public Function EnsureRegSheet(ByVal nm As String, ByVal titlu As String, ByVal hdr As Variant, ByVal wid As Variant, ByVal note As String) As Worksheet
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

Public Sub DoTermene()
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
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
    wt.Cells(rw, 1).Value = TextC("DoTermene_001")
    wt.Cells(rw, 2).Value = "art. 77"
    wt.Cells(rw, 3).Value = "Setat: " & CellS(WsA(), AsRowOf(aid), 15) & " zile termen, " & CellS(WsA(), AsRowOf(aid), 16) & " zile gratie, " & CellS(WsA(), AsRowOf(aid), 17) & "%/zi"
    wt.Cells(rw, 4).Value = IIf(ToD(CellS(WsA(), AsRowOf(aid), 15)) > 30 Or ToD(CellS(WsA(), AsRowOf(aid), 17)) > 0.2, "ATENTIE: depaseste limitele legale", "ok")
    rw = rw + 1
    wt.Cells(rw, 1).Value = TextC("DoTermene_002")
    wt.Cells(rw, 2).Value = "art. 66 alin. 1 lit. n, art. 70 alin. 2"
    wt.Cells(rw, 3).Value = "30.06 si 31.12 (Documente > Raport semestrial)"
    wt.Cells(rw, 4).Value = "periodic"
    rw = rw + 1
    wt.Cells(rw, 1).Value = "Incasari in numerar depuse in cont in 24 de ore; numerar maximum 1.000 lei pe luna"
    wt.Cells(rw, 2).Value = "art. 67 alin. 2 si 5"
    BuildRegistre aid
    wt.Cells(rw, 3).Value = IIf(gAlert = "", "Nicio abatere in registrul CASA", Replace(gAlert, vbLf, " | "))
    wt.Cells(rw, 4).Value = IIf(gAlert = "", "ok", "ATENTIE")
    rw = rw + 1
    wt.Cells(rw, 1).Value = TextC("DoTermene_003")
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
                    wt.Cells(rw, 2).Value = "art. 46 alin. 1 (maximum 4 ani)"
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

Public Sub DoBuget()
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
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
    wb.Cells(3, 1).Value = TextC("DoBuget_001")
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
    wb.Cells(rw + 2, 1).Value = TextC("DoBuget_002")
    SignBlock wb, rw + 4, aid, True
    FastOff
    InMsg "Bugetul si executia anului " & an & " sunt in foaia BUGET_" & aid & " (completeaza coloana B)" & PrTail(PrintDirect(wb)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la buget: " & Err.Description, False
End Sub

Public Sub DoInventar(Optional ByVal dInv As Date = 0)
    Dim aid As Long, wt As Worksheet, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double, cred As Double, r As Long, rw As Long, i As Long
    Dim nmv As Variant, vl As Variant, svAs As Date
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia.", False
        Exit Sub
    End If
    svAs = gAsOf
    If dInv > 0 Then gAsOf = dInv
    FastOn
    On Error GoTo eh
    BuildRegistre aid
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
    wt.Cells(1, 1).Value = "REGISTRUL-INVENTAR (cod 14-1-2) - " & CellS(WsA(), AsRowOf(aid), 2)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 1).Font.Size = 14
    wt.Cells(2, 1).Value = "Inventariere la " & Format$(AsOfD(), "dd.mm.yyyy") & TextC("DoInventar_001")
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
    wt.Cells(15, 1).Value = "Comisia de inventariere: ______________  ______________"
    SignBlock wt, 17, aid, True
    DbWb.Activate
    wt.Activate
    FastOff
    gAsOf = svAs
    InMsg "Registrul-inventar este in foaia INVENTAR_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    gAsOf = svAs
    InMsg "Eroare la inventar: " & Err.Description, False
End Sub

Public Sub DoPredare()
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
    PLine wt, rw, TextC("DoPredare_001"), False, 9
    rw = rw + 1
    PLine wt, rw, "Predator: ______________________    Primitor: ______________________", False, 10
    rw = rw + 1
    PLine wt, rw, TextC("DoPredare_002"), False, 10
    rw = rw + 1
    PLine wt, rw, "Situatia financiara la data predarii:", True, 10
    PLine wt, rw, "Casa: " & Format$(gCasa, "0.00") & " lei;  Banca: " & Format$(gBanca, "0.00") & " lei", False, 10
    PLine wt, rw, "Fond de rulment: " & Format$(gFr, "0.00") & " lei;  Fond de reparatii: " & Format$(gFrep, "0.00") & " lei;  Fond de penalizari: " & Format$(gFpen, "0.00") & " lei;  Sume speciale: " & Format$(gSs, "0.00") & " lei", False, 10
    PLine wt, rw, "Debitori (restante proprietari): " & Format$(gDeb, "0.00") & " lei;  Penalizari de incasat: " & Format$(gPenC, "0.00") & " lei", False, 10
    rw = rw + 1
    PLine wt, rw, "Mentiuni / documente lipsa: ________________________________________________", False, 10
    rw = rw + 2
    PLine wt, rw, TextC("DoPredare_003") & RolName(aid, "pres") & "      Cenzor: ______________", False, 10
    FastOff
    InMsg "Procesul-verbal de predare-primire este in foaia PREDARE_PRIMIRE_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la predare-primire: " & Err.Description, False
End Sub

Public Sub Do_btnDcCrea_Click()
    DcBack
    DoCreante
End Sub

Public Sub Do_btnDcAdev_Click()
    DcBack
    DoAdev
End Sub

Public Sub Do_btnRrSem_Click()
    DoSemestrial
End Sub

Public Sub Do_btnDcTer_Click()
    DcBack
    DoTermene
End Sub

Public Sub Do_btnRrBug_Click()
    DoBuget
End Sub

Public Sub Do_btnDcPred_Click()
    DcBack
    DoPredare
End Sub

Public Sub DoExcDef()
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
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
        PLine wt, rw, TextC("DoExcDef_001") & Format$(deb, "0.00") & " lei) explica o parte din deficit si se recupereaza conform art. 77-80.", False, 10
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
                wt.Cells(rw, 1).Value = "Bloc " & VS(pv, rws(i - 1), 3) & ", scara " & VS(pv, rws(i - 1), 4) & ", apartament " & VS(pv, rws(i - 1), 5) & " - " & Trim$(VS(pv, rws(i - 1), 6) & " " & VS(pv, rws(i - 1), 7))
                wt.Cells(rw, 2).Value = VD(pv, rws(i - 1), 11) / tm * 100
                wt.Cells(rw, 3).Value = Round(-df * VD(pv, rws(i - 1), 11) / tm, 2)
                wt.Cells(rw, 2).NumberFormat = "0.0000"
                wt.Cells(rw, 3).NumberFormat = "#,##0.00"
            Next i
            wt.Columns(3).ColumnWidth = 16
        End If
    Else
        PLine wt, rw, TextC("DoExcDef_002"), False, 10
    End If
    rw = rw + 1
    PLine wt, rw, TextC("DoExcDef_003"), False, 9
    FastOff
    InMsg "Situatia excedent/deficit este in foaia EXCEDENT_DEFICIT_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la excedent/deficit: " & Err.Description, False
End Sub

Public Sub Do_btnRrExc_Click()
    DoExcDef
End Sub

' Contabilitate > Registre contabile > Situatia soldurilor: fereastra cu data si validarea
Public Sub Do_btnRrSit_Click()
    If SelAsId() = 0 Then
        RrMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Gt("txtDcSitD") = "" Then SetT "txtDcSitD", Format$(Date, "dd.mm.yyyy")
    SitLockLbl
    Ctl("lblSpMsg").Caption = ""
    Ctl("frSp").Visible = True
    Ctl("frSp").ZOrder 0
End Sub

Public Sub Do_btnSpGo_Click()
    DoSolduri
End Sub


' situatia soldurilor la sfarsitul lunii d (folosita dupa repartizarea lunii si la setul de documente)
Public Function MakeActivPasiv(ByVal aid As Long, ByVal d As Date, ByVal show As Boolean, ByRef ok As Boolean) As Double
    Dim dSit As Date
    dSit = DateSerial(Year(d), Month(d) + 1, 0)
    If dSit > Date Then dSit = Date
    MakeActivPasiv = SitBuild(aid, dSit, show, ok)
End Function

'  --- deschiderea (bilant initial) ---

Public Function OpLocked(ByVal aid As Long) As Boolean
    OpLocked = (SetFrom(SetAll(aid), "open_lock", "") <> "")
End Function

Public Function OpLockText(ByVal aid As Long) As String
    Dim s As String
    s = SetFrom(SetAll(aid), "open_lock", "")
    If s = "" Then
        OpLockText = "Deschiderea NU este validata (Contabilitate > Setari contabile, punctul 4)."
    Else
        OpLockText = "Deschidere validata la " & s & "."
    End If
End Function

' suma salvata pentru asociatie (soldurile de deschidere la nivelul asociatiei)
Public Function OpVal(ByVal aid As Long, ByVal k As String) As Double
    OpVal = Val(Replace(SetFrom(SetAll(aid), k, ""), ",", "."))
End Function

Private Sub OpPutVal(ByVal aid As Long, ByVal k As String, ByVal v As Double)
    SetPut aid, k, Replace(Format$(Round(v, 2), "0.00"), ",", ".")
End Sub

' prima zi a lunii de inceput (0 = nesetata)
Public Function OpStart(ByVal aid As Long) As Date
    Dim v As Variant
    If AsRowOf(aid) = 0 Then Exit Function
    v = WsA().Cells(AsRowOf(aid), 14).Value
    If IsDate(v) Then OpStart = DateSerial(Year(v), Month(v), 1)
End Function

' factura de la preluare: luna cheltuielilor (sau, fara luna, data facturii) inainte de luna de inceput
Public Function OpInvIs(ByRef fv As Variant, ByVal r As Long, ByVal dSt As Date) As Boolean
    Dim dd As Date
    If dSt = 0 Then Exit Function
    If ParseMon(VS(fv, r, 3), dd) Then
        OpInvIs = (dd < dSt)
    ElseIf VDt(fv, r, 6, dd) Then
        OpInvIs = (dd < dSt)
    End If
End Function

' facturile furnizorilor neachitate la preluare: suma ramasa de plata inainte de luna de inceput
Public Function OpFurn(ByVal aid As Long, ByRef nInv As Long) As Double
    Dim fv As Variant, nf As Long, pl As Variant, np As Long, r As Long, dSt As Date, ix As Collection, k As Long, dd As Date, s As Double
    Dim pd() As Double
    nInv = 0
    dSt = OpStart(aid)
    If dSt = 0 Then Exit Function
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
    If nf < 2 Then Exit Function
    np = LoadBlk(DbWb.Worksheets(SH_PL), pl, 7)
    ReDim pd(0 To nf)
    Set ix = New Collection
    For r = 2 To nf
        On Error Resume Next
        ix.Add r, "k" & VS(fv, r, 1)
        On Error GoTo 0
    Next r
    For r = 2 To np
        k = 0
        On Error Resume Next
        k = ix("k" & VS(pl, r, 2))
        On Error GoTo 0
        If k > 0 Then
            If VDt(pl, r, 3, dd) Then
                If dd < dSt Then pd(k) = pd(k) + VD(pl, r, 4)
            End If
        End If
    Next r
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If OpInvIs(fv, r, dSt) Then
                If Round(VD(fv, r, 9) - pd(r), 2) > 0.005 Then
                    s = s + Round(VD(fv, r, 9) - pd(r), 2)
                    nInv = nInv + 1
                End If
            End If
        End If
    Next r
    OpFurn = Round(s, 2)
End Function

Public Function OpCalc(ByVal aid As Long, ByRef casa As Double, ByRef banca As Double, ByRef rest As Double, ByRef fr As Double, ByRef frep As Double, ByRef alte As Double) As Double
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
            ' activ: restanta + datoria lunii curente + fondurile restante (de incasat)
            ' pasiv: fondurile constituite = achitat + restant
            ' sumele se iau rotunjite la bani, la fel ca in liste si in situatia soldurilor
            rest = rest + Round(CellD(wp, r, 19), 2) + Round(CellD(wp, r, 27), 2) + Round(CellD(wp, r, 28), 2) + Round(CellD(wp, r, 29), 2)
            fr = fr + Round(CellD(wp, r, 21), 2) + Round(CellD(wp, r, 28), 2)
            frep = frep + Round(CellD(wp, r, 22), 2) + Round(CellD(wp, r, 29), 2)
            alte = alte + Round(CellD(wp, r, 23), 2)
        End If
    Next r
    DbtMigrate aid
    gOpFurn = OpFurn(aid, gOpFurnN)
    gOpSs = OpVal(aid, "op_ss")
    gOpFpen = OpVal(aid, "op_fpen")
    gOpDeb = DbtTotal0(aid)
    gOpDif = OpVal(aid, "op_dif")
    ' diferenta la preluare: pozitiva = bani in plus (pasiv), negativa = bani lipsa (activ)
    OpCalc = Round(casa + banca + rest + gOpDeb - (fr + frep + alte + gOpFurn + gOpSs + gOpFpen + gOpDif), 2)
End Function

Public Sub OpRefresh()
    Dim aid As Long, casa As Double, banca As Double, rest As Double, fr As Double, frep As Double, alte As Double, dif As Double, s As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    Dim opA As Double, opP As Double
    dif = OpCalc(aid, casa, banca, rest, fr, frep, alte)
    opA = casa + banca + rest + gOpDeb
    opP = fr + frep + alte + gOpFurn + gOpSs + gOpFpen
    s = "ACTIV: casa " & Format$(casa, "0.00") & " + banca " & Format$(banca, "0.00") & " + restante (cu luna curenta si fondurile restante) " & Format$(rest, "0.00") & _
        IIf(Abs(gOpDeb) > 0.005, " + debitori " & Format$(gOpDeb, "0.00"), "") & IIf(gOpDif < -0.005, " + bani lipsa la preluare " & Format$(-gOpDif, "0.00"), "") & _
        " = " & Format$(opA + IIf(gOpDif < 0, -gOpDif, 0), "0.00") & vbCr & _
        "PASIV: fond rulment " & Format$(fr, "0.00") & " + fond reparatii " & Format$(frep, "0.00") & " + alte fonduri " & Format$(alte, "0.00") & _
        IIf(Abs(gOpFurn) > 0.005, " + furnizori " & Format$(gOpFurn, "0.00"), "") & IIf(Abs(gOpSs) > 0.005, " + sume speciale " & Format$(gOpSs, "0.00"), "") & _
        IIf(Abs(gOpFpen) > 0.005, " + fond penalizari " & Format$(gOpFpen, "0.00"), "") & IIf(gOpDif > 0.005, " + bani in plus la preluare " & Format$(gOpDif, "0.00"), "") & _
        " = " & Format$(opP + IIf(gOpDif > 0, gOpDif, 0), "0.00") & vbCr & _
        "DIFERENTA: " & Format$(dif, "0.00") & " lei"
    Ctl("lblOpVal").Caption = s
    If OpLocked(aid) Then
        Ctl("lblOpMsg").Caption = OpLockText(aid) & " Soldurile de deschidere nu mai pot fi modificate."
        Ctl("lblOpMsg").ForeColor = RGB(0, 110, 0)
    ElseIf Abs(dif) < 0.005 Then
        Ctl("lblOpMsg").Caption = "Echilibrat. Apasa 'Valideaza si blocheaza' ca sa fixezi deschiderea."
        Ctl("lblOpMsg").ForeColor = RGB(0, 110, 0)
    Else
        Ctl("lblOpMsg").Caption = TextC("OpRefresh_001")
        Ctl("lblOpMsg").ForeColor = RGB(160, 0, 0)
    End If
End Sub

' ---- Alte solduri de deschidere (fereastra din Setari contabile, pct. 4) ----
Public Sub Do_btnOpMore_Click()
    Dim aid As Long, lk As Boolean, n As Long, f As Double, dSt As Date, nm As Variant, i As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    lk = OpLocked(aid)
    dSt = OpStart(aid)
    f = OpFurn(aid, n)
    If dSt = 0 Then
        Ctl("lblOpFurn").Caption = "Luna de inceput nu este setata (tabul Structura)."
    Else
        Ctl("lblOpFurn").Caption = Format$(f, "0.00") & " lei, din " & n & " facturi cu luna cheltuielilor inainte de " & LCase$(MonthNameRo(Month(dSt))) & " " & Year(dSt) & _
            ". Se introduc in Contabilitate > Facturi / Bon fiscal si se platesc apoi normal."
    End If
    Dim dv0 As Double, dex As String
    DbtMigrate aid
    SetT "txtOpSs", OpTxt(OpVal(aid, "op_ss"))
    SetT "txtOpFpen", OpTxt(OpVal(aid, "op_fpen"))
    SetT "txtOpDebN", ""
    SetT "txtOpDeb", ""
    SetT "txtOpDebX", ""
    DbtOpFill aid
    If DbtDifId(aid, dv0, dex) > 0 Then
        ' bani lipsa la preluare: sunt un debitor (de recuperat)
        SetT "txtOpDif", OpTxt(dv0)
        Ctl("cboOpDifS").ListIndex = 1
        SetT "txtOpDifPv", Trim$(Replace(dex, "Proces-verbal ", ""))
    Else
        SetT "txtOpDif", OpTxt(OpVal(aid, "op_dif"))
        Ctl("cboOpDifS").ListIndex = 0
        SetT "txtOpDifPv", SetFrom(SetAll(aid), "op_difpv", "")
    End If
    nm = Array("txtOpSs", "txtOpFpen", "txtOpDebN", "txtOpDeb", "txtOpDebX", "btnOpDebAdd", "btnOpDebDel", "txtOpDif", "cboOpDifS", "txtOpDifPv", "btnOpSave")
    For i = 0 To UBound(nm)
        Ctl(nm(i)).Enabled = Not lk
    Next i
    Ctl("lblOpXMsg").Caption = IIf(lk, OpLockText(aid) & " Sumele nu mai pot fi modificate.", "Scrie sumele si apasa Salveaza; bilantul de deschidere se recalculeaza.")
    Ctl("lblOpXMsg").ForeColor = IIf(lk, RGB(0, 110, 0), RGB(89, 89, 89))
    Ctl("frOp").Visible = True
    Ctl("frOp").ZOrder 0
End Sub

Private Function OpTxt(ByVal v As Double) As String
    If Abs(v) < 0.005 Then OpTxt = "" Else OpTxt = Format$(v, "0.00")
End Function

Private Function OpNum(ByVal nm As String, ByRef v As Double, ByVal cap As String) As Boolean
    Dim t As String
    t = Trim$(Gt(nm))
    v = 0
    If t = "" Then
        OpNum = True
        Exit Function
    End If
    If Not IsNumeric(t) Then
        Ctl("lblOpXMsg").Caption = cap & ": scrie o suma (de exemplu 1250,50)."
        Ctl("lblOpXMsg").ForeColor = RGB(190, 0, 0)
        Exit Function
    End If
    v = Round(ToD(t), 2)
    If v < 0 Then
        Ctl("lblOpXMsg").Caption = cap & ": suma nu poate fi negativa."
        Ctl("lblOpXMsg").ForeColor = RGB(190, 0, 0)
        Exit Function
    End If
    OpNum = True
End Function

Public Sub Do_btnOpSave_Click()
    Dim aid As Long, ss As Double, fp As Double, df As Double, difId As Long, dv0 As Double, dex As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If OpLocked(aid) Then
        Do_btnOpMore_Click
        Exit Sub
    End If
    If Not OpNum("txtOpSs", ss, "Sume speciale") Then Exit Sub
    If Not OpNum("txtOpFpen", fp, "Fond de penalizari") Then Exit Sub
    If Not OpNum("txtOpDif", df, "Diferenta la preluare") Then Exit Sub
    If df > 0.005 And Trim$(Gt("txtOpDifPv")) = "" Then
        Ctl("lblOpXMsg").Caption = "Diferenta la preluare: scrie numarul si data procesului-verbal de predare-primire."
        Ctl("lblOpXMsg").ForeColor = RGB(190, 0, 0)
        Exit Sub
    End If
    OpPutVal aid, "op_ss", ss
    OpPutVal aid, "op_fpen", fp
    SetPut aid, "op_difpv", Trim$(Gt("txtOpDifPv"))
    difId = DbtDifId(aid, dv0, dex)
    If Ctl("cboOpDifS").ListIndex = 1 And df > 0.005 Then
        ' bani lipsa la preluare = debitor de recuperat
        DbtPut aid, difId, "Lipsa la preluare", df, "Proces-verbal " & Trim$(Gt("txtOpDifPv")), "DIF"
        OpPutVal aid, "op_dif", 0
    Else
        If difId > 0 Then DbtDel difId
        OpPutVal aid, "op_dif", df
    End If
    SaveData
    DbtOpFill aid
    OpRefresh
    Ctl("lblOpXMsg").Caption = "Salvat. " & Replace(Ctl("lblOpVal").Caption, vbCr, "  ")
    Ctl("lblOpXMsg").ForeColor = RGB(0, 110, 0)
End Sub

Public Sub Do_btnOpChk_Click()
    If SelAsId() = 0 Then Exit Sub
    OpRefresh
End Sub

Public Sub Do_btnOpLock_Click()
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
    If MsgRo(TextC("Do_btnOpLock_Click_001"), vbYesNo + vbQuestion, "Valideaza deschiderea") = vbNo Then Exit Sub
    SetPut aid, "open_lock", Format$(Date, "dd.mm.yyyy")
    OpRefresh
    RefreshSt
End Sub

Public Sub Do_btnDcRap_Click()
    DcBack
    Do_btnInRap_Click
End Sub

Public Sub Do_btnDcCen_Click()
    DcBack
    DoCentRest
End Sub

Public Sub Do_btnRrChq_Click()
    DoChqRange
End Sub

' Plaja chitantelor folosite: un rand pentru fiecare serie si perioada de numerotare (de la o resetare la alta)
Public Sub DoChqRange()
    Dim aid As Long, v As Variant, n As Long, r As Long, i As Long, j As Long, k As String, ng As Long
    Dim gSer() As String, gSeg() As Long, gMin() As Long, gMax() As Long, gCnt() As Long, gAn() As Long
    Dim gD1() As Date, gD2() As Date, gSum() As Double, gNr() As String
    Dim wt As Worksheet, rw As Long, nr As Long, t As String, used As Object, a As Long, b As Long, lip As Long
    Dim tmpS As String, tmpL As Long, tmpD As Date, tmpX As Double
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    n = LoadBlk(DbWb.Worksheets(SH_CH), v, 21)
    ReDim gSer(1 To n + 1): ReDim gSeg(1 To n + 1): ReDim gMin(1 To n + 1): ReDim gMax(1 To n + 1)
    ReDim gCnt(1 To n + 1): ReDim gAn(1 To n + 1): ReDim gD1(1 To n + 1): ReDim gD2(1 To n + 1)
    ReDim gSum(1 To n + 1): ReDim gNr(1 To n + 1)
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) And VS(v, r, 3) = "CH" Then
            j = 0
            For i = 1 To ng
                If gSer(i) = ChRowSer(v, r) And gSeg(i) = ChRowSeg(v, r) Then j = i: Exit For
            Next i
            nr = CLng(VD(v, r, 4))
            If j = 0 Then
                ng = ng + 1: j = ng
                gSer(j) = ChRowSer(v, r): gSeg(j) = ChRowSeg(v, r)
                gMin(j) = nr: gMax(j) = nr
                gD1(j) = CDate(v(r, 6)): gD2(j) = CDate(v(r, 6))
            End If
            If nr < gMin(j) Then gMin(j) = nr
            If nr > gMax(j) Then gMax(j) = nr
            If CDate(v(r, 6)) < gD1(j) Then gD1(j) = CDate(v(r, 6))
            If CDate(v(r, 6)) > gD2(j) Then gD2(j) = CDate(v(r, 6))
            gCnt(j) = gCnt(j) + 1
            If VS(v, r, 16) <> "" Then
                gAn(j) = gAn(j) + 1
            Else
                gSum(j) = gSum(j) + VD(v, r, 9)
            End If
            gNr(j) = gNr(j) & "," & CStr(nr) & ","
        End If
    Next r
    If ng = 0 Then
        InMsg "Asociatia nu are chitante emise.", True
        Exit Sub
    End If
    ' ordinea: dupa prima data de emitere
    For i = 1 To ng - 1
        For j = i + 1 To ng
            If gD1(j) < gD1(i) Then
                tmpS = gSer(i): gSer(i) = gSer(j): gSer(j) = tmpS
                tmpL = gSeg(i): gSeg(i) = gSeg(j): gSeg(j) = tmpL
                tmpL = gMin(i): gMin(i) = gMin(j): gMin(j) = tmpL
                tmpL = gMax(i): gMax(i) = gMax(j): gMax(j) = tmpL
                tmpL = gCnt(i): gCnt(i) = gCnt(j): gCnt(j) = tmpL
                tmpL = gAn(i): gAn(i) = gAn(j): gAn(j) = tmpL
                tmpD = gD1(i): gD1(i) = gD1(j): gD1(j) = tmpD
                tmpD = gD2(i): gD2(i) = gD2(j): gD2(j) = tmpD
                tmpX = gSum(i): gSum(i) = gSum(j): gSum(j) = tmpX
                tmpS = gNr(i): gNr(i) = gNr(j): gNr(j) = tmpS
            End If
        Next j
    Next i
    FastOn
    On Error GoTo eh
    Set wt = DocSheet("PLAJA_CHITANTE_" & aid, True)
    DocHead wt, aid, "PLAJA CHITANTELOR FOLOSITE", "Situatie la " & Format$(Date, "dd.mm.yyyy") & " - fiecare rand = o serie de la o resetare a numerotarii la urmatoarea"
    rw = 8
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 10)).Value = Array("Seria", "Perioada numerotarii", "De la nr.", "Pana la nr.", "Emise", "Anulate", "Numere lipsa (nefolosite)", "Prima emitere", "Ultima emitere", "Incasat (lei, fara anulate)")
    TblHead wt, rw, 1, 10
    For i = 1 To ng
        rw = rw + 1
        wt.Cells(rw, 1).Value = gSer(i)
        wt.Cells(rw, 2).Value = IIf(gSeg(i) > 0, "Anul " & CStr(gSeg(i)), "Fara resetare anuala")
        wt.Cells(rw, 3).Value = gMin(i)
        wt.Cells(rw, 4).Value = gMax(i)
        wt.Cells(rw, 5).Value = gCnt(i)
        wt.Cells(rw, 6).Value = gAn(i)
        ' numerele dintre primul si ultimul care nu apar (grupate in intervale)
        t = "": lip = 0: a = 0
        For nr = gMin(i) To gMax(i) + 1
            If nr <= gMax(i) And InStr(gNr(i), "," & CStr(nr) & ",") = 0 Then
                lip = lip + 1
                If a = 0 Then a = nr
                b = nr
            ElseIf a > 0 Then
                If Len(t) < 200 Then t = t & IIf(t = "", "", ", ") & IIf(a = b, CStr(a), CStr(a) & "-" & CStr(b))
                a = 0
            End If
        Next nr
        If lip = 0 Then t = "-" Else t = CStr(lip) & ": " & t
        wt.Cells(rw, 7).Value = t
        wt.Cells(rw, 8).Value = Format$(gD1(i), "dd.mm.yyyy")
        wt.Cells(rw, 9).Value = Format$(gD2(i), "dd.mm.yyyy")
        wt.Cells(rw, 10).Value = Round(gSum(i), 2)
        wt.Cells(rw, 10).NumberFormat = "#,##0.00"
    Next i
    With wt.Range(wt.Cells(8, 1), wt.Cells(rw, 10))
        .Borders.LineStyle = 1
        .VerticalAlignment = -4160
    End With
    wt.Range(wt.Cells(9, 7), wt.Cells(rw, 7)).WrapText = True
    wt.Range(wt.Cells(9, 3), wt.Cells(rw, 6)).HorizontalAlignment = -4108
    wt.Columns(1).ColumnWidth = 12
    wt.Columns(2).ColumnWidth = 20
    wt.Columns(3).ColumnWidth = 9
    wt.Columns(4).ColumnWidth = 9
    wt.Columns(5).ColumnWidth = 8
    wt.Columns(6).ColumnWidth = 8
    wt.Columns(7).ColumnWidth = 40
    wt.Columns(8).ColumnWidth = 12
    wt.Columns(9).ColumnWidth = 12
    wt.Columns(10).ColumnWidth = 16
    wt.Rows(8).RowHeight = 28
    rw = rw + 2
    wt.Cells(rw, 1).Value = "Seria curenta: " & ChSerie(aid) & ", primul numar " & CStr(ChStart(aid)) & IIf(ChReset(aid), ", numerotarea reincepe in fiecare an.", ", numerotarea continua de la un an la altul.")
    wt.Cells(rw + 1, 1).Value = "Numerele lipsa sunt numere din plaja care nu au fost emise in program (de exemplu chitante din chitantierul de hartie sau un prim numar mai mare)."
    wt.Cells(rw + 1, 1).Font.Size = 9
    SignBlock wt, rw + 3, aid
    DbWb.Activate: wt.Activate
    FastOff
    InMsg "Plaja chitantelor: " & CStr(ng) & " serie(i) / perioada(e) in foaia PLAJA_CHITANTE_" & aid & PrTail(PrintDirect(wt)) & ".", True
    Exit Sub
eh:
    FastReset
    InMsg "Eroare la plaja chitantelor: " & Err.Description, False
End Sub

Public Sub Do_btnDcPen_Click()
    DcBack
    DoPenExpl
End Sub

'  Explicatia penalizarilor: o pagina pe apartament cu penalizari, calculul pe fiecare datorie
Public Sub DoPenExpl()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, r As Long, ar As Long
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim wt As Worksheet, rw As Long, nN As Long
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
            wt.Cells(rw + 3, 1).Value = "Bloc " & VS(pv, r, 3) & ", scara " & VS(pv, r, 4) & ", apartament " & VS(pv, r, 5) & "  -  " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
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

' ============================================================
'  Faza 6: roluri asociatie, format tiparire variabil
' ============================================================

Public Function RolGet(ByVal aid As Long, ByVal k As String) As String
    If aid = 0 Then Exit Function
    If k = "pres" Then
        RolGet = CellS(WsA(), AsRowOf(aid), 7)
    ElseIf SheetExists(SH_SE) Then
        RolGet = SetFrom(SetAll(aid), "rol_" & k, "")
    End If
End Function

Public Function RolName(ByVal aid As Long, ByVal k As String) As String
    RolName = Trim$(RolGet(aid, k))
    If RolName = "" Then RolName = "______________"
End Function

Public Function ComTxt(ByVal aid As Long) As String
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

' semnaturile rapoartelor: presedinte, cenzor si administrator pe acelasi rand, in trei coloane
' (functia, numele, semnatura). Latimea foii se imparte in trei dupa latimea coloanelor folosite;
' o foaie cu mai putin de trei coloane primeste semnaturile pe doua randuri de text.
' comitet = True adauga dedesubt membrii comitetului executiv. Intoarce primul rand liber de dupa bloc.
Public Function SignBlock(ByVal ws As Worksheet, ByVal r0 As Long, ByVal aid As Long, Optional ByVal comitet As Boolean = False) As Long
    Dim t As Variant, k As Variant, ln As Variant, i As Long, j As Long, r As Long, lc As Long, c As Long
    Dim tot As Double, cs(0 To 3) As Long, rg As Range, s As String
    Dim cw() As Double, b1 As Long, b2 As Long, w1 As Double, w2 As Double, w3 As Double, sc As Double, best As Double
    t = Array("PRESEDINTE", "CENZOR", "ADMINISTRATOR")
    k = Array("pres", "cen", "adm")
    lc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If lc >= 3 Then
        ' cele trei grupe de coloane: cat mai apropiate de o treime din latime, fiecare de cel putin 24
        ReDim cw(0 To lc) As Double
        For c = 1 To lc
            cw(c) = cw(c - 1) + ws.Columns(c).ColumnWidth
        Next c
        tot = cw(lc)
        best = -1
        For b1 = 2 To lc - 1
            For b2 = b1 + 1 To lc
                w1 = cw(b1 - 1)
                w2 = cw(b2 - 1) - cw(b1 - 1)
                w3 = tot - cw(b2 - 1)
                sc = Abs(w1 - tot / 3) + Abs(w2 - tot / 3) + Abs(w3 - tot / 3)
                If w1 < 24 Then sc = sc + 1000
                If w2 < 24 Then sc = sc + 1000
                If w3 < 24 Then sc = sc + 1000
                If best < 0 Or sc < best Then
                    best = sc
                    cs(1) = b1
                    cs(2) = b2
                End If
            Next b2
        Next b1
        cs(0) = 1
        cs(3) = lc + 1
        For i = 0 To 2
            ln = Array(t(i), RolName(aid, CStr(k(i))), "Semnatura: ______________")
            For j = 0 To 2
                Set rg = ws.Range(ws.Cells(r0 + j, cs(i)), ws.Cells(r0 + j, cs(i + 1) - 1))
                If rg.Columns.Count > 1 Then rg.Merge
                ws.Cells(r0 + j, cs(i)).Value = ln(j)
                rg.HorizontalAlignment = -4131
                rg.WrapText = False
                rg.ShrinkToFit = True
                rg.Font.Bold = (j = 0)
            Next j
        Next i
        r = r0 + 3
    Else
        s = ""
        For i = 0 To 2
            If i > 0 Then s = s & "          "
            s = s & t(i) & ": " & RolName(aid, CStr(k(i)))
        Next i
        ws.Cells(r0, 1).Value = s
        ws.Cells(r0, 1).Font.Bold = True
        ws.Cells(r0 + 1, 1).Value = "Semnatura: ______________          Semnatura: ______________          Semnatura: ______________"
        r = r0 + 2
    End If
    If comitet Then
        s = Trim$(ComTxt(aid))
        If s <> "" Then
            ws.Cells(r, 1).Value = s
            ws.Cells(r, 1).Font.Size = 9
            r = r + 1
        End If
    End If
    SignBlock = r + 1
End Function

Public Sub RolLoad(ByVal aid As Long)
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

Public Sub RolClear()
    SetT "txtRolAdm", ""
    SetT "txtRolCen", ""
    Ctl("lstRolCom").Clear
    SetT "txtRcN", ""
    SetT "txtRcF", ""
End Sub

Public Sub RcAddPending()
    Dim n As String, fn As String
    n = Replace(Replace(Trim$(Gt("txtRcN")), ";", ","), "|", "/")
    fn = Replace(Replace(Trim$(Gt("txtRcF")), ";", ","), "|", "/")
    If n = "" Then Exit Sub
    Ctl("lstRolCom").AddItem n
    Ctl("lstRolCom").List(Ctl("lstRolCom").ListCount - 1, 1) = fn
    SetT "txtRcN", ""
    SetT "txtRcF", ""
End Sub

Public Sub Do_btnRcAdd_Click()
    If Trim$(Gt("txtRcN")) = "" Then
        StMsg "Scrie numele si prenumele membrului.", False
        Exit Sub
    End If
    RcAddPending
    StMsg "Membrul a fost adaugat in lista. Apasa Salveaza ca sa il pastrezi.", True
End Sub

Public Sub Do_btnRcDel_Click()
    Dim i As Long
    i = Ctl("lstRolCom").ListIndex
    If i < 0 Then
        StMsg "Alege din lista membrul pe care vrei sa il stergi.", False
        Exit Sub
    End If
    Ctl("lstRolCom").RemoveItem i
    StMsg "Membrul a fost scos din lista. Apasa Salveaza ca sa pastrezi modificarea.", True
End Sub

Public Sub RolSave(ByVal aid As Long)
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

Public Sub FmtItems(ByVal cb As Object)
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
    cb.AddItem "3 exemplare pe A4 orizontal"
    cb.ListIndex = 7
    busy = old
End Sub

Public Sub FmtEnable()
    Dim e As Boolean
    e = (Ctl("cboFmt").ListIndex = 6)
    Ctl("txtFmtMm").Enabled = e
    Ctl("txtFmtMm2").Enabled = e
End Sub

Public Sub FmtLoad()
    Dim c As Collection, old As Boolean, i As Long, mm As String
    If Not SheetExists(SH_SE) Then Exit Sub
    Set c = SetAll(0)
    old = busy
    busy = True
    i = CLng(Val(SetFrom(c, "fmt_tip", "7")))
    ' versiunea 3.25: formatul cu 3 exemplare pe A4 devine implicit (o singura data)
    If SetFrom(c, "fmt_3ex", "") = "" Then
        i = 7
        SetPut 0, "fmt_tip", "7"
        SetPut 0, "fmt_3ex", "1"
    End If
    If i < 0 Or i > 7 Then i = 7
    mm = SetFrom(c, "fmt_mm", "80")
    Ctl("cboFmt").ListIndex = i
    Ctl("cboFmt2").ListIndex = i
    SetT "txtFmtMm", mm
    SetT "txtFmtMm2", mm
    FmtEnable
    busy = old
End Sub

Public Sub FmtSync(ByVal src As String)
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

Public Sub Do_cboFmt_Change()
    FmtSync "cboFmt"
End Sub

Public Sub Do_cboFmt2_Change()
    FmtSync "cboFmt2"
End Sub

Public Function FmtMm(ByVal dp As Boolean) As Double
    Dim v As Double, t As String
    Select Case Ctl("cboFmt").ListIndex
        Case 0: FmtMm = 210
        Case 2: FmtMm = 112
        Case 3: FmtMm = 80
        Case 4: FmtMm = 58
        Case 5: FmtMm = 48
        Case 7: FmtMm = IIf(dp, 210, 297)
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

Public Function FmtName(ByVal dp As Boolean) As String
    Dim m As Double
    m = FmtMm(dp)
    If m >= 297 Then
        FmtName = "3 exemplare pe A4 orizontal"
    ElseIf m >= 200 Then
        FmtName = "A4"
    ElseIf m >= 148 Then
        FmtName = "A5"
    Else
        FmtName = "latime " & CStr(m) & " mm, imprimanta termica"
    End If
End Function

Public Sub ThermalFit(ByVal wt As Worksheet, ByVal mm As Double)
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

' ==================================================================================
'  SITUATIA SOLDURILOR ELEMENTELOR DE ACTIV SI DE PASIV (cod 14-6-30/d, OMFP 3103/2017)
'  Toate soldurile se iau la data intocmirii D. Fondurile se trec ca "sold si datorii":
'  ce este in fond plus ce datoreaza proprietarii la fond (datoria apare si in activ, la restante).
'  Corelatie (cheia de control a formularului): total partea I = total partea a II-a.
' ==================================================================================
Public Function SitCalc(ByVal aid As Long, ByVal dSit As Date, ByRef sA() As Double, ByRef sP() As Double, _
                        ByRef dE() As String, ByRef dT() As String, ByRef dV() As Double, ByRef nDt As Long) As Double
    Dim apv As Variant, rws() As Long, m As Long, i As Long, r As Long, k As Long, j As Long, dd As Date
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double
    Dim lv As Variant, nl As Long, lastM As Date, hasL As Boolean, lastC As Collection, sumL As Double
    Dim iv As Variant, ni As Long, pf1() As Double, pf2() As Double
    Dim mjRow() As Long, mjT() As Double, mjDue() As Double, mjPaid() As Double, mjWarn As String, nMj As Long, mvv As Variant
    Dim due1 As Double, due2 As Double, u1 As Double, u2 As Double, a3 As Double, U As Double, nm As String
    Dim fv As Variant, nf As Long, pl As Variant, np As Long, ix As Collection, pdA() As Double, sd As Double, dm As Date, invRep As Double
    Dim pFnd As String, penF As Double, penU As Double
    Dim dpv As Variant, nd As Long, casa0 As Double, banca0 As Double, r0 As Double, f0a As Double, f0b As Double, alte0 As Double, dPre As Double
    Dim fn As Collection, fz As String, difL As Double, mMon As Date, hasRep As Boolean, fnd As String, dSt As Date, pvT As String
    ReDim sA(1 To 7)
    ReDim sP(1 To 6)
    ReDim dE(1 To 3000)
    ReDim dT(1 To 3000)
    ReDim dV(1 To 3000)
    nDt = 0
    mMon = DateSerial(Year(dSit), Month(dSit), 1)
    ' ---- casa si banca: registrele la data D ----
    gAsOf = dSit
    BuildRegistre aid
    sA(1) = gCasa
    SitDet dE, dT, dV, nDt, "A1", "Sold final in registrul de casa (foaia CASA_" & aid & ")", gCasa
    sA(2) = gBanca
    If mvNb = 0 Then
        SitDet dE, dT, dV, nDt, "A2", "Sold in registrul de banca (foaia BANCA_" & aid & ")", gBanca
    Else
        For k = 0 To mvNb - 1
            SitDet dE, dT, dV, nDt, "A2", mvLb(k) & " (foaia " & BankSheet(aid, k) & ")", gBk(k)
        Next k
    End If
    ' ---- fondurile: bani in fond (incasat - cheltuit) ----
    sP(1) = gFr
    SitDet dE, dT, dV, nDt, "P1", "Fond de rulment: incasat (inclusiv soldul preluat) minus cheltuit si restituit", gFr
    sP(2) = gFrep
    SitDet dE, dT, dV, nDt, "P2", "Fond de reparatii: incasat (inclusiv soldul preluat) minus cheltuit si restituit", gFrep
    sP(3) = gSs
    SitDet dE, dT, dV, nDt, "P3", "Sume speciale: incasat de la terti minus platit (foaia SUME_SPECIALE_" & aid & ")", gSs
    sP(4) = gFpen
    SitDet dE, dT, dV, nDt, "P4", "Fond de penalizari: penalizari incasate minus cheltuite", gFpen
    ' ---- proprietarii ----
    m = SortedApts(aid, apv, rws)
    If m > 0 Then
        CalcRest aid, DateAdd("d", 1, dSit), dSit, apv, rws, m, rest, pen, tc, tp, True
        For i = 1 To m
            rest(i) = Round(rest(i), 2)
            pen(i) = Round(pen(i), 2)
        Next i
        ' ultima lista de plata emisa pana la data D
        nl = LoadBlk(DbWb.Worksheets(SH_LG), lv, 5)
        For r = 2 To nl
            If VS(lv, r, 1) = CStr(aid) Then
                If VDt(lv, r, 2, dd) Then
                    If ListIssue(aid, dd) <= dSit Then
                        sumL = sumL + VD(lv, r, 4)
                        If Not hasL Or dd > lastM Then lastM = dd
                        hasL = True
                    End If
                End If
            End If
        Next r
        Set lastC = New Collection
        If hasL Then
            On Error Resume Next
            For r = 2 To nl
                If VS(lv, r, 1) = CStr(aid) Then
                    If VDt(lv, r, 2, dd) Then
                        If dd = lastM Then lastC.Add VD(lv, r, 4), "k" & VS(lv, r, 3)
                    End If
                End If
            Next r
            On Error GoTo 0
        End If
        ' platile la fonduri pana la D
        ReDim pf1(1 To m)
        ReDim pf2(1 To m)
        ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
        For r = 2 To ni
            If VS(iv, r, 2) = CStr(aid) Then
                If VDt(iv, r, 4, dd) Then
                    If dd <= dSit Then
                        For i = 1 To m
                            If VS(iv, r, 3) = AptKey(apv, rws(i - 1)) Then
                                Select Case Norm(VS(iv, r, 6))
                                    Case "fond rulment": pf1(i) = pf1(i) + VD(iv, r, 5)
                                    Case "fond reparatii": pf2(i) = pf2(i) + VD(iv, r, 5)
                                End Select
                                Exit For
                            End If
                        Next i
                    End If
                End If
            End If
        Next r
        nMj = MjRun(aid, dSit, m, apv, rws, mjRow, mjT, mjDue, mjPaid, mjWarn)
        If nMj > 0 Then LoadBlk DbWb.Worksheets(SH_MJ), mvv, 13
        For i = 1 To m
            r = rws(i - 1)
            nm = "Ap. " & VS(apv, r, 5) & " " & Trim$(VS(apv, r, 6) & " " & VS(apv, r, 7))
            ' intretinere: datorie neta (rest > 0) sau avans (rest < 0)
            U = 0
            If rest(i) > 0.005 Then U = rest(i)
            a3 = 0
            On Error Resume Next
            a3 = lastC("k" & AptKey(apv, r))
            On Error GoTo 0
            If a3 > U Then a3 = U
            If a3 < 0 Then a3 = 0
            If a3 > 0.005 Then
                sA(3) = sA(3) + a3
                SitDet dE, dT, dV, nDt, "A3", nm & " - intretinere " & LunaTxt(lastM), a3
            End If
            If U - a3 > 0.005 Then
                sA(4) = sA(4) + U - a3
                SitDet dE, dT, dV, nDt, "A4", nm & " - intretinere, luni mai vechi", U - a3
            End If
            If rest(i) < -0.005 Then
                sP(6) = sP(6) - rest(i)
                SitDet dE, dT, dV, nDt, "P6", nm & " - avans intretinere", -rest(i)
            End If
            ' fonduri datorate: restant preluat + rate (majorari) scadente pana la D, minus platile la fond
            due1 = VD(apv, r, 28)
            due2 = VD(apv, r, 29)
            For k = 0 To nMj - 1
                If VS(mvv, mjRow(k), 3) = "Fond rulment" Then due1 = due1 + mjDue(i, k) Else due2 = due2 + mjDue(i, k)
            Next k
            u1 = Round(due1 - pf1(i), 2)
            u2 = Round(due2 - pf2(i), 2)
            If u1 > 0.005 Then
                sA(4) = sA(4) + u1
                sP(1) = sP(1) + u1
                SitDet dE, dT, dV, nDt, "A4", nm & " - fond de rulment neachitat", u1
                SitDet dE, dT, dV, nDt, "P1", nm & " - datorie la fondul de rulment", u1
            End If
            If u2 > 0.005 Then
                sA(4) = sA(4) + u2
                sP(2) = sP(2) + u2
                SitDet dE, dT, dV, nDt, "A4", nm & " - fond de reparatii neachitat", u2
                SitDet dE, dT, dV, nDt, "P2", nm & " - datorie la fondul de reparatii", u2
            End If
            If pen(i) > 0.005 Then
                sA(4) = sA(4) + pen(i)
                sP(4) = sP(4) + pen(i)
                SitDet dE, dT, dV, nDt, "A4", nm & " - penalizari de incasat", pen(i)
                SitDet dE, dT, dV, nDt, "P4", nm & " - penalizari de incasat", pen(i)
            End If
        Next i
    End If
    ' ---- soldurile de deschidere: diferenta nerepartizata la preluare ----
    dPre = OpCalc(aid, casa0, banca0, r0, f0a, f0b, alte0)
    If Abs(alte0) > 0.005 Then
        sP(4) = sP(4) + alte0
        SitDet dE, dT, dV, nDt, "P4", "Alte fonduri preluate la deschidere", alte0
    End If
    ' sume speciale si fondul de penalizari preluate sunt deja in soldurile fondurilor (registre);
    ' facturile neachitate la preluare intra mai jos la furnizori
    ' debitorii: ce mai au de dat la data situatiei (preluat - recuperat - scos din evidenta)
    sA(5) = sA(5) + DbtSit(aid, dSit, dE, dT, dV, nDt)
    pvT = SetFrom(SetAll(aid), "op_difpv", "")
    If gOpDif > 0.005 Then
        sP(4) = sP(4) + gOpDif
        SitDet dE, dT, dV, nDt, "P4", "Diferenta la preluare - bani in plus (proces-verbal " & pvT & ")", gOpDif
    ElseIf gOpDif < -0.005 Then
        sA(5) = sA(5) - gOpDif
        SitDet dE, dT, dV, nDt, "A5", "Diferenta la preluare - bani lipsa, de recuperat (proces-verbal " & pvT & ")", -gOpDif
    End If
    If Abs(dPre) > 0.005 Then
        sP(4) = sP(4) + dPre
        SitDet dE, dT, dV, nDt, "P4", "Diferenta la preluarea soldurilor (deschidere" & IIf(OpLocked(aid), " validata", " NEVALIDATA") & ")", dPre
    End If
    ' ---- facturi ----
    dSt = OpStart(aid)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 14)
    pFnd = FondOfMode(EffMode(aid, CAT_PEN, ""))
    np = LoadBlk(DbWb.Worksheets(SH_PL), pl, 7)
    Set fn = FzNames()
    If nf >= 2 Then
        ReDim pdA(0 To nf)
        Set ix = New Collection
        For r = 2 To nf
            On Error Resume Next
            ix.Add r, "k" & VS(fv, r, 1)
            On Error GoTo 0
        Next r
        For r = 2 To np
            k = 0
            On Error Resume Next
            k = ix("k" & VS(pl, r, 2))
            On Error GoTo 0
            If k > 0 Then
                If VDt(pl, r, 3, dd) Then
                    If dd <= dSit Then pdA(k) = pdA(k) + VD(pl, r, 4)
                End If
            End If
        Next r
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then
                If SitInvDate(fv, r, dd) Then
                    If dd <= dSit Then
                        fz = FzNm(fn, VS(fv, r, 4)) & " - factura " & VS(fv, r, 5) & " (" & VS(fv, r, 8) & ")"
                        sd = Round(VD(fv, r, 9) - pdA(r), 2)
                        fnd = FondOfMode(EffMode(aid, VS(fv, r, 8), VS(fv, r, 10)))
                        ' penalitatile din factura achitate din fond nu intra in lista: platile le acopera intai pe ele
                        penF = 0
                        If fnd = "" And pFnd <> "" Then penF = FaPenV(fv, r)
                        If sd > 0.005 Then
                            sP(5) = sP(5) + sd
                            SitDet dE, dT, dV, nDt, "P5", fz, sd
                            If fnd <> "" Then
                                sA(7) = sA(7) + sd
                                SitDet dE, dT, dV, nDt, "A7", fz & " - se plateste din " & LCase$(fnd), sd
                            ElseIf penF > 0 Then
                                penU = penF - pdA(r)
                                If penU > sd Then penU = sd
                                If penU > 0.005 Then
                                    sA(7) = sA(7) + Round(penU, 2)
                                    SitDet dE, dT, dV, nDt, "A7", fz & " - penalitatile, se platesc din " & LCase$(pFnd), Round(penU, 2)
                                End If
                            End If
                        ElseIf sd < -0.005 Then
                            sA(5) = sA(5) - sd
                            SitDet dE, dT, dV, nDt, "A5", fz & " - de primit inapoi de la furnizor", -sd
                        End If
                        If fnd = "" And Not OpInvIs(fv, r, dSt) Then
                            ' facturile de la preluare au fost acoperite din listele vechi: nu sunt de repartizat
                            hasRep = False
                            If VS(fv, r, 12) <> "" Then
                                If ParseMon(VS(fv, r, 12), dm) Then hasRep = (ListIssue(aid, dm) <= dSit And hasL)
                            End If
                            If hasRep Then
                                invRep = invRep + Round(VD(fv, r, 9) - penF, 2)
                            ElseIf Round(VD(fv, r, 9) - penF, 2) <> 0 Then
                                sA(6) = sA(6) + Round(VD(fv, r, 9) - penF, 2)
                                SitDet dE, dT, dV, nDt, "A6", fz, Round(VD(fv, r, 9) - penF, 2)
                            End If
                        End If
                    End If
                End If
            End If
        Next r
    End If
    ' ---- diferente intre listele de plata si facturile repartizate (rotunjiri, valori importate) ----
    difL = Round(sumL - invRep, 2)
    If difL > 0.005 Then
        sP(6) = sP(6) + difL
        SitDet dE, dT, dV, nDt, "P6", "Diferenta intre totalul listelor de plata si facturile repartizate (rotunjiri, valori importate)", difL
    ElseIf difL < -0.005 Then
        sA(5) = sA(5) - difL
        SitDet dE, dT, dV, nDt, "A5", "Diferenta intre facturile repartizate si totalul listelor de plata (rotunjiri)", -difL
    End If
    ' ---- dispozitii fara document de cheltuiala / fara destinatie ----
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dpv, 25)
    For r = 2 To nd
        If VS(dpv, r, 2) = CStr(aid) And VS(dpv, r, 19) = "" And VS(dpv, r, 23) = "" And VS(dpv, r, 13) = "" Then
            If VDt(dpv, r, 7, dd) Then
                If dd <= dSit And (VS(dpv, r, 15) = "" Or VS(dpv, r, 15) = "(fara fond)") Then
                    If VS(dpv, r, 3) = "Plata" Then
                        sA(5) = sA(5) + VD(dpv, r, 10)
                        SitDet dE, dT, dV, nDt, "A5", VS(dpv, r, 20) & " " & VS(dpv, r, 8) & " - plata fara factura (de justificat)", VD(dpv, r, 10)
                    ElseIf VS(dpv, r, 3) = "Incasare" Then
                        sP(6) = sP(6) + VD(dpv, r, 10)
                        SitDet dE, dT, dV, nDt, "P6", VS(dpv, r, 20) & " " & VS(dpv, r, 8) & " - incasare fara destinatie", VD(dpv, r, 10)
                    End If
                End If
            End If
        End If
    Next r
    For k = 1 To 7
        sA(k) = Round(sA(k), 2)
    Next k
    For k = 1 To 6
        sP(k) = Round(sP(k), 2)
    Next k
    gAsOf = 0
    SitCalc = Round(sA(1) + sA(2) + sA(3) + sA(4) + sA(5) + sA(6) + sA(7) - (sP(1) + sP(2) + sP(3) + sP(4) + sP(5) + sP(6)), 2)
End Function

Public Function SitInvDate(ByRef fv As Variant, ByVal r As Long, ByRef dd As Date) As Boolean
    ' data facturii; fara data: prima zi a lunii cheltuielilor
    If VDt(fv, r, 6, dd) Then
        SitInvDate = True
    ElseIf ParseMon(VS(fv, r, 3), dd) Then
        SitInvDate = True
    End If
End Function

Public Sub SitDet(ByRef dE() As String, ByRef dT() As String, ByRef dV() As Double, ByRef nDt As Long, ByVal e As String, ByVal t As String, ByVal v As Double)
    If nDt >= UBound(dE) Then Exit Sub
    nDt = nDt + 1
    dE(nDt) = e
    dT(nDt) = t
    dV(nDt) = Round(v, 2)
End Sub

' foaia ACTIVPASIV_<id>: formularul 14-6-30/d, cheile de control si detaliile fiecarui rand
Public Function SitBuild(ByVal aid As Long, ByVal dSit As Date, ByVal show As Boolean, ByRef ok As Boolean) As Double
    Dim sA() As Double, sP() As Double, dE() As String, dT() As String, dV() As Double, nDt As Long, dif As Double
    Dim wt As Worksheet, rw As Long, i As Long, k As Long, prev As Object, la As Variant, lp As Variant, e As String, s As Double
    Dim kOk As Boolean, kt As String, lk As String, j As Long, bad As String, rEnd As Long, rDet As Long, ans As VbMsgBoxResult
    ok = False
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    dif = SitCalc(aid, dSit, sA, sP, dE, dT, dV, nDt)
    Set wt = DocSheet("ACTIVPASIV_" & aid, True)
    DocHead wt, aid, "SITUATIA SOLDURILOR ELEMENTELOR DE ACTIV SI DE PASIV", "(cod 14-6-30/d)  la data de " & Format$(dSit, "dd.mm.yyyy")
    wt.Columns(1).ColumnWidth = 6
    wt.Columns(2).ColumnWidth = 52
    wt.Columns(3).ColumnWidth = 15
    wt.Columns(4).ColumnWidth = 6
    wt.Columns(5).ColumnWidth = 52
    wt.Columns(6).ColumnWidth = 15
    la = Array("Sold in casa", "Sold conturi la banci", "Sume neachitate de proprietarii din asociatie pentru lista de plata curenta", _
               "Restante existente la data intocmirii acestei situatii", "Debitori, altii decat membrii asociatiei", _
               "Actele de plata pe luna in curs, nerepartizate proprietarilor (facturi de apa, gaze, energie electrica sau termica, reparatii neprevazute, salarii, indemnizatii, prime)", _
               "Acte de plati pentru cheltuielile aferente fondurilor de reparatii, speciale, de penalizari care nu au fost inca scazute din fondurile respective")
    lp = Array("Sold fond de rulment", "Sold fond de reparatii", "Sold fond sume speciale", _
               "Soldul altor fonduri legal stabilite (de penalizari, de cheltuieli administrative, de recuperari debite etc.)", _
               "Furnizori pentru facturi neachitate (utilitati, servicii, livrari, prestatii, lucrari etc.)", "Creditori diversi")
    wt.Range("A8:C8").Merge
    wt.Cells(8, 1).Value = "Partea I"
    wt.Range("D8:F8").Merge
    wt.Cells(8, 4).Value = "Partea a II-a"
    wt.Range("A9:F9").Value = Array("Nr. crt.", "Elemente de activ", "Valori (lei)", "Nr. crt.", "Elemente de pasiv", "Valori (lei)")
    TblHead wt, 8, 1, 6
    TblHead wt, 9, 1, 6
    For i = 1 To 7
        rw = 9 + i
        wt.Cells(rw, 1).Value = CStr(i) & "."
        wt.Cells(rw, 2).Value = la(i - 1)
        wt.Cells(rw, 3).Value = sA(i)
        If i <= 6 Then
            wt.Cells(rw, 4).Value = CStr(i) & "."
            wt.Cells(rw, 5).Value = lp(i - 1)
            wt.Cells(rw, 6).Value = sP(i)
        End If
    Next i
    rw = 17
    wt.Cells(rw, 1).Value = "8."
    wt.Cells(rw, 2).Value = "TOTAL PARTEA I (ACTIV)"
    wt.Cells(rw, 3).Formula = "=SUM(C10:C16)"
    wt.Cells(rw, 4).Value = "7."
    wt.Cells(rw, 5).Value = "TOTAL PARTEA A II-A (PASIV)"
    wt.Cells(rw, 6).Formula = "=SUM(F10:F15)"
    wt.Range("A17:F17").Font.Bold = True
    wt.Range("B10:B17").WrapText = True
    wt.Range("E10:E17").WrapText = True
    wt.Range("A8:F17").Borders.LineStyle = 1
    wt.Range("C10:C17,F10:F17").NumberFormat = "#,##0.00"
    wt.Range("A10:F17").VerticalAlignment = -4160
    wt.Rows("10:17").AutoFit
    For i = 10 To 17
        wt.Rows(i).RowHeight = wt.Rows(i).RowHeight + 6
    Next i
    wt.Cells(18, 1).Value = "Corelatie: total partea I = total partea a II-a."
    wt.Cells(18, 1).Font.Italic = True
    rw = SignBlock(wt, 20, aid)
    rEnd = rw
    ' ---- chei de control: nu se tiparesc; cele care nu trec apar pe ecran ----
    SitKey bad, Abs(dif) < 0.005, "Total activ nu este egal cu total pasiv: diferenta " & Format$(dif, "0.00") & " lei."
    SitKey bad, sA(1) >= -0.005, "Soldul casei este negativ: " & Format$(sA(1), "0.00") & " lei."
    For k = 0 To mvNb - 1
        SitKey bad, gBk(k) >= -0.005, "Contul " & mvLb(k) & " are sold negativ: " & Format$(gBk(k), "0.00") & " lei."
    Next k
    SitKey bad, gFr >= -0.005, "Fondul de rulment (fara datoriile proprietarilor) este negativ: " & Format$(gFr, "0.00") & " lei."
    SitKey bad, gFrep >= -0.005, "Fondul de reparatii (fara datoriile proprietarilor) este negativ: " & Format$(gFrep, "0.00") & " lei."
    SitKey bad, gSs >= -0.005, "Fondul de sume speciale este negativ: " & Format$(gSs, "0.00") & " lei."
    SitKey bad, gFpen >= -0.005, "Fondul de penalizari este negativ: " & Format$(gFpen, "0.00") & " lei."
    SitKey bad, OpLocked(aid), "Soldurile de deschidere nu sunt validate (Contabilitate > Setari contabile, punctul 4)."
    gSitBad = bad
    rw = rw + 2
    ' ---- detalii (pe pagina urmatoare; se tiparesc doar daca vrei) ----
    rDet = rw
    wt.Cells(rw, 1).Value = "DETALII (de unde vine fiecare suma)"
    wt.Cells(rw, 1).Font.Bold = True
    rw = rw + 1
    For i = 1 To 13
        If i <= 7 Then
            e = "A" & i
            kt = "Activ " & i & ". " & la(i - 1)
            s = sA(i)
        Else
            e = "P" & (i - 7)
            kt = "Pasiv " & (i - 7) & ". " & lp(i - 8)
            s = sP(i - 7)
        End If
        wt.Range(wt.Cells(rw, 2), wt.Cells(rw, 5)).Merge
        wt.Cells(rw, 2).Value = kt
        wt.Cells(rw, 2).WrapText = True
        wt.Rows(rw).RowHeight = IIf(Len(kt) > 120, 28, 15)
        wt.Cells(rw, 6).Value = s
        wt.Range(wt.Cells(rw, 2), wt.Cells(rw, 6)).Font.Bold = True
        wt.Range(wt.Cells(rw, 2), wt.Cells(rw, 6)).Borders(9).LineStyle = 1
        rw = rw + 1
        k = 0
        For j = 1 To nDt
            If dE(j) = e And Abs(dV(j)) > 0.004 Then
                wt.Range(wt.Cells(rw, 2), wt.Cells(rw, 5)).Merge
                wt.Cells(rw, 2).Value = "   " & dT(j)
                If Len(dT(j)) > 120 Then
                    wt.Cells(rw, 2).WrapText = True
                    wt.Rows(rw).RowHeight = 28
                End If
                wt.Cells(rw, 6).Value = dV(j)
                rw = rw + 1
                k = k + 1
            End If
        Next j
        If k = 0 Then
            wt.Cells(rw, 2).Value = "   (nimic)"
            rw = rw + 1
        End If
    Next i
    wt.Range("F1:F" & rw).NumberFormat = "#,##0.00"
    wt.Range("C10:C17").NumberFormat = "#,##0.00"
    wt.HPageBreaks.Add Before:=wt.Cells(rDet, 1)
    ' implicit se tipareste doar formularul, pe o pagina
    SitPrintArea wt, rEnd, False
    BuildRegistre aid
    DbWb.Activate
    If show Then
        wt.Activate
    Else
        prev.Activate
    End If
    FastOff
    If show Then
        If bad <> "" Then
            lk = SetFrom(SetAll(aid), "sit_lock", "")
            MsgRo "Chei de control care NU se verifica la " & Format$(dSit, "dd.mm.yyyy") & ":" & vbCrLf & vbCrLf & bad & vbCrLf & _
                   "Situatia se poate tipari, dar nu poate fi validata pana nu se corecteaza. De unde vine fiecare suma vezi in detaliile din foaie." & _
                   IIf(lk = "", "", vbCrLf & vbCrLf & "Ultima situatie validata: " & lk & "."), vbExclamation, "Situatia soldurilor - chei de control"
        End If
        ans = MsgRo("Tiparesti si detaliile (de unde vine fiecare suma), pe paginile urmatoare?" & vbCrLf & vbCrLf & _
                     "Da = formularul si detaliile" & vbCrLf & "Nu = doar formularul, pe o pagina" & vbCrLf & "Anuleaza = fara tiparire (foaia ramane deschisa)", _
                     vbYesNoCancel + vbQuestion, "Tiparire situatia soldurilor")
        If ans = vbYes Then SitPrintArea wt, rw - 1, True
        If ans <> vbCancel Then PrintDirect wt
    End If
    ok = True
    SitBuild = dif
    Exit Function
eh:
    gAsOf = 0
    FastReset
    InMsg "Eroare la situatia soldurilor: " & Err.Description, False
End Function

' cheie de control: cele care nu trec se aduna in lista afisata pe ecran (nu se tiparesc)
Private Sub SitKey(ByRef bad As String, ByVal good As Boolean, ByVal t As String)
    If Not good Then bad = bad & "- " & t & vbCrLf
End Sub

' zona de tiparire a situatiei: doar formularul (o pagina, landscape) sau si detaliile
Private Sub SitPrintArea(ByVal wt As Worksheet, ByVal lastR As Long, ByVal withDet As Boolean)
    On Error Resume Next
    With wt.PageSetup
        .PrintArea = "$A$1:$F$" & lastR
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = IIf(withDet, False, 1)
        .CenterHorizontally = True
    End With
End Sub

' ---- validarea situatiei: dupa validare, operatiile cu data pana la D nu mai pot fi modificate ----
' data dintr-o celula (data sau text zz.ll.aaaa); 0 daca nu e o data
Public Function CellDate(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Date
    Dim v As Variant, d As Date
    v = ws.Cells(r, c).Value
    If IsDate(v) And VarType(v) = vbDate Then
        CellDate = v
    ElseIf ParseDt(CStr(v), d) Then
        CellDate = d
    End If
End Function

Public Function SitLockDate(ByVal aid As Long, ByRef d As Date) As Boolean
    SitLockDate = ParseDt(SetFrom(SetAll(aid), "sit_lock", ""), d)
End Function

' mesaj de blocare pentru o operatie cu data dt ("" daca nu e blocata)
Public Function PerLockMsg(ByVal aid As Long, ByVal dt As Date) As String
    Dim d As Date
    If dt = 0 Then Exit Function
    If OpLocked(aid) Then
        d = OpStart(aid)
        If d > 0 And dt < d Then
            PerLockMsg = "Operatia are data " & Format$(dt, "dd.mm.yyyy") & ", dinaintea lunii de inceput, si ar schimba soldurile de deschidere, care sunt validate. Nu se mai poate adauga sau modifica."
            Exit Function
        End If
    End If
    If SitLockDate(aid, d) Then
        If dt <= d Then PerLockMsg = "Operatia are data " & Format$(dt, "dd.mm.yyyy") & " si este cuprinsa in situatia soldurilor validata la " & Format$(d, "dd.mm.yyyy") & _
                                     ". Nu se mai poate modifica; corectia se face cu o operatie cu data ulterioara."
    End If
End Function

Public Sub Do_btnDcSitVal_Click()
    Dim aid As Long, dSit As Date, sA() As Double, sP() As Double, dE() As String, dT() As String, dV() As Double, nDt As Long, dif As Double
    Dim ok As Boolean, k As Long, t As String, ex As Double, bad As String, ws As Worksheet, rr As Long, lk As Date, extr As String
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtDcSitD"), dSit) Then
        InMsg "Scrie data situatiei (zz.ll.aaaa).", False
        Exit Sub
    End If
    If dSit > Date Then
        InMsg "Data situatiei nu poate fi in viitor.", False
        Exit Sub
    End If
    If SitLockDate(aid, lk) Then
        If dSit <= lk Then
            InMsg "Exista deja o situatie validata la " & Format$(lk, "dd.mm.yyyy") & ". Alege o data ulterioara.", False
            Exit Sub
        End If
    End If
    If Not OpLocked(aid) Then
        InMsg "Valideaza intai soldurile de deschidere (Contabilitate > Setari contabile).", False
        Exit Sub
    End If
    dif = SitBuild(aid, dSit, False, ok)
    If Not ok Then Exit Sub
    If Abs(dif) >= 0.005 Then bad = bad & "total activ <> total pasiv (diferenta " & Format$(dif, "0.00") & " lei); "
    dif = SitCalc(aid, dSit, sA, sP, dE, dT, dV, nDt)
    If gCasa < -0.005 Then bad = bad & "casa are sold negativ; "
    If gFr < -0.005 Or gFrep < -0.005 Or gSs < -0.005 Or gFpen < -0.005 Then bad = bad & "un fond are sold negativ; "
    ' extrasele de cont: soldul fiecarui cont la data D
    For k = 0 To mvNb - 1
        If gBk(k) < -0.005 Then bad = bad & mvLb(k) & " are sold negativ; "
        t = InputRo("Soldul din extrasul de cont la " & Format$(dSit, "dd.mm.yyyy") & " pentru:" & vbCrLf & mvLb(k) & vbCrLf & vbCrLf & _
                     "Soldul din registru: " & Format$(gBk(k), "0.00") & " lei", "Extras de cont", Format$(gBk(k), "0.00"))
        If t = "" Then
            BuildRegistre aid
            InMsg "Validarea a fost oprita: nu ai scris soldul din extras.", False
            Exit Sub
        End If
        ex = ToD(t)
        If Abs(ex - gBk(k)) >= 0.005 Then bad = bad & mvLb(k) & ": extrasul (" & Format$(ex, "0.00") & ") difera de registru (" & Format$(gBk(k), "0.00") & "); "
        extr = extr & mvIb(k) & "=" & Format$(ex, "0.00") & ";"
    Next k
    If bad <> "" Then
        BuildRegistre aid
        InMsg "Situatia NU poate fi validata: " & bad & "vezi detaliile din foaia ACTIVPASIV_" & aid & ".", False
        DbWb.Worksheets("ACTIVPASIV_" & aid).Activate
        Exit Sub
    End If
    If MsgRo("Situatia soldurilor la " & Format$(dSit, "dd.mm.yyyy") & " este echilibrata: " & Format$(sA(1) + sA(2) + sA(3) + sA(4) + sA(5) + sA(6) + sA(7), "#,##0.00") & " lei." & vbCrLf & vbCrLf & _
              "Dupa validare, chitantele, dispozitiile, platile, facturile si listele cu data pana la " & Format$(dSit, "dd.mm.yyyy") & _
              " NU mai pot fi modificate sau anulate. Validezi?", vbYesNo + vbExclamation, "Validare situatie") = vbNo Then
        BuildRegistre aid
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_SL)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Value = dSit
    ws.Cells(rr, 2).NumberFormat = "dd.mm.yyyy"
    For k = 1 To 7
        ws.Cells(rr, 2 + k).Value = sA(k)
    Next k
    For k = 1 To 6
        ws.Cells(rr, 9 + k).Value = sP(k)
    Next k
    ws.Cells(rr, 16).Value = Format$(Now, "dd.mm.yyyy hh:nn")
    ws.Cells(rr, 17).Value = extr
    SetPut aid, "sit_lock", Format$(dSit, "dd.mm.yyyy")
    SitBuild aid, dSit, True, ok
    SitLockLbl
    InMsg "Situatia soldurilor la " & Format$(dSit, "dd.mm.yyyy") & " a fost validata. Operatiile pana la aceasta data sunt blocate.", True
End Sub

Public Sub SitLockLbl()
    Dim d As Date
    If SitLockDate(SelAsId(), d) Then
        Ctl("lbDc3").Caption = "Ultima situatie validata: " & Format$(d, "dd.mm.yyyy") & ". Operatiile pana la aceasta data sunt blocate."
    Else
        Ctl("lbDc3").Caption = "Nu exista inca o situatie validata."
    End If
End Sub
