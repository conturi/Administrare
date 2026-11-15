Attribute VB_Name = "modDocumente"
Option Explicit
Option Private Module

' ============================================================
'  Documente, registre, rapoarte contabile
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

' ============================================================
'  Documente: fisa apartament, situatia soldurilor, notificari,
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

' lista datoriilor lunare ale unui apartament (cronologic): restanta preluata + luni din evidenta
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

Public Sub DoFisa()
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

Public Sub DoSolduri()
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

Public Function NotifBlock(ByVal wt As Worksheet, ByVal rw As Long, ByVal aid As Long, ByVal pv As Variant, ByVal r As Long, ByVal rest As Double, ByVal pen As Double, ByVal zile As Long, ByVal nrN As Long) As Long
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

Public Sub DoNotif(ByVal allAp As Boolean)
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

Public Sub DocOpen()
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
    Ctl("frDc").Visible = True
    Ctl("frDc").ZOrder 0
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

Public Sub JurnalSheet(ByVal aid As Long)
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

Public Sub DoInventar()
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

Public Sub Do_btnDcJur_Click()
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

Public Sub Do_btnDcCrea_Click()
    DcBack
    DoCreante
End Sub

Public Sub Do_btnDcAdev_Click()
    DcBack
    DoAdev
End Sub

Public Sub Do_btnDcSem_Click()
    DcBack
    DoSemestrial
End Sub

Public Sub Do_btnDcTer_Click()
    DcBack
    DoTermene
End Sub

Public Sub Do_btnDcBug_Click()
    DcBack
    DoBuget
End Sub

Public Sub Do_btnDcInv_Click()
    DcBack
    DoInventar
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

Public Sub Do_btnDcExc_Click()
    DcBack
    DoExcDef
End Sub

Public Sub Do_btnDcSold_Click()
    DcBack
    DoSolduri
End Sub

Public Sub Do_btnDcAp_Click()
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

Public Function MakeActivPasiv(ByVal aid As Long, ByVal d As Date, ByVal show As Boolean, ByRef ok As Boolean) As Double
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

Public Function OpLocked(ByVal aid As Long) As Boolean
    OpLocked = (SetFrom(SetAll(aid), "open_lock", "") <> "")
End Function

Public Function OpLockText(ByVal aid As Long) As String
    Dim s As String
    s = SetFrom(SetAll(aid), "open_lock", "")
    If s = "" Then
        OpLockText = "Deschiderea NU este validata (Contabilitate > Setari contabile, pct. 4)."
    Else
        OpLockText = "Deschidere validata la " & s & "."
    End If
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
            rest = rest + CellD(wp, r, 19)
            fr = fr + CellD(wp, r, 21)
            frep = frep + CellD(wp, r, 22)
            alte = alte + CellD(wp, r, 23)
        End If
    Next r
    OpCalc = Round(casa + banca + rest - (fr + frep + alte), 2)
End Function

Public Sub OpRefresh()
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
    If MsgBox("Dupa validare, soldurile de deschidere (bani in casa, sume in conturi, restante si fonduri preluate) nu mai pot fi modificate. Continui?", vbYesNo + vbQuestion, "Valideaza deschiderea") = vbNo Then Exit Sub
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

Public Sub Do_btnDcReg_Click()
    DcBack
    Do_btnInReg_Click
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

' semnaturi pe listele de plata si centralizator: doar presedinte, cenzor, administrator (fara membrii comitetului executiv)
Public Function SignBlock(ByVal ws As Worksheet, ByVal r0 As Long, ByVal aid As Long) As Long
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
    cb.ListIndex = 1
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
    If m >= 200 Then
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
