Attribute VB_Name = "modTiparReg"
Option Explicit

' ============================================================
'  Contabilitate > Registre contabile: fiecare registru se vizualizeaza
'  si se tipareste pentru toata perioada, o luna, un interval de date sau un
'  apartament, pe formularul cu codul lui:
'  14-1-1/A registrul-jurnal, 14-1-2 registrul-inventar, 14-6-25/a-d fondurile,
'  14-4-7A registrul de casa (zilnic, doua exemplare), registrul unic de venituri si cheltuieli.
' ============================================================

Private tN As Long
Private tD() As Date
Private tDoc() As String
Private tEx() As String
Private tIn() As Double
Private tOut() As Double
Private tAp() As String
Private tCs() As Boolean
Private tTr() As Boolean

Private pD1 As Date
Private pD2 As Date
Private pLbl As String
Private rxWhat As String       ' registrul ales in fereastra frRp (RxOpen)
Private pApK As String
Private pApLbl As String

Private Sub TrReset()
    tN = 0
    ReDim tD(1 To 6000)
    ReDim tDoc(1 To 6000)
    ReDim tEx(1 To 6000)
    ReDim tIn(1 To 6000)
    ReDim tOut(1 To 6000)
    ReDim tAp(1 To 6000)
    ReDim tCs(1 To 6000)
    ReDim tTr(1 To 6000)
End Sub

Private Sub TrAdd(ByVal d As Date, ByVal doc As String, ByVal ex As String, ByVal inn As Double, ByVal outt As Double, ByVal ap As String, ByVal cs As Boolean, ByVal tr As Boolean)
    If tN >= 6000 Then Exit Sub
    tN = tN + 1
    tD(tN) = d
    tDoc(tN) = doc
    tEx(tN) = ex
    tIn(tN) = inn
    tOut(tN) = outt
    tAp(tN) = ap
    tCs(tN) = cs
    tTr(tN) = tr
End Sub

' toate miscarile de bani: md = "J" (toate), "U" (fara transferuri intre casa si banca), "C" (casa), "B" (contul acct)
Private Sub TrMov(ByVal aid As Long, ByVal md As String, Optional ByVal acct As String = "")
    Dim i As Long, ok As Boolean
    TrReset
    MovLoad aid, DateSerial(2099, 12, 31)
    For i = 1 To rgN
        Select Case md
            Case "U": ok = Not rgT(i)
            Case "C": ok = (rgA(i) = "")
            Case "B": ok = (rgA(i) = acct)
            Case Else: ok = True
        End Select
        If ok Then TrAdd rgD(i), rgDoc(i), rgEx(i), rgIn(i), rgOut(i), "", rgC(i), rgT(i)
    Next i
End Sub

Private Function TrName(ByVal c As Collection, ByVal k As String) As String
    On Error Resume Next
    TrName = c("k" & k)
End Function

' operatiunile unui fond; intoarce soldul la inceput (din fisa apartamentelor) pentru apartamentul ales sau pentru toate
Private Function TrFond(ByVal aid As Long, ByVal fund As String) As Double
    Dim apv As Variant, rws() As Long, m As Long, i As Long, r As Long, nmc As Collection, iv As Variant, ni As Long, dv As Variant, nd As Long
    Dim incTip As String, opCol As Long, xd As Date, k As String, op As Double, sv As Date
    Dim iD() As Date, iA() As Double, iE() As String, iC() As String, iP() As String, nIv As Long
    TrReset
    Select Case fund
        Case "Fond rulment"
            incTip = "fond rulment"
            opCol = 21
        Case "Fond reparatii"
            incTip = "fond reparatii"
            opCol = 22
        Case "Fond penalizari"
            incTip = "penalizari"
    End Select
    Set nmc = New Collection
    m = SortedApts(aid, apv, rws)
    For i = 1 To m
        r = rws(i - 1)
        k = AptKey(apv, r)
        On Error Resume Next
        nmc.Add Trim$(VS(apv, r, 6) & " " & VS(apv, r, 7)), "k" & k
        On Error GoTo 0
        If opCol > 0 And (pApK = "" Or pApK = k) Then op = op + VD(apv, r, opCol)
    Next i
    ' sumele speciale si fondul de penalizari preluate la nivelul asociatiei (Alte solduri de deschidere)
    If pApK = "" Then
        If fund = "Sume speciale" Then op = op + OpVal(aid, "op_ss")
        If fund = "Fond penalizari" Then op = op + OpVal(aid, "op_fpen")
    End If
    If incTip <> "" Then
        ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
        For r = 2 To ni
            If VS(iv, r, 2) = CStr(aid) And Norm(VS(iv, r, 6)) = incTip Then
                If VDt(iv, r, 4, xd) Then
                    k = VS(iv, r, 3)
                    TrAdd xd, VS(iv, r, 7), "Incasare de la " & TrName(nmc, k) & " (ap. " & Replace(k, "|", "/") & ")", VD(iv, r, 5), 0, k, False, False
                End If
            End If
        Next r
    End If
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For r = 2 To nd
        If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" And VS(dv, r, 15) = fund Then
            If VDt(dv, r, 7, xd) Then
                If VS(dv, r, 3) = "Incasare" Then
                    TrAdd xd, VS(dv, r, 20), "Incasat de la " & VS(dv, r, 8) & IIf(VS(dv, r, 12) <> "", " - " & VS(dv, r, 12), ""), VD(dv, r, 10), 0, VS(dv, r, 24), False, False
                ElseIf VS(dv, r, 3) = "Plata" Then
                    TrAdd xd, VS(dv, r, 20), "Plata catre " & VS(dv, r, 8) & IIf(VS(dv, r, 12) <> "", " - " & VS(dv, r, 12), "") & IIf(VS(dv, r, 16) <> "", " [" & VS(dv, r, 16) & "]", ""), 0, VD(dv, r, 10), VS(dv, r, 24), False, False
                End If
            End If
        End If
    Next r
    ' debitori scosi din evidenta pe seama fondului (hotararea adunarii generale)
    If pApK = "" And SheetExists(SH_DS) Then
        ni = LoadBlk(DbWb.Worksheets(SH_DS), iv, 8)
        For r = 2 To ni
            If VS(iv, r, 2) = CStr(aid) And VS(iv, r, 8) = "" And VS(iv, r, 7) = fund Then
                If VDt(iv, r, 4, xd) Then TrAdd xd, VS(iv, r, 6), "Debitor scos din evidenta (hotararea adunarii generale)", 0, VD(iv, r, 5), "", False, False
            End If
        Next r
    End If
    If opCol > 0 Or fund = "Fond penalizari" Then
        sv = gAsOf
        gAsOf = DateSerial(2099, 12, 31)
        nIv = FondInvList(aid, fund, iD, iA, iE, iC, iP)
        gAsOf = sv
        For i = 1 To nIv
            TrAdd iD(i), iC(i), iE(i), 0, iA(i), "", False, False
        Next i
    End If
    TrFond = op
End Function

' operatiunea i intra in filtrul de apartament
Private Function TrHit(ByVal i As Long) As Boolean
    If pApK = "" Then
        TrHit = True
    ElseIf tAp(i) = pApK Then
        TrHit = True
    ElseIf tAp(i) = "" Then
        TrHit = (InStr(1, tEx(i), "(ap. " & Replace(pApK, "|", "/") & ")", vbTextCompare) > 0)
    End If
End Function

Private Function TrInPer(ByVal i As Long) As Boolean
    TrInPer = (tD(i) >= pD1 And tD(i) <= pD2)
End Function

' ordinea cronologica a operatiunilor (stabila)
Private Function TrOrder(ByRef ord() As Long) As Long
    Dim i As Long, j As Long, t As Long
    ReDim ord(1 To tN + 1)
    For i = 1 To tN
        t = i
        j = i - 1
        Do While j >= 1
            If tD(ord(j)) <= tD(t) Then Exit Do
            ord(j + 1) = ord(j)
            j = j - 1
        Loop
        ord(j + 1) = t
    Next i
    TrOrder = tN
End Function

Private Function TrSub() As String
    TrSub = pLbl & IIf(pApLbl <> "", "  -  " & pApLbl, "")
End Function

' perioada si apartamentul alese in ecran
Private Function TrCtx(ByRef aid As Long) As Boolean
    Dim d As Date
    aid = SelAsId()
    If aid = 0 Then
        RrMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Function
    End If
    Select Case Ctl("cboRrPer").ListIndex
        Case 1
            If Not ParseMon(Ctl("cboRrLuna").Text, d) Then
                RrMsg "Alege luna din lista.", False
                Exit Function
            End If
            pD1 = DateSerial(Year(d), Month(d), 1)
            pD2 = DateSerial(Year(d), Month(d) + 1, 0)
            pLbl = "Luna " & Ctl("cboRrLuna").Text & " (" & Format$(pD1, "dd.mm.yyyy") & " - " & Format$(pD2, "dd.mm.yyyy") & ")"
        Case 2
            If Not ParseDt(Gt("txtRrD1"), pD1) Or Not ParseDt(Gt("txtRrD2"), pD2) Then
                RrMsg "Completeaza perioada: de la ... pana la ... (zz.ll.aaaa).", False
                Exit Function
            End If
            If pD2 < pD1 Then
                RrMsg "Data de sfarsit a perioadei este inaintea datei de inceput.", False
                Exit Function
            End If
            pLbl = "Perioada " & Format$(pD1, "dd.mm.yyyy") & " - " & Format$(pD2, "dd.mm.yyyy")
        Case Else
            pD1 = DateSerial(1900, 1, 1)
            pD2 = DateSerial(2099, 12, 31)
            pLbl = "Toata perioada (situatie la " & Format$(Date, "dd.mm.yyyy") & ")"
    End Select
    pApK = ""
    pApLbl = ""
    If Ctl("cboRrAp").ListIndex > 0 Then
        pApK = CStr(Ctl("cboRrAp").List(Ctl("cboRrAp").ListIndex, 1))
        pApLbl = "Apartament " & Ctl("cboRrAp").Text
    End If
    TrCtx = True
End Function

' completeaza listele din ecran (perioada, luna, apartament, cont bancar); se apeleaza la deschiderea ecranului
Public Sub RrFill(ByVal aid As Long)
    Dim apv As Variant, rws() As Long, m As Long, i As Long, r As Long, keep As String, c As Object, k As Long, kc As Long
    On Error Resume Next
    Set c = Ctl("cboRrPer")
    If c.ListCount = 0 Then
        c.AddItem "Toata perioada"
        c.AddItem "O luna"
        c.AddItem "Interval de date"
        c.ListIndex = 0
    End If
    PFillLuni "cboRrLuna"
    If Gt("txtRrD1") = "" Then SetT "txtRrD1", Format$(DateSerial(Year(Date), Month(Date), 1), "dd.mm.yyyy")
    If Gt("txtRrD2") = "" Then SetT "txtRrD2", Format$(Date, "dd.mm.yyyy")
    Set c = Ctl("cboRrAp")
    If c.ListIndex > 0 Then keep = CStr(c.List(c.ListIndex, 1))
    c.Clear
    c.ColumnCount = 2
    c.ColumnWidths = "280 pt;0 pt"
    c.AddItem "(toate apartamentele)"
    c.List(0, 1) = ""
    m = SortedApts(aid, apv, rws)
    For i = 1 To m
        r = rws(i - 1)
        c.AddItem VS(apv, r, 3) & "/" & VS(apv, r, 4) & "/" & VS(apv, r, 5) & " - " & Trim$(VS(apv, r, 6) & " " & VS(apv, r, 7))
        c.List(i, 1) = AptKey(apv, r)
        If AptKey(apv, r) = keep Then k = i
    Next i
    c.ListIndex = k
    Set c = Ctl("cboRrCont")
    kc = c.ListIndex
    c.Clear
    mvNb = AcctList(aid, mvIb, mvLb, mvOp)
    If mvNb = 0 Then
        c.AddItem "Banca (niciun cont definit)"
    Else
        For i = 0 To mvNb - 1
            c.AddItem mvLb(i)
        Next i
    End If
    If kc < 0 Or kc >= c.ListCount Then kc = 0
    c.ListIndex = kc
End Sub

' ------------------------------------------------------------
'  Fereastra fiecarui registru: perioada; apartamentul (cautare) doar unde se aplica; contul la banca
' ------------------------------------------------------------
Public Sub RxOpen(ByVal k As String)
    Dim aid As Long, f As Object, ap As Boolean, ct As Boolean, y As Single, old As Boolean
    aid = SelAsId()
    If aid = 0 Then
        RrMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    rxWhat = k
    If Ctl("cboRrPer").ListCount = 0 Then RrFill aid
    Select Case k
        Case "Jur": Ctl("lblRxTit").Caption = "Registrul-jurnal (cod 14-1-1/A)"
        Case "Inv": Ctl("lblRxTit").Caption = "Registrul-inventar (cod 14-1-2) - la sfarsitul perioadei"
        Case "Unic": Ctl("lblRxTit").Caption = "Registrul unic de venituri si cheltuieli"
        Case "Fr": Ctl("lblRxTit").Caption = "Registrul fondului de rulment (cod 14-6-25/a)"
        Case "Frep": Ctl("lblRxTit").Caption = "Registrul fondului de reparatii (cod 14-6-25/b)"
        Case "Ss": Ctl("lblRxTit").Caption = "Registrul sumelor speciale (cod 14-6-25/c)"
        Case "Fpen": Ctl("lblRxTit").Caption = "Registrul fondului de penalizari (cod 14-6-25/d)"
        Case "Casa": Ctl("lblRxTit").Caption = "Registrul de casa (cod 14-4-7A) - zilnic, 2 exemplare"
        Case "PiC": Ctl("lblRxTit").Caption = "Registru de plati si incasari - casa"
        Case "PiB": Ctl("lblRxTit").Caption = "Registru de plati si incasari - banca"
    End Select
    ' apartamentul se aplica doar registrelor care pot fi filtrate pe apartament
    ap = (InStr("|Jur|Unic|Fr|Frep|Fpen|PiC|PiB|", "|" & k & "|") > 0)
    ct = (k = "PiB")
    Ctl("lbRxCont").Visible = ct
    Ctl("cboRrCont").Visible = ct
    y = IIf(ct, 110, 70)
    Ctl("lbRr6").Visible = ap
    Ctl("txtRxQ").Visible = ap
    Ctl("lstRxAp").Visible = ap
    If ap Then
        Ctl("lbRr6").Top = y
        Ctl("txtRxQ").Top = y + 13
        Ctl("lstRxAp").Top = y + 36
        y = y + 176
    End If
    Ctl("btnRxOk").Top = y
    Ctl("btnRxX").Top = y
    Ctl("lblRxMsg").Top = y - 2
    Ctl("lblRxMsg").Caption = ""
    Set f = Ctl("frRx")
    f.Height = y + 44
    If Not ap Then
        ' registrul nu se filtreaza pe apartament: toate apartamentele
        If Ctl("cboRrAp").ListCount > 0 Then Ctl("cboRrAp").ListIndex = 0
    Else
        old = busy
        busy = True
        SetT "txtRxQ", ""
        busy = old
        RxFillAp
    End If
    Ctl("frSp").Visible = False
    f.Visible = True
    f.ZOrder 0
End Sub

' lista apartamentelor din cboRrAp (primul rand = toate apartamentele), filtrata dupa nume sau numar
Public Sub RxFillAp()
    Dim q As String, i As Long, n As Long, l As Object, cb As Object, s As String, nr As String, ok As Boolean, p As Long, sel As Long
    Set l = Ctl("lstRxAp")
    Set cb = Ctl("cboRrAp")
    l.Clear
    q = Norm(Trim$(Gt("txtRxQ")))
    sel = -1
    For i = 0 To cb.ListCount - 1
        s = CStr(cb.List(i, 0))
        If i = 0 Then
            ok = (q = "")
        ElseIf q = "" Then
            ok = True
        Else
            ' textul: bloc/scara/apartament - proprietar
            p = InStr(s, " - ")
            nr = ""
            If p > 0 Then nr = Mid$(Left$(s, p - 1), InStrRev(Left$(s, p - 1), "/") + 1)
            ok = (Norm(nr) = q) Or (Left$(Norm(nr), Len(q)) = q) Or (InStr(1, Norm(Mid$(s, p + 3)), q) > 0)
        End If
        If ok Then
            l.AddItem s
            l.List(n, 1) = CStr(i)
            If i = cb.ListIndex Then sel = n
            n = n + 1
        End If
    Next i
    If n = 1 Then
        l.ListIndex = 0
    ElseIf sel >= 0 Then
        l.ListIndex = sel
    ElseIf n > 0 And q = "" Then
        l.ListIndex = 0
    End If
End Sub

Public Sub Do_txtRxQ_Change()
    If busy Then Exit Sub
    RxFillAp
End Sub

Public Sub Do_btnRxOk_Click()
    Dim aid As Long, l As Object
    Set l = Ctl("lstRxAp")
    If l.Visible Then
        If l.ListIndex < 0 Then
            Ctl("lblRxMsg").Caption = "Alege apartamentul din lista (pentru toate apartamentele sterge textul cautat si alege primul rand)."
            Exit Sub
        End If
        Ctl("cboRrAp").ListIndex = CLng(l.List(l.ListIndex, 1))
    End If
    If Not TrCtx(aid) Then
        Ctl("lblRxMsg").Caption = Ctl("lblRrMsg").Caption
        Exit Sub
    End If
    Ctl("frRx").Visible = False
    Select Case rxWhat
        Case "Jur": Do_btnRrJur_Click
        Case "Inv": Do_btnRrInv_Click
        Case "Unic": Do_btnRrUnic_Click
        Case "Fr": Do_btnRrFr_Click
        Case "Frep": Do_btnRrFrep_Click
        Case "Ss": Do_btnRrSs_Click
        Case "Fpen": Do_btnRrFpen_Click
        Case "Casa": Do_btnRrCasa_Click
        Case "PiC": Do_btnRrPiC_Click
        Case "PiB": Do_btnRrPiB_Click
    End Select
End Sub

Private Sub TrShow(ByVal wt As Worksheet, ByVal what As String)
    DbWb.Activate
    wt.Activate
    wt.Range("A1").Select
    FastOff
    RrMsg what & " este in foaia " & wt.Name & PrTail(PrintDirect(wt)) & ".", True
End Sub

' inaltimea randurilor cu text pe mai multe linii, cu o rezerva ca textul sa nu fie taiat la tiparire
Private Sub TrFit(ByVal wt As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    Dim r As Long
    If r2 < r1 Then Exit Sub
    wt.Rows(CStr(r1) & ":" & CStr(r2)).AutoFit
    For r = r1 To r2
        If wt.Rows(r).RowHeight > 16 And wt.Rows(r).RowHeight < 380 Then wt.Rows(r).RowHeight = wt.Rows(r).RowHeight * 1.25 + 3
    Next r
End Sub

Private Sub TrPage(ByVal wt As Worksheet, ByVal land As Boolean, ByVal titleRows As String)
    On Error Resume Next
    With wt.PageSetup
        .Orientation = IIf(land, 2, 1)
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = titleRows
        .CenterFooter = "Pagina &P din &N"
    End With
    On Error GoTo 0
End Sub

' registru cronologic cu incasari / plati (si sold, daca withBal)
Private Sub TrLedger(ByVal aid As Long, ByVal shn As String, ByVal titlu As String, ByVal hIn As String, ByVal hOut As String, _
                     ByVal opening As Double, ByVal withBal As Boolean, ByVal note As String, Optional ByVal resRow As Boolean = False)
    Dim wt As Worksheet, ord() As Long, n As Long, i As Long, t As Long, k As Long, bal As Double, ti As Double, tou As Double
    Dim arr() As Variant, rw As Long, nc As Long, h As Variant
    n = TrOrder(ord)
    bal = opening
    For i = 1 To n
        t = ord(i)
        If tD(t) < pD1 And TrHit(t) Then bal = bal + tIn(t) - tOut(t)
    Next i
    nc = IIf(withBal, 7, 6)
    Set wt = DocSheet(shn, True)
    DocHead wt, aid, titlu, TrSub()
    If note <> "" Then
        wt.Cells(7, 1).Value = note
        wt.Cells(7, 1).Font.Size = 9
        wt.Cells(7, 1).Font.Italic = True
    End If
    If withBal Then
        h = Array("Nr. crt.", "Data", "Document (felul, numarul)", "Explicatii", hIn, hOut, "Sold (lei)")
    Else
        h = Array("Nr. crt.", "Data", "Document (felul, numarul)", "Explicatii", hIn, hOut)
    End If
    wt.Range(wt.Cells(8, 1), wt.Cells(8, nc)).Value = h
    TblHead wt, 8, 1, nc
    ReDim arr(1 To n + 1, 1 To nc)
    If withBal Then
        k = 1
        arr(1, 4) = "Sold la inceputul perioadei"
        arr(1, 7) = Round(bal, 2)
    End If
    For i = 1 To n
        t = ord(i)
        If TrInPer(t) And TrHit(t) Then
            k = k + 1
            bal = bal + tIn(t) - tOut(t)
            ti = ti + tIn(t)
            tou = tou + tOut(t)
            arr(k, 1) = k - IIf(withBal, 1, 0)
            arr(k, 2) = tD(t)
            arr(k, 3) = tDoc(t)
            arr(k, 4) = tEx(t)
            If tIn(t) <> 0 Then arr(k, 5) = tIn(t)
            If tOut(t) <> 0 Then arr(k, 6) = tOut(t)
            If withBal Then arr(k, 7) = Round(bal, 2)
        End If
    Next i
    If k > 0 Then wt.Range("A9").Resize(k, nc).Value = arr
    rw = 9 + k
    wt.Cells(rw, 4).Value = "TOTAL PERIOADA"
    wt.Cells(rw, 5).Value = Round(ti, 2)
    wt.Cells(rw, 6).Value = Round(tou, 2)
    If withBal Then
        rw = rw + 1
        wt.Cells(rw, 4).Value = "SOLD LA SFARSITUL PERIOADEI"
        wt.Cells(rw, 7).Value = Round(bal, 2)
    End If
    If resRow Then
        rw = rw + 1
        wt.Cells(rw, 4).Value = "REZULTAT (venituri - cheltuieli)"
        wt.Cells(rw, 6).Value = Round(ti - tou, 2)
    End If
    wt.Range(wt.Cells(9 + k, 1), wt.Cells(rw, nc)).Font.Bold = True
    wt.Range(wt.Cells(9, 2), wt.Cells(rw, 2)).NumberFormat = "dd.mm.yyyy"
    wt.Range(wt.Cells(9, 5), wt.Cells(rw, nc)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(8, 1), wt.Cells(rw, nc)).Borders.LineStyle = 1
    wt.Range(wt.Cells(9, 1), wt.Cells(rw, nc)).VerticalAlignment = -4160
    wt.Columns(1).ColumnWidth = 7
    wt.Columns(2).ColumnWidth = 11
    wt.Columns(3).ColumnWidth = 18
    wt.Columns(4).ColumnWidth = 70
    wt.Columns(4).WrapText = True
    wt.Range(wt.Columns(5), wt.Columns(nc)).ColumnWidth = 15
    wt.Rows(8).RowHeight = 30
    TrFit wt, 9, rw
    SignBlock wt, rw + 3, aid
    TrPage wt, True, "$8:$8"
End Sub

' ---------------- butoanele ecranului ----------------

Public Sub Do_btnRrJur_Click()
    Dim aid As Long, wt As Worksheet, ord() As Long, n As Long, i As Long, t As Long, k As Long, arr() As Variant, rw As Long
    Dim c0 As Double, b0 As Double, c1 As Double, b1 As Double, s(1 To 4) As Double, j As Long
    If Not TrCtx(aid) Then Exit Sub
    FastOn
    On Error GoTo eh
    TrMov aid, "J"
    c0 = CellD(WsA(), AsRowOf(aid), 21)
    For j = 0 To mvNb - 1
        b0 = b0 + mvOp(j)
    Next j
    n = TrOrder(ord)
    For i = 1 To n
        t = ord(i)
        If tD(t) < pD1 Then
            If tCs(t) Then c0 = c0 + tIn(t) - tOut(t) Else b0 = b0 + tIn(t) - tOut(t)
        End If
    Next i
    c1 = c0
    b1 = b0
    Set wt = DocSheet("TIPAR_JURNAL_" & aid, True)
    DocHead wt, aid, "REGISTRUL-JURNAL DE INCASARI SI PLATI (cod 14-1-1/A)", TrSub()
    wt.Range("A8:H8").Value = Array("Nr. crt.", "Data", "Documentul (felul, numarul)", "Felul operatiunii (explicatii)", "Incasari - numerar (lei)", "Incasari - banca (lei)", "Plati - numerar (lei)", "Plati - banca (lei)")
    TblHead wt, 8, 1, 8
    ReDim arr(1 To n + 1, 1 To 8)
    For i = 1 To n
        t = ord(i)
        If TrInPer(t) And TrHit(t) Then
            k = k + 1
            arr(k, 1) = k
            arr(k, 2) = tD(t)
            arr(k, 3) = tDoc(t)
            arr(k, 4) = tEx(t)
            j = IIf(tCs(t), 0, 1)
            If tIn(t) <> 0 Then
                arr(k, 5 + j) = tIn(t)
                s(1 + j) = s(1 + j) + tIn(t)
            End If
            If tOut(t) <> 0 Then
                arr(k, 7 + j) = tOut(t)
                s(3 + j) = s(3 + j) + tOut(t)
            End If
        End If
    Next i
    If k > 0 Then wt.Range("A9").Resize(k, 8).Value = arr
    rw = 9 + k
    wt.Cells(rw, 4).Value = "TOTAL PERIOADA"
    For j = 1 To 4
        wt.Cells(rw, 4 + j).Value = Round(s(j), 2)
    Next j
    wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 8)).Font.Bold = True
    wt.Range(wt.Cells(9, 2), wt.Cells(rw, 2)).NumberFormat = "dd.mm.yyyy"
    wt.Range(wt.Cells(9, 5), wt.Cells(rw + 3, 8)).NumberFormat = "#,##0.00"
    wt.Range(wt.Cells(8, 1), wt.Cells(rw, 8)).Borders.LineStyle = 1
    wt.Range(wt.Cells(9, 1), wt.Cells(rw, 8)).VerticalAlignment = -4160
    If pApK = "" Then
        wt.Cells(rw + 2, 4).Value = "Sold la inceputul perioadei"
        wt.Cells(rw + 2, 5).Value = Round(c0, 2)
        wt.Cells(rw + 2, 6).Value = Round(b0, 2)
        wt.Cells(rw + 3, 4).Value = "Sold la sfarsitul perioadei"
        wt.Cells(rw + 3, 5).Value = Round(c0 + s(1) - s(3), 2)
        wt.Cells(rw + 3, 6).Value = Round(b0 + s(2) - s(4), 2)
        wt.Range(wt.Cells(rw + 2, 4), wt.Cells(rw + 3, 6)).Font.Bold = True
        wt.Cells(rw + 4, 4).Value = "(coloana numerar = casa, coloana banca = toate conturile bancare)"
        wt.Cells(rw + 4, 4).Font.Size = 9
        wt.Cells(rw + 4, 4).Font.Italic = True
    End If
    wt.Columns(1).ColumnWidth = 7
    wt.Columns(2).ColumnWidth = 11
    wt.Columns(3).ColumnWidth = 18
    wt.Columns(4).ColumnWidth = 58
    wt.Columns(4).WrapText = True
    wt.Range("E:H").ColumnWidth = 13
    wt.Rows(8).RowHeight = 30
    TrFit wt, 9, rw
    SignBlock wt, rw + 6, aid
    TrPage wt, True, "$8:$8"
    TrShow wt, "Registrul-jurnal (14-1-1/A)"
    Exit Sub
eh:
    FastReset
    RrMsg "Eroare la registrul-jurnal: " & Err.Description, False
End Sub

Public Sub Do_btnRrInv_Click()
    Dim aid As Long
    If Not TrCtx(aid) Then Exit Sub
    DoInventar IIf(pD2 > Date, Date, pD2)
End Sub

Public Sub Do_btnRrUnic_Click()
    Dim aid As Long
    If Not TrCtx(aid) Then Exit Sub
    FastOn
    On Error GoTo eh
    TrMov aid, "U"
    TrLedger aid, "TIPAR_UNIC_" & aid, "REGISTRUL UNIC DE VENITURI SI CHELTUIELI AL ASOCIATIEI", "Venituri - incasari (lei)", "Cheltuieli - plati (lei)", 0, False, _
             "Toate incasarile si platile asociatiei, din casa si din banca; depunerile, ridicarile de numerar si transferurile intre conturi nu sunt venituri sau cheltuieli si nu apar aici.", True
    TrShow DbWb.Worksheets("TIPAR_UNIC_" & aid), "Registrul unic de venituri si cheltuieli"
    Exit Sub
eh:
    FastReset
    RrMsg "Eroare la registrul unic: " & Err.Description, False
End Sub

Private Sub TrFondGo(ByVal fund As String, ByVal titlu As String, ByVal shn As String, ByVal hIn As String, ByVal hOut As String)
    Dim aid As Long, op As Double, note As String
    If Not TrCtx(aid) Then Exit Sub
    FastOn
    On Error GoTo eh
    If fund = "Sume speciale" And pApK <> "" Then
        pApK = ""
        pApLbl = ""
        note = "Sumele speciale sunt ale intregii asociatiei; filtrul de apartament nu se aplica."
    ElseIf pApK <> "" Then
        note = "Pentru un apartament apar doar incasarile si restituirile apartamentului; cheltuielile din fond ale asociatiei apar in registrul intregii asociatii."
    Else
        note = "Sold la inceput = soldurile preluate (din fisa apartamentelor sau din Alte solduri de deschidere); se adauga incasarile si se scad platile din fond."
    End If
    op = TrFond(aid, fund)
    TrLedger aid, shn & "_" & aid, titlu, hIn, hOut, op, True, note
    TrShow DbWb.Worksheets(shn & "_" & aid), titlu
    Exit Sub
eh:
    FastReset
    RrMsg "Eroare la registrul fondului: " & Err.Description, False
End Sub

Public Sub Do_btnRrFr_Click()
    TrFondGo "Fond rulment", "REGISTRUL PENTRU EVIDENTA FONDULUI DE RULMENT (cod 14-6-25/a)", "TIPAR_FOND_RULMENT", "Incasat (lei)", "Utilizat / restituit (lei)"
End Sub

Public Sub Do_btnRrFrep_Click()
    TrFondGo "Fond reparatii", "REGISTRUL PENTRU EVIDENTA FONDULUI DE REPARATII (cod 14-6-25/b)", "TIPAR_FOND_REPARATII", "Incasat (lei)", "Utilizat / restituit (lei)"
End Sub

Public Sub Do_btnRrSs_Click()
    TrFondGo "Sume speciale", "REGISTRUL PENTRU EVIDENTA FONDULUI SUMELOR SPECIALE (cod 14-6-25/c)", "TIPAR_SUME_SPECIALE", "Incasat (lei)", "Utilizat (lei)"
End Sub

Public Sub Do_btnRrFpen_Click()
    TrFondGo "Fond penalizari", "REGISTRUL PENTRU EVIDENTA FONDULUI DE PENALIZARI (cod 14-6-25/d)", "TIPAR_FOND_PENALIZARI", "Incasat (lei)", "Utilizat (lei)"
End Sub

' registrul de plati si incasari al casei sau al contului bancar ales
Private Sub TrCont(ByVal bank As Boolean)
    Dim aid As Long, op As Double, acct As String, titlu As String, shn As String, k As Long
    If Not TrCtx(aid) Then Exit Sub
    FastOn
    On Error GoTo eh
    If bank Then
        mvNb = AcctList(aid, mvIb, mvLb, mvOp)
        k = Ctl("cboRrCont").ListIndex
        If k < 0 Then k = 0
        If mvNb = 0 Then
            acct = "-"
            titlu = "REGISTRU DE PLATI SI INCASARI - BANCA"
        Else
            If k > mvNb - 1 Then k = 0
            acct = mvIb(k)
            op = mvOp(k)
            titlu = "REGISTRU DE PLATI SI INCASARI - " & UCase$(mvLb(k))
        End If
        TrMov aid, "B", acct
        shn = "TIPAR_BANCA_" & aid
    Else
        TrMov aid, "C"
        op = CellD(WsA(), AsRowOf(aid), 21)
        titlu = "REGISTRU DE PLATI SI INCASARI - CASA"
        shn = "TIPAR_CASA_" & aid
    End If
    TrLedger aid, shn, titlu, "Incasari (lei)", "Plati (lei)", op, (pApK = ""), IIf(pApK <> "", "Pentru un apartament se listeaza doar operatiunile lui, fara sold.", "")
    TrShow DbWb.Worksheets(shn), "Registrul de plati si incasari"
    Exit Sub
eh:
    FastReset
    RrMsg "Eroare la registru: " & Err.Description, False
End Sub

Public Sub Do_btnRrPiC_Click()
    TrCont False
End Sub

Public Sub Do_btnRrPiB_Click()
    TrCont True
End Sub

' Registrul de casa (cod 14-4-7A): o pagina pentru fiecare zi cu operatiuni, in doua exemplare
Public Sub Do_btnRrCasa_Click()
    Dim aid As Long, wt As Worksheet, ord() As Long, n As Long, i As Long, t As Long, j As Long, ex As Long, rw As Long, r0 As Long
    Dim bal As Double, d As Date, i0 As Long, i1 As Long, si As Double, so As Double, pg As Long, nm As String, k As Long
    If Not TrCtx(aid) Then Exit Sub
    FastOn
    On Error GoTo eh
    TrMov aid, "C"
    n = TrOrder(ord)
    bal = CellD(WsA(), AsRowOf(aid), 21)
    nm = CellS(WsA(), AsRowOf(aid), 2)
    Set wt = DocSheet("TIPAR_REG_CASA_" & aid, False)
    wt.Columns(1).ColumnWidth = 6
    wt.Columns(2).ColumnWidth = 12
    wt.Columns(3).ColumnWidth = 7
    wt.Columns(4).ColumnWidth = 52
    wt.Columns(5).ColumnWidth = 13
    wt.Columns(6).ColumnWidth = 13
    rw = 1
    i = 1
    Do While i <= n
        t = ord(i)
        d = Int(tD(t))
        i0 = i
        Do While i <= n
            If Int(tD(ord(i))) <> d Then Exit Do
            i = i + 1
        Loop
        i1 = i - 1
        If d >= pD1 And d <= pD2 Then
            pg = pg + 1
            si = 0
            so = 0
            For j = i0 To i1
                si = si + tIn(ord(j))
                so = so + tOut(ord(j))
            Next j
            For ex = 1 To 2
                If rw > 1 Then wt.HPageBreaks.Add Before:=wt.Cells(rw, 1)
                r0 = rw
                wt.Cells(rw, 1).Value = nm
                wt.Cells(rw, 1).Font.Bold = True
                rw = rw + 1
                wt.Cells(rw, 1).Value = "REGISTRU DE CASA (cod 14-4-7A)"
                wt.Cells(rw, 1).Font.Bold = True
                wt.Cells(rw, 1).Font.Size = 13
                rw = rw + 1
                wt.Cells(rw, 1).Value = "Data: " & Format$(d, "dd.mm.yyyy") & "          Pagina nr. " & pg & "          Exemplarul " & ex & IIf(ex = 1, " - ramane la casier", " - se preda la contabilitate impreuna cu actele de casa")
                rw = rw + 2
                wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 6)).Value = Array("Nr. crt.", "Nr. act casa", "Nr. anexe", "Explicatii", "Incasari (lei)", "Plati (lei)")
                TblHead wt, rw, 1, 6
                wt.Rows(rw).RowHeight = 28
                k = rw
                rw = rw + 1
                wt.Cells(rw, 4).Value = "Report / sold din ziua precedenta"
                wt.Cells(rw, 5).Value = Round(bal, 2)
                wt.Cells(rw, 4).Font.Bold = True
                For j = i0 To i1
                    rw = rw + 1
                    wt.Cells(rw, 1).Value = j - i0 + 1
                    wt.Cells(rw, 2).NumberFormat = "@"
                    wt.Cells(rw, 2).Value = tDoc(ord(j))
                    wt.Cells(rw, 4).Value = tEx(ord(j))
                    If tIn(ord(j)) <> 0 Then wt.Cells(rw, 5).Value = tIn(ord(j))
                    If tOut(ord(j)) <> 0 Then wt.Cells(rw, 6).Value = tOut(ord(j))
                Next j
                rw = rw + 1
                wt.Cells(rw, 4).Value = "TOTAL ZI"
                wt.Cells(rw, 5).Value = Round(bal + si, 2)
                wt.Cells(rw, 6).Value = Round(so, 2)
                rw = rw + 1
                wt.Cells(rw, 4).Value = "SOLD FINAL"
                wt.Cells(rw, 5).Value = Round(bal + si - so, 2)
                wt.Range(wt.Cells(rw - 1, 1), wt.Cells(rw, 6)).Font.Bold = True
                wt.Range(wt.Cells(k + 1, 5), wt.Cells(rw, 6)).NumberFormat = "#,##0.00"
                wt.Range(wt.Cells(k, 1), wt.Cells(rw, 6)).Borders.LineStyle = 1
                wt.Range(wt.Cells(k + 1, 4), wt.Cells(rw, 4)).WrapText = True
                wt.Range(wt.Cells(k + 1, 1), wt.Cells(rw, 6)).VerticalAlignment = -4160
                TrFit wt, k + 1, rw
                rw = rw + 2
                wt.Cells(rw, 1).Value = "Casier: ______________________          Am primit exemplarul 2 si actele de casa (contabil): ______________________"
                wt.Cells(rw, 1).Font.Size = 9
                rw = rw + 2
            Next ex
        End If
        For j = i0 To i1
            bal = bal + tIn(ord(j)) - tOut(ord(j))
        Next j
    Loop
    If pg = 0 Then
        wt.Cells(1, 1).Value = nm
        wt.Cells(2, 1).Value = "REGISTRU DE CASA (cod 14-4-7A) - " & TrSub()
        wt.Cells(4, 1).Value = "Nu exista operatiuni de casa in perioada aleasa."
    End If
    TrPage wt, False, ""
    TrShow wt, "Registrul de casa (14-4-7A, " & pg & " zile, cate doua exemplare)"
    Exit Sub
eh:
    FastReset
    RrMsg "Eroare la registrul de casa: " & Err.Description, False
End Sub
