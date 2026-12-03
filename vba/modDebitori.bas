Attribute VB_Name = "modDebitori"
Option Explicit
Option Private Module

' ============================================================
'  Debitorii asociatiei (Activ, randul 5 al situatiei soldurilor)
'  - se preiau la deschidere (Situatia soldurilor, bilantul de deschidere > Alte solduri de deschidere)
'  - scad prin recuperare (Dispozitii > Recuperare de la debitor)
'  - sau prin scoatere din evidenta, cu hotararea adunarii generale,
'    acoperita dintr-un fond ales
'  Foi: DEBITORI (Id, Id asoc., Nume, Suma la preluare, Explicatie, Tip)
'       DEBITORI_SCOSI (Id, Id asoc., Id debitor, Data, Suma, Hotarare AG, Fond, Anulata)
' ============================================================

Private dbtId() As Long          ' debitorii din lista ferestrei Debitori (index din lista + 1)
Private dbtSId() As Long         ' randurile din lista scoaterilor din evidenta
Public dpDbtId() As Long         ' debitorii din lista de la Dispozitii > Recuperare de la debitor

Public Sub EnsureDbt()
    EnsureSheet SH_DB, Array("Id", "Id asoc.", "Debitor", "Suma la preluare (lei)", "Explicatie", "Tip"), Array(7, 9, 36, 16, 50, 8)
    EnsureSheet SH_DS, Array("Id", "Id asoc.", "Id debitor", "Data", "Suma (lei)", "Hotararea adunarii generale", "Fondul din care se acopera", "Anulata"), Array(7, 9, 10, 12, 14, 36, 22, 10)
End Sub

' debitorii asociatiei: intoarce numarul lor
Public Function DbtLoad(ByVal aid As Long, ByRef ids() As Long, ByRef nm() As String, ByRef v0() As Double, ByRef ex() As String, ByRef kd() As String) As Long
    Dim dv As Variant, nd As Long, r As Long, n As Long
    EnsureDbt
    nd = LoadBlk(DbWb.Worksheets(SH_DB), dv, 6)
    ReDim ids(0 To nd)
    ReDim nm(0 To nd)
    ReDim v0(0 To nd)
    ReDim ex(0 To nd)
    ReDim kd(0 To nd)
    For r = 2 To nd
        If VS(dv, r, 2) = CStr(aid) Then
            n = n + 1
            ids(n) = CLng(VD(dv, r, 1))
            nm(n) = VS(dv, r, 3)
            v0(n) = VD(dv, r, 4)
            ex(n) = VS(dv, r, 5)
            kd(n) = VS(dv, r, 6)
        End If
    Next r
    DbtLoad = n
End Function

' totalul debitorilor la preluare (intra in bilantul de deschidere)
Public Function DbtTotal0(ByVal aid As Long) As Double
    Dim ids() As Long, nm() As String, v0() As Double, ex() As String, kd() As String, n As Long, i As Long, s As Double
    n = DbtLoad(aid, ids, nm, v0, ex, kd)
    For i = 1 To n
        s = s + v0(i)
    Next i
    DbtTotal0 = Round(s, 2)
End Function

' sume recuperate de la debitor (dispozitii de incasare neanulate) pana la data dLim
Public Function DbtRecov(ByVal aid As Long, ByVal id As Long, ByVal dLim As Date) As Double
    Dim dv As Variant, nd As Long, r As Long, d As Date, s As Double
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 26)
    For r = 2 To nd
        If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" And VS(dv, r, 23) = "Recuperare debitor" And VS(dv, r, 26) = CStr(id) Then
            If VDt(dv, r, 7, d) Then
                If d <= dLim Then s = s + VD(dv, r, 10)
            End If
        End If
    Next r
    DbtRecov = Round(s, 2)
End Function

' sume scoase din evidenta pentru debitor (id = 0: toti), eventual doar dintr-un fond, pana la data dLim
Public Function DbtOff(ByVal aid As Long, ByVal id As Long, ByVal dLim As Date, Optional ByVal fund As String = "") As Double
    Dim sv As Variant, ns As Long, r As Long, d As Date, s As Double
    If Not SheetExists(SH_DS) Then Exit Function
    ns = LoadBlk(DbWb.Worksheets(SH_DS), sv, 8)
    For r = 2 To ns
        If VS(sv, r, 2) = CStr(aid) And VS(sv, r, 8) = "" Then
            If id = 0 Or VS(sv, r, 3) = CStr(id) Then
                If fund = "" Or VS(sv, r, 7) = fund Then
                    If VDt(sv, r, 4, d) Then
                        If d <= dLim Then s = s + VD(sv, r, 5)
                    End If
                End If
            End If
        End If
    Next r
    DbtOff = Round(s, 2)
End Function

' scoaterile din evidenta acoperite dintr-un fond, pana la data registrelor (pentru soldul fondului)
Public Function DbtOffFund(ByVal aid As Long, ByVal fund As String) As Double
    DbtOffFund = DbtOff(aid, 0, AsOfD(), fund)
End Function

' ce mai are de dat debitorul la data dLim
Public Function DbtRest(ByVal aid As Long, ByVal id As Long, ByVal v0 As Double, ByVal dLim As Date) As Double
    DbtRest = Round(v0 - DbtRecov(aid, id, dLim) - DbtOff(aid, id, dLim), 2)
End Function

Private Function DbtRowOf(ByVal id As Long) As Long
    Dim ws As Worksheet, r As Long, n As Long
    Set ws = DbWb.Worksheets(SH_DB)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(id) Then
            DbtRowOf = r
            Exit Function
        End If
    Next r
End Function

' adauga sau modifica un debitor (id = 0: nou); intoarce id-ul
Public Function DbtPut(ByVal aid As Long, ByVal id As Long, ByVal nm As String, ByVal v0 As Double, ByVal ex As String, ByVal kd As String) As Long
    Dim ws As Worksheet, r As Long
    EnsureDbt
    Set ws = DbWb.Worksheets(SH_DB)
    If id > 0 Then r = DbtRowOf(id)
    If r = 0 Then
        r = LastRow(ws) + 1
        id = NewId(ws)
        ws.Cells(r, 1).Value = id
        ws.Cells(r, 2).Value = aid
    End If
    ws.Cells(r, 3).Value = nm
    ws.Cells(r, 4).Value = Round(v0, 2)
    ws.Cells(r, 4).NumberFormat = "0.00"
    ws.Cells(r, 5).Value = ex
    ws.Cells(r, 6).Value = kd
    DbtPut = id
End Function

Public Sub DbtDel(ByVal id As Long)
    Dim r As Long
    r = DbtRowOf(id)
    If r > 0 Then DbWb.Worksheets(SH_DB).Rows(r).Delete
End Sub

' debitorul de tip "lipsa la preluare" (diferenta la preluare - bani lipsa); 0 = nu exista
Public Function DbtDifId(ByVal aid As Long, ByRef v0 As Double, ByRef ex As String) As Long
    Dim ids() As Long, nm() As String, vv() As Double, ee() As String, kd() As String, n As Long, i As Long
    n = DbtLoad(aid, ids, nm, vv, ee, kd)
    For i = 1 To n
        If kd(i) = "DIF" Then
            DbtDifId = ids(i)
            v0 = vv(i)
            ex = ee(i)
            Exit Function
        End If
    Next i
End Function

' un singur debitor salvat inainte de 3.34 (op_deb / op_debx) trece in lista
Public Sub DbtMigrate(ByVal aid As Long)
    Dim v As Double, d As Double
    v = OpVal(aid, "op_deb")
    If v > 0.005 Then
        DbtPut aid, 0, IIf(SetFrom(SetAll(aid), "op_debx", "") = "", "Debitor preluat", SetFrom(SetAll(aid), "op_debx", "")), v, SetFrom(SetAll(aid), "op_debx", ""), ""
        SetPut aid, "op_deb", "0.00"
    End If
    d = OpVal(aid, "op_dif")
    If d < -0.005 Then
        DbtPut aid, 0, "Lipsa la preluare", -d, "Proces-verbal " & SetFrom(SetAll(aid), "op_difpv", ""), "DIF"
        SetPut aid, "op_dif", "0.00"
    End If
End Sub

' ---------------- lista debitorilor din fereastra Alte solduri de deschidere ----------------
Public Sub DbtOpFill(ByVal aid As Long)
    Dim ids() As Long, nm() As String, v0() As Double, ex() As String, kd() As String, n As Long, i As Long, c As Object
    n = DbtLoad(aid, ids, nm, v0, ex, kd)
    Set c = Ctl("lstOpDeb")
    c.Clear
    ReDim dbtId(0 To n + 1)
    For i = 1 To n
        c.AddItem nm(i)
        c.List(c.ListCount - 1, 1) = Format$(v0(i), "0.00")
        c.List(c.ListCount - 1, 2) = ex(i)
        dbtId(c.ListCount) = ids(i)
    Next i
End Sub

Public Sub Do_lstOpDeb_Click()
    Dim i As Long, c As Object
    Set c = Ctl("lstOpDeb")
    i = c.ListIndex
    If i < 0 Then Exit Sub
    SetT "txtOpDebN", c.List(i, 0)
    SetT "txtOpDeb", c.List(i, 1)
    SetT "txtOpDebX", c.List(i, 2)
End Sub

Public Sub Do_btnOpDebAdd_Click()
    Dim aid As Long, v As Double, id As Long, i As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If OpLocked(aid) Then Exit Sub
    If Trim$(Gt("txtOpDebN")) = "" Then
        OpXMsg "Debitori: scrie numele debitorului.", False
        Exit Sub
    End If
    If Not IsNum(Gt("txtOpDeb")) Then
        OpXMsg "Debitori: scrie suma (de exemplu 1250,50).", False
        Exit Sub
    End If
    v = Round(ToD(Gt("txtOpDeb")), 2)
    If v <= 0 Then
        OpXMsg "Debitori: suma trebuie sa fie mai mare ca zero.", False
        Exit Sub
    End If
    If Trim$(Gt("txtOpDebX")) = "" Then
        OpXMsg "Debitori: scrie de ce datoreaza (de exemplu furnizorul X - plata in plus).", False
        Exit Sub
    End If
    ' acelasi nume = modificare
    For i = 0 To Ctl("lstOpDeb").ListCount - 1
        If StrComp(Ctl("lstOpDeb").List(i, 0), Trim$(Gt("txtOpDebN")), vbTextCompare) = 0 Then id = dbtId(i + 1)
    Next i
    DbtPut aid, id, Trim$(Gt("txtOpDebN")), v, Trim$(Gt("txtOpDebX")), ""
    DbtOpFill aid
    SetT "txtOpDebN", ""
    SetT "txtOpDeb", ""
    SetT "txtOpDebX", ""
    OpRefresh
    OpXMsg IIf(id > 0, "Debitor modificat. ", "Debitor adaugat. ") & "Bilantul de deschidere a fost recalculat.", True
End Sub

Public Sub Do_btnOpDebDel_Click()
    Dim aid As Long, i As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If OpLocked(aid) Then Exit Sub
    i = Ctl("lstOpDeb").ListIndex
    If i < 0 Then
        OpXMsg "Selecteaza mai intai debitorul din lista.", False
        Exit Sub
    End If
    DbtDel dbtId(i + 1)
    DbtOpFill aid
    OpRefresh
    OpXMsg "Debitor sters. Bilantul de deschidere a fost recalculat.", True
End Sub

Public Sub OpXMsg(ByVal t As String, ByVal ok As Boolean)
    Ctl("lblOpXMsg").Caption = t
    Ctl("lblOpXMsg").ForeColor = IIf(ok, RGB(0, 110, 0), RGB(190, 0, 0))
End Sub

' ---------------- fereastra Debitori (Dispozitii) ----------------
Public Sub Do_btnDpDbt_Click()
    Dim aid As Long
    aid = SelAsId()
    If aid = 0 Then
        DpMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Gt("txtDbtD") = "" Then SetT "txtDbtD", Format$(Date, "dd.mm.yyyy")
    DbtFill aid
    DbtMsg "Selecteaza debitorul, completeaza data, suma, hotararea adunarii generale si fondul, apoi apasa Scoate din evidenta. Recuperarea banilor se face cu o dispozitie de incasare de tip Recuperare de la debitor.", True
    Ctl("frDbt").Visible = True
    Ctl("frDbt").ZOrder 0
    GiRepaint
End Sub

Private Sub DbtFill(ByVal aid As Long)
    Dim ids() As Long, nm() As String, v0() As Double, ex() As String, kd() As String, n As Long, i As Long, c As Object
    Dim rc As Double, so As Double, far As Date, sv As Variant, ns As Long, r As Long, k As Long
    far = DateSerial(2099, 12, 31)
    n = DbtLoad(aid, ids, nm, v0, ex, kd)
    Set c = Ctl("lstDbt")
    c.Clear
    ReDim dbtId(0 To n + 1)
    For i = 1 To n
        rc = DbtRecov(aid, ids(i), far)
        so = DbtOff(aid, ids(i), far)
        c.AddItem nm(i)
        c.List(c.ListCount - 1, 1) = Format$(v0(i), "0.00")
        c.List(c.ListCount - 1, 2) = Format$(rc, "0.00")
        c.List(c.ListCount - 1, 3) = Format$(so, "0.00")
        c.List(c.ListCount - 1, 4) = Format$(Round(v0(i) - rc - so, 2), "0.00")
        c.List(c.ListCount - 1, 5) = ex(i)
        dbtId(c.ListCount) = ids(i)
    Next i
    Set c = Ctl("lstDbtS")
    c.Clear
    ns = LoadBlk(DbWb.Worksheets(SH_DS), sv, 8)
    ReDim dbtSId(0 To ns + 1)
    For r = 2 To ns
        If VS(sv, r, 2) = CStr(aid) Then
            c.AddItem VS(sv, r, 4)
            k = 0
            For i = 1 To n
                If CStr(ids(i)) = VS(sv, r, 3) Then k = i
            Next i
            c.List(c.ListCount - 1, 0) = Format$(VDt0(sv, r, 4), "dd.mm.yyyy")
            c.List(c.ListCount - 1, 1) = IIf(k > 0, nm(k), "(debitor sters)")
            c.List(c.ListCount - 1, 2) = Format$(VD(sv, r, 5), "0.00")
            c.List(c.ListCount - 1, 3) = VS(sv, r, 6)
            c.List(c.ListCount - 1, 4) = VS(sv, r, 7)
            c.List(c.ListCount - 1, 5) = IIf(VS(sv, r, 8) = "", "valabila", "anulata")
            dbtSId(c.ListCount) = CLng(VD(sv, r, 1))
        End If
    Next r
End Sub

Private Function VDt0(ByRef v As Variant, ByVal r As Long, ByVal c As Long) As Date
    Dim d As Date
    If VDt(v, r, c, d) Then VDt0 = d
End Function

Public Sub DbtMsg(ByVal t As String, ByVal ok As Boolean)
    Ctl("lblDbtMsg").Caption = t
    Ctl("lblDbtMsg").ForeColor = IIf(ok, RGB(0, 110, 0), RGB(190, 0, 0))
End Sub

Public Sub Do_btnDbtOff_Click()
    Dim aid As Long, i As Long, id As Long, d As Date, sm As Double, rest As Double, fd As String, av As Double
    Dim ws As Worksheet, rr As Long, ids() As Long, nm() As String, v0() As Double, ex() As String, kd() As String, n As Long, k As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    i = Ctl("lstDbt").ListIndex
    If i < 0 Then
        DbtMsg "Selecteaza mai intai debitorul din lista de sus.", False
        Exit Sub
    End If
    id = dbtId(i + 1)
    If Not ParseDt(Gt("txtDbtD"), d) Then
        DbtMsg "Data: foloseste formatul zz.ll.aaaa.", False
        Exit Sub
    End If
    If d > Date Then
        DbtMsg "Data nu poate fi in viitor.", False
        Exit Sub
    End If
    If PerLockMsg(aid, d) <> "" Then
        DbtMsg PerLockMsg(aid, d), False
        Exit Sub
    End If
    If Not IsNum(Gt("txtDbtS")) Then
        DbtMsg "Suma: scrie un numar (de exemplu 250,00).", False
        Exit Sub
    End If
    sm = Round(ToD(Gt("txtDbtS")), 2)
    If sm <= 0 Then
        DbtMsg "Suma trebuie sa fie mai mare ca zero.", False
        Exit Sub
    End If
    If Trim$(Gt("txtDbtH")) = "" Then
        DbtMsg "Scrie numarul si data hotararii adunarii generale care aproba scoaterea din evidenta.", False
        Exit Sub
    End If
    fd = Ctl("cboDbtF").Text
    If Ctl("cboDbtF").ListIndex < 0 Then
        DbtMsg "Alege fondul din care se acopera suma.", False
        Exit Sub
    End If
    n = DbtLoad(aid, ids, nm, v0, ex, kd)
    For k = 1 To n
        If ids(k) = id Then rest = DbtRest(aid, id, v0(k), d)
    Next k
    If sm > rest + 0.005 Then
        DbtMsg "Suma depaseste ce mai are de dat debitorul la " & Format$(d, "dd.mm.yyyy") & ": " & Format$(rest, "0.00") & " lei.", False
        Exit Sub
    End If
    AutoReg
    Select Case fd
        Case "Fond rulment": av = gFr
        Case "Fond reparatii": av = gFrep
        Case "Fond penalizari": av = gFpen
        Case "Sume speciale": av = gSs
    End Select
    If sm > av + 0.005 Then
        DbtMsg "Sold insuficient in " & LCase$(fd) & ": " & Format$(av, "0.00") & " lei disponibili. Fondul ar ajunge pe minus.", False
        Exit Sub
    End If
    If MsgRo("Scoti din evidenta " & Format$(sm, "0.00") & " lei de la " & Ctl("lstDbt").List(i, 0) & ", acoperiti din " & LCase$(fd) & _
              " (hotararea " & Trim$(Gt("txtDbtH")) & ")?", vbYesNo + vbQuestion, "Scoatere din evidenta") <> vbYes Then Exit Sub
    EnsureDbt
    Set ws = DbWb.Worksheets(SH_DS)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = NewId(ws)
    ws.Cells(rr, 2).Value = aid
    ws.Cells(rr, 3).Value = id
    ws.Cells(rr, 4).Value = d
    ws.Cells(rr, 4).NumberFormat = "dd.mm.yyyy"
    ws.Cells(rr, 5).Value = sm
    ws.Cells(rr, 5).NumberFormat = "0.00"
    ws.Cells(rr, 6).Value = Trim$(Gt("txtDbtH"))
    ws.Cells(rr, 7).Value = fd
    SaveData
    AutoReg
    DbtFill aid
    SetT "txtDbtS", ""
    DbtMsg "Scos din evidenta: " & Format$(sm, "0.00") & " lei, acoperiti din " & LCase$(fd) & ".", True
    GiRepaint
End Sub

Public Sub Do_btnDbtAn_Click()
    Dim aid As Long, i As Long, ws As Worksheet, r As Long, n As Long, d As Date
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    i = Ctl("lstDbtS").ListIndex
    If i < 0 Then
        DbtMsg "Selecteaza mai intai scoaterea din evidenta din lista de jos.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_DS)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(dbtSId(i + 1)) Then Exit For
    Next r
    If r > n Then Exit Sub
    If CellS(ws, r, 8) <> "" Then
        DbtMsg "Scoaterea selectata este deja anulata.", False
        Exit Sub
    End If
    d = CellDate(ws, r, 4)
    If PerLockMsg(aid, d) <> "" Then
        DbtMsg PerLockMsg(aid, d), False
        Exit Sub
    End If
    If MsgRo("Anulezi scoaterea din evidenta din " & Format$(d, "dd.mm.yyyy") & " (" & Format$(CellD(ws, r, 5), "0.00") & " lei)? Suma revine la debitor si in fond.", vbYesNo + vbQuestion, "Anulare") <> vbYes Then Exit Sub
    ws.Cells(r, 8).Value = "DA"
    SaveData
    AutoReg
    DbtFill aid
    DbtMsg "Scoaterea din evidenta a fost anulata.", True
    GiRepaint
End Sub

' ---------------- Dispozitii > Recuperare de la debitor ----------------
Public Sub DpDbtFill(ByVal aid As Long)
    Dim ids() As Long, nm() As String, v0() As Double, ex() As String, kd() As String, n As Long, i As Long, c As Object, rs As Double
    n = DbtLoad(aid, ids, nm, v0, ex, kd)
    Set c = Ctl("cboDpDbt")
    c.Clear
    c.AddItem "(alege debitorul)"
    ReDim dpDbtId(0 To n + 1)
    For i = 1 To n
        rs = DbtRest(aid, ids(i), v0(i), DateSerial(2099, 12, 31))
        If rs > 0.005 Then
            c.AddItem nm(i) & " - de recuperat " & Format$(rs, "0.00") & " lei"
            dpDbtId(c.ListCount - 1) = ids(i)
        End If
    Next i
    c.ListIndex = 0
End Sub

Public Sub Do_cboDpDbt_Change()
    Dim i As Long, t As String, p As Long
    i = Ctl("cboDpDbt").ListIndex
    If i <= 0 Then Exit Sub
    t = Ctl("cboDpDbt").Text
    p = InStr(t, " - de recuperat ")
    If p > 0 Then
        SetT "txtDpBen", Left$(t, p - 1)
        SetT "txtDpSuma", Trim$(Replace(Mid$(t, p + 16), " lei", ""))
    End If
    If Gt("txtDpExp") = "" Then SetT "txtDpExp", "Recuperare suma datorata asociatiei"
End Sub

' verificarea la emiterea dispozitiei de recuperare: intoarce id-ul debitorului (0 = eroare, mesajul e afisat)
Public Function DpDbtCheck(ByVal aid As Long, ByVal dt As Date, ByVal sm As Double) As Long
    Dim i As Long, id As Long, ids() As Long, nm() As String, v0() As Double, ex() As String, kd() As String, n As Long, k As Long, rs As Double
    i = Ctl("cboDpDbt").ListIndex
    If i <= 0 Then
        DpMsg "Alege debitorul de la care recuperezi banii.", False
        Exit Function
    End If
    id = dpDbtId(i)
    n = DbtLoad(aid, ids, nm, v0, ex, kd)
    For k = 1 To n
        If ids(k) = id Then rs = DbtRest(aid, id, v0(k), DateSerial(2099, 12, 31))
    Next k
    If sm > rs + 0.005 Then
        DpMsg "Suma depaseste ce mai are de dat debitorul: " & Format$(rs, "0.00") & " lei.", False
        Exit Function
    End If
    DpDbtCheck = id
End Function

' situatia soldurilor, randul 5: ce mai are de dat fiecare debitor la data situatiei
Public Function DbtSit(ByVal aid As Long, ByVal dSit As Date, ByRef dE() As String, ByRef dT() As String, ByRef dV() As Double, ByRef nDt As Long) As Double
    Dim ids() As Long, nm() As String, v0() As Double, ex() As String, kd() As String, n As Long, i As Long, rc As Double, so As Double, rs As Double, s As Double
    n = DbtLoad(aid, ids, nm, v0, ex, kd)
    For i = 1 To n
        rc = DbtRecov(aid, ids(i), dSit)
        so = DbtOff(aid, ids(i), dSit)
        rs = Round(v0(i) - rc - so, 2)
        If Abs(rs) > 0.005 Then
            SitDet dE, dT, dV, nDt, "A5", "Debitor " & nm(i) & IIf(ex(i) <> "", " (" & ex(i) & ")", "") & ": preluat " & Format$(v0(i), "0.00") & _
                IIf(rc > 0.005, ", recuperat " & Format$(rc, "0.00"), "") & IIf(so > 0.005, ", scos din evidenta " & Format$(so, "0.00"), ""), rs
            s = s + rs
        End If
    Next i
    DbtSit = Round(s, 2)
End Function
