Attribute VB_Name = "modProprietar"
Option Explicit
Option Private Module
' ============================================================
'  3. Proprietari: garaje / boxe adaugate dupa constructie, preluarea datelor proprietarului
'  de la alta proprietate si schimbarea proprietarului la vanzare (istoric in ISTORIC_PROPRIETARI).
' ============================================================

Public Const SH_IP As String = "ISTORIC_PROPRIETARI"
Public Const COL_GL As Long = 30      ' APARTAMENTE: la garaj / boxa, cheia apartamentului proprietar (bloc|scara|ap)
Private Const TIP_GAR As String = "Garaj / boxa"
Private vzSrc As Long                 ' randul de la care s-au preluat datele noului proprietar (fereastra de vanzare)

Private Sub MsgOk(ByVal s As String)
    Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    Ctl("lblMsg").Caption = s
End Sub

' ---- listele "Preia proprietarul de la" (proprietatea principala si fereastra de vanzare) ----
Public Sub PrCopyFill()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, r As Long, nm As Variant, old As Boolean, c As Object
    aid = SelAsId()
    old = busy
    busy = True
    PrApFill
    For Each nm In Array("cboPrCp", "cboVzCp")
        Set c = Ctl(CStr(nm))
        c.Clear
        If nm = "cboPrCp" Then
            c.AddItem "(alege noul proprietar)"
            c.List(0, 1) = "0"
            c.AddItem "Proprietar din afara asociatiei (rand separat in lista)"
            c.List(1, 1) = "-1"
        Else
            c.AddItem "(alege proprietatea)"
            c.List(0, 1) = "0"
        End If
        If aid > 0 Then
            m = SortedApts(aid, pv, rws)
            For i = 1 To m
                r = rws(i - 1)
                If Trim$(VS(pv, r, 6) & VS(pv, r, 7)) <> "" And Not (nm = "cboPrCp" And IsGaraj(pv, r)) Then
                    c.AddItem GarKeyTxt(AptKey(pv, r)) & " - " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
                    c.List(c.ListCount - 1, 1) = CStr(r)
                End If
            Next i
        End If
        c.ListIndex = 0
    Next nm
    busy = old
End Sub

Private Function CpRow(ByVal nm As String) As Long
    Dim c As Object
    Set c = Ctl(nm)
    If c.ListIndex > 0 Then CpRow = CLng(c.List(c.ListIndex, 1))
End Function

' Transfer garaj / boxa, proprietar nou: garajul ales trece la proprietarul altui apartament (cu istoric)
Public Sub Do_cboPrCp_Change()
    Dim r As Long, ws As Worksheet, old As Boolean, g As Long, aid As Long, lk As String
    If busy Then Exit Sub
    r = CpRow("cboPrCp")
    If r = 0 Then Exit Sub
    old = busy
    busy = True
    Ctl("cboPrCp").ListIndex = 0
    busy = old
    aid = SelAsId()
    Set ws = WsP()
    g = curAp
    If g = 0 Then
        Msg "Alege mai intai din lista garajul sau boxa care se transfera."
        Exit Sub
    End If
    If Norm(CellS(ws, g, 16)) <> Norm(TIP_GAR) Then
        Msg "Transferul se face doar pentru garaje / boxe. Pentru un apartament foloseste Schimba proprietarul."
        Exit Sub
    End If
    If r < 0 Then
        ' proprietar din afara asociatiei: datele se scriu in fereastra de schimbare a proprietarului
        Do_btnPrVz_Click
        Exit Sub
    End If
    lk = CellS(ws, r, 3) & "|" & CellS(ws, r, 4) & "|" & CellS(ws, r, 5)
    If MsgRo("Transferi " & CellS(ws, g, 5) & " (bloc " & CellS(ws, g, 3) & ", scara " & CellS(ws, g, 4) & ") de la " & _
             Trim$(CellS(ws, g, 6) & " " & CellS(ws, g, 7)) & " la " & Trim$(CellS(ws, r, 6) & " " & CellS(ws, r, 7)) & _
             " (apartamentul " & GarKeyTxt(lk) & "), cu data de azi?" & vbCrLf & vbCrLf & _
             "Cheltuielile garajului vor aparea pe randul acestui apartament.", vbYesNo + vbQuestion, "Transfer garaj / boxa") = vbNo Then Exit Sub
    PrOwnerSet aid, g, Date, "Transfer garaj / boxa", CellS(ws, r, 6), CellS(ws, r, 7), CellS(ws, r, 8), CellS(ws, r, 9), CellS(ws, r, 10), "", lk
    ListAp
    ShowAp g
    MsgOk "Garajul " & CellS(ws, g, 5) & " apartine acum apartamentului " & GarKeyTxt(lk) & "; vechiul proprietar ramane in foaia " & SH_IP & "."
End Sub

' schimbarea proprietarului unei proprietati: randul in ISTORIC_PROPRIETARI si datele noi in APARTAMENTE
' (lk = apartamentul de care tine un garaj; "-" = nu se schimba legatura)
Public Sub PrOwnerSet(ByVal aid As Long, ByVal r As Long, ByVal d As Date, ByVal doc As String, ByVal nm As String, ByVal pr As String, _
                      ByVal cnp As String, ByVal tel As String, ByVal mail As String, ByVal pers As String, ByVal lk As String)
    Dim ws As Worksheet, wh As Worksheet, h As Long, rest As Double, pen As Double
    Set ws = WsP()
    rest = UnitRest(aid, CellS(ws, r, 3) & "|" & CellS(ws, r, 4) & "|" & CellS(ws, r, 5), pen)
    EnsureSheet SH_IP, Array("Id asoc.", "Bloc", "Scara", "Apartament", "Tip", "Data schimbarii", "Fost proprietar", "CNP fost proprietar", _
        "Proprietar nou", "CNP proprietar nou", "Restanta la schimbare (lei)", "Penalizari la schimbare (lei)", "Actul", "Inregistrat la"), _
        Array(8, 8, 8, 10, 14, 14, 28, 16, 28, 16, 14, 14, 36, 18)
    Set wh = DbWb.Worksheets(SH_IP)
    h = LastRow(wh) + 1
    wh.Range(wh.Cells(h, 2), wh.Cells(h, 4)).NumberFormat = "@"
    wh.Cells(h, 8).NumberFormat = "@"
    wh.Cells(h, 10).NumberFormat = "@"
    wh.Cells(h, 1).Value = aid
    wh.Cells(h, 2).Value = CellS(ws, r, 3)
    wh.Cells(h, 3).Value = CellS(ws, r, 4)
    wh.Cells(h, 4).Value = CellS(ws, r, 5)
    wh.Cells(h, 5).Value = CellS(ws, r, 16)
    wh.Cells(h, 6).Value = d
    wh.Cells(h, 6).NumberFormat = "dd.mm.yyyy"
    wh.Cells(h, 7).Value = Trim$(CellS(ws, r, 6) & " " & CellS(ws, r, 7))
    wh.Cells(h, 8).Value = CellS(ws, r, 8)
    wh.Cells(h, 9).Value = Trim$(nm & " " & pr)
    wh.Cells(h, 10).Value = cnp
    wh.Cells(h, 11).Value = Round(rest, 2)
    wh.Cells(h, 12).Value = Round(pen, 2)
    wh.Cells(h, 13).Value = doc
    wh.Cells(h, 14).Value = Now
    wh.Cells(h, 14).NumberFormat = "dd.mm.yyyy hh:mm"
    ws.Range(ws.Cells(r, 8), ws.Cells(r, 9)).NumberFormat = "@"
    ws.Cells(r, 6).Value = nm
    ws.Cells(r, 7).Value = pr
    ws.Cells(r, 8).Value = cnp
    ws.Cells(r, 9).Value = tel
    ws.Cells(r, 10).Value = mail
    If pers <> "" Then ws.Cells(r, 26).Value = CLng(pers)
    If lk <> "-" Then
        ws.Cells(r, COL_GL).NumberFormat = "@"
        ws.Cells(r, COL_GL).Value = lk
    End If
End Sub

Public Sub Do_cboVzCp_Change()
    Dim r As Long, ws As Worksheet, old As Boolean
    If busy Then Exit Sub
    r = CpRow("cboVzCp")
    If r = 0 Then Exit Sub
    Set ws = WsP()
    old = busy
    busy = True
    SetT "txtVzNume", CellS(ws, r, 6)
    SetT "txtVzPren", CellS(ws, r, 7)
    SetT "txtVzCnp", CellS(ws, r, 8)
    SetT "txtVzTel", CellS(ws, r, 9)
    SetT "txtVzMail", CellS(ws, r, 10)
    vzSrc = r
    Ctl("cboVzCp").ListIndex = 0
    busy = old
End Sub

' ---- garaj / boxa nou (construit dupa infiintare) ----
Private Function GarNext(ByVal aid As Long, ByVal bl As String, ByVal sc As String) As Long
    Dim ws As Worksheet, n As Long, r As Long, a As String, mx As Long
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) And Norm(CellS(ws, r, 3)) = Norm(bl) And Norm(CellS(ws, r, 4)) = Norm(sc) Then
            a = UCase$(CellS(ws, r, 5))
            If Left$(a, 1) = "G" Then
                If IsInt(Mid$(a, 2)) Then
                    If CLng(Mid$(a, 2)) > mx Then mx = CLng(Mid$(a, 2))
                End If
            End If
        End If
    Next r
    GarNext = mx + 1
End Function

' garaj / boxa nou pentru proprietarul apartamentului ales in lista: acelasi proprietar, legat de apartament
Public Sub Do_btnPrGa_Click()
    Dim aid As Long, bl As String, sc As String, ws As Worksheet, old As Boolean, r As Long, v(1 To 5) As String, k As String
    aid = SelAsId()
    If aid = 0 Then
        Msg "Selecteaza mai intai o asociatie."
        Exit Sub
    End If
    Set ws = WsP()
    r = curAp
    If r = 0 Then
        Msg "Alege mai intai din lista apartamentul proprietarului, apoi apasa Adauga garaj / boxa."
        Exit Sub
    End If
    If Norm(CellS(ws, r, 16)) = Norm(TIP_GAR) Then
        Msg "Ai ales un garaj. Alege din lista apartamentul proprietarului, apoi apasa Adauga garaj / boxa."
        Exit Sub
    End If
    bl = CellS(ws, r, 3)
    sc = CellS(ws, r, 4)
    k = bl & "|" & sc & "|" & CellS(ws, r, 5)
    v(1) = CellS(ws, r, 6)
    v(2) = CellS(ws, r, 7)
    v(3) = CellS(ws, r, 8)
    v(4) = CellS(ws, r, 9)
    v(5) = CellS(ws, r, 10)
    NewAp
    old = busy
    busy = True
    Ctl("lstAp").ListIndex = -1
    Ctl("cboBloc").Text = bl
    Ctl("cboScara").Text = sc
    SetT "txtAp", "G" & CStr(GarNext(aid, bl, sc))
    SetT "txtNume", v(1)
    SetT "txtPren", v(2)
    SetT "txtCnp", v(3)
    SetT "txtTel", v(4)
    SetT "txtMail", v(5)
    busy = old
    SetTip TIP_GAR
    PrApSet k
    PrApVis
    Ctl("txtSup").SetFocus
    MsgOk "Garaj / boxa nou pentru apartamentul " & GarKeyTxt(k) & " (" & Trim$(v(1) & " " & v(2)) & "). Numarul se poate schimba, " & _
          "suprafata utila e optionala. Apasa Salveaza."
End Sub

' dupa adaugarea sau stergerea unui garaj: Structura tine numarul de garaje / boxe al scarii la zi
Public Sub PrStGarSync(ByVal aid As Long, ByVal bl As String, ByVal sc As String)
    Dim wsS As Worksheet, wp As Worksheet, r As Long, n As Long, cnt As Long
    On Error Resume Next
    Set wp = WsP()
    n = LastRow(wp)
    For r = 2 To n
        If CellS(wp, r, 1) = CStr(aid) And Norm(CellS(wp, r, 3)) = Norm(bl) And Norm(CellS(wp, r, 4)) = Norm(sc) Then
            If Norm(CellS(wp, r, 16)) = Norm(TIP_GAR) Then cnt = cnt + 1
        End If
    Next r
    Set wsS = DbWb.Worksheets(SH_S)
    n = LastRow(wsS)
    For r = 2 To n
        If CellS(wsS, r, 1) = CStr(aid) And Norm(CellS(wsS, r, 2)) = Norm(bl) And Norm(CellS(wsS, r, 3)) = Norm(sc) Then
            wsS.Cells(r, 7).Value = cnt
        End If
    Next r
End Sub

' ---- schimbarea proprietarului (vanzare) ----
Private Function UnitRest(ByVal aid As Long, ByVal key As String, ByRef pen As Double) As Double
    Dim pv As Variant, rws() As Long, m As Long, i As Long, rest() As Double, pn() As Double, tc() As Double, tp() As Double
    On Error GoTo Gata
    m = SortedApts(aid, pv, rws)
    If m = 0 Then Exit Function
    CalcRest aid, DateSerial(2100, 1, 1), Date, pv, rws, m, rest, pn, tc, tp
    For i = 1 To m
        If AptKey(pv, rws(i - 1)) = key Then
            UnitRest = rest(i)
            pen = pn(i)
            Exit Function
        End If
    Next i
Gata:
End Function

Public Sub Do_btnPrVz_Click()
    Dim ws As Worksheet, r As Long, aid As Long, rest As Double, pen As Double, tip As String, old As Boolean
    aid = SelAsId()
    If aid = 0 Or curAp = 0 Then
        Msg "Alege din lista proprietatea care si-a schimbat proprietarul."
        Exit Sub
    End If
    Set ws = WsP()
    r = curAp
    tip = CellS(ws, r, 16)
    If tip = "" Then tip = "Apartament"
    Ctl("lblVzTit").Caption = "Schimbarea proprietarului - " & tip & " " & CellS(ws, r, 5) & ", bloc " & CellS(ws, r, 3) & ", scara " & CellS(ws, r, 4)
    Ctl("lblVzAct").Caption = "Proprietar actual: " & Trim$(CellS(ws, r, 6) & " " & CellS(ws, r, 7)) & IIf(CellS(ws, r, 8) <> "", ", CNP " & CellS(ws, r, 8), "")
    rest = UnitRest(aid, CellS(ws, r, 3) & "|" & CellS(ws, r, 4) & "|" & CellS(ws, r, 5), pen)
    If rest + pen > 0.005 Then
        Ctl("lblVzRest").Caption = "Atentie: proprietatea are de plata " & Format$(rest, "0.00") & " lei restanta si " & Format$(pen, "0.00") & _
            " lei penalizari. Datoriile si fondurile raman in evidenta proprietatii si apar pe listele urmatoare, pe numele noului proprietar."
        Ctl("lblVzRest").ForeColor = RGB(160, 0, 0)
    Else
        Ctl("lblVzRest").Caption = "Proprietatea nu are datorii la data de azi."
        Ctl("lblVzRest").ForeColor = RGB(0, 120, 0)
    End If
    old = busy
    busy = True
    SetT "txtVzData", Format$(Date, "dd.mm.yyyy")
    SetT "txtVzDoc", ""
    SetT "txtVzNume", ""
    SetT "txtVzPren", ""
    SetT "txtVzCnp", ""
    SetT "txtVzTel", ""
    SetT "txtVzMail", ""
    SetT "txtVzPers", CellS(ws, r, 26)
    Ctl("txtVzPers").Enabled = (Norm(tip) = "apartament")
    Ctl("cboVzCp").ListIndex = 0
    vzSrc = 0
    Ctl("lblVzMsg").Caption = ""
    busy = old
    Ctl("frVz").Visible = True
    Ctl("frVz").ZOrder 0
End Sub

Public Sub Do_btnVzX_Click()
    Ctl("frVz").Visible = False
End Sub

Private Sub VzMsg(ByVal s As String)
    Ctl("lblVzMsg").ForeColor = RGB(160, 0, 0)
    Ctl("lblVzMsg").Caption = s
End Sub

Public Sub Do_btnVzOk_Click()
    Dim ws As Worksheet, wh As Worksheet, r As Long, aid As Long, d As Date, nm As String, cnp As String, mail As String
    Dim h As Long, rest As Double, pen As Double, key As String
    aid = SelAsId()
    r = curAp
    If aid = 0 Or r = 0 Then
        Ctl("frVz").Visible = False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtVzData"), d) Then
        VzMsg "Scrie data schimbarii (zz.ll.aaaa)."
        Exit Sub
    End If
    nm = Gt("txtVzNume")
    cnp = Gt("txtVzCnp")
    mail = Gt("txtVzMail")
    If nm = "" Then
        VzMsg "Completeaza numele noului proprietar."
        Exit Sub
    End If
    If cnp <> "" Then
        If Not CnpOk(cnp) Then
            If MsgRo("CNP-ul noului proprietar pare invalid. Salvezi oricum?", vbYesNo + vbQuestion, "CNP") = vbNo Then Exit Sub
        End If
    End If
    If mail <> "" Then
        If Not MailOk(mail) Then
            VzMsg "Adresa de email nu este valida."
            Exit Sub
        End If
    End If
    If Gt("txtVzPers") <> "" Then
        If Not IsInt(Gt("txtVzPers")) Then
            VzMsg "Numarul de persoane trebuie sa fie un numar intreg."
            Exit Sub
        End If
    End If
    Set ws = WsP()
    key = CellS(ws, r, 3) & "|" & CellS(ws, r, 4) & "|" & CellS(ws, r, 5)
    Dim lk As String, gl As String
    lk = "-"
    If Norm(CellS(ws, r, 16)) = Norm(TIP_GAR) Then
        ' garajul trece pe randul apartamentului noului proprietar (daca are unul in asociatie)
        lk = ""
        If vzSrc > 0 Then
            If CellS(ws, vzSrc, 1) = CStr(aid) And Norm(CellS(ws, vzSrc, 16)) <> Norm(TIP_GAR) Then lk = CellS(ws, vzSrc, 3) & "|" & CellS(ws, vzSrc, 4) & "|" & CellS(ws, vzSrc, 5)
        End If
        If lk = "" Then lk = PrApPropose(aid, cnp, nm, Gt("txtVzPren"))
        gl = IIf(lk <> "", " Cheltuielile garajului apar pe randul apartamentului " & GarKeyTxt(lk) & ".", " Noul proprietar nu are apartament in asociatie: garajul are rand separat in lista.")
    Else
        gl = PrGarOf(aid, key)
        If gl <> "" Then gl = " Garajele legate de aceasta proprietate (" & gl & ") raman la ea; daca vechiul proprietar le pastreaza, alege garajul si foloseste Transfer garaj / boxa, proprietar nou."
    End If
    PrOwnerSet aid, r, d, Gt("txtVzDoc"), nm, Gt("txtVzPren"), cnp, Gt("txtVzTel"), mail, IIf(Ctl("txtVzPers").Enabled, Gt("txtVzPers"), ""), lk
    Ctl("frVz").Visible = False
    ListAp
    ShowAp r
    MsgOk "Proprietarul s-a schimbat din " & Format$(d, "dd.mm.yyyy") & "; vechiul proprietar ramane in foaia " & SH_IP & "." & gl
End Sub

' ---- garaj / boxa: apartamentul pe al carui rand intra cheltuielile ----
Public Sub PrApFill()
    Dim aid As Long, pv As Variant, rws() As Long, m As Long, i As Long, r As Long, c As Object, old As Boolean, keep As String
    aid = SelAsId()
    Set c = Ctl("cboPrAp")
    keep = PrApKey()
    old = busy
    busy = True
    c.Clear
    c.AddItem "(rand separat in lista de plata)"
    c.List(0, 1) = ""
    If aid > 0 Then
        m = SortedApts(aid, pv, rws)
        For i = 1 To m
            r = rws(i - 1)
            If Not IsGaraj(pv, r) Then
                c.AddItem GarKeyTxt(AptKey(pv, r)) & " - " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
                c.List(c.ListCount - 1, 1) = AptKey(pv, r)
            End If
        Next i
    End If
    busy = old
    PrApSet keep
End Sub

Public Function PrApKey() As String
    Dim c As Object
    Set c = Ctl("cboPrAp")
    If c.ListIndex > 0 Then PrApKey = CStr(c.List(c.ListIndex, 1))
End Function

Public Sub PrApSet(ByVal k As String)
    Dim c As Object, i As Long, old As Boolean
    Set c = Ctl("cboPrAp")
    If c.ListCount = 0 Then Exit Sub
    old = busy
    busy = True
    c.ListIndex = 0
    If k <> "" Then
        For i = 1 To c.ListCount - 1
            If Norm(CStr(c.List(i, 1))) = Norm(k) Then
                c.ListIndex = i
                Exit For
            End If
        Next i
    End If
    busy = old
End Sub

' lista Transfer garaj / boxa se foloseste doar cand e ales un garaj existent
Public Sub PrApVis()
    Dim g As Boolean
    g = (Norm(Ctl("cboTip").Text) = Norm(TIP_GAR)) And curAp > 0
    Ctl("cboPrCp").Enabled = g
    Ctl("lbPrCp").Enabled = g
End Sub

' apartamentul (sau spatiul) cu acelasi CNP sau, fara CNP, cu acelasi nume si prenume
Public Function PrApPropose(ByVal aid As Long, ByVal cnp As String, ByVal nm As String, ByVal pr As String) As String
    Dim ws As Worksheet, n As Long, r As Long, byName As String
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) And Norm(CellS(ws, r, 16)) <> Norm(TIP_GAR) Then
            If Trim$(cnp) <> "" And CellS(ws, r, 8) = Trim$(cnp) Then
                PrApPropose = CellS(ws, r, 3) & "|" & CellS(ws, r, 4) & "|" & CellS(ws, r, 5)
                Exit Function
            End If
            If byName = "" And Trim$(nm) <> "" Then
                If Norm(Trim$(CellS(ws, r, 6) & " " & CellS(ws, r, 7))) = Norm(Trim$(nm & " " & pr)) Then byName = CellS(ws, r, 3) & "|" & CellS(ws, r, 4) & "|" & CellS(ws, r, 5)
            End If
        End If
    Next r
    PrApPropose = byName
End Function

' garajul afisat in formular: legatura salvata sau, daca lipseste, propunerea dupa CNP / nume
Public Sub PrApShow(ByVal r As Long)
    Dim ws As Worksheet, k As String
    Set ws = WsP()
    k = CellS(ws, r, COL_GL)
    PrApSet k
    PrApVis
    If Norm(CellS(ws, r, 16)) = Norm(TIP_GAR) And k = "" Then
        k = PrApPropose(SelAsId(), CellS(ws, r, 8), CellS(ws, r, 6), CellS(ws, r, 7))
        If k <> "" Then
            PrApSet k
            MsgOk "Propunere: garajul apartine apartamentului " & GarKeyTxt(k) & " (acelasi proprietar). Apasa Salveaza ca sa confirmi."
        End If
    End If
End Sub

' garajele legate de o proprietate (text "G1, G2")
Public Function PrGarOf(ByVal aid As Long, ByVal key As String) As String
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) And Norm(CellS(ws, r, COL_GL)) = Norm(key) Then
            PrGarOf = PrGarOf & IIf(PrGarOf <> "", ", ", "") & CellS(ws, r, 5)
        End If
    Next r
End Function

' legaturile garajelor catre o proprietate redenumita (newKey) sau stearsa (newKey = "")
Public Sub PrGarRelink(ByVal aid As Long, ByVal oldKey As String, ByVal newKey As String)
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) And Norm(CellS(ws, r, COL_GL)) = Norm(oldKey) Then ws.Cells(r, COL_GL).Value = newKey
    Next r
End Sub
