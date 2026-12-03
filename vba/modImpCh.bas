Attribute VB_Name = "modImpCh"
Option Explicit
Option Private Module

' ============================================================
'  Contabilitate > Emite chitante / Incasari > "Importa chitante din fisier"
'  Import din Excel / CSV cu potrivirea coloanelor (ca la importul de proprietari):
'  apartament / nume, data, numar chitanta (sau document banca), suma totala si/sau
'  sumele pe intretinere, fond rulment, fond reparatii, penalizari, modalitate, observatii.
'  Intretinerea acopera intai cea mai veche luna datorata; ce ramane devine avans.
'  Chitantele fara numar in fisier primesc numarul urmator din seria curenta.
' ============================================================

Private Const IH_NF As Long = 13

' rezultatul analizei
Private ihPv As Variant
Private ihRws() As Long
Private ihM As Long
Private ihN As Long
Private ihRow() As Long, ihK() As Long, ihDt() As Date, ihOk() As Boolean, ihSt() As String
Private ihBank() As Boolean, ihMo() As String, ihNrc() As String, ihSer() As String, ihNo() As Long, ihSeg() As Long
Private ihI() As Double, ihR() As Double, ihP() As Double, ihZ() As Double, ihPl() As String, ihObs() As String
Private ihMan As Collection       ' apartamentul ales de tine pe randul din fisier
Private ihManSig As String

Public Function IhFieldName(ByVal k As Long) As String
    Select Case k
        Case 1: IhFieldName = "Apartament (numar)"
        Case 2: IhFieldName = "Nume platitor / proprietar"
        Case 3: IhFieldName = "Bloc (daca e coloana in fisier)"
        Case 4: IhFieldName = "Scara (daca e coloana in fisier)"
        Case 5: IhFieldName = "Data chitantei"
        Case 6: IhFieldName = "Numar chitanta / document banca"
        Case 7: IhFieldName = "Suma totala (lei)"
        Case 8: IhFieldName = "Din care intretinere (lei)"
        Case 9: IhFieldName = "Din care fond rulment (lei)"
        Case 10: IhFieldName = "Din care fond reparatii (lei)"
        Case 11: IhFieldName = "Din care penalizari (lei)"
        Case 12: IhFieldName = "Modalitate (numerar / banca)"
        Case 13: IhFieldName = "Observatii"
    End Select
End Function

' ------------------------------------------------------------
'  Panou
' ------------------------------------------------------------

Public Sub Do_btnInImp_Click()
    Dim aid As Long, old As Boolean, pv As Variant, rws() As Long, m As Long, i As Long, s As String
    aid = SelAsId()
    If aid = 0 Then
        InMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    GiUse "Ih", IH_NF, aid
    old = busy
    busy = True
    AcctFill "cboIhMod", aid, "Numerar"
    Ctl("cboIhBl").Clear
    Ctl("cboIhSc").Clear
    m = SortedApts(aid, pv, rws)
    For i = 0 To m - 1
        s = VS(pv, rws(i), 3)
        If s <> "" And Not IhInList("cboIhBl", s) Then Ctl("cboIhBl").AddItem s
        s = VS(pv, rws(i), 4)
        If s <> "" And Not IhInList("cboIhSc", s) Then Ctl("cboIhSc").AddItem s
    Next i
    If Gt("txtInData") <> "" Then SetT "txtIhData", Gt("txtInData") Else SetT "txtIhData", Format$(Date, "dd.mm.yyyy")
    busy = old
    Ctl("lblIhTitle").Caption = "Import chitante din Excel sau CSV - " & CellS(WsA(), AsRowOf(aid), 2)
    If Not GiHas() Then GiMsg "Alege fisierul cu chitantele. Programul potriveste singur coloanele; verifica-le, apoi apasa Previzualizeaza.", True
    GiStep False
    PageVis ncIn, False
    Ctl("frIh").Visible = True
    Ctl("frIh").ZOrder 0
End Sub

Private Function IhInList(ByVal cn As String, ByVal s As String) As Boolean
    Dim i As Long
    For i = 0 To Ctl(cn).ListCount - 1
        If Ctl(cn).List(i) = s Then
            IhInList = True
            Exit Function
        End If
    Next i
End Function

Public Sub Do_btnIhClose_Click()
    Ctl("frIh").Visible = False
    PageVis ncIn, True
    RefreshIn
End Sub

Public Sub Do_btnIhBack_Click()
    GiUse "Ih", IH_NF, SelAsId()
    GiStep False
End Sub

' ------------------------------------------------------------
'  Fisierul (motorul comun modImpGen)
' ------------------------------------------------------------

Public Sub Do_btnIhFile_Click()
    GiUse "Ih", IH_NF, SelAsId()
    GiFileDialog "Alege fisierul cu chitantele"
End Sub

Public Sub Do_cboIhSh_Change()
    If busy Then Exit Sub
    GiUse "Ih", IH_NF, SelAsId()
    GiShChange
End Sub

Public Sub Do_btnIhRd_Click()
    GiUse "Ih", IH_NF, SelAsId()
    GiReread
End Sub

Public Function IhIsField(ByVal k As Long, ByVal t As String) As Boolean
    Dim tt As String, part As Boolean
    tt = Trim$(t)
    If tt = "" Then Exit Function
    part = (InStr(t, "intretinere") > 0 Or InStr(t, "rulment") > 0 Or InStr(t, "reparat") > 0 Or InStr(t, "penal") > 0)
    Select Case k
        Case 1
            IhIsField = (GiTok(t, "ap") Or InStr(t, "apartament") > 0) And InStr(t, "suma") = 0 And InStr(t, "nume") = 0
        Case 2
            IhIsField = InStr(t, "nume") > 0 Or InStr(t, "platitor") > 0 Or InStr(t, "proprietar") > 0 Or InStr(t, "denumire") > 0
        Case 3
            IhIsField = (tt = "bloc" Or tt = "bl" Or tt = "nr bloc")
        Case 4
            IhIsField = (tt = "scara" Or tt = "sc" Or tt = "nr scara")
        Case 5
            IhIsField = GiTok(t, "data")
        Case 6
            IhIsField = (InStr(t, "chitanta") > 0 Or InStr(t, "document") > 0 Or GiTok(t, "doc") Or tt = "nr" Or tt = "numar" Or InStr(t, "serie") > 0) _
                        And InStr(t, "data") = 0 And InStr(t, "suma") = 0 And InStr(t, "crt") = 0
        Case 7
            IhIsField = (InStr(t, "suma") > 0 Or GiTok(t, "total") Or InStr(t, "valoare") > 0 Or InStr(t, "incasat") > 0 Or GiTok(t, "lei")) _
                        And Not part And InStr(t, "data") = 0 And InStr(t, "litere") = 0
        Case 8
            IhIsField = InStr(t, "intretinere") > 0 Or GiTok(t, "cote") Or GiTok(t, "cota")
        Case 9
            IhIsField = InStr(t, "rulment") > 0
        Case 10
            IhIsField = InStr(t, "reparat") > 0
        Case 11
            IhIsField = InStr(t, "penal") > 0
        Case 12
            IhIsField = InStr(t, "modalitate") > 0 Or InStr(t, "mod plata") > 0 Or InStr(t, "tip plata") > 0 Or InStr(t, "metoda") > 0
        Case 13
            IhIsField = InStr(t, "observ") > 0 Or InStr(t, "explicat") > 0 Or InStr(t, "detalii") > 0 Or InStr(t, "mentiuni") > 0
    End Select
End Function

' ------------------------------------------------------------
'  Interpretarea valorilor
' ------------------------------------------------------------

' "CH 123/2026", "AB-0045", "Nr. 12", "123" -> seria si numarul ("" = seria curenta)
Private Function IhParseNr(ByVal s As String, ByRef ser As String, ByRef nr As Long) As Boolean
    Dim p As Long, dg As String, w As Variant, ch As String, i As Long
    s = UCase$(Trim$(s))
    p = InStr(s, "/")
    If p > 0 Then s = Trim$(Left$(s, p - 1))
    i = Len(s)
    Do While i > 0
        If Not (Mid$(s, i, 1) Like "#") Then Exit Do
        i = i - 1
    Loop
    dg = Mid$(s, i + 1)
    If dg = "" Or Len(dg) > 9 Then Exit Function
    nr = CLng(dg)
    If nr < 1 Then Exit Function
    s = Left$(s, i)
    For Each w In Array(".", "-", ",", ":", "#", "_")
        s = Replace(s, CStr(w), " ")
    Next w
    s = " " & s & " "
    For Each w In Array("SERIA", "SERIE", "NUMARUL", "NUMAR", "NR", "CHITANTA", "CHIT", "ULUI")
        s = Replace(s, " " & CStr(w) & " ", " ")
    Next w
    ser = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Z]" Or ch Like "#" Then ser = ser & ch
    Next i
    If Len(ser) > 12 Then Exit Function
    IhParseNr = True
End Function

' modalitatea din fisier: numerar, banca (contul implicit sau primul cont) sau un text din lista; "" = necunoscuta
Private Function IhMoOf(ByVal s As String, ByVal moDef As String) As String
    Dim t As String, i As Long, c As Object
    Set c = Ctl("cboIhMod")
    t = FiTn(s)
    For i = 0 To c.ListCount - 1
        If Norm(Trim$(c.List(i))) = Norm(Trim$(s)) Then
            IhMoOf = c.List(i)
            Exit Function
        End If
    Next i
    If InStr(t, "numerar") > 0 Or GiTok(t, "casa") Or GiTok(t, "cash") Then
        IhMoOf = "Numerar"
    ElseIf InStr(t, "banca") > 0 Or GiTok(t, "op") Or InStr(t, "ordin") > 0 Or InStr(t, "virament") > 0 Or InStr(t, "transfer") > 0 _
           Or GiTok(t, "card") Or InStr(t, "extras") > 0 Or InStr(t, "cont") > 0 Or GiTok(t, "pos") Or InStr(t, "online") > 0 Then
        If Not IsCashTxt(moDef) Then
            IhMoOf = moDef
        Else
            For i = 0 To c.ListCount - 1
                If Not IsCashTxt(c.List(i)) Then
                    IhMoOf = c.List(i)
                    Exit Function
                End If
            Next i
        End If
    End If
End Function

' ------------------------------------------------------------
'  Analiza (comuna pentru previzualizare si import)
' ------------------------------------------------------------

Private Function IhAnalyze(ByVal aid As Long) As Boolean
    Dim r As Long, n As Long, k As Long, note As String, apT As String, nmT As String, blT As String, scT As String
    Dim x As Double, st As Long, hT As Boolean, hI As Boolean, aT As Double, s As String, e As String, hasV As Boolean
    Dim dDef As Date, hasDef As Boolean, moDef As String, cv As Variant, nCh As Long, i As Long, seen As String, ky As String, mSel As Long
    GiReadMap
    If GiMapC(1) = 0 And GiMapC(2) = 0 Then
        GiMsg "Alege coloana cu apartamentul (sau cel putin cu numele platitorului).", False
        Exit Function
    End If
    If GiMapC(7) = 0 And GiMapC(8) = 0 And GiMapC(9) = 0 And GiMapC(10) = 0 And GiMapC(11) = 0 Then
        GiMsg "Alege coloana cu suma (sau cu sumele pe intretinere / fonduri / penalizari).", False
        Exit Function
    End If
    hasDef = ParseDt(Gt("txtIhData"), dDef)
    If GiMapC(5) = 0 And Not hasDef Then
        GiMsg "Fisierul nu are coloana cu data: scrie data chitantelor (zz.ll.aaaa).", False
        Exit Function
    End If
    moDef = Ctl("cboIhMod").Text
    If moDef = "" Then moDef = "Numerar"
    ihM = SortedApts(aid, ihPv, ihRws)
    If ihM = 0 Then
        GiMsg "Asociatia nu are apartamente.", False
        Exit Function
    End If
    ManCheck ihMan, ihManSig, CStr(aid) & "|" & Ctl("lblIhFile").Caption & "|" & Ctl("cboIhSh").Text & "|" & CStr(ihM)
    nCh = LoadBlk(DbWb.Worksheets(SH_CH), cv, 21)
    ReDim ihRow(1 To GiNR()): ReDim ihK(1 To GiNR()): ReDim ihDt(1 To GiNR()): ReDim ihOk(1 To GiNR()): ReDim ihSt(1 To GiNR())
    ReDim ihBank(1 To GiNR()): ReDim ihMo(1 To GiNR()): ReDim ihNrc(1 To GiNR()): ReDim ihSer(1 To GiNR()): ReDim ihNo(1 To GiNR())
    ReDim ihSeg(1 To GiNR()): ReDim ihI(1 To GiNR()): ReDim ihR(1 To GiNR()): ReDim ihP(1 To GiNR()): ReDim ihZ(1 To GiNR())
    ReDim ihPl(1 To GiNR()): ReDim ihObs(1 To GiNR())
    n = 0
    seen = "|"
    For r = GiHr() + 1 To GiNR()
        apT = GiTxt(r, GiMapC(1))
        nmT = GiTxt(r, GiMapC(2))
        If Left$(Norm(apT), 5) = "total" Or Left$(Norm(nmT), 5) = "total" Then GoTo nxt
        If apT = "" And nmT = "" Then GoTo nxt
        ' randul trebuie sa aiba cel putin o suma
        hasV = False
        For k = 7 To 11
            If GiF(r, k) <> "" Then hasV = True
        Next k
        If Not hasV Then GoTo nxt
        n = n + 1
        ihRow(n) = r
        e = ""
        ' apartamentul
        If GiMapC(3) > 0 Then blT = GiTxt(r, GiMapC(3)) Else blT = Ctl("cboIhBl").Text
        If GiMapC(4) > 0 Then scT = GiTxt(r, GiMapC(4)) Else scT = Ctl("cboIhSc").Text
        ihK(n) = AptMatch(ihPv, ihRws, ihM, apT, blT, scT, nmT, note)
        mSel = ManGet(ihMan, r)
        If mSel > 0 And mSel <= ihM Then
            ihK(n) = mSel
        ElseIf mSel = -1 Then
            ihK(n) = 0
            e = "nu se importa (ales de tine)"
        ElseIf ihK(n) = 0 Then
            e = note
        End If
        ' sumele
        hT = False: hI = False: aT = 0
        ihI(n) = 0: ihR(n) = 0: ihP(n) = 0: ihZ(n) = 0
        st = GiNum(r, GiMapC(7), x)
        If st = 2 Then e = IhAdd(e, "suma totala nu este numar")
        If st = 1 Then hT = True: aT = x
        st = GiNum(r, GiMapC(8), x)
        If st = 2 Then e = IhAdd(e, "intretinerea nu este numar")
        If st = 1 Then hI = True: ihI(n) = x
        st = GiNum(r, GiMapC(9), x)
        If st = 1 Then ihR(n) = x
        If st = 2 Then e = IhAdd(e, "fondul de rulment nu este numar")
        st = GiNum(r, GiMapC(10), x)
        If st = 1 Then ihP(n) = x
        If st = 2 Then e = IhAdd(e, "fondul de reparatii nu este numar")
        st = GiNum(r, GiMapC(11), x)
        If st = 1 Then ihZ(n) = x
        If st = 2 Then e = IhAdd(e, "penalizarile nu sunt numar")
        If hT Then
            If hI Then
                If Abs(ihI(n) + ihR(n) + ihP(n) + ihZ(n) - aT) > 0.005 Then e = IhAdd(e, "suma totala difera de suma partilor")
            Else
                ihI(n) = aT - ihR(n) - ihP(n) - ihZ(n)
            End If
        End If
        ihI(n) = Round(ihI(n), 2): ihR(n) = Round(ihR(n), 2): ihP(n) = Round(ihP(n), 2): ihZ(n) = Round(ihZ(n), 2)
        If ihI(n) < -0.005 Or ihR(n) < -0.005 Or ihP(n) < -0.005 Or ihZ(n) < -0.005 Then e = IhAdd(e, "sume negative")
        If ihI(n) + ihR(n) + ihP(n) + ihZ(n) <= 0.005 Then e = IhAdd(e, "suma lipsa sau zero")
        ' data
        s = GiTxt(r, GiMapC(5))
        If s = "" Then
            If hasDef Then ihDt(n) = dDef Else e = IhAdd(e, "data lipsa")
        ElseIf Not GiParseDt(s, ihDt(n)) Then
            e = IhAdd(e, "data neinteleasa: " & s)
        End If
        If ihDt(n) > 0 Then
            If ihDt(n) > Date Then e = IhAdd(e, "data in viitor")
            If PerLockMsg(aid, ihDt(n)) <> "" Then e = IhAdd(e, "perioada blocata")
        End If
        ' modalitatea
        s = GiTxt(r, GiMapC(12))
        If s = "" Then ihMo(n) = moDef Else ihMo(n) = IhMoOf(s, moDef)
        If ihMo(n) = "" Then e = IhAdd(e, "modalitate necunoscuta: " & s)
        ihBank(n) = (ihMo(n) <> "" And Not IsCashTxt(ihMo(n)))
        ' numarul
        s = GiTxt(r, GiMapC(6))
        ihNo(n) = 0: ihSer(n) = "": ihSeg(n) = 0: ihNrc(n) = ""
        If ihBank(n) Then
            If s = "" Then
                e = IhAdd(e, "lipseste documentul bancii")
            Else
                ihNrc(n) = s
                If ihK(n) > 0 And ihDt(n) > 0 Then
                    For i = 2 To nCh
                        If VS(cv, i, 2) = CStr(aid) And VS(cv, i, 3) = "BANCA" And VS(cv, i, 18) = s And VS(cv, i, 7) = AptKey(ihPv, ihRws(ihK(n) - 1)) Then
                            If Abs(VD(cv, i, 9) - (ihI(n) + ihR(n) + ihP(n) + ihZ(n))) < 0.005 Then e = IhAdd(e, "incasarea exista deja")
                        End If
                    Next i
                End If
            End If
        ElseIf ihMo(n) <> "" Then
            If ihDt(n) > 0 Then
                If ChReset(aid) Then ihSeg(n) = Year(ihDt(n)) Else ihSeg(n) = 0
            End If
            If s <> "" Then
                If Not IhParseNr(s, ihSer(n), ihNo(n)) Then
                    e = IhAdd(e, "numar de chitanta neinteles: " & s)
                Else
                    If ihSer(n) = "" Then ihSer(n) = ChSerie(aid)
                    ihNrc(n) = ihSer(n) & " " & CStr(ihNo(n)) & IIf(ihSeg(n) > 0, "/" & CStr(ihSeg(n)), "")
                    ky = ihSer(n) & "#" & ihSeg(n) & "#" & ihNo(n)
                    If InStr(seen, "|" & ky & "|") > 0 Then e = IhAdd(e, "numar repetat in fisier")
                    seen = seen & ky & "|"
                    For i = 2 To nCh
                        If VS(cv, i, 2) = CStr(aid) And VS(cv, i, 3) = "CH" Then
                            If ChRowSer(cv, i) = ihSer(n) And ChRowSeg(cv, i) = ihSeg(n) And CLng(VD(cv, i, 4)) = ihNo(n) Then
                                e = IhAdd(e, "chitanta " & ihNrc(n) & " exista deja")
                                Exit For
                            End If
                        End If
                    Next i
                End If
            End If
        End If
        ' platitor si observatii
        If ihK(n) > 0 Then
            ihPl(n) = nmT
            If ihPl(n) = "" Then ihPl(n) = Trim$(VS(ihPv, ihRws(ihK(n) - 1), 6) & " " & VS(ihPv, ihRws(ihK(n) - 1), 7))
        End If
        ihObs(n) = GiTxt(r, GiMapC(13))
        ihSt(n) = e
        ihOk(n) = (e = "")
nxt:
    Next r
    ihN = n
    If n = 0 Then
        GiMsg "Nu am gasit randuri cu chitante sub titluri (apartament sau nume si o suma). Verifica randul cu titluri si coloanele.", False
        Exit Function
    End If
    IhAnalyze = True
End Function

Private Function IhAdd(ByVal e As String, ByVal t As String) As String
    If e = "" Then IhAdd = t Else IhAdd = e & "; " & t
End Function

Private Function IhAptTxt(ByVal k As Long) As String
    IhAptTxt = AptLbl(ihPv, ihRws(k - 1))
End Function

Public Sub Do_btnIhPrev_Click()
    Dim aid As Long, i As Long, a() As Variant, nOk As Long, nBad As Long, sm As Double
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    GiUse "Ih", IH_NF, aid
    If Not GiHas() Then
        GiMsg "Alege mai intai fisierul.", False
        Exit Sub
    End If
    If Not IhAnalyze(aid) Then Exit Sub
    GiSaveMap
    ReDim a(0 To ihN - 1, 0 To 10)
    For i = 1 To ihN
        a(i - 1, 0) = ihRow(i)
        If ihK(i) > 0 Then a(i - 1, 1) = IhAptTxt(ihK(i)) Else a(i - 1, 1) = "NEGASIT: " & GiTxt(ihRow(i), GiMapC(1)) & " " & GiTxt(ihRow(i), GiMapC(2))
        If ihDt(i) > 0 Then a(i - 1, 2) = Format$(ihDt(i), "dd.mm.yyyy") Else a(i - 1, 2) = ""
        If ihNrc(i) <> "" Then
            a(i - 1, 3) = ihNrc(i)
        ElseIf ihMo(i) <> "" And Not ihBank(i) Then
            a(i - 1, 3) = "(urmatorul " & ChSerie(aid) & ")"
        Else
            a(i - 1, 3) = ""
        End If
        a(i - 1, 4) = Format$(ihI(i) + ihR(i) + ihP(i) + ihZ(i), "0.00")
        a(i - 1, 5) = Format$(ihI(i), "0.00")
        a(i - 1, 6) = Format$(ihR(i), "0.00")
        a(i - 1, 7) = Format$(ihP(i), "0.00")
        a(i - 1, 8) = Format$(ihZ(i), "0.00")
        a(i - 1, 9) = IIf(ihBank(i), "banca", IIf(ihMo(i) = "", "?", "numerar"))
        If ihOk(i) Then
            a(i - 1, 10) = IIf(ManGet(ihMan, ihRow(i)) > 0, "se importa (apartament ales de tine)", "se importa")
            nOk = nOk + 1
            sm = sm + ihI(i) + ihR(i) + ihP(i) + ihZ(i)
        Else
            a(i - 1, 10) = ihSt(i)
            nBad = nBad + 1
        End If
    Next i
    Ctl("lstIh").Clear
    Ctl("lstIh").List = a
    Ctl("lblIhSum").Caption = CStr(ihN) & " randuri: " & CStr(nOk) & " chitante de importat (" & Format$(sm, "#,##0.00") & " lei)" & _
        IIf(nBad > 0, ", " & CStr(nBad) & " cu probleme (nu se importa; vezi coloana Stare)", "") & "."
    Ctl("lblIhSum").ForeColor = IIf(nBad > 0, RGB(160, 0, 0), RGB(0, 120, 0))
    Ctl("cboIhAs").Clear
    Ctl("lblIhNote").Caption = "Apartament negasit sau gresit: selecteaza randul, alege apartamentul dedesubt si apasa Atribuie. Chitantele fara numar primesc numarul urmator din seria " & ChSerie(aid) & " (Setari contabile). Intretinerea acopera intai cea mai veche luna datorata; " & _
        "ce ramane devine avans. Chitantele importate nu se tiparesc (le poti tipari din lista chitantelor apartamentului)."
    Ctl("btnIhGo").Enabled = (nOk > 0)
    GiStep True
End Sub

' randul selectat in previzualizare: lista apartamentelor pentru atribuire
Public Sub Do_lstIh_Click()
    Dim i As Long
    i = Ctl("lstIh").ListIndex + 1
    If i < 1 Or i > ihN Then Exit Sub
    AptCboFill Ctl("cboIhAs"), ihPv, ihRws, ihM, ihK(i)
End Sub

Public Sub Do_btnIhAs_Click()
    Dim i As Long, k As Long, r As Long
    i = Ctl("lstIh").ListIndex + 1
    If i < 1 Or i > ihN Then
        Ctl("lblIhNote").Caption = "Selecteaza mai intai un rand din lista."
        Exit Sub
    End If
    r = ihRow(i)
    k = Ctl("cboIhAs").ListIndex
    ManSet ihMan, r, IIf(k <= 0, -1, k)
    Do_btnIhPrev_Click
    If i <= ihN Then
        Ctl("lstIh").ListIndex = i - 1
        Ctl("lstIh").TopIndex = IIf(i > 5, i - 5, 0)
        If Not ihOk(i) Then
            Ctl("lblIhNote").Caption = "Randul " & CStr(r) & " din fisier: " & ihSt(i)
        ElseIf k > 0 Then
            Ctl("lblIhNote").Caption = "Randul " & CStr(r) & " din fisier: se importa la " & IhAptTxt(k) & "."
        End If
    End If
End Sub

' ------------------------------------------------------------
'  Import
' ------------------------------------------------------------

Public Sub Do_btnIhGo_Click()
    Dim aid As Long, i As Long, j As Long, ord() As Long, n As Long, t As Long, key As String, nr As Long, nrc As String
    Dim ser As String, seg As Long, det As String, av As Double, sm As Double, nAv As Long, nBad As Long, bad As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    GiUse "Ih", IH_NF, aid
    If Not GiHas() Then Exit Sub
    If Not IhAnalyze(aid) Then
        Do_btnIhBack_Click
        Exit Sub
    End If
    ReDim ord(1 To ihN)
    For i = 1 To ihN
        If ihOk(i) Then
            n = n + 1
            ord(n) = i
            sm = sm + ihI(i) + ihR(i) + ihP(i) + ihZ(i)
        Else
            nBad = nBad + 1
        End If
    Next i
    If n = 0 Then
        Ctl("lblIhSum").Caption = "Nu este nicio chitanta de importat."
        Exit Sub
    End If
    If MsgRo("Import " & CStr(n) & " chitante / incasari (" & Format$(sm, "#,##0.00") & " lei) in " & CellS(WsA(), AsRowOf(aid), 2) & "?" & _
              IIf(nBad > 0, vbCrLf & CStr(nBad) & " randuri cu probleme nu se importa.", ""), vbQuestion + vbYesNo, "Import chitante") <> vbYes Then Exit Sub
    ' in ordinea datei (la acelasi apartament, plata mai veche acopera intai lunile vechi)
    For i = 2 To n
        t = ord(i)
        j = i - 1
        Do While j >= 1
            If ihDt(ord(j)) < ihDt(t) Or (ihDt(ord(j)) = ihDt(t) And ihRow(ord(j)) < ihRow(t)) Then Exit Do
            ord(j + 1) = ord(j)
            j = j - 1
        Loop
        ord(j + 1) = t
    Next i
    FastOn
    On Error GoTo eh
    ChColsEnsure
    For j = 1 To n
        i = ord(j)
        key = AptKey(ihPv, ihRws(ihK(i) - 1))
        If ihBank(i) Then
            nr = 0: nrc = ihNrc(i): ser = "": seg = 0
        ElseIf ihNo(i) = 0 Then
            nr = ChNext(aid, Year(ihDt(i)), ser, seg, nrc)
        Else
            nr = ihNo(i): nrc = ihNrc(i): ser = ihSer(i): seg = ihSeg(i)
        End If
        det = ChDetailFor(aid, key, ihI(i), ihR(i), ihP(i), ihZ(i), av)
        If av > 0.005 Then nAv = nAv + 1
        ChSave aid, key, ihPl(i), ihDt(i), ihMo(i), nr, nrc, ser, seg, ihI(i), ihR(i), ihP(i), ihZ(i), det, ihObs(i)
    Next j
    FastOff
    GoTo fin
eh:
    bad = Err.Description
    FastReset
fin:
    Ctl("frIh").Visible = False
    PageVis ncIn, True
    RefreshIn
    AutoReg
    GiRepaint
    If bad <> "" Then
        InMsg "Importul s-a oprit dupa " & CStr(j - 1) & " chitante (eroare: " & bad & "). Cele importate sunt in registre; verifica lista inainte sa reiei importul.", False
    Else
        InMsg "Import: " & CStr(n) & " chitante / incasari (" & Format$(sm, "#,##0.00") & " lei) trecute in registre" & _
              IIf(nAv > 0, "; " & CStr(nAv) & " au avans cote intretinere", "") & IIf(nBad > 0, "; " & CStr(nBad) & " randuri cu probleme nu s-au importat", "") & ".", True
    End If
End Sub
