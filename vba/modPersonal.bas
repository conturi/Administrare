Attribute VB_Name = "modPersonal"
Option Explicit
Option Private Module

' ============================================================
'  Personal: angajati, pontaj, salarii, contracte, adeverinte
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

' ============================================================
'  Faza 7: Personal - angajati, functii, pontaj, stat de plata,
'  contracte individuale de munca, adeverinte
' ============================================================

Public Sub EnsurePers()
    EnsureSheet SH_AN, Array("Id", "Id asoc.", "Nume", "Prenume", "CNP", "Domiciliu", "Act identitate", "Telefon", "IBAN", "Functia", "Data angajarii", "Salar baza brut (lei)", "Norma (ore/zi)", "Pers. in intretinere", "Functie de baza", "Stare", "Data incetarii", "Observatii"), Array(7, 9, 20, 20, 16, 34, 34, 15, 28, 28, 13, 14, 10, 10, 10, 10, 13, 30)
    EnsureSheet SH_FU, Array("Id asoc.", "Functia", "Cod COR", "Subordonat fata de", "Scopul postului", "Atributii (separate prin |)", "Cerinte", "Conditii de munca"), Array(9, 30, 10, 34, 50, 80, 50, 40)
    EnsureSheet SH_PO, Array("Id asoc.", "Luna", "Id angajat", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "28", "29", "30", "31"), Array(9, 10, 10, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4, 4)
    EnsureSheet SH_SB, Array("Data", "Denumire"), Array(14, 40)
    EnsureSheet SH_SP, Array("Id asoc.", "Luna", "Id angajat", "Angajat", "Functia", "Salar baza", "Zile norma", "Zile platite", "Brut", "Scutire", "Baza CAS/CASS", "CAS", "CASS", "Deducere personala", "Baza impozit", "Impozit", "Net", "CAM", "Cost total", "Pers. intretinere"), Array(9, 10, 10, 26, 24, 12, 10, 10, 11, 10, 12, 10, 10, 12, 12, 10, 11, 10, 12, 10)
    EnsureSheet SH_CO, Array("Id", "Id asoc.", "Id angajat", "Tip", "Nr.", "An", "Data", "Durata", "Data inceperii", "Data sfarsitului", "Functia", "Salar baza brut (lei)", "Norma (ore/zi)", "Perioada de proba (zile)", "REGES transmis la", "Stare", "Data incetarii", "Motiv incetare", "Locul muncii", "Zile CO / an", "Zi plata salariu", "Hotarare AG nr.", "Hotarare AG data"), Array(7, 9, 10, 8, 6, 6, 12, 14, 13, 13, 28, 14, 10, 12, 14, 10, 13, 30, 34, 10, 10, 14, 14)
    EnsureSheet SH_AD, Array("Id", "Id asoc.", "Nr.", "An", "Data", "Id angajat", "Tip", "Scop", "Luni", "Anulata"), Array(7, 9, 6, 6, 12, 10, 26, 40, 8, 9)
End Sub

Public Function RoundH(ByVal x As Double) As Double
    RoundH = Int(x + 0.5)
End Function

Public Function FmtDt(ByVal d As Date) As String
    FmtDt = Format$(d, "dd.mm.yyyy")
End Function

Public Sub PMsg(ByVal k As String, ByVal t As String, ByVal ok As Boolean)
    Dim c As Object
    Set c = Ctl("lbl" & k & "Msg")
    If ok Then
        c.ForeColor = RGB(0, 120, 0)
    Else
        c.ForeColor = RGB(160, 0, 0)
    End If
    c.Caption = t
End Sub

Public Function PFld(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                      ByVal l As Single, ByVal t As Single, ByVal w As Single) As Object
    MkLbl host, "lb" & nm, cap, l, t, w, 12
    Set PFld = MkTxt(host, nm, l, t + 12, w, 18)
End Function

Public Function PMemo(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    MkLbl host, "lb" & nm, cap, l, t, w, 12
    Set c = MkTxt(host, nm, l, t + 12, w, h)
    c.MultiLine = True
    c.EnterKeyBehavior = True
    c.WordWrap = True
    c.ScrollBars = 2
    Set PMemo = c
End Function

Public Function PList(ByVal host As Object, ByVal nm As String, ByVal l As Single, ByVal t As Single, _
                       ByVal w As Single, ByVal h As Single, ByVal nc As Long, ByVal cw As String) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.ListBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    c.ColumnCount = nc
    c.ColumnWidths = cw
    reg.Add c, nm
    Set PList = c
End Function

Public Function PNote(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = MkLbl(host, nm, cap, l, t, w, h)
    c.Font.Size = 8
    c.ForeColor = RGB(89, 89, 89)
    c.WordWrap = True
    Set PNote = c
End Function

Public Function PTitle(ByVal host As Object, ByVal nm As String, ByVal cap As String) As Object
    Dim c As Object
    Set c = MkLbl(host, nm, cap, 10, 6, 810, 16)
    c.Font.Bold = True
    c.Font.Size = 11
    Set PTitle = c
End Function

' ---------------- navigare ----------------

Public Sub PsHideAll()
    Dim k As Variant
    On Error Resume Next
    For Each k In Array("frPe", "frPf", "frPo", "frPs", "frPc", "frPa")
        Ctl(CStr(k)).Visible = False
    Next k
    On Error GoTo 0
End Sub

Public Sub PsRefresh()
    Dim i As Long, c As Object
    On Error Resume Next
    For i = 1 To 6
        Set c = Ctl("btnPs" & CStr(i))
        c.Visible = (Ctl("mpMain").Value = 5)
        If i = psSub Then
            c.BackColor = RGB(31, 78, 121)
            c.ForeColor = RGB(255, 255, 255)
        Else
            c.BackColor = RGB(221, 235, 247)
            c.ForeColor = RGB(0, 0, 0)
        End If
    Next i
    Set c = Ctl("btnTab5")
    If Ctl("mpMain").Value = 5 Then
        c.BackColor = RGB(31, 78, 121)
        c.ForeColor = RGB(255, 255, 255)
    Else
        c.BackColor = RGB(217, 217, 217)
        c.ForeColor = RGB(64, 64, 64)
    End If
    On Error GoTo 0
End Sub

' ---------------- date comune ----------------

Public Function PAsNm(ByVal aid As Long) As String
    PAsNm = CellS(WsA(), AsRowOf(aid), 2)
End Function

Public Function PAsAdr(ByVal aid As Long) As String
    Dim ar As Long, s As String
    ar = AsRowOf(aid)
    s = CellS(WsA(), ar, 4)
    If CellS(WsA(), ar, 5) <> "" Then
        If s <> "" Then s = s & ", "
        s = s & CellS(WsA(), ar, 5)
    End If
    If CellS(WsA(), ar, 6) <> "" Then
        If s <> "" Then s = s & ", "
        s = s & "jud. " & CellS(WsA(), ar, 6)
    End If
    PAsAdr = s
End Function

Public Function PEmpNm(ByVal r As Long) As String
    Dim ws As Worksheet
    Set ws = DbWb.Worksheets(SH_AN)
    PEmpNm = Trim$(CellS(ws, r, 3) & " " & CellS(ws, r, 4))
End Function

Public Function PEmpRow(ByVal eid As Long) As Long
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_AN)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(eid) Then
            PEmpRow = r
            Exit Function
        End If
    Next r
End Function

Public Function PTitlu(ByVal cnp As String) As String
    Dim c As String
    c = Left$(Trim$(cnp), 1)
    Select Case c
        Case "1", "3", "5", "7"
            PTitlu = "domnul"
        Case "2", "4", "6", "8"
            PTitlu = "doamna"
        Case Else
            PTitlu = "domnul / doamna"
    End Select
End Function

Public Function PParseNum(ByVal s As String, ByRef x As Double) As Boolean
    If Not IsNum(s) Then Exit Function
    x = ToD(s)
    PParseNum = True
End Function

' ---------------- sarbatori legale ----------------

Public Function EasterOrt(ByVal y As Long) As Date
    Dim a As Long, b As Long, c As Long, d As Long, e As Long, s As Long, m As Long, dz As Long
    a = y Mod 4
    b = y Mod 7
    c = y Mod 19
    d = (19 * c + 15) Mod 30
    e = (2 * a + 4 * b - d + 34) Mod 7
    s = d + e + 114
    m = s \ 31
    dz = (s Mod 31) + 1
    EasterOrt = DateSerial(y, m, dz) + 13
End Function

Public Sub SarbAdd(ByVal ws As Worksheet, ByVal d As Date, ByVal nm As String)
    Dim r As Long
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = d
    ws.Cells(r, 1).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 2).Value = nm
End Sub

Public Sub EnsureSarb(ByVal y As Long)
    Dim ws As Worksheet, n As Long, r As Long, d As Date, e As Date
    Set ws = DbWb.Worksheets(SH_SB)
    n = LastRow(ws)
    For r = 2 To n
        If CellDt(ws, r, 1, d) Then
            If Year(d) = y Then Exit Sub
        End If
    Next r
    e = EasterOrt(y)
    SarbAdd ws, DateSerial(y, 1, 1), "Anul Nou"
    SarbAdd ws, DateSerial(y, 1, 2), "A doua zi de Anul Nou"
    SarbAdd ws, DateSerial(y, 1, 6), "Boboteaza"
    SarbAdd ws, DateSerial(y, 1, 7), "Sf. Ioan Botezatorul"
    SarbAdd ws, DateSerial(y, 1, 24), "Ziua Unirii Principatelor Romane"
    SarbAdd ws, e - 2, "Vinerea Mare"
    SarbAdd ws, e, "Pastele ortodox"
    SarbAdd ws, e + 1, "A doua zi de Paste"
    SarbAdd ws, DateSerial(y, 5, 1), "Ziua Muncii"
    SarbAdd ws, e + 49, "Rusaliile"
    SarbAdd ws, e + 50, "A doua zi de Rusalii"
    If e + 50 <> DateSerial(y, 6, 1) Then SarbAdd ws, DateSerial(y, 6, 1), "Ziua Copilului"
    SarbAdd ws, DateSerial(y, 8, 15), "Adormirea Maicii Domnului"
    SarbAdd ws, DateSerial(y, 11, 30), "Sf. Andrei"
    SarbAdd ws, DateSerial(y, 12, 1), "Ziua Nationala a Romaniei"
    SarbAdd ws, DateSerial(y, 12, 25), "Craciunul"
    SarbAdd ws, DateSerial(y, 12, 26), "A doua zi de Craciun"
End Sub

Public Function HolSet(ByVal y As Long) As Collection
    Dim c As Collection, ws As Worksheet, n As Long, r As Long, d As Date
    EnsureSarb y
    EnsureSarb y + 1
    Set c = New Collection
    Set ws = DbWb.Worksheets(SH_SB)
    n = LastRow(ws)
    On Error Resume Next
    For r = 2 To n
        If CellDt(ws, r, 1, d) Then c.Add 1, Format$(d, "yyyymmdd")
    Next r
    On Error GoTo 0
    Set HolSet = c
End Function

Public Function IsHolD(ByVal c As Collection, ByVal d As Date) As Boolean
    Dim x As Long
    On Error Resume Next
    x = c(Format$(d, "yyyymmdd"))
    On Error GoTo 0
    IsHolD = (x = 1)
End Function

Public Function IsWorkD(ByVal c As Collection, ByVal d As Date) As Boolean
    If Weekday(d, vbMonday) >= 6 Then Exit Function
    If IsHolD(c, d) Then Exit Function
    IsWorkD = True
End Function

Public Function WorkDaysIn(ByVal d1 As Date) As Long
    Dim c As Collection, k As Long, n As Long, dd As Date
    Set c = HolSet(Year(d1))
    n = Day(DateSerial(Year(d1), Month(d1) + 1, 0))
    For k = 1 To n
        dd = DateSerial(Year(d1), Month(d1), k)
        If IsWorkD(c, dd) Then WorkDaysIn = WorkDaysIn + 1
    Next k
End Function

' ---------------- modele de functii ----------------

Public Function DefFn(ByVal i As Long, ByVal f As Long) As String
    Dim s As String
    Select Case i
        Case 1
            Select Case f
                Case 1: s = "Administrator de condominiu"
                Case 2: s = "515303"
                Case 3: s = "Presedintele asociatiei de proprietari si comitetul executiv"
                Case 4: s = "Asigura administrarea curenta a condominiului, executarea hotararilor adunarii generale si ale comitetului executiv si gestiunea corecta a evidentelor asociatiei."
                Case 5
                    s = "Asigura executarea hotararilor adunarii generale si ale comitetului executiv|Intocmeste lunar lista de plata si repartizeaza cheltuielile pe proprietari|Tine evidenta incasarilor si platilor si pregateste registrele asociatiei|Urmareste incasarea cotelor de intretinere si transmite notificarile de restanta|Relationeaza cu furnizorii de utilitati si cu prestatorii de servicii, verifica facturile|Pregateste documentele pentru adunarile generale si raportul anual de activitate|Pastreaza arhiva asociatiei si respecta regulile privind protectia datelor personale"
                Case 6: s = "Studii medii sau superioare; cunostinte de contabilitate primara si de legislatia asociatiilor de proprietari; abilitati de comunicare; operare PC."
                Case 7: s = "Program de birou, deplasari in teren la blocurile asociatiei."
            End Select
        Case 2
            Select Case f
                Case 1: s = "Contabil"
                Case 2: s = ""
                Case 3: s = "Presedintele asociatiei de proprietari"
                Case 4: s = "Tine contabilitatea asociatiei si asigura corectitudinea si legalitatea evidentelor financiar-contabile."
                Case 5
                    s = "Tine evidenta contabila in conformitate cu legislatia in vigoare|Inregistreaza documentele justificative (facturi, chitante, extrase de cont)|Intocmeste situatiile financiare si balanta de verificare|Calculeaza salariile si obligatiile catre bugetul de stat, intocmeste si depune declaratiile aferente|Pastreaza si arhiveaza documentele contabile|Colaboreaza cu administratorul si cu cenzorul asociatiei"
                Case 6: s = "Studii economice medii sau superioare; experienta in contabilitate; cunoasterea legislatiei fiscale."
                Case 7: s = "Program de birou."
            End Select
        Case 3
            Select Case f
                Case 1: s = "Casier"
                Case 2: s = ""
                Case 3: s = "Administratorul si presedintele asociatiei de proprietari"
                Case 4: s = "Incaseaza si plateste in numerar, tine registrul de casa si raspunde de numerarul asociatiei."
                Case 5
                    s = "Incaseaza cotele de intretinere si elibereaza chitante|Efectueaza plati in numerar pe baza de dispozitii de plata|Tine registrul de casa si il reconciliaza cu documentele justificative|Depune si ridica numerarul de la banca, in limitele legale|Raspunde de gestionarea numerarului incredintat"
                Case 6: s = "Studii medii; probitate; atentie la detalii."
                Case 7: s = "Program de lucru la sediu, gestionare de valori."
            End Select
        Case 4
            Select Case f
                Case 1: s = "Ingrijitor cladiri"
                Case 2: s = "515301"
                Case 3: s = "Administratorul si presedintele asociatiei de proprietari"
                Case 4: s = "Mentine curatenia si ordinea in spatiile comune ale blocului."
                Case 5
                    s = "Curata si dezinfecteaza scarile, holurile, lifturile si celelalte spatii comune, conform programului stabilit|Colecteaza gunoiul menajer din spatiile comune si respecta regulile de colectare selectiva|Sesizeaza administratorul asupra defectiunilor constatate|Respecta normele de securitate si sanatate in munca si foloseste echipamentul de protectie|Pastreaza materialele si utilajele de curatenie incredintate"
                Case 6: s = "Studii generale; fara cerinte de experienta; stare de sanatate corespunzatoare."
                Case 7: s = "Munca fizica; program stabilit de administrator; contact cu substante de curatare."
            End Select
        Case 5
            Select Case f
                Case 1: s = "Muncitor intretinere (instalator / electrician)"
                Case 2: s = ""
                Case 3: s = "Administratorul asociatiei de proprietari"
                Case 4: s = "Executa lucrari curente de intretinere si reparatii la instalatiile si partile comune ale blocului."
                Case 5
                    s = "Executa reparatii curente la instalatiile sanitare, termice si electrice din spatiile comune|Verifica periodic starea instalatiilor si a echipamentelor comune|Intervine la sesizari si avarii, in limita competentelor si a autorizarilor detinute|Respecta normele de securitate si sanatate in munca si de PSI|Raporteaza administratorului lucrarile efectuate si materialele folosite"
                Case 6: s = "Calificare in domeniu, atestate/autorizari necesare lucrarilor executate; experienta."
                Case 7: s = "Munca fizica, lucru la inaltime si in spatii tehnice, risc de accidentare."
            End Select
        Case 6
            Select Case f
                Case 1: s = "Paznic / portar"
                Case 2: s = ""
                Case 3: s = "Administratorul si presedintele asociatiei de proprietari"
                Case 4: s = "Asigura paza si controlul accesului in imobil."
                Case 5
                    s = "Supravegheaza accesul persoanelor si al vehiculelor in imobil|Tine evidenta vizitatorilor, coletelor si evenimentelor deosebite|Anunta de urgenta administratorul si serviciile de urgenta in caz de incident|Verifica inchiderea usilor si a accesului in spatiile comune la sfarsitul programului|Respecta regulamentul de ordine interioara"
                Case 6: s = "Studii medii; atestat de paznic unde este cazul; stare de sanatate corespunzatoare."
                Case 7: s = "Program in ture sau de noapte, conform contractului."
            End Select
    End Select
    DefFn = s
End Function

Public Function FnRow(ByVal aid As Long, ByVal nm As String) As Long
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_FU)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(nm) Then
                FnRow = r
                Exit Function
            End If
        End If
    Next r
End Function

Public Sub EnsureFn(ByVal aid As Long)
    Dim ws As Worksheet, n As Long, r As Long, i As Long, f As Long
    If aid = 0 Then Exit Sub
    Set ws = DbWb.Worksheets(SH_FU)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then Exit Sub
    Next r
    For i = 1 To 6
        r = LastRow(ws) + 1
        ws.Cells(r, 1).Value = aid
        For f = 1 To 7
            ws.Cells(r, f + 1).Value = DefFn(i, f)
        Next f
    Next i
End Sub

' ---------------- angajati ----------------

Public Sub PeFnLoad(ByVal aid As Long, ByVal keep As String)
    Dim ws As Worksheet, n As Long, r As Long, old As Boolean
    old = busy
    busy = True
    Ctl("cboPeFn").Clear
    EnsureFn aid
    Set ws = DbWb.Worksheets(SH_FU)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then Ctl("cboPeFn").AddItem CellS(ws, r, 2)
    Next r
    SelCombo "cboPeFn", keep, True
    busy = old
End Sub

Public Sub PeClear()
    Dim old As Boolean
    old = busy
    busy = True
    curPe = 0
    SetT "txtPeNume", ""
    SetT "txtPePren", ""
    SetT "txtPeCnp", ""
    SetT "txtPeTel", ""
    SetT "txtPeAdr", ""
    SetT "txtPeAct", ""
    SetT "txtPeIban", ""
    SetT "txtPeDa", ""
    SetT "txtPeSal", ""
    SetT "txtPeDi", ""
    SetT "txtPeObs", ""
    Ctl("chkPeFb").Value = True
    Ctl("cboPeNorma").ListIndex = 0
    Ctl("cboPePi").ListIndex = 0
    Ctl("cboPeSt").ListIndex = 0
    If Ctl("cboPeFn").ListCount > 0 Then Ctl("cboPeFn").ListIndex = 0
    busy = old
End Sub

Public Sub RefreshPe()
    Dim aid As Long, ws As Worksheet, n As Long, r As Long, k As Long, d As Date, ds As String
    Dim old As Boolean
    aid = SelAsId()
    old = busy
    busy = True
    Ctl("lstPe").Clear
    peN = 0
    ReDim peRw(0 To 0)
    If aid = 0 Then
        Ctl("lblPeTitle").Caption = "Angajati - selecteaza mai intai asociatia (bara de sus)"
        busy = old
        Exit Sub
    End If
    Ctl("lblPeTitle").Caption = "Angajati - " & PAsNm(aid)
    PeFnLoad aid, ""
    Set ws = DbWb.Worksheets(SH_AN)
    n = LastRow(ws)
    ReDim peRw(0 To IIf(n > 1, n, 1))
    For r = 2 To n
        If CellS(ws, r, 2) = CStr(aid) Then
            Ctl("lstPe").AddItem PEmpNm(r)
            k = Ctl("lstPe").ListCount - 1
            Ctl("lstPe").List(k, 1) = CellS(ws, r, 10)
            ds = ""
            If CellDt(ws, r, 11, d) Then ds = FmtDt(d)
            Ctl("lstPe").List(k, 2) = ds
            Ctl("lstPe").List(k, 3) = Format$(CellD(ws, r, 12), "0.00")
            Ctl("lstPe").List(k, 4) = CellS(ws, r, 16)
            peRw(k) = r
            peN = peN + 1
        End If
    Next r
    busy = old
    PeClear
    PMsg "Pe", "", True
End Sub

Public Sub Do_lstPe_Click()
    Dim i As Long, r As Long, ws As Worksheet, d As Date, old As Boolean, pi As String
    If busy Then Exit Sub
    i = Ctl("lstPe").ListIndex
    If i < 0 Then Exit Sub
    r = peRw(i)
    Set ws = DbWb.Worksheets(SH_AN)
    old = busy
    busy = True
    curPe = r
    SetT "txtPeNume", CellS(ws, r, 3)
    SetT "txtPePren", CellS(ws, r, 4)
    SetT "txtPeCnp", CellS(ws, r, 5)
    SetT "txtPeAdr", CellS(ws, r, 6)
    SetT "txtPeAct", CellS(ws, r, 7)
    SetT "txtPeTel", CellS(ws, r, 8)
    SetT "txtPeIban", CellS(ws, r, 9)
    SelCombo "cboPeFn", CellS(ws, r, 10), True
    SetT "txtPeDa", ""
    If CellDt(ws, r, 11, d) Then SetT "txtPeDa", FmtDt(d)
    SetT "txtPeSal", Format$(CellD(ws, r, 12), "0.00")
    SelCombo "cboPeNorma", CStr(CLng(CellD(ws, r, 13))), True
    pi = CStr(CLng(CellD(ws, r, 14)))
    If CLng(CellD(ws, r, 14)) >= 4 Then pi = "4+"
    SelCombo "cboPePi", pi, False
    Ctl("chkPeFb").Value = (CellS(ws, r, 15) <> "0")
    SelCombo "cboPeSt", CellS(ws, r, 16), False
    SetT "txtPeDi", ""
    If CellDt(ws, r, 17, d) Then SetT "txtPeDi", FmtDt(d)
    SetT "txtPeObs", CellS(ws, r, 18)
    busy = old
    PMsg "Pe", "", True
End Sub

Public Function PeCheck(ByVal exceptRow As Long) As Boolean
    Dim d As Date, x As Double, aid As Long, sm As Double, nrm As Double, ws As Worksheet, n As Long, r As Long
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pe", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Function
    End If
    If Gt("txtPeNume") = "" Or Gt("txtPePren") = "" Then
        PMsg "Pe", "Completeaza numele si prenumele.", False
        Exit Function
    End If
    If Gt("txtPeCnp") <> "" Then
        If Not CnpOk(Gt("txtPeCnp")) Then
            If MsgBox("CNP-ul pare invalid (cifra de control). Il salvezi oricum?", vbYesNo + vbQuestion, "CNP") = vbNo Then Exit Function
        End If
    End If
    If Ctl("cboPeFn").Text = "" Then
        PMsg "Pe", "Alege functia (o definesti in sectiunea Functii).", False
        Exit Function
    End If
    If Not ParseDt(Gt("txtPeDa"), d) Then
        PMsg "Pe", "Data angajarii nu este valida (zz.ll.aaaa).", False
        Exit Function
    End If
    If Not PParseNum(Gt("txtPeSal"), x) Then
        PMsg "Pe", "Salariul de baza nu este valid.", False
        Exit Function
    End If
    If x <= 0 Then
        PMsg "Pe", "Salariul de baza trebuie sa fie mai mare ca zero.", False
        Exit Function
    End If
    nrm = Val(Ctl("cboPeNorma").Text)
    If nrm <= 0 Then nrm = 8
    sm = PsPrmOne(aid, Date, 5) * nrm / 8
    If x + 0.005 < sm Then
        If MsgBox("Salariul de baza (" & Format$(x, "0.00") & " lei) este sub salariul minim brut proportional cu norma (" & Format$(sm, "0.00") & " lei). Il salvezi oricum?", vbYesNo + vbExclamation, "Salariu minim") = vbNo Then Exit Function
    End If
    If Ctl("cboPeSt").Text = "Incetat" Then
        If Not ParseDt(Gt("txtPeDi"), d) Then
            PMsg "Pe", "Pentru un angajat incetat completeaza data incetarii.", False
            Exit Function
        End If
    End If
    PeCheck = True
End Function

Public Sub PeWrite(ByVal r As Long)
    Dim ws As Worksheet, d As Date, pi As Long
    Set ws = DbWb.Worksheets(SH_AN)
    If r = 0 Then
        r = LastRow(ws) + 1
        ws.Cells(r, 1).Value = NewId(ws)
        ws.Cells(r, 2).Value = SelAsId()
    End If
    ws.Cells(r, 3).Value = Gt("txtPeNume")
    ws.Cells(r, 4).Value = Gt("txtPePren")
    ws.Cells(r, 5).NumberFormat = "@"
    ws.Cells(r, 5).Value = Gt("txtPeCnp")
    ws.Cells(r, 6).Value = Gt("txtPeAdr")
    ws.Cells(r, 7).NumberFormat = "@"
    ws.Cells(r, 7).Value = Gt("txtPeAct")
    ws.Cells(r, 8).NumberFormat = "@"
    ws.Cells(r, 8).Value = Gt("txtPeTel")
    ws.Cells(r, 9).NumberFormat = "@"
    ws.Cells(r, 9).Value = Gt("txtPeIban")
    ws.Cells(r, 10).Value = Ctl("cboPeFn").Text
    ParseDt Gt("txtPeDa"), d
    ws.Cells(r, 11).Value = d
    ws.Cells(r, 11).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 12).Value = ToD(Gt("txtPeSal"))
    ws.Cells(r, 13).Value = Val(Ctl("cboPeNorma").Text)
    pi = Val(Ctl("cboPePi").Text)
    ws.Cells(r, 14).Value = pi
    If Ctl("chkPeFb").Value Then
        ws.Cells(r, 15).Value = 1
    Else
        ws.Cells(r, 15).Value = 0
    End If
    ws.Cells(r, 16).Value = Ctl("cboPeSt").Text
    ws.Cells(r, 17).ClearContents
    If Ctl("cboPeSt").Text = "Incetat" Then
        If ParseDt(Gt("txtPeDi"), d) Then
            ws.Cells(r, 17).Value = d
            ws.Cells(r, 17).NumberFormat = "dd.mm.yyyy"
        End If
    End If
    ws.Cells(r, 18).Value = Gt("txtPeObs")
End Sub

Public Sub Do_btnPeAdd_Click()
    If Not PeCheck(0) Then Exit Sub
    PeWrite 0
    RefreshPe
    PMsg "Pe", "Angajat adaugat.", True
End Sub

Public Sub Do_btnPeUpd_Click()
    If curPe = 0 Then
        PMsg "Pe", "Selecteaza mai intai un angajat din lista.", False
        Exit Sub
    End If
    If Not PeCheck(curPe) Then Exit Sub
    PeWrite curPe
    RefreshPe
    PMsg "Pe", "Angajat modificat.", True
End Sub

Public Function PeUsed(ByVal eid As String) As Boolean
    Dim v As Variant, n As Long, r As Long
    n = LoadBlk(DbWb.Worksheets(SH_CO), v, 3)
    For r = 2 To n
        If VS(v, r, 3) = eid Then PeUsed = True
    Next r
    n = LoadBlk(DbWb.Worksheets(SH_PO), v, 3)
    For r = 2 To n
        If VS(v, r, 3) = eid Then PeUsed = True
    Next r
    n = LoadBlk(DbWb.Worksheets(SH_SP), v, 3)
    For r = 2 To n
        If VS(v, r, 3) = eid Then PeUsed = True
    Next r
End Function

Public Sub Do_btnPeDel_Click()
    Dim eid As String
    If curPe = 0 Then
        PMsg "Pe", "Selecteaza mai intai un angajat din lista.", False
        Exit Sub
    End If
    eid = CellS(DbWb.Worksheets(SH_AN), curPe, 1)
    If PeUsed(eid) Then
        PMsg "Pe", "Angajatul are pontaj, stat sau contract inregistrat si nu poate fi sters. Marcheaza-l ca Incetat.", False
        Exit Sub
    End If
    If MsgBox("Stergi angajatul selectat?", vbYesNo + vbQuestion, "Stergere angajat") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_AN).Rows(curPe).Delete
    RefreshPe
    PMsg "Pe", "Angajat sters.", True
End Sub

' ---------------- functii / fisa postului ----------------

Public Sub PfLoad(ByVal r As Long)
    Dim ws As Worksheet, old As Boolean, s As String
    Set ws = DbWb.Worksheets(SH_FU)
    old = busy
    busy = True
    SetT "txtPfCor", CellS(ws, r, 3)
    SetT "txtPfSub", CellS(ws, r, 4)
    SetT "txtPfScop", CellS(ws, r, 5)
    s = Replace(CellS(ws, r, 6), "|", vbCrLf)
    SetT "txtPfAtr", s
    SetT "txtPfCer", CellS(ws, r, 7)
    SetT "txtPfCond", CellS(ws, r, 8)
    busy = old
End Sub

Public Sub PfClear()
    Dim old As Boolean
    old = busy
    busy = True
    SetT "txtPfCor", ""
    SetT "txtPfSub", ""
    SetT "txtPfScop", ""
    SetT "txtPfAtr", ""
    SetT "txtPfCer", ""
    SetT "txtPfCond", ""
    busy = old
End Sub

Public Sub RefreshPf()
    Dim aid As Long, ws As Worksheet, n As Long, r As Long, old As Boolean
    aid = SelAsId()
    old = busy
    busy = True
    Ctl("cboPfFn").Clear
    PfClear
    If aid = 0 Then
        Ctl("lblPfTitle").Caption = "Functii si fisa postului - selecteaza mai intai asociatia (bara de sus)"
        busy = old
        Exit Sub
    End If
    Ctl("lblPfTitle").Caption = "Functii si fisa postului - " & PAsNm(aid)
    EnsureFn aid
    Set ws = DbWb.Worksheets(SH_FU)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then Ctl("cboPfFn").AddItem CellS(ws, r, 2)
    Next r
    busy = old
    If Ctl("cboPfFn").ListCount > 0 Then
        busy = True
        Ctl("cboPfFn").ListIndex = 0
        busy = old
        r = FnRow(aid, Ctl("cboPfFn").Text)
        If r > 0 Then PfLoad r
    End If
    PMsg "Pf", "", True
End Sub

Public Sub Do_cboPfFn_Change()
    Dim r As Long
    If busy Then Exit Sub
    r = FnRow(SelAsId(), Ctl("cboPfFn").Text)
    If r > 0 Then PfLoad r
End Sub

Public Sub Do_btnPfSave_Click()
    Dim aid As Long, ws As Worksheet, r As Long, nm As String, s As String
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pf", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    nm = Trim$(Ctl("cboPfFn").Text)
    If nm = "" Then
        PMsg "Pf", "Scrie denumirea functiei.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FU)
    r = FnRow(aid, nm)
    If r = 0 Then
        r = LastRow(ws) + 1
        ws.Cells(r, 1).Value = aid
    End If
    ws.Cells(r, 2).Value = nm
    ws.Cells(r, 3).NumberFormat = "@"
    ws.Cells(r, 3).Value = Gt("txtPfCor")
    ws.Cells(r, 4).Value = Gt("txtPfSub")
    ws.Cells(r, 5).Value = Gt("txtPfScop")
    s = Ctl("txtPfAtr").Text
    s = Replace(s, vbCrLf, "|")
    s = Replace(s, vbLf, "|")
    s = Replace(s, vbCr, "|")
    Do While InStr(s, "||") > 0
        s = Replace(s, "||", "|")
    Loop
    If Left$(s, 1) = "|" Then s = Mid$(s, 2)
    If Right$(s, 1) = "|" Then s = Left$(s, Len(s) - 1)
    ws.Cells(r, 6).Value = s
    ws.Cells(r, 7).Value = Ctl("txtPfCer").Text
    ws.Cells(r, 8).Value = Gt("txtPfCond")
    RefreshPf
    SelCombo "cboPfFn", nm, False
    PMsg "Pf", "Functia a fost salvata.", True
End Sub

Public Sub Do_btnPfDel_Click()
    Dim aid As Long, r As Long, ws As Worksheet, an As Worksheet, n As Long, i As Long
    aid = SelAsId()
    r = FnRow(aid, Ctl("cboPfFn").Text)
    If r = 0 Then
        PMsg "Pf", "Alege o functie existenta.", False
        Exit Sub
    End If
    Set an = DbWb.Worksheets(SH_AN)
    n = LastRow(an)
    For i = 2 To n
        If CellS(an, i, 2) = CStr(aid) Then
            If Norm(CellS(an, i, 10)) = Norm(Ctl("cboPfFn").Text) Then
                PMsg "Pf", "Functia este folosita de un angajat si nu poate fi stearsa.", False
                Exit Sub
            End If
        End If
    Next i
    If MsgBox("Stergi functia selectata?", vbYesNo + vbQuestion, "Stergere functie") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_FU).Rows(r).Delete
    RefreshPf
    PMsg "Pf", "Functia a fost stearsa.", True
End Sub

Public Sub Do_btnPfDef_Click()
    Dim i As Long, nm As String, old As Boolean, f As Long
    nm = Norm(Ctl("cboPfFn").Text)
    For i = 1 To 6
        If Norm(DefFn(i, 1)) = nm Then
            old = busy
            busy = True
            SetT "txtPfCor", DefFn(i, 2)
            SetT "txtPfSub", DefFn(i, 3)
            SetT "txtPfScop", DefFn(i, 4)
            SetT "txtPfAtr", Replace(DefFn(i, 5), "|", vbCrLf)
            SetT "txtPfCer", DefFn(i, 6)
            SetT "txtPfCond", DefFn(i, 7)
            busy = old
            PMsg "Pf", "S-a reincarcat modelul implicit. Apasa Salveaza functia ca sa il pastrezi.", True
            Exit Sub
        End If
    Next i
    PMsg "Pf", "Pentru aceasta functie nu exista un model implicit.", False
End Sub

Public Sub Do_btnPfDoc_Click()
    Dim aid As Long, r As Long
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pf", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    r = FnRow(aid, Ctl("cboPfFn").Text)
    If r = 0 Then
        PMsg "Pf", "Salveaza mai intai functia.", False
        Exit Sub
    End If
    DocFisaPost aid, r, 0, "", ""
    PMsg "Pf", "Fisa postului (model) este in foaia TIPAR_FISAPOST.", True
End Sub

' ---------------- pontaj ----------------

Public Sub PFillLuni(ByVal nm As String)
    Dim old As Boolean, i As Long, b As Date, keep As String
    old = busy
    busy = True
    keep = Ctl(nm).Text
    Ctl(nm).Clear
    b = DateSerial(Year(Date), Month(Date), 1)
    For i = -24 To 3
        Ctl(nm).AddItem Format$(DateAdd("m", i, b), "mm.yyyy")
    Next i
    If keep = "" Then keep = Format$(b, "mm.yyyy")
    SelCombo nm, keep, True
    busy = old
End Sub

Public Function PLuna(ByVal nm As String, ByRef d As Date) As Boolean
    PLuna = ParseMon(Ctl(nm).Text, d)
End Function

Public Function EmpInMonth(ByVal r As Long, ByVal d1 As Date, ByVal d2 As Date) As Boolean
    Dim ws As Worksheet, h As Date, e As Date
    Set ws = DbWb.Worksheets(SH_AN)
    If Not CellDt(ws, r, 11, h) Then Exit Function
    If h > d2 Then Exit Function
    If CellS(ws, r, 16) = "Incetat" Then
        If CellDt(ws, r, 17, e) Then
            If e < d1 Then Exit Function
        End If
    End If
    EmpInMonth = True
End Function

Public Function PoRowOf(ByVal aid As Long, ByVal d As Date, ByVal eid As String) As Long
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, x As Date
    Set ws = DbWb.Worksheets(SH_PO)
    n = LoadBlk(ws, v, 3)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VS(v, r, 3) = eid Then
                If VDt(v, r, 2, x) Then
                    If Year(x) = Year(d) And Month(x) = Month(d) Then
                        PoRowOf = r
                        Exit Function
                    End If
                End If
            End If
        End If
    Next r
End Function

Public Function DayCode(ByVal dd As Date, ByVal hol As Collection, ByVal hire As Date, ByVal hasEnd As Boolean, ByVal endD As Date) As String
    If dd < hire Then
        DayCode = "-"
        Exit Function
    End If
    If hasEnd Then
        If dd > endD Then
            DayCode = "-"
            Exit Function
        End If
    End If
    If Weekday(dd, vbMonday) >= 6 Then
        DayCode = "L"
        Exit Function
    End If
    If IsHolD(hol, dd) Then
        DayCode = "S"
        Exit Function
    End If
    DayCode = "P"
End Function

Public Sub PoCnt(ByVal ws As Worksheet, ByVal r As Long, ByVal d1 As Date, ByVal hol As Collection, _
                  ByRef zp As Long, ByRef zn As Long, ByRef cP As Long, ByRef cCO As Long, _
                  ByRef cCM As Long, ByRef cN As Long, ByRef cF As Long)
    Dim v As Variant, k As Long, nd As Long, dd As Date, cd As String
    v = ws.Range(ws.Cells(r, 4), ws.Cells(r, 34)).Value
    nd = Day(DateSerial(Year(d1), Month(d1) + 1, 0))
    zp = 0
    zn = 0
    cP = 0
    cCO = 0
    cCM = 0
    cN = 0
    cF = 0
    For k = 1 To nd
        dd = DateSerial(Year(d1), Month(d1), k)
        cd = ""
        If Not IsError(v(1, k)) Then
            If Not IsEmpty(v(1, k)) Then cd = UCase$(Trim$(CStr(v(1, k))))
        End If
        Select Case cd
            Case "P": cP = cP + 1
            Case "CO": cCO = cCO + 1
            Case "CM": cCM = cCM + 1
            Case "N": cN = cN + 1
            Case "CFS": cF = cF + 1
        End Select
        If IsWorkD(hol, dd) Then
            zn = zn + 1
            If cd = "P" Or cd = "CO" Then zp = zp + 1
        End If
    Next k
End Sub

Public Sub RefreshPo()
    Dim aid As Long, d As Date, ws As Worksheet, we As Worksheet, v As Variant, n As Long, r As Long, k As Long
    Dim hol As Collection, zp As Long, zn As Long, cP As Long, cCO As Long, cCM As Long, cN As Long, cF As Long
    Dim x As Date, er As Long, old As Boolean
    aid = SelAsId()
    old = busy
    busy = True
    If Ctl("cboPoLuna").ListCount = 0 Then PFillLuni "cboPoLuna"
    Ctl("lstPo").Clear
    poN = 0
    curPo = 0
    ReDim poRw(0 To 0)
    Ctl("lblPoEmp").Caption = "-"
    If aid = 0 Then
        Ctl("lblPoTitle").Caption = "Pontaj - selecteaza mai intai asociatia (bara de sus)"
        busy = old
        Exit Sub
    End If
    Ctl("lblPoTitle").Caption = "Pontaj (foaie colectiva de prezenta) - " & PAsNm(aid)
    If Not PLuna("cboPoLuna", d) Then
        busy = old
        Exit Sub
    End If
    Set hol = HolSet(Year(d))
    Set ws = DbWb.Worksheets(SH_PO)
    n = LoadBlk(ws, v, 3)
    ReDim poRw(0 To IIf(n > 1, n, 1))
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    er = PEmpRow(CLng(VD(v, r, 3)))
                    If er > 0 Then
                        PoCnt ws, r, d, hol, zp, zn, cP, cCO, cCM, cN, cF
                        Ctl("lstPo").AddItem PEmpNm(er)
                        k = Ctl("lstPo").ListCount - 1
                        Ctl("lstPo").List(k, 1) = CStr(cP)
                        Ctl("lstPo").List(k, 2) = CStr(cCO)
                        Ctl("lstPo").List(k, 3) = CStr(cCM)
                        Ctl("lstPo").List(k, 4) = CStr(cN)
                        Ctl("lstPo").List(k, 5) = CStr(cF)
                        Ctl("lstPo").List(k, 6) = CStr(zp) & " / " & CStr(zn)
                        poRw(k) = r
                        poN = poN + 1
                    End If
                End If
            End If
        End If
    Next r
    busy = old
    PMsg "Po", "Zile lucratoare in luna: " & CStr(WorkDaysIn(d)) & ". " & CStr(poN) & " angajati in pontaj.", True
End Sub

Public Sub Do_cboPoLuna_Change()
    If busy Then Exit Sub
    RefreshPo
End Sub

Public Sub Do_lstPo_Click()
    Dim i As Long, r As Long, d As Date, er As Long, ws As Worksheet, old As Boolean
    If busy Then Exit Sub
    i = Ctl("lstPo").ListIndex
    If i < 0 Then Exit Sub
    r = poRw(i)
    curPo = r
    If Not PLuna("cboPoLuna", d) Then Exit Sub
    Set ws = DbWb.Worksheets(SH_PO)
    er = PEmpRow(CLng(CellD(ws, r, 3)))
    If er > 0 Then Ctl("lblPoEmp").Caption = PEmpNm(er)
    old = busy
    busy = True
    SetT "txtPoDe", "1"
    SetT "txtPoPana", CStr(Day(DateSerial(Year(d), Month(d) + 1, 0)))
    busy = old
End Sub

Public Sub Do_btnPoGen_Click()
    Dim aid As Long, d As Date, d2 As Date, we As Worksheet, wp As Worksheet, n As Long, r As Long, k As Long
    Dim hol As Collection, h As Date, e As Date, hasE As Boolean, nr As Long, nadd As Long, nex As Long
    Dim eid As String, nd As Long, dd As Date
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Po", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPoLuna", d) Then
        PMsg "Po", "Alege luna.", False
        Exit Sub
    End If
    d2 = DateSerial(Year(d), Month(d) + 1, 0)
    nd = Day(d2)
    Set hol = HolSet(Year(d))
    Set we = DbWb.Worksheets(SH_AN)
    Set wp = DbWb.Worksheets(SH_PO)
    n = LastRow(we)
    For r = 2 To n
        If CellS(we, r, 2) = CStr(aid) Then
            If EmpInMonth(r, d, d2) Then
                eid = CellS(we, r, 1)
                If PoRowOf(aid, d, eid) > 0 Then
                    nex = nex + 1
                Else
                    CellDt we, r, 11, h
                    hasE = False
                    If CellS(we, r, 16) = "Incetat" Then hasE = CellDt(we, r, 17, e)
                    nr = LastRow(wp) + 1
                    wp.Cells(nr, 1).Value = aid
                    wp.Cells(nr, 2).Value = DateSerial(Year(d), Month(d), 1)
                    wp.Cells(nr, 2).NumberFormat = "mm.yyyy"
                    wp.Cells(nr, 3).Value = CLng(eid)
                    For k = 1 To 31
                        If k <= nd Then
                            dd = DateSerial(Year(d), Month(d), k)
                            wp.Cells(nr, 3 + k).Value = DayCode(dd, hol, h, hasE, e)
                        End If
                    Next k
                    nadd = nadd + 1
                End If
            End If
        End If
    Next r
    RefreshPo
    If nadd + nex = 0 Then
        PMsg "Po", "Nu exista angajati activi in luna aleasa (adauga-i in sectiunea Angajati).", False
    Else
        PMsg "Po", "Pontaj generat pentru " & CStr(nadd) & " angajati (" & CStr(nex) & " existau deja). Zilele de weekend si sarbatorile legale sunt completate automat.", True
    End If
End Sub

Public Sub Do_btnPoAp_Click()
    Dim d As Date, ws As Worksheet, a As Long, b As Long, k As Long, nd As Long, dd As Date, cod As String, hol As Collection
    Dim nap As Long, cur As String, p As Long
    If curPo = 0 Then
        PMsg "Po", "Alege un angajat din lista.", False
        Exit Sub
    End If
    If Not PLuna("cboPoLuna", d) Then Exit Sub
    nd = Day(DateSerial(Year(d), Month(d) + 1, 0))
    If Not IsInt(Gt("txtPoDe")) Or Not IsInt(Gt("txtPoPana")) Then
        PMsg "Po", "Completeaza zilele (numere de la 1 la " & CStr(nd) & ").", False
        Exit Sub
    End If
    a = CLng(Gt("txtPoDe"))
    b = CLng(Gt("txtPoPana"))
    If a < 1 Or b > nd Or a > b Then
        PMsg "Po", "Interval de zile invalid (1 - " & CStr(nd) & ").", False
        Exit Sub
    End If
    cod = Ctl("cboPoCod").Text
    p = InStr(cod, " ")
    If p > 0 Then cod = Left$(cod, p - 1)
    Set hol = HolSet(Year(d))
    Set ws = DbWb.Worksheets(SH_PO)
    For k = a To b
        dd = DateSerial(Year(d), Month(d), k)
        If IsWorkD(hol, dd) Then
            cur = UCase$(Trim$(CellS(ws, curPo, 3 + k)))
            If cur <> "-" Then
                ws.Cells(curPo, 3 + k).Value = cod
                nap = nap + 1
            End If
        End If
    Next k
    RefreshPo
    PMsg "Po", "Codul " & cod & " a fost aplicat pe " & CStr(nap) & " zile lucratoare.", True
End Sub

Public Sub Do_btnPoTip_Click()
    Dim aid As Long, d As Date
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Po", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPoLuna", d) Then
        PMsg "Po", "Alege luna.", False
        Exit Sub
    End If
    If poN = 0 Then
        PMsg "Po", "Genereaza mai intai pontajul lunii.", False
        Exit Sub
    End If
    DocPontaj aid, d
    PMsg "Po", "Foaia de pontaj este in foaia TIPAR_PONTAJ (A4 tip vedere).", True
End Sub

' ---------------- parametri salarii ----------------

Public Function PsDef(ByVal d As Date, ByVal k As Long) As Double
    Dim y As Long, m As Long, mn As Double, sc As Double, pl As Double
    y = Year(d)
    m = Month(d)
    If y = 2026 And m >= 7 Then
        mn = 4325
        sc = 200
        pl = 4600
    ElseIf y = 2026 Then
        mn = 4050
        sc = 300
        pl = 4300
    ElseIf y < 2026 Then
        mn = 4050
    Else
        mn = 4325
    End If
    Select Case k
        Case 5: PsDef = mn
        Case 6: PsDef = sc
        Case 7: PsDef = pl
    End Select
End Function

Public Function PsPrmOne(ByVal aid As Long, ByVal d As Date, ByVal k As Long) As Double
    Dim c As Collection, key As String, def As Double, s As String, ym As String
    Set c = SetAll(aid)
    ym = Format$(d, "yyyymm")
    Select Case k
        Case 1
            key = "sal_cas"
            def = 25
        Case 2
            key = "sal_cass"
            def = 10
        Case 3
            key = "sal_imp"
            def = 10
        Case 4
            key = "sal_cam"
            def = 2.25
        Case 5
            key = "sal_min_" & ym
            def = PsDef(d, 5)
        Case 6
            key = "sal_scut_" & ym
            def = PsDef(d, 6)
        Case Else
            key = "sal_plaf_" & ym
            def = PsDef(d, 7)
    End Select
    s = SetFrom(c, key, "")
    If s <> "" Then
        If IsNum(s) Then def = ToD(s)
    End If
    PsPrmOne = def
End Function

Public Sub PsPrmShow(ByVal aid As Long, ByVal d As Date)
    Dim old As Boolean
    old = busy
    busy = True
    SetT "txtPsCas", CStr(PsPrmOne(aid, d, 1))
    SetT "txtPsCass", CStr(PsPrmOne(aid, d, 2))
    SetT "txtPsImp", CStr(PsPrmOne(aid, d, 3))
    SetT "txtPsCam", CStr(PsPrmOne(aid, d, 4))
    SetT "txtPsMin", CStr(PsPrmOne(aid, d, 5))
    SetT "txtPsScut", CStr(PsPrmOne(aid, d, 6))
    SetT "txtPsPlaf", CStr(PsPrmOne(aid, d, 7))
    busy = old
End Sub

Public Function PsNumStr(ByVal x As Double) As String
    PsNumStr = Replace(CStr(x), ",", ".")
End Function

Public Sub Do_btnPsPrm_Click()
    Dim aid As Long, d As Date, nm As Variant, a As Variant, x As Double, i As Long, ym As String
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Ps", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPsLuna", d) Then Exit Sub
    nm = Array("txtPsCas", "txtPsCass", "txtPsImp", "txtPsCam", "txtPsMin", "txtPsScut", "txtPsPlaf")
    For i = 0 To 6
        If Not PParseNum(Gt(CStr(nm(i))), x) Then
            PMsg "Ps", "Valoare invalida in parametri.", False
            Exit Sub
        End If
    Next i
    ym = Format$(d, "yyyymm")
    SetPut aid, "sal_cas", PsNumStr(ToD(Gt("txtPsCas")))
    SetPut aid, "sal_cass", PsNumStr(ToD(Gt("txtPsCass")))
    SetPut aid, "sal_imp", PsNumStr(ToD(Gt("txtPsImp")))
    SetPut aid, "sal_cam", PsNumStr(ToD(Gt("txtPsCam")))
    SetPut aid, "sal_min_" & ym, PsNumStr(ToD(Gt("txtPsMin")))
    SetPut aid, "sal_scut_" & ym, PsNumStr(ToD(Gt("txtPsScut")))
    SetPut aid, "sal_plaf_" & ym, PsNumStr(ToD(Gt("txtPsPlaf")))
    PMsg "Ps", "Parametrii au fost salvati. Recalculeaza statul pentru ca ei sa se aplice.", True
End Sub

Public Sub Do_btnPsDef_Click()
    Dim aid As Long, d As Date, ws As Worksheet, n As Long, r As Long, k As String, ym As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not PLuna("cboPsLuna", d) Then Exit Sub
    ym = Format$(d, "yyyymm")
    Set ws = DbWb.Worksheets(SH_SE)
    n = LastRow(ws)
    For r = n To 2 Step -1
        If CellS(ws, r, 1) = CStr(aid) Then
            k = CellS(ws, r, 2)
            If k = "sal_cas" Or k = "sal_cass" Or k = "sal_imp" Or k = "sal_cam" Or k = "sal_min_" & ym Or k = "sal_scut_" & ym Or k = "sal_plaf_" & ym Then ws.Rows(r).Delete
        End If
    Next r
    PsPrmShow aid, d
    PMsg "Ps", "S-au reluat valorile implicite pentru luna aleasa.", True
End Sub

' ---------------- stat de plata ----------------

Public Sub PsCalcEmp(ByVal aid As Long, ByVal d As Date, ByVal sal As Double, ByVal norma As Double, _
                      ByVal fb As Boolean, ByVal pi As Long, ByVal zn As Long, ByVal zp As Long, ByRef o() As Double)
    Dim cas As Double, cass As Double, impz As Double, cam As Double, mn As Double, sc As Double, pl As Double
    Dim brut As Double, scut As Double, baza As Double, ded As Double, bi As Double, pct As Double, st As Long, bs As Double
    cas = PsPrmOne(aid, d, 1) / 100
    cass = PsPrmOne(aid, d, 2) / 100
    impz = PsPrmOne(aid, d, 3) / 100
    cam = PsPrmOne(aid, d, 4) / 100
    mn = PsPrmOne(aid, d, 5)
    sc = PsPrmOne(aid, d, 6)
    pl = PsPrmOne(aid, d, 7)
    If norma <= 0 Then norma = 8
    ReDim o(1 To 11)
    If zn > 0 Then brut = RoundH(sal * zp / zn)
    If brut > RoundH(sal) Then brut = RoundH(sal)
    If fb And zp > 0 And zn > 0 And sc > 0 And pl > 0 Then
        If Abs(sal - mn * norma / 8) < 0.5 Then
            If sal <= pl Then
                scut = RoundH(sc * norma / 8 * zp / zn)
                If scut > brut Then scut = brut
            End If
        End If
    End If
    baza = brut - scut
    o(1) = brut
    o(2) = scut
    o(3) = baza
    o(4) = RoundH(baza * cas)
    o(5) = RoundH(baza * cass)
    ded = 0
    If fb And brut > 0 Then
        Select Case pi
            Case 0: pct = 0.2
            Case 1: pct = 0.25
            Case 2: pct = 0.3
            Case 3: pct = 0.35
            Case Else: pct = 0.45
        End Select
        bs = pct * mn
        If brut <= mn Then
            ded = bs
        ElseIf brut <= mn + 2000 Then
            st = Int((brut - mn) / 50)
            ded = bs * (1 - st / 40)
        End If
        ded = RoundH(ded)
    End If
    o(6) = ded
    bi = baza - o(4) - o(5) - ded
    If bi < 0 Then bi = 0
    o(7) = bi
    o(8) = RoundH(bi * impz)
    o(9) = brut - o(4) - o(5) - o(8)
    o(10) = RoundH(baza * cam)
    o(11) = brut + o(10)
End Sub

Public Sub RefreshPs()
    Dim aid As Long, d As Date, ws As Worksheet, v As Variant, n As Long, r As Long, k As Long, x As Date, old As Boolean
    Dim tb As Double, tc As Double, tcs As Double, ti As Double, tn As Double, tm As Double, cnt As Long
    aid = SelAsId()
    old = busy
    busy = True
    If Ctl("cboPsLuna").ListCount = 0 Then PFillLuni "cboPsLuna"
    Ctl("lstPs").Clear
    Ctl("lblPsTot").Caption = ""
    If aid = 0 Then
        Ctl("lblPsTitle").Caption = "Stat de plata - selecteaza mai intai asociatia (bara de sus)"
        busy = old
        Exit Sub
    End If
    Ctl("lblPsTitle").Caption = "Stat de plata - " & PAsNm(aid)
    If Not PLuna("cboPsLuna", d) Then
        busy = old
        Exit Sub
    End If
    PsPrmShow aid, d
    Set ws = DbWb.Worksheets(SH_SP)
    n = LoadBlk(ws, v, 20)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    Ctl("lstPs").AddItem VS(v, r, 4)
                    k = Ctl("lstPs").ListCount - 1
                    Ctl("lstPs").List(k, 1) = Format$(VD(v, r, 9), "0")
                    Ctl("lstPs").List(k, 2) = Format$(VD(v, r, 12), "0")
                    Ctl("lstPs").List(k, 3) = Format$(VD(v, r, 13), "0")
                    Ctl("lstPs").List(k, 4) = Format$(VD(v, r, 16), "0")
                    Ctl("lstPs").List(k, 5) = Format$(VD(v, r, 17), "0")
                    Ctl("lstPs").List(k, 6) = Format$(VD(v, r, 18), "0")
                    tb = tb + VD(v, r, 9)
                    tc = tc + VD(v, r, 12)
                    tcs = tcs + VD(v, r, 13)
                    ti = ti + VD(v, r, 16)
                    tn = tn + VD(v, r, 17)
                    tm = tm + VD(v, r, 18)
                    cnt = cnt + 1
                End If
            End If
        End If
    Next r
    busy = old
    If cnt = 0 Then
        Ctl("lblPsTot").Caption = "Statul lunii " & Format$(d, "mm.yyyy") & " nu a fost calculat inca."
    Else
        Ctl("lblPsTot").Caption = "TOTAL (" & CStr(cnt) & " angajati): brut " & Format$(tb, "0") & " lei | net " & Format$(tn, "0") & " lei" & vbCr & _
            "De virat (D112): CAS " & Format$(tc, "0") & " + CASS " & Format$(tcs, "0") & " + impozit " & Format$(ti, "0") & " + CAM " & Format$(tm, "0") & " = " & Format$(tc + tcs + ti + tm, "0") & " lei"
    End If
End Sub

Public Sub Do_cboPsLuna_Change()
    If busy Then Exit Sub
    RefreshPs
End Sub

Public Sub PsToFactura(ByVal aid As Long, ByVal d As Date)
    Dim wsp As Worksheet, wf As Worksheet, v As Variant, n As Long, r As Long, tot As Double, dd As Date, rr As Long
    Dim key As String, fid As Long
    Set wsp = DbWb.Worksheets(SH_SP)
    n = LoadBlk(wsp, v, 20)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then tot = tot + VD(v, r, 9) + VD(v, r, 18)
            End If
        End If
    Next r
    key = "STAT-" & Format$(d, "yyyymm")
    Set wf = DbWb.Worksheets(SH_FA)
    For r = 2 To LastRow(wf)
        If CellS(wf, r, 2) = CStr(aid) And CellS(wf, r, 5) = key Then rr = r
    Next r
    If rr = 0 Then
        If tot <= 0 Then Exit Sub
        rr = LastRow(wf) + 1
        wf.Cells(rr, 1).Value = NewId(wf)
    ElseIf Abs(CellD(wf, rr, 9) - tot) > 0.005 Then
        wf.Cells(rr, 12).ClearContents
    End If
    fid = FzIdOf("Personal asociatie - salarii", True)
    wf.Cells(rr, 2).Value = aid
    wf.Cells(rr, 3).NumberFormat = "mm.yyyy"
    wf.Cells(rr, 3).Value = DateSerial(Year(d), Month(d), 1)
    If fid > 0 Then wf.Cells(rr, 4).Value = fid
    wf.Cells(rr, 5).NumberFormat = "@"
    wf.Cells(rr, 5).Value = key
    wf.Cells(rr, 6).NumberFormat = "dd.mm.yyyy"
    wf.Cells(rr, 6).Value = DateSerial(Year(d), Month(d) + 1, 0)
    wf.Cells(rr, 8).Value = "Salarii si contributii"
    wf.Cells(rr, 9).NumberFormat = "0.00"
    wf.Cells(rr, 9).Value = tot
    wf.Cells(rr, 11).Value = "Generat automat din statul de plata (brut + CAM)"
End Sub

Public Sub Do_btnPsCalc_Click()
    Dim aid As Long, d As Date, d2 As Date, we As Worksheet, wp As Worksheet, wsp As Worksheet, n As Long, r As Long, nr As Long
    Dim hol As Collection, pr As Long, zp As Long, zn As Long, cP As Long, cCO As Long, cCM As Long, cN As Long, cF As Long
    Dim o() As Double, sal As Double, fb As Boolean, ok As Long, miss As String, nrm As Double, pi As Long
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Ps", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPsLuna", d) Then
        PMsg "Ps", "Alege luna.", False
        Exit Sub
    End If
    d2 = DateSerial(Year(d), Month(d) + 1, 0)
    Set hol = HolSet(Year(d))
    Set we = DbWb.Worksheets(SH_AN)
    Set wp = DbWb.Worksheets(SH_PO)
    Set wsp = DbWb.Worksheets(SH_SP)
    FastOn
    On Error GoTo eh
    n = LastRow(wsp)
    For r = n To 2 Step -1
        If CellS(wsp, r, 1) = CStr(aid) Then
            If CellDt(wsp, r, 2, d2) Then
                If Year(d2) = Year(d) And Month(d2) = Month(d) Then wsp.Rows(r).Delete
            End If
        End If
    Next r
    d2 = DateSerial(Year(d), Month(d) + 1, 0)
    n = LastRow(we)
    For r = 2 To n
        If CellS(we, r, 2) = CStr(aid) Then
            If EmpInMonth(r, d, d2) Then
                pr = PoRowOf(aid, d, CellS(we, r, 1))
                If pr = 0 Then
                    miss = miss & PEmpNm(r) & "; "
                Else
                    PoCnt wp, pr, d, hol, zp, zn, cP, cCO, cCM, cN, cF
                    sal = CellD(we, r, 12)
                    nrm = CellD(we, r, 13)
                    fb = (CellS(we, r, 15) <> "0")
                    pi = CLng(CellD(we, r, 14))
                    PsCalcEmp aid, d, sal, nrm, fb, pi, zn, zp, o
                    nr = LastRow(wsp) + 1
                    wsp.Cells(nr, 1).Value = aid
                    wsp.Cells(nr, 2).Value = DateSerial(Year(d), Month(d), 1)
                    wsp.Cells(nr, 2).NumberFormat = "mm.yyyy"
                    wsp.Cells(nr, 3).Value = CLng(CellD(we, r, 1))
                    wsp.Cells(nr, 4).Value = PEmpNm(r)
                    wsp.Cells(nr, 5).Value = CellS(we, r, 10)
                    wsp.Cells(nr, 6).Value = sal
                    wsp.Cells(nr, 7).Value = zn
                    wsp.Cells(nr, 8).Value = zp
                    wsp.Cells(nr, 9).Value = o(1)
                    wsp.Cells(nr, 10).Value = o(2)
                    wsp.Cells(nr, 11).Value = o(3)
                    wsp.Cells(nr, 12).Value = o(4)
                    wsp.Cells(nr, 13).Value = o(5)
                    wsp.Cells(nr, 14).Value = o(6)
                    wsp.Cells(nr, 15).Value = o(7)
                    wsp.Cells(nr, 16).Value = o(8)
                    wsp.Cells(nr, 17).Value = o(9)
                    wsp.Cells(nr, 18).Value = o(10)
                    wsp.Cells(nr, 19).Value = o(11)
                    wsp.Cells(nr, 20).Value = pi
                    ok = ok + 1
                End If
            End If
        End If
    Next r
    If ok > 0 Then PsToFactura aid, d
    FastOff
    RefreshPs
    If ok = 0 Then
        If miss <> "" Then
            PMsg "Ps", "Genereaza mai intai pontajul lunii (sectiunea Pontaj).", False
        Else
            PMsg "Ps", "Nu exista angajati activi in luna aleasa.", False
        End If
    ElseIf miss <> "" Then
        PMsg "Ps", "Stat calculat pentru " & CStr(ok) & " angajati. Fara pontaj (omisi): " & miss, False
    Else
        PMsg "Ps", "Statul a fost calculat si salvat pentru " & CStr(ok) & " angajati.", True
    End If
    Exit Sub
eh:
    FastReset
    PMsg "Ps", "Eroare la calcul: " & Err.Description, False
End Sub

Public Sub Do_btnPsTip_Click()
    Dim aid As Long, d As Date
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Ps", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPsLuna", d) Then Exit Sub
    If Ctl("lstPs").ListCount = 0 Then
        PMsg "Ps", "Calculeaza mai intai statul lunii.", False
        Exit Sub
    End If
    DocStat aid, d
    PMsg "Ps", "Statul de plata este in foaia TIPAR_STAT (A4 tip vedere).", True
End Sub

Public Sub Do_btnPsFl_Click()
    Dim aid As Long, d As Date
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Ps", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    If Not PLuna("cboPsLuna", d) Then Exit Sub
    If Ctl("lstPs").ListCount = 0 Then
        PMsg "Ps", "Calculeaza mai intai statul lunii.", False
        Exit Sub
    End If
    DocFluturasi aid, d
    PMsg "Ps", "Fluturasii sunt in foaia TIPAR_FLUTURAS (unul pe pagina).", True
End Sub

' ---------------- documente (foi de tiparit) ----------------

Public Function PTipar(ByVal nm As String) As Worksheet
    Dim wt As Worksheet
    If SheetExists(nm) Then
        Set wt = DbWb.Worksheets(nm)
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = nm
    End If
    On Error Resume Next
    wt.ResetAllPageBreaks
    wt.Cells.UnMerge
    On Error GoTo 0
    wt.Cells.Clear
    wt.Rows.RowHeight = 15
    Set PTipar = wt
End Function

Public Sub PSetup(ByVal wt As Worksheet, ByVal land As Boolean, ByVal fit As Boolean)
    On Error Resume Next
    With wt.PageSetup
        .PaperSize = 9
        If land Then
            .Orientation = 2
        Else
            .Orientation = 1
        End If
        .LeftMargin = Application.CentimetersToPoints(1.5)
        .RightMargin = Application.CentimetersToPoints(1.5)
        .TopMargin = Application.CentimetersToPoints(1.5)
        .BottomMargin = Application.CentimetersToPoints(1.5)
        If fit Then
            .Zoom = False
            .FitToPagesWide = 1
            .FitToPagesTall = False
        Else
            .Zoom = 100
        End If
    End With
    On Error GoTo 0
End Sub

Public Sub PDocCols(ByVal wt As Worksheet)
    wt.Columns(1).ColumnWidth = 16
    wt.Columns(2).ColumnWidth = 14
    wt.Columns(3).ColumnWidth = 14
    wt.Columns(4).ColumnWidth = 14
    wt.Columns(5).ColumnWidth = 14
    wt.Columns(6).ColumnWidth = 14
End Sub

Public Sub PLine(ByVal wt As Worksheet, ByRef r As Long, ByVal t As String, ByVal b As Boolean, ByVal sz As Single)
    Dim rg As Range, n As Long, cpl As Long
    Set rg = wt.Range(wt.Cells(r, 1), wt.Cells(r, 6))
    rg.Merge
    rg.NumberFormat = "@"
    wt.Cells(r, 1).Value = t
    rg.WrapText = True
    rg.VerticalAlignment = -4160
    rg.HorizontalAlignment = -4131
    rg.Font.Bold = b
    rg.Font.Size = sz
    cpl = CLng(78 * 10 / sz)
    n = 1
    If Len(t) > 0 Then n = Int((Len(t) - 1) / cpl) + 1
    wt.Rows(r).RowHeight = n * (sz * 1.35) + 3
    r = r + 1
End Sub

Public Sub PSign(ByVal wt As Worksheet, ByRef r As Long, ByVal a As String, ByVal b As String)
    Dim n As Long, n2 As Long, i As Long
    wt.Range(wt.Cells(r, 1), wt.Cells(r, 3)).Merge
    wt.Range(wt.Cells(r, 4), wt.Cells(r, 6)).Merge
    wt.Cells(r, 1).NumberFormat = "@"
    wt.Cells(r, 4).NumberFormat = "@"
    wt.Cells(r, 1).Value = a
    wt.Cells(r, 4).Value = b
    wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).WrapText = True
    wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).VerticalAlignment = -4160
    wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Font.Size = 10
    n = UBound(Split(a, vbLf)) + 1
    n2 = UBound(Split(b, vbLf)) + 1
    If n2 > n Then n = n2
    wt.Rows(r).RowHeight = n * 14 + 8
    r = r + 1
End Sub

Public Sub PHead(ByVal wt As Worksheet, ByVal aid As Long, ByVal ttl As String, ByVal st As String)
    wt.Cells(1, 1).Value = PAsNm(aid)
    wt.Cells(1, 1).Font.Bold = True
    wt.Cells(1, 1).Font.Size = 14
    wt.Cells(2, 1).Value = AsInfo(aid)
    wt.Cells(2, 1).Font.Size = 9
    wt.Cells(4, 1).Value = ttl
    wt.Cells(4, 1).Font.Bold = True
    wt.Cells(4, 1).Font.Size = 14
    wt.Cells(5, 1).NumberFormat = "@"
    wt.Cells(5, 1).Value = st
End Sub

Public Function MonRo(ByVal mm As Long) As String
    MonRo = CStr(Choose(mm, "Ianuarie", "Februarie", "Martie", "Aprilie", "Mai", "Iunie", "Iulie", "August", "Septembrie", "Octombrie", "Noiembrie", "Decembrie"))
End Function

' Deschide previzualizarea de tiparire (buton Tipareste). Shift apasat = doar afiseaza foaia.
Public Function PrintDirect(ByVal wsh As Worksheet) As String
    Dim fv As Boolean
    If noPrev Then Exit Function
    If GetKeyState(16) < 0 Then Exit Function
    On Error Resume Next
    BankFooter wsh
    fv = frmProprietari.Visible
    If fv Then frmProprietari.Hide
    DbWb.Activate
    wsh.Activate
    wsh.PrintPreview
    If Err.Number <> 0 Then
        PrintDirect = "previzualizarea nu s-a putut deschide (" & Err.Description & ") - tipareste din Excel"
        Err.Clear
    Else
        PrintDirect = "previzualizat"
    End If
    If fv Then frmProprietari.Show vbModeless
    On Error GoTo 0
End Function

Public Function PrTail(ByVal pm As String) As String
    If pm <> "" Then PrTail = " - " & pm
End Function

Public Sub PShow(ByVal wt As Worksheet)
    DbWb.Activate: wt.Activate
    wt.Range("A1").Select
    PrintDirect wt
End Sub

Public Sub DocPontaj(ByVal aid As Long, ByVal d As Date)
    Dim wt As Worksheet, ws As Worksheet, v As Variant, wv As Variant, n As Long, r As Long, rr As Long, k As Long, nd As Long
    Dim dd As Date, hol As Collection, x As Date, er As Long, nr As Long, prev As Object, r0 As Long
    Dim zp As Long, zn As Long, cP As Long, cCO As Long, cCM As Long, cN As Long, cF As Long, s As String
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wt = PTipar("TIPAR_PONTAJ")
    nd = Day(DateSerial(Year(d), Month(d) + 1, 0))
    Set hol = HolSet(Year(d))
    wt.Columns(1).ColumnWidth = 4
    wt.Columns(2).ColumnWidth = 26
    For k = 3 To 33
        wt.Columns(k).ColumnWidth = 3.3
    Next k
    For k = 34 To 38
        wt.Columns(k).ColumnWidth = 5
    Next k
    PHead wt, aid, "FOAIE COLECTIVA DE PREZENTA (PONTAJ)", "Luna: " & Format$(d, "mm.yyyy")
    r0 = 7
    wt.Cells(r0, 1).Value = "Nr."
    wt.Cells(r0, 2).Value = "Nume si prenume"
    For k = 1 To nd
        dd = DateSerial(Year(d), Month(d), k)
        wt.Cells(r0, 2 + k).Value = k
        wt.Cells(r0 + 1, 2 + k).Value = Choose(Weekday(dd, vbMonday), "L", "Ma", "Mi", "J", "V", "S", "D")
    Next k
    wt.Cells(r0, 34).Value = "P"
    wt.Cells(r0, 35).Value = "CO"
    wt.Cells(r0, 36).Value = "CM"
    wt.Cells(r0, 37).Value = "N"
    wt.Cells(r0, 38).Value = "CFS"
    Set ws = DbWb.Worksheets(SH_PO)
    n = LoadBlk(ws, v, 3)
    rr = r0 + 2
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    er = PEmpRow(CLng(VD(v, r, 3)))
                    If er > 0 Then
                        nr = nr + 1
                        wv = ws.Range(ws.Cells(r, 4), ws.Cells(r, 34)).Value
                        wt.Cells(rr, 1).Value = nr
                        wt.Cells(rr, 2).Value = PEmpNm(er)
                        For k = 1 To nd
                            s = ""
                            If Not IsEmpty(wv(1, k)) Then s = Trim$(CStr(wv(1, k)))
                            wt.Cells(rr, 2 + k).NumberFormat = "@"
                            wt.Cells(rr, 2 + k).Value = s
                        Next k
                        PoCnt ws, r, d, hol, zp, zn, cP, cCO, cCM, cN, cF
                        wt.Cells(rr, 34).Value = cP
                        wt.Cells(rr, 35).Value = cCO
                        wt.Cells(rr, 36).Value = cCM
                        wt.Cells(rr, 37).Value = cN
                        wt.Cells(rr, 38).Value = cF
                        rr = rr + 1
                    End If
                End If
            End If
        End If
    Next r
    rr = rr - 1
    With wt.Range(wt.Cells(r0, 1), wt.Cells(rr, 38))
        .Borders.LineStyle = 1
        .HorizontalAlignment = -4108
        .Font.Size = 8
    End With
    wt.Range(wt.Cells(r0 + 2, 2), wt.Cells(rr, 2)).HorizontalAlignment = -4131
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0 + 1, 38)).Font.Bold = True
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0 + 1, 38)).Interior.Color = RGB(221, 235, 247)
    For k = 1 To nd
        dd = DateSerial(Year(d), Month(d), k)
        If Not IsWorkD(hol, dd) Then wt.Range(wt.Cells(r0 + 2, 2 + k), wt.Cells(rr, 2 + k)).Interior.Color = RGB(217, 217, 217)
    Next k
    wt.Cells(rr + 2, 1).Value = "P = prezent, CO = concediu de odihna, CM = concediu medical, N = absent nemotivat, CFS = concediu fara salariu, S = sarbatoare legala, L = sambata / duminica, - = neangajat."
    wt.Cells(rr + 2, 1).Font.Size = 8
    wt.Cells(rr + 4, 1).Value = "Administrator: " & RolName(aid, "adm") & "                    Presedinte: " & RolName(aid, "pres")
    wt.Cells(rr + 4, 1).Font.Size = 10
    PSetup wt, True, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea pontajului: " & Err.Description, vbExclamation
End Sub

Public Sub DocStat(ByVal aid As Long, ByVal d As Date)
    Dim wt As Worksheet, ws As Worksheet, v As Variant, n As Long, r As Long, rr As Long, x As Date, nr As Long, prev As Object
    Dim t(1 To 13) As Double, k As Long, due As Date, r0 As Long, tt As Double
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wt = PTipar("TIPAR_STAT")
    wt.Columns(1).ColumnWidth = 4
    wt.Columns(2).ColumnWidth = 26
    wt.Columns(3).ColumnWidth = 22
    For k = 4 To 13
        wt.Columns(k).ColumnWidth = 10
    Next k
    wt.Columns(14).ColumnWidth = 18
    PHead wt, aid, "STAT DE PLATA A SALARIILOR", "Luna: " & Format$(d, "mm.yyyy")
    r0 = 7
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).Value = Array("Nr.", "Nume si prenume", "Functia", "Salar baza", "Zile lucr./norma", "Brut", "Scutire", "CAS", "CASS", "Deducere pers.", "Impozit", "Net de plata", "CAM (angajator)", "Semnatura")
    Set ws = DbWb.Worksheets(SH_SP)
    n = LoadBlk(ws, v, 20)
    rr = r0 + 1
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    nr = nr + 1
                    wt.Cells(rr, 1).Value = nr
                    wt.Cells(rr, 2).Value = VS(v, r, 4)
                    wt.Cells(rr, 3).Value = VS(v, r, 5)
                    wt.Cells(rr, 4).Value = VD(v, r, 6)
                    wt.Cells(rr, 5).NumberFormat = "@"
                    wt.Cells(rr, 5).Value = CStr(CLng(VD(v, r, 8))) & " / " & CStr(CLng(VD(v, r, 7)))
                    wt.Cells(rr, 6).Value = VD(v, r, 9)
                    wt.Cells(rr, 7).Value = VD(v, r, 10)
                    wt.Cells(rr, 8).Value = VD(v, r, 12)
                    wt.Cells(rr, 9).Value = VD(v, r, 13)
                    wt.Cells(rr, 10).Value = VD(v, r, 14)
                    wt.Cells(rr, 11).Value = VD(v, r, 16)
                    wt.Cells(rr, 12).Value = VD(v, r, 17)
                    wt.Cells(rr, 13).Value = VD(v, r, 18)
                    t(4) = t(4) + VD(v, r, 6)
                    t(6) = t(6) + VD(v, r, 9)
                    t(7) = t(7) + VD(v, r, 10)
                    t(8) = t(8) + VD(v, r, 12)
                    t(9) = t(9) + VD(v, r, 13)
                    t(10) = t(10) + VD(v, r, 14)
                    t(11) = t(11) + VD(v, r, 16)
                    t(12) = t(12) + VD(v, r, 17)
                    t(13) = t(13) + VD(v, r, 18)
                    rr = rr + 1
                End If
            End If
        End If
    Next r
    wt.Cells(rr, 2).Value = "TOTAL"
    For k = 4 To 13
        If k <> 5 Then wt.Cells(rr, k).Value = t(k)
    Next k
    wt.Range(wt.Cells(r0 + 1, 4), wt.Cells(rr, 13)).NumberFormat = "#,##0"
    With wt.Range(wt.Cells(r0, 1), wt.Cells(rr, 14))
        .Borders.LineStyle = 1
        .Font.Size = 9
    End With
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).Font.Bold = True
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).Interior.Color = RGB(221, 235, 247)
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).WrapText = True
    wt.Range(wt.Cells(r0, 1), wt.Cells(r0, 14)).HorizontalAlignment = -4108
    wt.Range(wt.Cells(rr, 1), wt.Cells(rr, 14)).Font.Bold = True
    due = DateSerial(Year(d), Month(d) + 1, 25)
    wt.Cells(rr + 2, 1).Value = "De virat la bugetul de stat pentru luna " & Format$(d, "mm.yyyy") & ": CAS " & Format$(t(8), "0") & " lei, CASS " & Format$(t(9), "0") & " lei, impozit pe venit " & Format$(t(11), "0") & " lei, CAM " & Format$(t(13), "0") & " lei (total " & Format$(t(8) + t(9) + t(11) + t(13), "0") & " lei)."
    wt.Cells(rr + 3, 1).Value = "Declaratia 112 si plata se fac pana la " & FmtDt(due) & " (daca este zi nelucratoare, in prima zi lucratoare urmatoare)."
    wt.Cells(rr + 4, 1).Value = "Salariul net = brut - CAS - CASS - impozit. Scutirea (OUG 89/2025) diminueaza baza de calcul a contributiilor si a impozitului; CAM se calculeaza la baza diminuata."
    wt.Range(wt.Cells(rr + 2, 1), wt.Cells(rr + 4, 1)).Font.Size = 8
    wt.Cells(rr + 6, 1).Value = "Intocmit (administrator): " & RolName(aid, "adm") & "                    Aprobat (presedinte): " & RolName(aid, "pres")
    wt.Cells(rr + 6, 1).Font.Size = 10
    PSetup wt, True, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea statului: " & Err.Description, vbExclamation
End Sub

Public Sub DocFluturasi(ByVal aid As Long, ByVal d As Date)
    Dim wt As Worksheet, ws As Worksheet, v As Variant, n As Long, r As Long, rr As Long, x As Date, prev As Object, cnt As Long
    Dim lab As Variant, vl As Variant, i As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wt = PTipar("TIPAR_FLUTURAS")
    wt.Columns(1).ColumnWidth = 46
    wt.Columns(2).ColumnWidth = 18
    Set ws = DbWb.Worksheets(SH_SP)
    n = LoadBlk(ws, v, 20)
    rr = 1
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, x) Then
                If Year(x) = Year(d) And Month(x) = Month(d) Then
                    cnt = cnt + 1
                    If cnt > 1 Then wt.Rows(rr).PageBreak = -4135
                    wt.Cells(rr, 1).Value = PAsNm(aid)
                    wt.Cells(rr, 1).Font.Bold = True
                    wt.Cells(rr, 1).Font.Size = 12
                    wt.Cells(rr + 1, 1).Value = AsInfo(aid)
                    wt.Cells(rr + 1, 1).Font.Size = 8
                    wt.Cells(rr + 3, 1).Value = "FLUTURAS DE SALARIU - luna " & Format$(d, "mm.yyyy")
                    wt.Cells(rr + 3, 1).Font.Bold = True
                    wt.Cells(rr + 3, 1).Font.Size = 13
                    wt.Cells(rr + 5, 1).Value = "Angajat: " & VS(v, r, 4)
                    wt.Cells(rr + 5, 1).Font.Bold = True
                    wt.Cells(rr + 6, 1).Value = "Functia: " & VS(v, r, 5)
                    lab = Array("Salar de baza brut (lei)", "Zile lucrate / zile norma luna", "Venit brut realizat (lei)", "Scutire - baza neimpozabila (lei)", "CAS retinut (lei)", "CASS retinut (lei)", "Deducere personala (lei)", "Impozit pe venit (lei)", "SALARIU NET DE PLATA (lei)", "CAM suportat de angajator (lei) - informativ")
                    vl = Array(VD(v, r, 6), CStr(CLng(VD(v, r, 8))) & " / " & CStr(CLng(VD(v, r, 7))), VD(v, r, 9), VD(v, r, 10), VD(v, r, 12), VD(v, r, 13), VD(v, r, 14), VD(v, r, 16), VD(v, r, 17), VD(v, r, 18))
                    For i = 0 To 9
                        wt.Cells(rr + 8 + i, 1).Value = lab(i)
                        wt.Cells(rr + 8 + i, 2).NumberFormat = "@"
                        wt.Cells(rr + 8 + i, 2).HorizontalAlignment = -4152
                        If i = 1 Then
                            wt.Cells(rr + 8 + i, 2).Value = vl(i)
                        Else
                            wt.Cells(rr + 8 + i, 2).Value = Format$(vl(i), "0.00")
                        End If
                    Next i
                    wt.Range(wt.Cells(rr + 8, 1), wt.Cells(rr + 17, 2)).Borders.LineStyle = 1
                    wt.Range(wt.Cells(rr + 16, 1), wt.Cells(rr + 16, 2)).Font.Bold = True
                    wt.Cells(rr + 19, 1).Value = "Administrator: " & RolName(aid, "adm")
                    wt.Cells(rr + 19, 2).Value = "Primit, semnatura:"
                    rr = rr + 24
                End If
            End If
        End If
    Next r
    PSetup wt, False, False
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea fluturasilor: " & Err.Description, vbExclamation
End Sub

Public Sub DocFisaPost(ByVal aid As Long, ByVal fr As Long, ByVal er As Long, ByVal cNr As String, ByVal cDt As String)
    Dim wt As Worksheet, wf As Worksheet, we As Worksheet, r As Long, prev As Object, parts() As String, i As Long
    Dim fn As String, cor As String, sub1 As String, scop As String, atr As String, cer As String, cond As String
    Dim titular As String, nrm As String
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wf = DbWb.Worksheets(SH_FU)
    Set we = DbWb.Worksheets(SH_AN)
    If fr > 0 Then
        fn = CellS(wf, fr, 2)
        cor = CellS(wf, fr, 3)
        sub1 = CellS(wf, fr, 4)
        scop = CellS(wf, fr, 5)
        atr = CellS(wf, fr, 6)
        cer = CellS(wf, fr, 7)
        cond = CellS(wf, fr, 8)
    End If
    titular = "______________________________"
    If er > 0 Then
        titular = PEmpNm(er)
        If fr = 0 Then fn = CellS(we, er, 10)
        nrm = CStr(CLng(CellD(we, er, 13)))
    End If
    Set wt = PTipar("TIPAR_FISAPOST")
    PDocCols wt
    r = 1
    PLine wt, r, PAsNm(aid), True, 13
    PLine wt, r, AsInfo(aid), False, 9
    r = r + 1
    PLine wt, r, "FISA POSTULUI", True, 16
    If cNr <> "" Then PLine wt, r, "Anexa nr. 1 la contractul individual de munca nr. " & cNr & " din " & cDt, False, 10
    r = r + 1
    PLine wt, r, "Denumirea postului: " & fn, True, 10
    If cor <> "" Then PLine wt, r, "Cod COR: " & cor, False, 10
    PLine wt, r, "Titularul postului: " & titular, False, 10
    If sub1 <> "" Then PLine wt, r, "Subordonat fata de: " & sub1, False, 10
    PLine wt, r, "Locul muncii: " & PAsAdr(aid), False, 10
    If nrm <> "" Then PLine wt, r, "Norma de lucru: " & nrm & " ore/zi", False, 10
    r = r + 1
    PLine wt, r, "1. SCOPUL POSTULUI", True, 10
    PLine wt, r, scop, False, 10
    r = r + 1
    PLine wt, r, "2. ATRIBUTII SI RESPONSABILITATI", True, 10
    If atr <> "" Then
        parts = Split(atr, "|")
        For i = 0 To UBound(parts)
            PLine wt, r, "2." & CStr(i + 1) & ". " & Trim$(parts(i)) & ".", False, 10
        Next i
    End If
    r = r + 1
    PLine wt, r, "3. CERINTE PENTRU OCUPAREA POSTULUI", True, 10
    PLine wt, r, cer, False, 10
    r = r + 1
    PLine wt, r, "4. CONDITII DE MUNCA", True, 10
    PLine wt, r, cond, False, 10
    r = r + 1
    PLine wt, r, "5. EVALUARE SI RASPUNDERE", True, 10
    PLine wt, r, "Performantele profesionale se apreciaza dupa indeplinirea corecta si la termen a atributiilor, respectarea regulamentului intern si a instructiunilor primite. Salariatul raspunde disciplinar si material pentru nerespectarea atributiilor, in conditiile Codului muncii.", False, 10
    r = r + 2
    PSign wt, r, "APROBAT," & vbLf & "Presedinte: " & RolName(aid, "pres") & vbLf & "Semnatura si stampila: ____________", "LUAT LA CUNOSTINTA," & vbLf & "Salariat: " & titular & vbLf & "Data: ___________  Semnatura: ____________"
    r = r + 1
    PSign wt, r, "INTOCMIT," & vbLf & "Administrator: " & RolName(aid, "adm"), ""
    PSetup wt, False, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea fisei postului: " & Err.Description, vbExclamation
End Sub

Public Function NrmTxt(ByVal x As Double) As String
    If x = Int(x) Then
        NrmTxt = CStr(CLng(x))
    Else
        NrmTxt = CStr(x)
    End If
End Function

Public Sub PArt(ByVal wt As Worksheet, ByRef r As Long, ByRef ar As Long, ByVal t As String)
    ar = ar + 1
    PLine wt, r, "Art. " & CStr(ar) & ". " & t, False, 10
End Sub

Public Sub DocCim(ByVal aid As Long, ByVal cr As Long)
    Dim wc As Worksheet, we As Worksheet, wt As Worksheet, er As Long, r As Long, ar As Long, prev As Object
    Dim dt As Date, di As Date, df As Date, rg As Date, sal As Double, nrm As Double, proba As Long, det As Boolean
    Dim fn As String, cor As String, fr As Long, cui As String, nr As String, loc As String, nm As String, s As String
    Dim co As String, zi As String, h As Double
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wc = DbWb.Worksheets(SH_CO)
    Set we = DbWb.Worksheets(SH_AN)
    er = PEmpRow(CLng(CellD(wc, cr, 3)))
    If er = 0 Then
        FastOff
        MsgBox "Angajatul din contract nu mai exista.", vbExclamation
        Exit Sub
    End If
    CellDt wc, cr, 7, dt
    CellDt wc, cr, 9, di
    det = (CellS(wc, cr, 8) = "Determinata")
    If det Then CellDt wc, cr, 10, df
    sal = CellD(wc, cr, 12)
    nrm = CellD(wc, cr, 13)
    If nrm <= 0 Then nrm = 8
    proba = CLng(CellD(wc, cr, 14))
    fn = CellS(wc, cr, 11)
    fr = FnRow(aid, fn)
    If fr > 0 Then cor = CellS(DbWb.Worksheets(SH_FU), fr, 3)
    cui = CellS(WsA(), AsRowOf(aid), 3)
    nr = CellS(wc, cr, 5) & "/" & CellS(wc, cr, 6)
    loc = CellS(wc, cr, 19)
    co = CellS(wc, cr, 20)
    zi = CellS(wc, cr, 21)
    nm = PEmpNm(er)
    h = nrm
    Set wt = PTipar("TIPAR_CIM")
    PDocCols wt
    r = 1
    PLine wt, r, "CONTRACT INDIVIDUAL DE MUNCA", True, 15
    PLine wt, r, "Nr. " & nr & " din " & FmtDt(dt), True, 11
    PLine wt, r, "Incheiat in baza Legii nr. 53/2003 - Codul muncii, republicata, cu modificarile si completarile ulterioare.", False, 10
    r = r + 1
    PLine wt, r, "I. PARTILE CONTRACTULUI", True, 10
    s = "Angajator: " & PAsNm(aid) & ", cu sediul in " & PAsAdr(aid)
    If cui <> "" Then s = s & ", CUI " & cui
    s = s & ", reprezentata legal prin presedinte " & RolName(aid, "pres") & ", denumita in continuare angajator,"
    PLine wt, r, s, False, 10
    PLine wt, r, "si", False, 10
    s = "Salariatul: " & nm & ", domiciliat(a) in " & CellS(we, er, 6)
    If CellS(we, er, 7) <> "" Then s = s & ", " & CellS(we, er, 7)
    s = s & ", CNP " & CellS(we, er, 5) & ", denumit(a) in continuare salariat,"
    PLine wt, r, s, False, 10
    PLine wt, r, "au convenit incheierea prezentului contract individual de munca, in urmatoarele conditii:", False, 10
    r = r + 1
    PLine wt, r, "II. OBIECTUL CONTRACTULUI", True, 10
    s = "Salariatul se obliga sa presteze munca de " & fn
    If cor <> "" Then s = s & " (cod COR " & cor & ")"
    s = s & " in cadrul asociatiei, sub autoritatea angajatorului, iar angajatorul se obliga sa plateasca salariul si sa asigure conditiile de munca prevazute de lege si de prezentul contract."
    PArt wt, r, ar, s
    PArt wt, r, ar, "Atributiile postului sunt cele din fisa postului, care constituie Anexa nr. 1 si face parte integranta din contract. Salariatul declara ca a primit fisa postului."
    r = r + 1
    PLine wt, r, "III. DURATA CONTRACTULUI", True, 10
    If det Then
        PArt wt, r, ar, "Contractul se incheie pe durata determinata, de la " & FmtDt(di) & " pana la " & FmtDt(df) & " (durata maxima a unui contract pe durata determinata este de 36 de luni - art. 12 din Codul muncii)."
    Else
        PArt wt, r, ar, "Contractul se incheie pe durata nedeterminata."
    End If
    PArt wt, r, ar, "Data inceperii activitatii este " & FmtDt(di) & "."
    If proba > 0 Then
        PArt wt, r, ar, "Se stabileste o perioada de proba de " & CStr(proba) & " zile calendaristice, in conditiile art. 31 din Codul muncii."
    Else
        PArt wt, r, ar, "Nu se stabileste perioada de proba."
    End If
    r = r + 1
    PLine wt, r, "IV. LOCUL MUNCII", True, 10
    PArt wt, r, ar, "Locul muncii este: " & loc & "."
    r = r + 1
    PLine wt, r, "V. DURATA MUNCII SI PROGRAMUL DE LUCRU", True, 10
    If nrm >= 8 Then
        PArt wt, r, ar, "Durata normala a timpului de lucru este de 8 ore pe zi si 40 de ore pe saptamana (art. 112 din Codul muncii), repartizate pe 5 zile lucratoare."
    Else
        PArt wt, r, ar, "Contract cu timp partial (art. 104 din Codul muncii): norma de " & NrmTxt(nrm) & " ore pe zi si " & NrmTxt(nrm * 5) & " ore pe saptamana, repartizate pe 5 zile lucratoare."
    End If
    PArt wt, r, ar, "Programul de lucru este stabilit de angajator si comunicat salariatului. Repausul saptamanal se acorda, de regula, sambata si duminica."
    r = r + 1
    PLine wt, r, "VI. CONCEDIUL", True, 10
    PArt wt, r, ar, "Salariatul are dreptul la concediu de odihna anual de " & co & " zile lucratoare (durata minima legala este de 20 de zile lucratoare - art. 145 din Codul muncii), acordat proportional cu timpul lucrat in anul calendaristic respectiv, precum si la celelalte concedii prevazute de lege."
    r = r + 1
    PLine wt, r, "VII. SALARIZARE", True, 10
    PArt wt, r, ar, "Salariul de baza lunar brut este de " & Format$(sal, "0.00") & " lei (" & SumaLitere(sal) & ")."
    PArt wt, r, ar, "Salariul se plateste lunar, in data de " & zi & " a lunii urmatoare celei pentru care se datoreaza, in numerar sau prin virament bancar. Impozitul pe venit si contributiile sociale obligatorii se retin si se vireaza de catre angajator, potrivit legii."
    PArt wt, r, ar, "Alte drepturi salariale se acorda numai daca sunt prevazute de lege, de regulamentul intern sau de un act aditional la prezentul contract."
    r = r + 1
    PLine wt, r, "VIII. CONDITII DE MUNCA", True, 10
    PArt wt, r, ar, "Conditiile de munca sunt cele normale pentru functia respectiva. Angajatorul asigura instruirea salariatului privind securitatea si sanatatea in munca, potrivit Legii nr. 319/2006."
    r = r + 1
    PLine wt, r, "IX. DREPTURI SI OBLIGATII", True, 10
    PArt wt, r, ar, "Drepturile si obligatiile partilor sunt cele prevazute de Codul muncii (inclusiv art. 39 si 40), de regulamentul intern, daca exista, si de prezentul contract."
    PArt wt, r, ar, "Salariatul se obliga sa respecte disciplina muncii, sa pastreze confidentialitatea informatiilor si a datelor cu caracter personal la care are acces (inclusiv datele proprietarilor din asociatie) si sa foloseasca bunurile asociatiei conform destinatiei lor."
    r = r + 1
    PLine wt, r, "X. MODIFICAREA SI INCETAREA CONTRACTULUI", True, 10
    PArt wt, r, ar, "Contractul poate fi modificat numai prin act aditional, cu acordul partilor (art. 41 din Codul muncii), si inceteaza in cazurile si in conditiile prevazute de lege."
    PArt wt, r, ar, "In caz de demisie, preavizul este de cel mult 20 de zile lucratoare pentru functiile de executie (art. 81 din Codul muncii); in caz de concediere pentru motive neimputabile salariatului, preavizul este de cel putin 20 de zile lucratoare (art. 75 din Codul muncii)."
    r = r + 1
    PLine wt, r, "XI. PROTECTIA DATELOR", True, 10
    PArt wt, r, ar, "Datele cu caracter personal ale salariatului sunt prelucrate de angajator pentru executarea contractului si respectarea obligatiilor legale, in conformitate cu Regulamentul (UE) 2016/679."
    r = r + 1
    PLine wt, r, "XII. DISPOZITII FINALE", True, 10
    s = "Contractul se inregistreaza in registrul general de evidenta a salariatilor (REGES) inainte de inceperea activitatii (HG nr. 905/2017)."
    If CellDt(wc, cr, 15, rg) Then s = s & " Transmis in REGES la data de " & FmtDt(rg) & "."
    PArt wt, r, ar, s
    PArt wt, r, ar, "Salariatul declara ca a fost informat, inainte de semnare, cu privire la clauzele esentiale ale contractului (art. 17 din Codul muncii). Litigiile privind contractul se solutioneaza de instanta competenta, potrivit legii."
    PArt wt, r, ar, "Prezentul contract s-a incheiat in 2 exemplare, cate unul pentru fiecare parte, si produce efecte de la data inceperii activitatii."
    r = r + 2
    PSign wt, r, "ANGAJATOR," & vbLf & PAsNm(aid) & vbLf & "Presedinte: " & RolName(aid, "pres") & vbLf & "Semnatura si stampila: ____________", "SALARIAT," & vbLf & nm & vbLf & "Am primit un exemplar si fisa postului." & vbLf & "Semnatura: ____________"
    r = r + 1
    PLine wt, r, "Anexa nr. 1 - Fisa postului. Document completat automat din evidenta; verifica-l inainte de semnare.", False, 8
    PSetup wt, False, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea contractului: " & Err.Description, vbExclamation
End Sub

' ---------------- contracte: evidenta ----------------

Public Sub PEmpCombo(ByVal nm As String, ByVal aid As Long, ByVal onlyAct As Boolean)
    Dim ws As Worksheet, n As Long, r As Long, k As Long, old As Boolean, ok As Boolean
    old = busy
    busy = True
    Ctl(nm).Clear
    Set ws = DbWb.Worksheets(SH_AN)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 2) = CStr(aid) Then
            ok = True
            If onlyAct Then
                If CellS(ws, r, 16) = "Incetat" Then ok = False
            End If
            If ok Then
                Ctl(nm).AddItem PEmpNm(r)
                k = Ctl(nm).ListCount - 1
                Ctl(nm).List(k, 1) = CStr(r)
            End If
        End If
    Next r
    busy = old
End Sub

Public Function PCboEmp(ByVal nm As String) As Long
    Dim i As Long
    i = Ctl(nm).ListIndex
    If i < 0 Then Exit Function
    PCboEmp = CLng(Val(CStr(Ctl(nm).List(i, 1))))
End Function

Public Sub RefreshPc()
    Dim aid As Long, ws As Worksheet, we As Worksheet, v As Variant, n As Long, r As Long, k As Long, d As Date, er As Long
    Dim old As Boolean
    aid = SelAsId()
    old = busy
    busy = True
    Ctl("lstPc").Clear
    pcN = 0
    curPc = 0
    ReDim pcRw(0 To 0)
    If aid = 0 Then
        Ctl("lblPcTitle").Caption = "Contracte de munca si de mandat - selecteaza mai intai asociatia (bara de sus)"
        Ctl("cboPcAng").Clear
        busy = old
        Exit Sub
    End If
    Ctl("lblPcTitle").Caption = "Contracte de munca si de mandat - " & PAsNm(aid)
    busy = old
    PEmpCombo "cboPcAng", aid, True
    busy = True
    Set ws = DbWb.Worksheets(SH_CO)
    n = LoadBlk(ws, v, 23)
    ReDim pcRw(0 To IIf(n > 1, n, 1))
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) Then
            er = PEmpRow(CLng(VD(v, r, 3)))
            Ctl("lstPc").AddItem VS(v, r, 5) & "/" & VS(v, r, 6)
            k = Ctl("lstPc").ListCount - 1
            If er > 0 Then Ctl("lstPc").List(k, 1) = PEmpNm(er)
            Ctl("lstPc").List(k, 2) = VS(v, r, 11)
            If VDt(v, r, 7, d) Then Ctl("lstPc").List(k, 3) = FmtDt(d)
            Ctl("lstPc").List(k, 4) = IIf(VS(v, r, 4) = "MANDAT", "Mandat", VS(v, r, 8))
            Ctl("lstPc").List(k, 5) = VS(v, r, 16)
            pcRw(k) = r
            pcN = pcN + 1
        End If
    Next r
    SetT "txtPcData", ""
    SetT "txtPcIni", ""
    SetT "txtPcSf", ""
    SetT "txtPcProba", "30"
    SetT "txtPcLoc", PAsAdr(aid)
    SetT "txtPcCo", "20"
    SetT "txtPcZi", "10"
    SetT "txtPcReges", ""
    SetT "txtPcAgNr", ""
    SetT "txtPcAgDt", ""
    busy = old
    If Ctl("cboPcAng").ListCount > 0 Then
        busy = True
        Ctl("cboPcAng").ListIndex = 0
        busy = old
        PcDefaults
    End If
    PMsg "Pc", "", True
End Sub

Public Sub PcDefaults()
    Dim er As Long, d As Date, old As Boolean, we As Worksheet
    er = PCboEmp("cboPcAng")
    If er = 0 Then Exit Sub
    Set we = DbWb.Worksheets(SH_AN)
    old = busy
    busy = True
    If CellDt(we, er, 11, d) Then
        SetT "txtPcData", FmtDt(d)
        SetT "txtPcIni", FmtDt(d)
    End If
    busy = old
End Sub

Public Sub Do_cboPcAng_Change()
    If busy Then Exit Sub
    PcDefaults
End Sub

Public Sub Do_lstPc_Click()
    If busy Then Exit Sub
    If Ctl("lstPc").ListIndex < 0 Then Exit Sub
    curPc = pcRw(Ctl("lstPc").ListIndex)
End Sub

Public Sub Do_btnPcEmit_Click()
    Dim aid As Long, er As Long, ws As Worksheet, we As Worksheet, dt As Date, di As Date, df As Date, r As Long, an As Long
    Dim proba As Long, det As Boolean, x As Double, fr As Long, nrs As String
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pc", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    er = PCboEmp("cboPcAng")
    If er = 0 Then
        PMsg "Pc", "Alege angajatul (sectiunea Angajati).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPcData"), dt) Then
        PMsg "Pc", "Data contractului nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPcIni"), di) Then
        PMsg "Pc", "Data inceperii nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    det = (Ctl("cboPcDur").Text = "Determinata")
    If det Then
        If Not ParseDt(Gt("txtPcSf"), df) Then
            PMsg "Pc", "Pentru durata determinata completeaza data pana la care se incheie contractul.", False
            Exit Sub
        End If
        If df <= di Then
            PMsg "Pc", "Data de sfarsit trebuie sa fie dupa data inceperii.", False
            Exit Sub
        End If
        If DateAdd("m", 36, di) < df Then
            PMsg "Pc", "Durata determinata nu poate depasi 36 de luni (art. 12 Codul muncii).", False
            Exit Sub
        End If
    End If
    If Not IsInt(Gt("txtPcProba")) Then
        PMsg "Pc", "Perioada de proba: numar de zile (0 daca nu exista).", False
        Exit Sub
    End If
    proba = CLng(Gt("txtPcProba"))
    If proba > 90 Then
        If MsgBox("Perioada de proba depaseste 90 de zile calendaristice (maximul pentru functiile de executie, art. 31 Codul muncii). Continui?", vbYesNo + vbExclamation, "Perioada de proba") = vbNo Then Exit Sub
    End If
    If Not IsInt(Gt("txtPcCo")) Or Not IsInt(Gt("txtPcZi")) Then
        PMsg "Pc", "Zilele de concediu si ziua de plata trebuie sa fie numere.", False
        Exit Sub
    End If
    If CLng(Gt("txtPcCo")) < 20 Then
        If MsgBox("Concediul de odihna minim legal este de 20 de zile lucratoare (art. 145). Continui?", vbYesNo + vbExclamation, "Concediu") = vbNo Then Exit Sub
    End If
    Set we = DbWb.Worksheets(SH_AN)
    Set ws = DbWb.Worksheets(SH_CO)
    r = LoadBlkRows(ws, CellS(we, er, 1), aid)
    If r > 0 Then
        If MsgBox("Angajatul are deja un contract activ inregistrat. Emiti un alt contract?", vbYesNo + vbQuestion, "Contract existent") = vbNo Then Exit Sub
    End If
    an = Year(dt)
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = NewId(ws)
    ws.Cells(r, 2).Value = aid
    ws.Cells(r, 3).Value = CLng(CellD(we, er, 1))
    ws.Cells(r, 4).Value = "CIM"
    ws.Cells(r, 5).Value = NextNo(SH_CO, aid, 6, 5, an, 0, "")
    ws.Cells(r, 6).Value = an
    ws.Cells(r, 7).Value = dt
    ws.Cells(r, 7).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 8).Value = Ctl("cboPcDur").Text
    ws.Cells(r, 9).Value = di
    ws.Cells(r, 9).NumberFormat = "dd.mm.yyyy"
    If det Then
        ws.Cells(r, 10).Value = df
        ws.Cells(r, 10).NumberFormat = "dd.mm.yyyy"
    End If
    ws.Cells(r, 11).Value = CellS(we, er, 10)
    ws.Cells(r, 12).Value = CellD(we, er, 12)
    ws.Cells(r, 13).Value = CellD(we, er, 13)
    ws.Cells(r, 14).Value = proba
    If ParseDt(Gt("txtPcReges"), dt) Then
        ws.Cells(r, 15).Value = dt
        ws.Cells(r, 15).NumberFormat = "dd.mm.yyyy"
    End If
    ws.Cells(r, 16).Value = "Activ"
    ws.Cells(r, 19).Value = Gt("txtPcLoc")
    ws.Cells(r, 20).Value = CLng(Gt("txtPcCo"))
    ws.Cells(r, 21).Value = CLng(Gt("txtPcZi"))
    we.Cells(er, 11).Value = di
    we.Cells(er, 11).NumberFormat = "dd.mm.yyyy"
    nrs = CellS(ws, r, 5) & "/" & CellS(ws, r, 6)
    fr = FnRow(aid, CellS(we, er, 10))
    RefreshPc
    DocFisaPost aid, fr, er, nrs, FmtDt(CDate(ws.Cells(r, 7).Value))
    DocCim aid, r
    PMsg "Pc", "Contractul " & nrs & " a fost inregistrat. Contractul este in foaia TIPAR_CIM, iar fisa postului in TIPAR_FISAPOST.", True
End Sub

Public Sub Do_btnPcMd_Click()
    Dim aid As Long, er As Long, ws As Worksheet, we As Worksheet, dt As Date, di As Date, df As Date, ag As Date, r As Long, an As Long
    Dim det As Boolean, nrs As String
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pc", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    er = PCboEmp("cboPcAng")
    If er = 0 Then
        PMsg "Pc", "Alege persoana (adaug-o mai intai in sectiunea Angajati, cu functia ei: Presedinte, Membru comitet executiv sau Cenzor; la functie de baza alege Nu).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPcData"), dt) Then
        PMsg "Pc", "Data contractului nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPcIni"), di) Then
        PMsg "Pc", "Data inceperii nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    If Gt("txtPcAgNr") = "" Or Not ParseDt(Gt("txtPcAgDt"), ag) Then
        PMsg "Pc", "Completeaza hotararea adunarii generale care aproba mandatul si remuneratia (nr. si data).", False
        Exit Sub
    End If
    det = (Ctl("cboPcDur").Text = "Determinata")
    If det Then
        If Not ParseDt(Gt("txtPcSf"), df) Then
            PMsg "Pc", "Pentru durata determinata completeaza data pana la care dureaza mandatul.", False
            Exit Sub
        End If
        If df <= di Then
            PMsg "Pc", "Data de sfarsit trebuie sa fie dupa data inceperii.", False
            Exit Sub
        End If
    End If
    If Not IsInt(Gt("txtPcZi")) Then
        PMsg "Pc", "Ziua de plata trebuie sa fie un numar.", False
        Exit Sub
    End If
    Set we = DbWb.Worksheets(SH_AN)
    Set ws = DbWb.Worksheets(SH_CO)
    If LoadBlkRows(ws, CellS(we, er, 1), aid) > 0 Then
        If MsgBox("Persoana are deja un contract activ inregistrat. Emiti un alt contract?", vbYesNo + vbQuestion, "Contract existent") = vbNo Then Exit Sub
    End If
    an = Year(dt)
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = NewId(ws)
    ws.Cells(r, 2).Value = aid
    ws.Cells(r, 3).Value = CLng(CellD(we, er, 1))
    ws.Cells(r, 4).Value = "MANDAT"
    ws.Cells(r, 5).Value = NextNo(SH_CO, aid, 6, 5, an, 0, "")
    ws.Cells(r, 6).Value = an
    ws.Cells(r, 7).Value = dt
    ws.Cells(r, 7).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 8).Value = Ctl("cboPcDur").Text
    ws.Cells(r, 9).Value = di
    ws.Cells(r, 9).NumberFormat = "dd.mm.yyyy"
    If det Then
        ws.Cells(r, 10).Value = df
        ws.Cells(r, 10).NumberFormat = "dd.mm.yyyy"
    End If
    ws.Cells(r, 11).Value = CellS(we, er, 10)
    ws.Cells(r, 12).Value = CellD(we, er, 12)
    ws.Cells(r, 16).Value = "Activ"
    ws.Cells(r, 19).Value = Gt("txtPcLoc")
    ws.Cells(r, 21).Value = CLng(Gt("txtPcZi"))
    ws.Cells(r, 22).NumberFormat = "@"
    ws.Cells(r, 22).Value = Gt("txtPcAgNr")
    ws.Cells(r, 23).Value = ag
    ws.Cells(r, 23).NumberFormat = "dd.mm.yyyy"
    we.Cells(er, 11).Value = di
    we.Cells(er, 11).NumberFormat = "dd.mm.yyyy"
    nrs = CellS(ws, r, 5) & "/" & CellS(ws, r, 6)
    RefreshPc
    DocMandat aid, r
    PMsg "Pc", "Contractul de mandat " & nrs & " a fost inregistrat si este in foaia TIPAR_MANDAT.", True
End Sub

Public Sub DocMandat(ByVal aid As Long, ByVal cr As Long)
    Dim wc As Worksheet, we As Worksheet, wt As Worksheet, er As Long, r As Long, ar As Long
    Dim dt As Date, di As Date, df As Date, ag As Date, sal As Double, det As Boolean
    Dim fn As String, cui As String, nr As String, nm As String, s As String, zi As String, agn As String, rep As String, pres As String
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set wc = DbWb.Worksheets(SH_CO)
    Set we = DbWb.Worksheets(SH_AN)
    er = PEmpRow(CLng(CellD(wc, cr, 3)))
    If er = 0 Then
        FastOff
        MsgBox "Persoana din contract nu mai exista.", vbExclamation
        Exit Sub
    End If
    CellDt wc, cr, 7, dt
    CellDt wc, cr, 9, di
    det = (CellS(wc, cr, 8) = "Determinata")
    If det Then CellDt wc, cr, 10, df
    CellDt wc, cr, 23, ag
    agn = CellS(wc, cr, 22)
    sal = CellD(wc, cr, 12)
    fn = CellS(wc, cr, 11)
    zi = CellS(wc, cr, 21)
    cui = CellS(WsA(), AsRowOf(aid), 3)
    nr = CellS(wc, cr, 5) & "/" & CellS(wc, cr, 6)
    nm = PEmpNm(er)
    pres = RolName(aid, "pres")
    If InStr(1, fn, "resedinte", vbTextCompare) > 0 Or Trim$(pres) = "" Or StrComp(Trim$(pres), Trim$(nm), vbTextCompare) = 0 Then
        rep = "____________________ (persoana desemnata prin Hotararea adunarii generale nr. " & agn & " din " & FmtDt(ag) & ")"
    Else
        rep = "presedinte " & pres
    End If
    Set wt = PTipar("TIPAR_MANDAT")
    PDocCols wt
    r = 1
    PLine wt, r, "CONTRACT DE MANDAT", True, 15
    PLine wt, r, "Nr. " & nr & " din " & FmtDt(dt), True, 11
    PLine wt, r, "Incheiat in baza art. 58 din Legea nr. 196/2018 privind infiintarea, organizarea si functionarea asociatiilor de proprietari si administrarea condominiilor, a dispozitiilor Codului civil privind mandatul (art. 2009 si urmatoarele) si a Hotararii adunarii generale a proprietarilor nr. " & agn & " din " & FmtDt(ag) & ".", False, 10
    r = r + 1
    PLine wt, r, "I. PARTILE CONTRACTULUI", True, 10
    s = "Mandant: " & PAsNm(aid) & ", cu sediul in " & PAsAdr(aid)
    If cui <> "" Then s = s & ", CUI " & cui
    s = s & ", reprezentata prin " & rep & ", denumita in continuare mandant,"
    PLine wt, r, s, False, 10
    PLine wt, r, "si", False, 10
    s = "Mandatar: " & nm & ", domiciliat(a) in " & CellS(we, er, 6)
    If CellS(we, er, 7) <> "" Then s = s & ", " & CellS(we, er, 7)
    s = s & ", CNP " & CellS(we, er, 5) & ", ales(a) in functia de " & fn & ", denumit(a) in continuare mandatar,"
    PLine wt, r, s, False, 10
    PLine wt, r, "au convenit incheierea prezentului contract de mandat, in urmatoarele conditii:", False, 10
    r = r + 1
    PLine wt, r, "II. OBIECTUL CONTRACTULUI", True, 10
    PArt wt, r, ar, "Mandantul il imputerniceste pe mandatar sa exercite functia de " & fn & " in cadrul asociatiei si sa indeplineasca atributiile prevazute pentru aceasta functie de Legea nr. 196/2018, de statutul asociatiei si de hotararile adunarii generale a proprietarilor."
    PArt wt, r, ar, "Mandatarul actioneaza in numele si pe seama asociatiei, in limitele mandatului primit. Prezentul contract nu creeaza un raport de munca intre parti, iar mandatarul nu are calitatea de salariat al asociatiei."
    r = r + 1
    PLine wt, r, "III. DURATA MANDATULUI", True, 10
    If det Then
        PArt wt, r, ar, "Mandatul se acorda pentru perioada " & FmtDt(di) & " - " & FmtDt(df) & "."
    Else
        PArt wt, r, ar, "Mandatul se acorda de la data de " & FmtDt(di) & " si dureaza cat timp mandatarul este ales in functie de adunarea generala a proprietarilor, pana la expirarea mandatului functiei sau pana la incetarea contractului in conditiile prezentului contract."
    End If
    r = r + 1
    PLine wt, r, "IV. REMUNERATIA", True, 10
    PArt wt, r, ar, "Pentru exercitarea mandatului, mandatarul primeste o remuneratie lunara bruta de " & Format$(sal, "0.00") & " lei (" & SumaLitere(sal) & "), aprobata prin Hotararea adunarii generale a proprietarilor nr. " & agn & " din " & FmtDt(ag) & "."
    PArt wt, r, ar, "Remuneratia se plateste lunar, pana in data de " & zi & " a lunii urmatoare celei pentru care se datoreaza, in numerar sau prin virament bancar, din fondurile asociatiei."
    PArt wt, r, ar, "Remuneratia reprezinta venit asimilat salariilor (art. 76 alin. (2) din Codul fiscal). Mandantul retine si vireaza impozitul pe venit si contributiile sociale datorate, potrivit legii, si depune declaratia aferenta (D112)."
    r = r + 1
    PLine wt, r, "V. DREPTURILE SI OBLIGATIILE PARTILOR", True, 10
    PArt wt, r, ar, "Mandatarul se obliga sa exercite mandatul cu diligenta si buna-credinta, sa informeze comitetul executiv si adunarea generala despre actele indeplinite, sa prezinte rapoartele cerute de lege si sa nu depaseasca limitele mandatului primit."
    PArt wt, r, ar, "Mandatarul raspunde, potrivit legii, pentru prejudiciile cauzate asociatiei prin incalcarea obligatiilor sale. Mandatarul pastreaza confidentialitatea informatiilor si a datelor cu caracter personal ale proprietarilor, la care are acces."
    PArt wt, r, ar, "Mandantul se obliga sa puna la dispozitia mandatarului documentele si informatiile necesare, sa ramburseze cheltuielile justificate efectuate in interesul asociatiei, aprobate potrivit legii, si sa plateasca remuneratia."
    r = r + 1
    PLine wt, r, "VI. INCETAREA CONTRACTULUI", True, 10
    PArt wt, r, ar, "Contractul inceteaza: la expirarea duratei mandatului; prin revocarea mandatarului de catre adunarea generala a proprietarilor; prin renuntarea mandatarului, cu notificare scrisa transmisa cu 15 zile inainte; la pierderea calitatii in baza careia a fost ales; precum si in alte cazuri prevazute de lege."
    PArt wt, r, ar, "La incetare, mandatarul preda mandantului documentele si bunurile asociatiei aflate in posesia sa si prezinta o dare de seama a activitatii desfasurate."
    r = r + 1
    PLine wt, r, "VII. PROTECTIA DATELOR", True, 10
    PArt wt, r, ar, "Datele cu caracter personal ale mandatarului sunt prelucrate de mandant pentru executarea contractului si respectarea obligatiilor legale, in conformitate cu Regulamentul (UE) 2016/679."
    r = r + 1
    PLine wt, r, "VIII. DISPOZITII FINALE", True, 10
    PArt wt, r, ar, "Modificarea contractului se face prin act aditional, cu acordul partilor si cu respectarea hotararii adunarii generale. Litigiile se solutioneaza pe cale amiabila, iar in caz contrar de instanta competenta."
    PArt wt, r, ar, "Prezentul contract s-a incheiat in 2 exemplare, cate unul pentru fiecare parte, si produce efecte de la data de " & FmtDt(di) & "."
    r = r + 2
    PSign wt, r, "MANDANT," & vbLf & PAsNm(aid) & vbLf & "Reprezentant: ____________" & vbLf & "Semnatura si stampila: ____________", "MANDATAR," & vbLf & nm & vbLf & "Functia: " & fn & vbLf & "Semnatura: ____________"
    r = r + 1
    PLine wt, r, "Model completat automat din evidenta; verifica-l impreuna cu hotararea adunarii generale inainte de semnare.", False, 8
    PSetup wt, False, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea contractului de mandat: " & Err.Description, vbExclamation
End Sub

Public Function LoadBlkRows(ByVal ws As Worksheet, ByVal eid As String, ByVal aid As Long) As Long
    Dim v As Variant, n As Long, r As Long
    n = LoadBlk(ws, v, 21)
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) Then
            If VS(v, r, 3) = eid Then
                If VS(v, r, 16) = "Activ" Then LoadBlkRows = r
            End If
        End If
    Next r
End Function

Public Sub Do_btnPcRe_Click()
    Dim aid As Long
    aid = SelAsId()
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    If CellS(DbWb.Worksheets(SH_CO), curPc, 4) = "MANDAT" Then
        DocMandat aid, curPc
        PMsg "Pc", "Contractul de mandat este in foaia TIPAR_MANDAT.", True
        Exit Sub
    End If
    DocCim aid, curPc
    PMsg "Pc", "Contractul este in foaia TIPAR_CIM.", True
End Sub

Public Sub Do_btnPcFp_Click()
    Dim aid As Long, wc As Worksheet, er As Long, fr As Long, nrs As String, d As Date, ds As String
    aid = SelAsId()
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    Set wc = DbWb.Worksheets(SH_CO)
    If CellS(wc, curPc, 4) = "MANDAT" Then
        PMsg "Pc", "Contractul de mandat nu are fisa postului; atributiile sunt in contract.", False
        Exit Sub
    End If
    er = PEmpRow(CLng(CellD(wc, curPc, 3)))
    fr = FnRow(aid, CellS(wc, curPc, 11))
    nrs = CellS(wc, curPc, 5) & "/" & CellS(wc, curPc, 6)
    If CellDt(wc, curPc, 7, d) Then ds = FmtDt(d)
    DocFisaPost aid, fr, er, nrs, ds
    PMsg "Pc", "Fisa postului este in foaia TIPAR_FISAPOST.", True
End Sub

Public Sub Do_btnPcReg_Click()
    Dim s As String, d As Date, wc As Worksheet
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    s = InputBox("Data transmiterii in REGES (zz.ll.aaaa):", "REGES", FmtDt(Date))
    If s = "" Then Exit Sub
    If Not ParseDt(s, d) Then
        PMsg "Pc", "Data nu este valida.", False
        Exit Sub
    End If
    Set wc = DbWb.Worksheets(SH_CO)
    wc.Cells(curPc, 15).Value = d
    wc.Cells(curPc, 15).NumberFormat = "dd.mm.yyyy"
    PMsg "Pc", "S-a notat transmiterea in REGES la " & FmtDt(d) & ".", True
End Sub

Public Sub Do_btnPcInc_Click()
    Dim s As String, d As Date, wc As Worksheet, we As Worksheet, er As Long, mt As String
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    Set wc = DbWb.Worksheets(SH_CO)
    If CellS(wc, curPc, 16) <> "Activ" Then
        PMsg "Pc", "Contractul selectat este deja incetat.", False
        Exit Sub
    End If
    s = InputBox("Data incetarii contractului (zz.ll.aaaa):", "Incetare contract", FmtDt(Date))
    If s = "" Then Exit Sub
    If Not ParseDt(s, d) Then
        PMsg "Pc", "Data nu este valida.", False
        Exit Sub
    End If
    mt = InputBox("Motivul incetarii (ex.: demisie art. 81; acordul partilor art. 55 lit. b; expirarea termenului art. 56; concediere):", "Incetare contract", "Demisie (art. 81)")
    wc.Cells(curPc, 16).Value = "Incetat"
    wc.Cells(curPc, 17).Value = d
    wc.Cells(curPc, 17).NumberFormat = "dd.mm.yyyy"
    wc.Cells(curPc, 18).Value = mt
    er = PEmpRow(CLng(CellD(wc, curPc, 3)))
    If er > 0 Then
        Set we = DbWb.Worksheets(SH_AN)
        we.Cells(er, 16).Value = "Incetat"
        we.Cells(er, 17).Value = d
        we.Cells(er, 17).NumberFormat = "dd.mm.yyyy"
    End If
    RefreshPc
    PMsg "Pc", "Contractul a fost marcat ca incetat la " & FmtDt(d) & ". Angajatul este trecut ca Incetat; transmite si in REGES.", True
End Sub

Public Sub Do_btnPcDel_Click()
    If curPc = 0 Then
        PMsg "Pc", "Alege un contract din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi inregistrarea contractului? Numarul lui nu va mai fi refolosit automat.", vbYesNo + vbQuestion, "Stergere contract") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_CO).Rows(curPc).Delete
    RefreshPc
    PMsg "Pc", "Inregistrarea a fost stearsa.", True
End Sub

' ---------------- adeverinte ----------------

Public Sub RefreshPa()
    Dim aid As Long, ws As Worksheet, v As Variant, n As Long, r As Long, k As Long, d As Date, er As Long, old As Boolean, t As String
    aid = SelAsId()
    old = busy
    busy = True
    Ctl("lstPa").Clear
    paN = 0
    curPa = 0
    ReDim paRw(0 To 0)
    If aid = 0 Then
        Ctl("lblPaTitle").Caption = "Adeverinte - selecteaza mai intai asociatia (bara de sus)"
        Ctl("cboPaAng").Clear
        busy = old
        Exit Sub
    End If
    Ctl("lblPaTitle").Caption = "Adeverinte - " & PAsNm(aid)
    busy = old
    PEmpCombo "cboPaAng", aid, False
    busy = True
    If Ctl("cboPaAng").ListCount > 0 Then Ctl("cboPaAng").ListIndex = 0
    Set ws = DbWb.Worksheets(SH_AD)
    n = LoadBlk(ws, v, 10)
    ReDim paRw(0 To IIf(n > 1, n, 1))
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) Then
            er = PEmpRow(CLng(VD(v, r, 6)))
            Ctl("lstPa").AddItem VS(v, r, 3) & "/" & VS(v, r, 4)
            k = Ctl("lstPa").ListCount - 1
            If VDt(v, r, 5, d) Then Ctl("lstPa").List(k, 1) = FmtDt(d)
            If er > 0 Then Ctl("lstPa").List(k, 2) = PEmpNm(er)
            t = VS(v, r, 7)
            If VS(v, r, 10) <> "" Then t = t & " (ANULATA)"
            Ctl("lstPa").List(k, 3) = t
            Ctl("lstPa").List(k, 4) = VS(v, r, 8)
            paRw(k) = r
            paN = paN + 1
        End If
    Next r
    SetT "txtPaLuni", "6"
    SetT "txtPaData", FmtDt(Date)
    SetT "txtPaScop", ""
    busy = old
    PMsg "Pa", "", True
End Sub

Public Sub Do_lstPa_Click()
    If busy Then Exit Sub
    If Ctl("lstPa").ListIndex < 0 Then Exit Sub
    curPa = paRw(Ctl("lstPa").ListIndex)
End Sub

Public Function PcLastOf(ByVal aid As Long, ByVal eid As String) As Long
    Dim v As Variant, n As Long, r As Long
    n = LoadBlk(DbWb.Worksheets(SH_CO), v, 21)
    For r = 2 To n
        If VS(v, r, 2) = CStr(aid) Then
            If VS(v, r, 3) = eid Then PcLastOf = r
        End If
    Next r
End Function

Public Function Vechime(ByVal d1 As Date, ByVal d2 As Date) As String
    Dim m As Long, z As Long
    If d2 < d1 Then
        Vechime = "0 zile"
        Exit Function
    End If
    m = DateDiff("m", d1, d2)
    If DateAdd("m", m, d1) > d2 Then m = m - 1
    z = CLng(d2 - DateAdd("m", m, d1)) + 1
    Vechime = CStr(m \ 12) & " ani, " & CStr(m Mod 12) & " luni, " & CStr(z) & " zile"
End Function

Public Sub Do_btnPaEmit_Click()
    Dim aid As Long, er As Long, ws As Worksheet, d As Date, r As Long, an As Long, tip As String, nl As Long
    aid = SelAsId()
    If aid = 0 Then
        PMsg "Pa", "Selecteaza mai intai asociatia (bara de sus).", False
        Exit Sub
    End If
    er = PCboEmp("cboPaAng")
    If er = 0 Then
        PMsg "Pa", "Alege angajatul.", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtPaData"), d) Then
        PMsg "Pa", "Data eliberarii nu este valida (zz.ll.aaaa).", False
        Exit Sub
    End If
    tip = Ctl("cboPaTip").Text
    nl = 0
    If Left$(tip, 20) = "Adeverinta de venit " Then
        If Not IsInt(Gt("txtPaLuni")) Then
            PMsg "Pa", "Completeaza numarul de luni.", False
            Exit Sub
        End If
        nl = CLng(Gt("txtPaLuni"))
        If nl < 1 Or nl > 36 Then
            PMsg "Pa", "Numarul de luni trebuie sa fie intre 1 si 36.", False
            Exit Sub
        End If
    End If
    Set ws = DbWb.Worksheets(SH_AD)
    an = Year(d)
    r = LastRow(ws) + 1
    ws.Cells(r, 1).Value = NewId(ws)
    ws.Cells(r, 2).Value = aid
    ws.Cells(r, 3).Value = NextNo(SH_AD, aid, 4, 3, an, 0, "")
    ws.Cells(r, 4).Value = an
    ws.Cells(r, 5).Value = d
    ws.Cells(r, 5).NumberFormat = "dd.mm.yyyy"
    ws.Cells(r, 6).Value = CLng(CellD(DbWb.Worksheets(SH_AN), er, 1))
    ws.Cells(r, 7).Value = tip
    ws.Cells(r, 8).Value = Gt("txtPaScop")
    ws.Cells(r, 9).Value = nl
    RefreshPa
    DocAdev aid, r
    PMsg "Pa", "Adeverinta nr. " & CellS(ws, r, 3) & "/" & CellS(ws, r, 4) & " a fost inregistrata si este in foaia TIPAR_ADEVERINTA.", True
End Sub

Public Sub Do_btnPaRe_Click()
    If curPa = 0 Then
        PMsg "Pa", "Alege o adeverinta din lista.", False
        Exit Sub
    End If
    DocAdev SelAsId(), curPa
    PMsg "Pa", "Adeverinta este in foaia TIPAR_ADEVERINTA.", True
End Sub

Public Sub Do_btnPaAn_Click()
    If curPa = 0 Then
        PMsg "Pa", "Alege o adeverinta din lista.", False
        Exit Sub
    End If
    If MsgBox("Anulezi adeverinta selectata?", vbYesNo + vbQuestion, "Anulare") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_AD).Cells(curPa, 10).Value = "DA"
    RefreshPa
    PMsg "Pa", "Adeverinta a fost marcata ca anulata (numarul ramane in registru).", True
End Sub

Public Sub DocAdev(ByVal aid As Long, ByVal ar As Long)
    Dim wa As Worksheet, we As Worksheet, wc As Worksheet, wt As Worksheet, er As Long, r As Long, cr As Long, prev As Object
    Dim nm As String, s As String, tip As String, d As Date, di As Date, df As Date, nl As Long, cui As String
    Dim sv As Worksheet, v As Variant, n As Long, k As Long, j As Long, best As Long, x As Date, bx As Date, used() As Boolean
    Dim tb As Double, tn As Double, tc As Double, tcs As Double, ti As Double, cnt As Long, ok As Boolean
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    Set wa = DbWb.Worksheets(SH_AD)
    Set we = DbWb.Worksheets(SH_AN)
    Set wc = DbWb.Worksheets(SH_CO)
    er = PEmpRow(CLng(CellD(wa, ar, 6)))
    If er = 0 Then
        FastOff
        MsgBox "Angajatul nu mai exista.", vbExclamation
        Exit Sub
    End If
    nm = PEmpNm(er)
    tip = CellS(wa, ar, 7)
    CellDt wa, ar, 5, d
    nl = CLng(CellD(wa, ar, 9))
    cui = CellS(WsA(), AsRowOf(aid), 3)
    cr = PcLastOf(aid, CellS(we, er, 1))
    Set wt = PTipar("TIPAR_ADEVERINTA")
    PDocCols wt
    r = 1
    PLine wt, r, PAsNm(aid), True, 13
    PLine wt, r, AsInfo(aid), False, 9
    r = r + 2
    PLine wt, r, "ADEVERINTA", True, 16
    PLine wt, r, "Nr. " & CellS(wa, ar, 3) & "/" & CellS(wa, ar, 4) & " din " & FmtDt(d), True, 11
    If CellS(wa, ar, 10) <> "" Then PLine wt, r, "ANULATA", True, 12
    r = r + 1
    s = "Prin prezenta se adevereste ca " & PTitlu(CellS(we, er, 5)) & " " & nm
    If CellS(we, er, 5) <> "" Then s = s & ", CNP " & CellS(we, er, 5)
    If Left$(tip, 20) = "Adeverinta de salari" Then
        s = s & ", este angajat(a) al " & PAsNm(aid)
        If cui <> "" Then s = s & " (CUI " & cui & ")"
        s = s & ", cu sediul in " & PAsAdr(aid) & ", "
        If cr > 0 Then
            CellDt wc, cr, 9, di
            s = s & "in baza " & IIf(CellS(wc, cr, 4) = "MANDAT", "contractului de mandat nr. ", "contractului individual de munca nr. ") & CellS(wc, cr, 5) & "/" & CellS(wc, cr, 6) & " din " & DtTxt(wc, cr, 7) & ", incheiat pe durata " & LCase$(CellS(wc, cr, 8)) & ", incepand cu " & FmtDt(di)
        Else
            CellDt we, er, 11, di
            s = s & "incepand cu " & FmtDt(di)
        End If
        s = s & ", in functia de " & CellS(we, er, 10) & ", cu norma de " & CStr(CLng(CellD(we, er, 13))) & " ore pe zi, salariul de baza lunar brut fiind de " & Format$(CellD(we, er, 12), "0.00") & " lei."
        PLine wt, r, s, False, 11
        If CellS(we, er, 16) = "Incetat" Then
            If CellDt(we, er, 17, df) Then PLine wt, r, "Contractul a incetat la data de " & FmtDt(df) & ".", False, 11
        Else
            PLine wt, r, "La data eliberarii prezentei adeverinte, contractul este in derulare.", False, 11
        End If
    ElseIf Left$(tip, 20) = "Adeverinta de vechim" Then
        CellDt we, er, 11, di
        If CellS(we, er, 16) = "Incetat" And CellDt(we, er, 17, df) Then
            s = s & " a fost angajat(a) al " & PAsNm(aid) & " in perioada " & FmtDt(di) & " - " & FmtDt(df)
        Else
            df = d
            s = s & " este angajat(a) al " & PAsNm(aid) & " din data de " & FmtDt(di)
        End If
        s = s & ", in functia de " & CellS(we, er, 10) & ". Vechimea la asociatie este de " & Vechime(di, df) & " (la data de " & FmtDt(df) & ")."
        PLine wt, r, s, False, 11
    Else
        s = s & ", este angajat(a) al " & PAsNm(aid) & " in functia de " & CellS(we, er, 10) & ". Veniturile salariale realizate in ultimele luni calculate sunt:"
        PLine wt, r, s, False, 11
        r = r + 1
        wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Value = Array("Luna", "Brut (lei)", "CAS (lei)", "CASS (lei)", "Impozit (lei)", "Net (lei)")
        wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Font.Bold = True
        wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Interior.Color = RGB(221, 235, 247)
        k = r
        Set sv = DbWb.Worksheets(SH_SP)
        n = LoadBlk(sv, v, 20)
        ReDim used(0 To IIf(n > 1, n, 1))
        For j = 1 To nl
            best = 0
            For cr = 2 To n
                If Not used(cr) Then
                    If VS(v, cr, 1) = CStr(aid) Then
                        If VS(v, cr, 3) = CellS(we, er, 1) Then
                            If VDt(v, cr, 2, x) Then
                                If x <= d Then
                                    If best = 0 Then
                                        best = cr
                                        bx = x
                                    ElseIf x > bx Then
                                        best = cr
                                        bx = x
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next cr
            If best > 0 Then
                used(best) = True
                r = r + 1
                wt.Cells(r, 1).NumberFormat = "@"
                wt.Cells(r, 1).Value = Format$(bx, "mm.yyyy")
                wt.Cells(r, 2).Value = VD(v, best, 9)
                wt.Cells(r, 3).Value = VD(v, best, 12)
                wt.Cells(r, 4).Value = VD(v, best, 13)
                wt.Cells(r, 5).Value = VD(v, best, 16)
                wt.Cells(r, 6).Value = VD(v, best, 17)
                tb = tb + VD(v, best, 9)
                tc = tc + VD(v, best, 12)
                tcs = tcs + VD(v, best, 13)
                ti = ti + VD(v, best, 16)
                tn = tn + VD(v, best, 17)
                cnt = cnt + 1
            End If
        Next j
        r = r + 1
        wt.Cells(r, 1).Value = "TOTAL"
        wt.Cells(r, 2).Value = tb
        wt.Cells(r, 3).Value = tc
        wt.Cells(r, 4).Value = tcs
        wt.Cells(r, 5).Value = ti
        wt.Cells(r, 6).Value = tn
        wt.Range(wt.Cells(r, 1), wt.Cells(r, 6)).Font.Bold = True
        wt.Range(wt.Cells(k + 1, 2), wt.Cells(r, 6)).NumberFormat = "#,##0"
        wt.Range(wt.Cells(k, 1), wt.Cells(r, 6)).Borders.LineStyle = 1
        r = r + 1
        If cnt < nl Then PLine wt, r, "Pentru lunile nementionate statul de plata nu este calculat in evidenta (" & CStr(cnt) & " din " & CStr(nl) & " luni solicitate).", False, 9
    End If
    s = CellS(wa, ar, 8)
    If s <> "" Then
        r = r + 1
        PLine wt, r, "Prezenta s-a eliberat la cererea salariatului, pentru a-i servi la " & s & ".", False, 11
    End If
    r = r + 2
    PSign wt, r, "PRESEDINTE," & vbLf & RolName(aid, "pres") & vbLf & "Semnatura si stampila: ____________", "ADMINISTRATOR," & vbLf & RolName(aid, "adm") & vbLf & "Semnatura: ____________"
    PSetup wt, False, True
    PShow wt
    FastOff
    Exit Sub
eh:
    FastReset
    MsgBox "Eroare la generarea adeverintei: " & Err.Description, vbExclamation
End Sub
