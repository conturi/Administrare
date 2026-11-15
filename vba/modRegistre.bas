Attribute VB_Name = "modRegistre"
Option Explicit
Option Private Module

' ============================================================
'  Registre asociatie: mandate, procese-verbale, contracte
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

' ============================================================
'  Conducere, mandate, procese-verbale si corespondenta
' ============================================================

Public Function RgSheet(ByVal k As Long) As Worksheet
    Dim aid As Long, nm As String
    aid = SelAsId()
    nm = CellS(WsA(), AsRowOf(aid), 2)
    Select Case k
        Case 1
            Set RgSheet = EnsureRegSheet("MANDATE_" & aid, "MANDATE, ATESTAT, CAZIER SI GARANTII - " & nm, _
                Array("Persoana", "Functia (Presedinte / Comitet / Cenzor / Administrator)", "Inceput mandat", "Sfarsit mandat", "Cazier depus la (max 5 zile dupa AG)", "Atestat administrator valabil pana la", "Garantie cenzor (lei)", "Observatii"), _
                Array(30, 28, 14, 14, 16, 18, 14, 30), _
                "Art. 46: mandat maxim 4 ani; cazier in 5 zile de la AG; art. 60: garantie cenzor; art. 64: atestat valabil 4 ani. Din aceste date se calculeaza foaia TERMENE.")
        Case 2
            Set RgSheet = EnsureRegSheet("PV_" & aid, "REGISTRUL UNIC DE PROCESE-VERBALE (AG, comitet executiv, cenzori) - " & nm, _
                Array("Nr.", "Data sedintei", "Organ", "Convocare afisata la", "Prezenta / cvorum (%)", "Ordinea de zi si hotararile adoptate", "Hotarari afisate la", "Semnat de presedinte si cenzori", "Observatii"), _
                Array(6, 13, 20, 14, 14, 70, 13, 16, 24), _
                "Art. 16, 47-49, 55 Legea 196/2018: AG ordinara cel putin o data pe an (primul trimestru); comitetul se intruneste lunar; hotararile se afiseaza in 7 zile.")
        Case Else
            Set RgSheet = EnsureRegSheet("COR_" & aid, "REGISTRUL DE CORESPONDENTA (intrari / iesiri) - " & nm, _
                Array("Nr. inregistrare", "Data", "Sens", "Expeditor / destinatar", "Obiectul", "Rezolvare / raspuns trimis", "Data raspunsului", "Observatii"), _
                Array(14, 12, 10, 30, 40, 40, 14, 30), _
                "Registru intern de intrari si iesiri. Se completeaza din ecranul Conducere, mandate, procese-verbale si corespondenta.")
    End Select
End Function

Public Function RgLast(ByVal ws As Worksheet) As Long
    RgLast = LastRow(ws)
    If RgLast < 4 Then RgLast = 4
End Function

Public Function DtTxt(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim d As Date
    If CellDt(ws, r, c, d) Then
        DtTxt = Format$(d, "dd.mm.yyyy")
    Else
        DtTxt = CellS(ws, r, c)
    End If
End Function

Public Sub PutDt(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal t As String)
    Dim d As Date
    If Trim$(t) = "" Then
        ws.Cells(r, c).ClearContents
    Else
        If ParseDt(t, d) Then
            ws.Cells(r, c).Value = d
            ws.Cells(r, c).NumberFormat = "dd.mm.yyyy"
        End If
    End If
End Sub

Public Function DtBad(ByVal t As String) As Boolean
    Dim d As Date
    If Trim$(t) = "" Then Exit Function
    DtBad = Not ParseDt(t, d)
End Function

Public Sub RgMsg(ByVal nm As String, ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl(nm).ForeColor = RGB(0, 120, 0)
    Else
        Ctl(nm).ForeColor = RGB(160, 0, 0)
    End If
    Ctl(nm).Caption = t
End Sub

Public Sub SeedMandate(ByVal wm As Worksheet, ByVal aid As Long)
    Dim r As Long, v As Variant, k As Long, s As String, p As Long
    If CellS(wm, 5, 1) <> "" Then Exit Sub
    r = 5
    If RolGet(aid, "pres") <> "" Then
        wm.Cells(r, 1).Value = RolGet(aid, "pres")
        wm.Cells(r, 2).Value = "Presedinte"
        r = r + 1
    End If
    v = Split(RolGet(aid, "com"), ";")
    For k = 0 To UBound(v)
        s = Trim$(CStr(v(k)))
        If s <> "" Then
            p = InStr(s, "|")
            If p > 0 Then s = Left$(s, p - 1)
            wm.Cells(r, 1).Value = s
            wm.Cells(r, 2).Value = "Membru comitet executiv"
            r = r + 1
        End If
    Next k
    If RolGet(aid, "cen") <> "" Then
        wm.Cells(r, 1).Value = RolGet(aid, "cen")
        wm.Cells(r, 2).Value = "Cenzor"
        r = r + 1
    End If
    If RolGet(aid, "adm") <> "" Then
        wm.Cells(r, 1).Value = RolGet(aid, "adm")
        wm.Cells(r, 2).Value = "Administrator"
    End If
End Sub

Public Sub Do_btnRgSalv_Click()
    Select Case rgSub
        Case 1: SaveMd
        Case 2: SavePv
        Case 3: SaveCo
        Case Else
            Ctl("lbNt1").Caption = "Functia (aceasta pagina este informativa, nu are ce salva)"
    End Select
End Sub

' ---------- mandate ----------

Public Function MdStare(ByVal ws As Worksheet, ByVal r As Long) As String
    Dim d As Date, s As String, fn As String
    fn = CellS(ws, r, 2)
    If CellDt(ws, r, 4, d) Then
        If d < Date Then
            s = "Mandat expirat"
        ElseIf d < Date + 60 Then
            s = "Mandatul expira in curand"
        End If
    End If
    If CellS(ws, r, 5) = "" Then
        If s <> "" Then s = s & "; "
        s = s & "Cazier nedepus"
    End If
    If fn = "Administrator" Then
        If CellDt(ws, r, 6, d) Then
            If d < Date Then
                If s <> "" Then s = s & "; "
                s = s & "ATESTAT EXPIRAT"
            ElseIf d < Date + 90 Then
                If s <> "" Then s = s & "; "
                s = s & "Atestatul expira in curand"
            End If
        Else
            If s <> "" Then s = s & "; "
            s = s & "Atestat lipsa"
        End If
    End If
    If s = "" Then s = "In regula"
    MdStare = s
End Function

Public Sub RgLoadMd()
    Dim ws As Worksheet, r As Long, n As Long, i As Long, bad As Long, st As String
    Set ws = RgSheet(1)
    Ctl("lstMd").Clear
    n = RgLast(ws)
    i = 0
    For r = 5 To n
        If CellS(ws, r, 1) <> "" And i < 300 Then
            Ctl("lstMd").AddItem CellS(ws, r, 1)
            Ctl("lstMd").List(i, 1) = CellS(ws, r, 2)
            Ctl("lstMd").List(i, 2) = DtTxt(ws, r, 3)
            Ctl("lstMd").List(i, 3) = DtTxt(ws, r, 4)
            Ctl("lstMd").List(i, 4) = DtTxt(ws, r, 6)
            st = MdStare(ws, r)
            Ctl("lstMd").List(i, 5) = st
            If st <> "In regula" Then bad = bad + 1
            mdRw(i) = r
            i = i + 1
        End If
    Next r
    If i = 0 Then
        RgMsg "lblMdSum", "Nu este introdusa nicio persoana. Completeaza campurile de sus si apasa Salveaza.", False
    ElseIf bad > 0 Then
        RgMsg "lblMdSum", "ATENTIE: " & bad & " persoane au documente lipsa sau expirate (vezi coloana Stare documente).", False
    Else
        RgMsg "lblMdSum", "Toate persoanele din conducere au documentele in regula.", True
    End If
    MdClear
End Sub

Public Sub MdClear()
    mdSel = 0
    SetT "txtMdPers", ""
    Ctl("cboMdFunc").ListIndex = -1
    SetT "txtMdIn", ""
    SetT "txtMdSf", ""
    SetT "txtMdCaz", ""
    SetT "txtMdAt", ""
    SetT "txtMdGar", ""
    SetT "txtMdObs", ""
End Sub

Public Sub Do_btnMdNew_Click()
    Ctl("lstMd").ListIndex = -1
    MdClear
    RgMsg "lblMdMsg", "Completeaza datele noii persoane si apasa Salveaza.", True
End Sub

Public Sub Do_lstMd_Click()
    Dim i As Long, ws As Worksheet, r As Long, k As Long
    i = Ctl("lstMd").ListIndex
    If i < 0 Then Exit Sub
    r = mdRw(i)
    Set ws = RgSheet(1)
    mdSel = r
    SetT "txtMdPers", CellS(ws, r, 1)
    Ctl("cboMdFunc").ListIndex = -1
    For k = 0 To Ctl("cboMdFunc").ListCount - 1
        If Ctl("cboMdFunc").List(k) = CellS(ws, r, 2) Then Ctl("cboMdFunc").ListIndex = k
    Next k
    SetT "txtMdIn", DtTxt(ws, r, 3)
    SetT "txtMdSf", DtTxt(ws, r, 4)
    SetT "txtMdCaz", DtTxt(ws, r, 5)
    SetT "txtMdAt", DtTxt(ws, r, 6)
    SetT "txtMdGar", CellS(ws, r, 7)
    SetT "txtMdObs", CellS(ws, r, 8)
    RgMsg "lblMdMsg", "Modifica datele si apasa Salveaza.", True
End Sub

Public Sub SaveMd()
    Dim ws As Worksheet, r As Long, fn As String, aid As Long
    If Gt("txtMdPers") = "" Then
        RgMsg "lblMdMsg", "Scrie numele si prenumele persoanei.", False
        Exit Sub
    End If
    If Ctl("cboMdFunc").ListIndex < 0 Then
        RgMsg "lblMdMsg", "Alege functia.", False
        Exit Sub
    End If
    If DtBad(Gt("txtMdIn")) Or DtBad(Gt("txtMdSf")) Or DtBad(Gt("txtMdCaz")) Or DtBad(Gt("txtMdAt")) Then
        RgMsg "lblMdMsg", "Datele trebuie scrise zi.luna.an (ex. 15.03.2027).", False
        Exit Sub
    End If
    If Gt("txtMdGar") <> "" Then
        If Not IsNumeric(Replace(Gt("txtMdGar"), ",", ".")) Then
            RgMsg "lblMdMsg", "Garantia trebuie sa fie o suma (lei).", False
            Exit Sub
        End If
    End If
    aid = SelAsId()
    Set ws = RgSheet(1)
    fn = Ctl("cboMdFunc").Text
    If mdSel > 0 Then
        r = mdSel
    Else
        r = RgLast(ws) + 1
        If r < 5 Then r = 5
    End If
    ws.Cells(r, 1).Value = Gt("txtMdPers")
    ws.Cells(r, 2).Value = fn
    PutDt ws, r, 3, Gt("txtMdIn")
    PutDt ws, r, 4, Gt("txtMdSf")
    PutDt ws, r, 5, Gt("txtMdCaz")
    PutDt ws, r, 6, Gt("txtMdAt")
    If Gt("txtMdGar") = "" Then
        ws.Cells(r, 7).ClearContents
    Else
        ws.Cells(r, 7).Value = CDbl(Replace(Gt("txtMdGar"), ",", "."))
        ws.Cells(r, 7).NumberFormat = "#,##0.00"
    End If
    ws.Cells(r, 8).Value = Gt("txtMdObs")
    SyncLead aid, fn, Gt("txtMdPers")
    SaveData
    RgLoadMd
    RgMsg "lblMdMsg", "Salvat. Conducerea din pasul 3 al tabului Structura a fost actualizata.", True
End Sub

Public Sub SyncLead(ByVal aid As Long, ByVal fn As String, ByVal nm As String)
    Dim cur As String
    Select Case fn
        Case "Presedinte"
            WsA().Cells(AsRowOf(aid), 7).Value = nm
        Case "Administrator"
            SetPut aid, "rol_adm", nm
        Case "Cenzor"
            SetPut aid, "rol_cen", nm
        Case "Membru comitet executiv"
            cur = RolGet(aid, "com")
            If InStr(1, cur, nm, vbTextCompare) = 0 Then
                If cur <> "" Then cur = cur & ";"
                SetPut aid, "rol_com", cur & nm & "|"
            End If
    End Select
    RolLoad aid
    SetT "txtAsPres", CellS(WsA(), AsRowOf(aid), 7)
End Sub

Public Sub Do_btnMdDel_Click()
    Dim ws As Worksheet
    If mdSel = 0 Then
        RgMsg "lblMdMsg", "Alege din lista persoana pe care vrei sa o stergi.", False
        Exit Sub
    End If
    If MsgBox("Stergi definitiv inregistrarea " & Gt("txtMdPers") & "?", vbYesNo + vbExclamation, "Stergere") = vbNo Then Exit Sub
    Set ws = RgSheet(1)
    ws.Rows(mdSel).Delete
    SaveData
    RgLoadMd
    RgMsg "lblMdMsg", "Inregistrarea a fost stearsa.", True
End Sub

' ---------- procese-verbale ----------

Public Function PvWarn(ByVal organ As String, ByVal ds As String, ByVal cv As String, ByVal hf As String) As String
    Dim d As Date, c As Date, h As Date, s As String
    If Not ParseDt(ds, d) Then Exit Function
    If ParseDt(cv, c) Then
        If organ = "AG ordinara" Or organ = "AG extraordinara" Then
            If d - c < 10 And organ = "AG ordinara" Then s = "Convocarea AG se afiseaza cu cel putin 10 zile inainte (art. 47). "
        ElseIf organ = "Comitet executiv" Then
            If d - c < 5 Then s = "Comitetul se convoaca cu cel putin 5 zile inainte (art. 55). "
        End If
    End If
    If ParseDt(hf, h) Then
        If h - d > 7 Then s = s & "Hotararile se afiseaza in 7 zile (art. 49, 57). "
    End If
    PvWarn = s
End Function

Public Sub RgLoadPv()
    Dim ws As Worksheet, r As Long, n As Long, i As Long, d As Date, okAg As Boolean, dAg As Date, nxt As Long
    Set ws = RgSheet(2)
    Ctl("lstPv").Clear
    n = RgLast(ws)
    i = 0
    For r = 5 To n
        If (CellS(ws, r, 2) <> "" Or CellS(ws, r, 3) <> "" Or CellS(ws, r, 6) <> "") And i < 300 Then
            Ctl("lstPv").AddItem CellS(ws, r, 1)
            Ctl("lstPv").List(i, 1) = DtTxt(ws, r, 2)
            Ctl("lstPv").List(i, 2) = CellS(ws, r, 3)
            Ctl("lstPv").List(i, 3) = DtTxt(ws, r, 4)
            Ctl("lstPv").List(i, 4) = DtTxt(ws, r, 7)
            Ctl("lstPv").List(i, 5) = CellS(ws, r, 8)
            Ctl("lstPv").List(i, 6) = Replace(Replace(CellS(ws, r, 6), vbCr, " "), vbLf, " ")
            pvRw(i) = r
            If CellS(ws, r, 3) = "AG ordinara" Then
                If CellDt(ws, r, 2, d) Then
                    If Year(d) = Year(Date) Then
                        okAg = True
                        dAg = d
                    End If
                End If
            End If
            i = i + 1
        End If
    Next r
    If okAg Then
        RgMsg "lblPvAg", "Adunarea generala ordinara din " & Year(Date) & " a fost tinuta la " & Format$(dAg, "dd.mm.yyyy") & ".", True
    ElseIf Date > DateSerial(Year(Date), 3, 31) Then
        RgMsg "lblPvAg", "ATENTIE: adunarea generala ordinara din " & Year(Date) & " nu este inregistrata; termenul legal era 31.03." & Year(Date) & " (art. 47).", False
    Else
        RgMsg "lblPvAg", "Adunarea generala ordinara din " & Year(Date) & " nu este inca inregistrata; termen legal 31.03." & Year(Date) & " (art. 47).", False
    End If
    PvClear
End Sub

Public Sub PvClear()
    pvSel = 0
    SetT "txtPvData", ""
    Ctl("cboPvOrgan").ListIndex = -1
    SetT "txtPvConv", ""
    SetT "txtPvPrez", ""
    Ctl("cboPvSem").ListIndex = -1
    SetT "txtPvOrd", ""
    SetT "txtPvHot", ""
    SetT "txtPvObs", ""
End Sub

Public Sub Do_btnPvNew_Click()
    Ctl("lstPv").ListIndex = -1
    PvClear
    RgMsg "lblPvMsg", "Completeaza datele sedintei si apasa Salveaza.", True
End Sub

Public Sub Do_lstPv_Click()
    Dim i As Long, ws As Worksheet, r As Long, k As Long
    i = Ctl("lstPv").ListIndex
    If i < 0 Then Exit Sub
    r = pvRw(i)
    Set ws = RgSheet(2)
    pvSel = r
    SetT "txtPvData", DtTxt(ws, r, 2)
    Ctl("cboPvOrgan").ListIndex = -1
    For k = 0 To Ctl("cboPvOrgan").ListCount - 1
        If Ctl("cboPvOrgan").List(k) = CellS(ws, r, 3) Then Ctl("cboPvOrgan").ListIndex = k
    Next k
    SetT "txtPvConv", DtTxt(ws, r, 4)
    SetT "txtPvPrez", CellS(ws, r, 5)
    SetT "txtPvOrd", CellS(ws, r, 6)
    SetT "txtPvHot", DtTxt(ws, r, 7)
    Ctl("cboPvSem").ListIndex = -1
    For k = 0 To Ctl("cboPvSem").ListCount - 1
        If Ctl("cboPvSem").List(k) = CellS(ws, r, 8) Then Ctl("cboPvSem").ListIndex = k
    Next k
    SetT "txtPvObs", CellS(ws, r, 9)
    RgMsg "lblPvMsg", PvWarn(Ctl("cboPvOrgan").Text, Gt("txtPvData"), Gt("txtPvConv"), Gt("txtPvHot")), False
End Sub

Public Sub SavePv()
    Dim ws As Worksheet, r As Long, mx As Long, k As Long, w As String
    If DtBad(Gt("txtPvData")) Or Gt("txtPvData") = "" Then
        RgMsg "lblPvMsg", "Scrie data sedintei zi.luna.an (ex. 15.03.2027).", False
        Exit Sub
    End If
    If Ctl("cboPvOrgan").ListIndex < 0 Then
        RgMsg "lblPvMsg", "Alege organul care s-a intrunit.", False
        Exit Sub
    End If
    If DtBad(Gt("txtPvConv")) Or DtBad(Gt("txtPvHot")) Then
        RgMsg "lblPvMsg", "Datele de afisare trebuie scrise zi.luna.an.", False
        Exit Sub
    End If
    If Gt("txtPvPrez") <> "" Then
        If Not IsNumeric(Replace(Gt("txtPvPrez"), ",", ".")) Then
            RgMsg "lblPvMsg", "Prezenta se scrie ca procent (ex. 62).", False
            Exit Sub
        End If
    End If
    If Gt("txtPvOrd") = "" Then
        RgMsg "lblPvMsg", "Scrie ordinea de zi si hotararile adoptate.", False
        Exit Sub
    End If
    Set ws = RgSheet(2)
    If pvSel > 0 Then
        r = pvSel
    Else
        r = RgLast(ws) + 1
        If r < 5 Then r = 5
        For k = 5 To RgLast(ws)
            If IsNumeric(ws.Cells(k, 1).Value) Then
                If CLng(Val(ws.Cells(k, 1).Value)) > mx Then mx = CLng(Val(ws.Cells(k, 1).Value))
            End If
        Next k
        ws.Cells(r, 1).Value = mx + 1
    End If
    PutDt ws, r, 2, Gt("txtPvData")
    ws.Cells(r, 3).Value = Ctl("cboPvOrgan").Text
    PutDt ws, r, 4, Gt("txtPvConv")
    If Gt("txtPvPrez") = "" Then
        ws.Cells(r, 5).ClearContents
    Else
        ws.Cells(r, 5).Value = CDbl(Replace(Gt("txtPvPrez"), ",", "."))
    End If
    ws.Cells(r, 6).Value = Gt("txtPvOrd")
    PutDt ws, r, 7, Gt("txtPvHot")
    If Ctl("cboPvSem").ListIndex >= 0 Then
        ws.Cells(r, 8).Value = Ctl("cboPvSem").Text
    Else
        ws.Cells(r, 8).ClearContents
    End If
    ws.Cells(r, 9).Value = Gt("txtPvObs")
    w = PvWarn(Ctl("cboPvOrgan").Text, Gt("txtPvData"), Gt("txtPvConv"), Gt("txtPvHot"))
    SaveData
    RgLoadPv
    If w = "" Then
        RgMsg "lblPvMsg", "Salvat in registrul unic de procese-verbale.", True
    Else
        RgMsg "lblPvMsg", "Salvat. Atentie: " & w, False
    End If
End Sub

Public Sub Do_btnPvDel_Click()
    Dim ws As Worksheet
    If pvSel = 0 Then
        RgMsg "lblPvMsg", "Alege din lista sedinta pe care vrei sa o stergi.", False
        Exit Sub
    End If
    If MsgBox("Stergi definitiv inregistrarea din " & Gt("txtPvData") & "?", vbYesNo + vbExclamation, "Stergere") = vbNo Then Exit Sub
    Set ws = RgSheet(2)
    ws.Rows(pvSel).Delete
    SaveData
    RgLoadPv
    RgMsg "lblPvMsg", "Inregistrarea a fost stearsa.", True
End Sub

' ---------- corespondenta ----------

Public Sub RgLoadCo()
    Dim ws As Worksheet, r As Long, n As Long, i As Long, d As Date, dd As Date, st As String
    Set ws = RgSheet(3)
    Ctl("lstCo").Clear
    n = RgLast(ws)
    i = 0
    For r = 5 To n
        If CellS(ws, r, 1) <> "" And i < 300 Then
            Ctl("lstCo").AddItem CellS(ws, r, 1)
            Ctl("lstCo").List(i, 1) = DtTxt(ws, r, 2)
            Ctl("lstCo").List(i, 2) = CellS(ws, r, 3)
            Ctl("lstCo").List(i, 3) = CellS(ws, r, 4)
            Ctl("lstCo").List(i, 4) = CellS(ws, r, 5)
            Ctl("lstCo").List(i, 5) = DtTxt(ws, r, 7)
            st = ""
            If CellS(ws, r, 3) = "Intrare" And CellS(ws, r, 7) = "" Then
                If CellDt(ws, r, 2, d) Then
                    If Date - d > 30 Then
                        st = "Fara raspuns > 30 zile"
                    Else
                        st = "De raspuns"
                    End If
                End If
            ElseIf CellS(ws, r, 3) = "Intrare" Then
                st = "Rezolvata"
            End If
            Ctl("lstCo").List(i, 6) = st
            coRw(i) = r
            i = i + 1
        End If
    Next r
    CoClear
End Sub

Public Sub CoClear()
    coSel = 0
    SetT "txtCoNr", ""
    SetT "txtCoData", Format$(Date, "dd.mm.yyyy")
    Ctl("cboCoSens").ListIndex = -1
    SetT "txtCoPart", ""
    SetT "txtCoObj", ""
    SetT "txtCoRez", ""
    SetT "txtCoDr", ""
    SetT "txtCoObs", ""
End Sub

Public Sub Do_btnCoNew_Click()
    Ctl("lstCo").ListIndex = -1
    CoClear
    RgMsg "lblCoMsg", "Completeaza datele si apasa Salveaza. Numarul se da automat.", True
End Sub

Public Sub Do_lstCo_Click()
    Dim i As Long, ws As Worksheet, r As Long, k As Long
    i = Ctl("lstCo").ListIndex
    If i < 0 Then Exit Sub
    r = coRw(i)
    Set ws = RgSheet(3)
    coSel = r
    SetT "txtCoNr", CellS(ws, r, 1)
    SetT "txtCoData", DtTxt(ws, r, 2)
    Ctl("cboCoSens").ListIndex = -1
    For k = 0 To Ctl("cboCoSens").ListCount - 1
        If Ctl("cboCoSens").List(k) = CellS(ws, r, 3) Then Ctl("cboCoSens").ListIndex = k
    Next k
    SetT "txtCoPart", CellS(ws, r, 4)
    SetT "txtCoObj", CellS(ws, r, 5)
    SetT "txtCoRez", CellS(ws, r, 6)
    SetT "txtCoDr", DtTxt(ws, r, 7)
    SetT "txtCoObs", CellS(ws, r, 8)
    RgMsg "lblCoMsg", "Modifica datele si apasa Salveaza.", True
End Sub

Public Sub SaveCo()
    Dim ws As Worksheet, r As Long, d As Date, k As Long, cnt As Long, d2 As Date
    If Not ParseDt(Gt("txtCoData"), d) Then
        RgMsg "lblCoMsg", "Scrie data zi.luna.an (ex. 15.03.2027).", False
        Exit Sub
    End If
    If Ctl("cboCoSens").ListIndex < 0 Then
        RgMsg "lblCoMsg", "Alege daca este intrare sau iesire.", False
        Exit Sub
    End If
    If Gt("txtCoPart") = "" Or Gt("txtCoObj") = "" Then
        RgMsg "lblCoMsg", "Completeaza expeditorul / destinatarul si obiectul.", False
        Exit Sub
    End If
    If DtBad(Gt("txtCoDr")) Then
        RgMsg "lblCoMsg", "Data raspunsului trebuie scrisa zi.luna.an.", False
        Exit Sub
    End If
    Set ws = RgSheet(3)
    If coSel > 0 Then
        r = coSel
    Else
        r = RgLast(ws) + 1
        If r < 5 Then r = 5
        For k = 5 To RgLast(ws)
            If CellDt(ws, k, 2, d2) Then
                If Year(d2) = Year(d) Then cnt = cnt + 1
            End If
        Next k
        ws.Cells(r, 1).NumberFormat = "@"
        ws.Cells(r, 1).Value = CStr(cnt + 1) & "/" & CStr(Year(d))
    End If
    PutDt ws, r, 2, Gt("txtCoData")
    ws.Cells(r, 3).Value = Ctl("cboCoSens").Text
    ws.Cells(r, 4).Value = Gt("txtCoPart")
    ws.Cells(r, 5).Value = Gt("txtCoObj")
    ws.Cells(r, 6).Value = Gt("txtCoRez")
    PutDt ws, r, 7, Gt("txtCoDr")
    ws.Cells(r, 8).Value = Gt("txtCoObs")
    SaveData
    RgLoadCo
    RgMsg "lblCoMsg", "Salvat in registrul de corespondenta.", True
End Sub

Public Sub Do_btnCoDel_Click()
    Dim ws As Worksheet
    If coSel = 0 Then
        RgMsg "lblCoMsg", "Alege din lista inregistrarea pe care vrei sa o stergi.", False
        Exit Sub
    End If
    If MsgBox("Stergi definitiv inregistrarea " & Gt("txtCoNr") & "?", vbYesNo + vbExclamation, "Stergere") = vbNo Then Exit Sub
    Set ws = RgSheet(3)
    ws.Rows(coSel).Delete
    SaveData
    RgLoadCo
    RgMsg "lblCoMsg", "Inregistrarea a fost stearsa.", True
End Sub

' ---------- documente de adus pe functii ----------

Public Sub Do_cboNtF_Change()
    NtShow
End Sub

Public Sub NtShow()
    Dim fn As String, t As String, ws As Worksheet, r As Long, n As Long, key As String, st As String, any1 As Boolean
    fn = Ctl("cboNtF").Text
    If fn = "" Then
        Ctl("cboNtF").ListIndex = 0
        Exit Sub
    End If
    Select Case fn
        Case "Presedinte": key = "Presedinte"
        Case "Comitet executiv (membri)": key = "Membru comitet executiv"
        Case "Cenzor": key = "Cenzor"
        Case Else: key = "Administrator"
    End Select
    t = NtText(fn)
    Set ws = RgSheet(1)
    n = RgLast(ws)
    t = t & vbCrLf & "STAREA LA ZI (din tabelul de mandate):" & vbCrLf
    For r = 5 To n
        If CellS(ws, r, 2) = key And CellS(ws, r, 1) <> "" Then
            any1 = True
            t = t & " - " & CellS(ws, r, 1) & ": mandat " & DtTxt(ws, r, 3) & " - " & DtTxt(ws, r, 4) & "; cazier depus la " & DtTxt(ws, r, 5)
            If key = "Administrator" Then t = t & "; atestat valabil pana la " & DtTxt(ws, r, 6)
            If key = "Cenzor" Then t = t & "; garantie " & CellS(ws, r, 7)
            t = t & "  =>  " & MdStare(ws, r) & vbCrLf
        End If
    Next r
    If Not any1 Then t = t & " - Nicio persoana introdusa pentru aceasta functie (pagina 1, Conducere si mandate)." & vbCrLf
    t = t & vbCrLf & "Notele rezuma Legea 196/2018 si trebuie verificate cu textul in vigoare; nu inlocuiesc consultanta juridica."
    Ctl("txtNtText").Text = t
End Sub

Public Function NtText(ByVal fn As String) As String
    Dim t As String
    Select Case fn
        Case "Presedinte"
            t = "PRESEDINTELE ASOCIATIEI - ce trebuie sa aiba, sa completeze si sa afiseze" & vbCrLf & vbCrLf
            t = t & "A. La alegere (art. 46 si 56):" & vbCrLf
            t = t & " - Cazier judiciar din care sa reiasa ca nu are condamnari definitive pentru infractiuni economico-financiare. Se prezinta la adunarea generala sau comitetului executiv in 5 zile de la adunare, altfel alegerea se anuleaza (art. 46 alin. 8-9)." & vbCrLf
            t = t & " - Capacitate deplina de exercitiu (art. 27); nu este ruda pana la gradul III cu o persoana deja aleasa in conducere (art. 46 alin. 6); nu poate fi si cenzor (art. 46 alin. 5)." & vbCrLf
            t = t & " - Mandat de cel mult 4 ani, reinnoibil (art. 46 alin. 1); alegere cu majoritatea proprietarilor prezenti plus unu (art. 56 alin. 1). Procesul-verbal de alegere se trece in registrul unic de procese-verbale." & vbCrLf & vbCrLf
            t = t & "B. Pe durata mandatului:" & vbCrLf
            t = t & " - Adunarea generala ordinara se tine cel putin o data pe an, in primul trimestru (art. 47 alin. 1); convocarea se afiseaza cu cel putin 10 zile inainte, cu ordinea de zi (art. 47 alin. 4)." & vbCrLf
            t = t & " - Hotararile adunarii generale si ale comitetului se afiseaza in 7 zile (art. 49 alin. 7, art. 57)." & vbCrLf
            t = t & " - Raspunde in 10 zile la contestatiile privind lista de plata (art. 28 alin. 4)." & vbCrLf
            t = t & " - Tine si actualizeaza cartea tehnica si documentele imobilului (art. 57). Poate delega atributii cel mult 90 de zile pe an (art. 56 alin. 1)." & vbCrLf & vbCrLf
            t = t & "C. La incetarea mandatului:" & vbCrLf
            t = t & " - Proces-verbal de predare-primire a documentelor catre succesor (art. 55 alin. 6-7, art. 56 alin. 3)." & vbCrLf
        Case "Comitet executiv (membri)"
            t = "COMITETUL EXECUTIV - ce trebuie sa aiba, sa completeze si sa afiseze" & vbCrLf & vbCrLf
            t = t & "A. Componenta si alegere (art. 46 si 54):" & vbCrLf
            t = t & " - Presedintele plus un numar par de membri, cel mult 4 (art. 54 alin. 2)." & vbCrLf
            t = t & " - Fiecare membru: cazier judiciar fara condamnari definitive economico-financiare, depus in 5 zile de la adunare; capacitate deplina de exercitiu; mandat de cel mult 4 ani; nu este ruda pana la gradul III cu alt ales (art. 46)." & vbCrLf
            t = t & " - Incompatibilitati: administratorul, reprezentantii si rudele lui apropiate si cenzorul nu pot fi membri ai comitetului (art. 54 alin. 5)." & vbCrLf & vbCrLf
            t = t & "B. Pe durata mandatului:" & vbCrLf
            t = t & " - Se intruneste cel putin o data pe luna, cu convocare cu 5 zile inainte (art. 55 alin. 3)." & vbCrLf
            t = t & " - Hotararile se trec in registrul unic de procese-verbale si se afiseaza in 7 zile (art. 55 alin. 4)." & vbCrLf
            t = t & " - Pastreaza arhiva documentelor financiar-contabile si raspunde de ea (art. 55 alin. 1 lit. s)." & vbCrLf
            t = t & " - Primeste de la administrator atestatul si cazierul la angajare (art. 64 alin. 5)." & vbCrLf & vbCrLf
            t = t & "C. La schimbare:" & vbCrLf
            t = t & " - Predare-primire a documentelor cu proces-verbal semnat (art. 55 alin. 6-7)." & vbCrLf
        Case "Cenzor"
            t = "CENZORUL - ce trebuie sa aiba, sa completeze si sa afiseze" & vbCrLf & vbCrLf
            t = t & "A. Conditii si alegere (art. 46, 59, 60):" & vbCrLf
            t = t & " - Cazier judiciar fara condamnari definitive economico-financiare, depus in 5 zile de la adunare (art. 46)." & vbCrLf
            t = t & " - Persoana fizica: studii medii economice sau juridice, cel putin (art. 60 alin. 1). Societate: lucreaza in contabilitate, audit sau consultanta fiscala (art. 60 alin. 2)." & vbCrLf
            t = t & " - Numar impar de cenzori, cel mult 5 (art. 59 alin. 2). Incompatibil cu functia de presedinte sau membru al comitetului (art. 46 alin. 5, art. 54 alin. 5)." & vbCrLf
            t = t & " - Daca nu exista un membru potrivit, comitetul poate angaja un cenzor din afara, pe baza de contract (art. 46 alin. 2)." & vbCrLf
            t = t & " - Garantie de cel putin media lunara a cheltuielilor totale, daca adunarea generala hotaraste asa; se elibereaza dupa descarcare si incetarea contractului (art. 60 alin. 3-4)." & vbCrLf & vbCrLf
            t = t & "B. Pe durata mandatului:" & vbCrLf
            t = t & " - Raport trimestrial catre comitet si anual catre adunarea generala (art. 60 alin. 6, art. 61 lit. d)." & vbCrLf
            t = t & " - Rezultatul controalelor se trece in registrul unic de procese-verbale (art. 61 lit. e)." & vbCrLf
        Case Else
            t = "ADMINISTRATORUL - ce trebuie sa aiba, sa completeze si sa afiseze" & vbCrLf & vbCrLf
            t = t & "A. Acte de angajare (art. 10, 64, 68):" & vbCrLf
            t = t & " - Atestat de administrator, eliberat prin primar (art. 10), valabil 4 ani si reinnoibil (art. 64 alin. 10). Daca expira, este suspendat sau retras, nu mai poate administra (art. 64 alin. 11)." & vbCrLf
            t = t & " - Dosar catre comitet: atestatul si cazierul judiciar fara condamnari definitive economico-financiare (art. 64 alin. 5); la atestare se cere si cazier fiscal (art. 10 alin. 6)." & vbCrLf
            t = t & " - Contract de administrare in scris, cu plata (art. 2 lit. i, art. 64 alin. 4). Atestatul se afiseaza pe panou la data cand contractul produce efecte (art. 64 alin. 8)." & vbCrLf
            t = t & " - Asigurare de raspundere civila profesionala, pe cheltuiala lui, la cererea asociatiei (art. 68). Din garantie se pot retine paguburile cauzate (art. 67 alin. 4)." & vbCrLf & vbCrLf
            t = t & "B. Pe durata contractului:" & vbCrLf
            t = t & " - Contabilitate in partida simpla, separat pentru fiecare asociatie (art. 66). Nu foloseste fonduri fara hotarare scrisa a adunarii generale sau a comitetului (art. 66 alin. 2)." & vbCrLf
            t = t & " - Sumele incasate se depun in contul asociatiei in 24 de ore (art. 67 alin. 2). Chitante si evidente separate pentru fondul de reparatii, fondul de rulment si fondurile speciale (art. 71-73)." & vbCrLf
            t = t & " - Lista lunara de cheltuieli se afiseaza in 5 zile de la ultima factura (art. 66 alin. 1 lit. m); raport semestral catre structura de specialitate (lit. n)." & vbCrLf
            t = t & " - Excedentul sau deficitul se regleaza in 30 de zile de la constatare (art. 74)." & vbCrLf
            t = t & " - La cererea oricarui proprietar da datele si documentele privind contractul si platile (art. 66 alin. 1 lit. k)." & vbCrLf & vbCrLf
            t = t & "C. La incetarea contractului:" & vbCrLf
            t = t & " - In 5 zile preda documentele, bunurile, fondurile si situatia financiara prin proces-verbal vizat de presedinte si cenzor (art. 69); prezinta in 5 zile conturile fondurilor de reparatii si rulment (art. 71 alin. 5)." & vbCrLf
    End Select
    NtText = t
End Function

Public Sub LpMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblLpMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblLpMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblLpMsg").Caption = t
End Sub
