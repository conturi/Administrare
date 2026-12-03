Attribute VB_Name = "modStructura"
Option Explicit
Option Private Module

' ============================================================
'  Structura: blocuri, scari, IBAN, contoare, apometre
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

Public Sub ColHead(ByVal pg As Object, ByVal pfx As String, ByVal t As Single, ByVal l As Single, _
                    ByVal cap As String, ByVal w As Single)
    Dim c As Object
    hdN = hdN + 1
    If Len(cap) * 5.6 > w - 2 And InStr(cap, " ") > 0 Then
        Set c = MkLbl(pg, pfx & CStr(hdN), cap, l, t - 12, w, 24)
        c.WordWrap = True
    Else
        Set c = MkLbl(pg, pfx & CStr(hdN), cap, l, t, w, 12)
    End If
    c.Font.Bold = True
End Sub

Public Sub StMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblStMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblStMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblStMsg").Caption = t
    Ctl("lblCsMsg").ForeColor = Ctl("lblStMsg").ForeColor
    Ctl("lblCsMsg").Caption = t
End Sub

Public Sub FocusC(ByVal nm As String)
    On Error Resume Next
    Ctl(nm).SetFocus
    On Error GoTo 0
End Sub

Public Function IsInt(ByVal s As String) As Boolean
    Dim i As Long
    s = Trim$(s)
    If Len(s) = 0 Or Len(s) > 5 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    IsInt = True
End Function

Public Function MonthNameRo(ByVal m As Long) As String
    Dim mn As Variant
    mn = Array("Ianuarie", "Februarie", "Martie", "Aprilie", "Mai", "Iunie", "Iulie", "August", _
               "Septembrie", "Octombrie", "Noiembrie", "Decembrie")
    MonthNameRo = CStr(mn(m - 1))
End Function

Public Function LunaOf(ByVal aid As Long, ByRef d As Date) As Boolean
    Dim ar As Long, v As Variant
    ar = AsRowOf(aid)
    If ar = 0 Then Exit Function
    v = WsA().Cells(ar, 14).Value
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = v
        LunaOf = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 30000 Then
            d = CDate(CDbl(v))
            LunaOf = True
        End If
    End If
End Function

Public Function NrSt(ByVal aid As Long) As Long
    Dim ws As Worksheet, r As Long, n As Long, m As Long
    Set ws = DbWb.Worksheets(SH_S)
    n = LastRow(ws)
    ReDim stRw(0 To 0)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            ReDim Preserve stRw(0 To m)
            stRw(m) = r
            m = m + 1
        End If
    Next r
    NrSt = m
End Function

Public Function NrBl(ByVal aid As Long) As Long
    Dim ws As Worksheet, r As Long, n As Long, m As Long
    Set ws = DbWb.Worksheets(SH_B)
    n = LastRow(ws)
    ReDim blRw(0 To 0)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            ReDim Preserve blRw(0 To m)
            blRw(m) = r
            m = m + 1
        End If
    Next r
    NrBl = m
End Function

Public Function DefPrima(ByVal aid As Long, ByVal bl As String) As Long
    Dim ws As Worksheet, r As Long, n As Long, mx As Long, e As Long
    Set ws = DbWb.Worksheets(SH_S)
    n = LastRow(ws)
    mx = 0
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(bl) Then
                e = CLng(CellD(ws, r, 6)) + CLng(CellD(ws, r, 4)) - 1
                If e > mx Then mx = e
            End If
        End If
    Next r
    DefPrima = mx + 1
End Function

Public Sub SetPrimaDef()
    Dim aid As Long, bl As String
    aid = SelAsId()
    bl = Trim$(Ctl("cboStBloc").Text)
    If aid = 0 Or bl = "" Then
        SetT "txtPrima", "1"
    Else
        SetT "txtPrima", CStr(DefPrima(aid, bl))
    End If
End Sub

Public Sub RefreshSt()
    Dim aid As Long, ar As Long, i As Long, nb As Long, ns As Long, ws As Worksheet
    Dim tAp As Long, tSc As Long, tGar As Long, d As Date, old As Boolean, keep As String, hint As String
    Dim hasLuna As Boolean, hasSet As Boolean, hasCasa As Boolean, nbIb As Long
    old = busy
    busy = True
    keep = Trim$(Ctl("cboStBloc").Text)
    Ctl("lstBl").Clear
    Ctl("lstSc").Clear
    Ctl("cboStBloc").Clear
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblStAs").Caption = TextC("RefreshSt_001")
        Ctl("lblStHint").Caption = ""
        Ctl("lblStTot").Caption = ""
        RefreshIban
        Ctl("lblMb").Caption = ""
        busy = old
        Exit Sub
    End If
    ar = AsRowOf(aid)
    Ctl("lblStAs").Caption = "Asociatia: " & CellS(WsA(), ar, 2)
    hasLuna = LunaOf(aid, d)
    If hasLuna Then
        Ctl("cboLuna").ListIndex = Month(d) - 1
        SetT "txtAn", CStr(Year(d))
    Else
        If Ctl("cboLuna").ListIndex < 0 Then Ctl("cboLuna").ListIndex = Month(Date) - 1
        If Gt("txtAn") = "" Then SetT "txtAn", CStr(Year(Date))
    End If
    hasSet = (CellS(WsA(), ar, 15) <> "")
    If hasSet Then
        SetT "txtStGr", CellS(WsA(), ar, 16)
        SetT "txtStPct", CellS(WsA(), ar, 17)
        Ctl("chkPenFr").Value = PenFrIn(aid)
        SetT "txtStCap", CStr(PenCapPct(aid))
        SetT "txtStStop", CStr(PenStopD(aid))
    Else
        ' asociatie noua: valorile implicite afisate se si salveaza (lista si penalizarile le folosesc imediat)
        WsA().Cells(ar, 15).Value = 15
        WsA().Cells(ar, 16).Value = 0
        WsA().Cells(ar, 17).Value = 0.02
        SetT "txtStGr", "0"
        SetT "txtStPct", "0.02"
        Ctl("chkPenFr").Value = True
        SetT "txtStCap", "100"
        SetT "txtStStop", "0"
    End If
    If CellS(WsA(), ar, 22) <> "" Then
        SetT "txtStVr", CellS(WsA(), ar, 22)
    Else
        SetT "txtStVr", "5"
    End If
    If CellS(WsA(), ar, 23) <> "" Then
        SetT "txtStVc", CellS(WsA(), ar, 23)
    Else
        SetT "txtStVc", "4"
    End If
    If CellS(WsA(), ar, 24) <> "" Then
        SetT "txtStAv", CellS(WsA(), ar, 24)
    Else
        SetT "txtStAv", "90"
    End If
    ChSerLoad aid
    nb = NrBl(aid)
    Set ws = DbWb.Worksheets(SH_B)
    For i = 0 To nb - 1
        Ctl("lstBl").AddItem CellS(ws, blRw(i), 2)
        Ctl("cboStBloc").AddItem CellS(ws, blRw(i), 2)
    Next i
    If nb > 0 Then
        Ctl("cboStBloc").ListIndex = 0
        For i = 0 To nb - 1
            If Norm(Ctl("cboStBloc").List(i)) = Norm(keep) Then Ctl("cboStBloc").ListIndex = i
        Next i
    End If
    ns = NrSt(aid)
    Set ws = DbWb.Worksheets(SH_S)
    For i = 0 To ns - 1
        Ctl("lstSc").AddItem CellS(ws, stRw(i), 2)
        Ctl("lstSc").List(i, 1) = CellS(ws, stRw(i), 3)
        Ctl("lstSc").List(i, 2) = CStr(CLng(CellD(ws, stRw(i), 4)))
        Ctl("lstSc").List(i, 3) = CStr(CLng(CellD(ws, stRw(i), 5)))
        Ctl("lstSc").List(i, 4) = CStr(CLng(CellD(ws, stRw(i), 7)))
        If CellD(ws, stRw(i), 4) > 0 Then
            Ctl("lstSc").List(i, 5) = CStr(CLng(CellD(ws, stRw(i), 6))) & " - " & _
                CStr(CLng(CellD(ws, stRw(i), 6)) + CLng(CellD(ws, stRw(i), 4)) - 1)
        End If
        tAp = tAp + CLng(CellD(ws, stRw(i), 4))
        tSc = tSc + CLng(CellD(ws, stRw(i), 5))
        tGar = tGar + CLng(CellD(ws, stRw(i), 7))
    Next i
    Ctl("lblStTot").Caption = "Blocuri: " & nb & "  |  Scari: " & ns & "  |  Contoare generale: " & NrContoare(aid) & vbCr & _
        "Apartamente: " & tAp & "  |  Spatii comerciale: " & tSc & vbCr & _
        "Garaje / boxe: " & tGar & "  |  Total proprietati: " & (tAp + tSc + tGar)
    RefreshIban
    nbIb = Ctl("lstIb").ListCount
    hasCasa = (CellS(WsA(), ar, 21) <> "")
    If hasCasa Then
        SetT "txtCasa", Format$(CellD(WsA(), ar, 21), "0.00")
    Else
        SetT "txtCasa", ""
    End If
    ShowMb
    If nb = 0 Then
        hint = "Pasul 1: scrie blocurile asociatiei (de exemplu A1, A2, A3) si apasa Adauga bloc."
    ElseIf ns = 0 Then
        hint = TextC("RefreshSt_002")
    Else
        hint = TextC("RefreshSt_003")
    End If
    Ctl("lblStHint").Caption = hint
    SetPrimaDef
    busy = old
    If Ctl("frMc").Visible Then RefreshMc
End Sub

Public Function SaveMonth(ByVal quiet As Boolean) As Boolean
    Dim aid As Long, ar As Long, y As Long, m As Long
    aid = SelAsId()
    If aid = 0 Then
        LpMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Function
    End If
    If Ctl("cboLuna").ListIndex < 0 Then
        LpMsg "Alege luna cu care incepe lista de plata.", False
        Exit Function
    End If
    If Not IsInt(Gt("txtAn")) Then
        LpMsg "Anul trebuie sa fie un numar (de exemplu 2027).", False
        Exit Function
    End If
    y = CLng(Gt("txtAn"))
    If y < 2000 Or y > 2100 Then
        LpMsg "Anul trebuie sa fie intre 2000 si 2100.", False
        Exit Function
    End If
    m = Ctl("cboLuna").ListIndex + 1
    ar = AsRowOf(aid)
    WsA().Cells(ar, 14).Value = DateSerial(y, m, 1)
    WsA().Cells(ar, 14).NumberFormat = "[$-418]mmmm yyyy"
    RebuildIfAny aid
    RefreshSt
    If Not quiet Then LpMsg "Luna de inceput salvata: " & MonthNameRo(m) & " " & y & ".", True
    SaveMonth = True
End Function

Public Sub Do_btnBlAdd_Click()
    Dim aid As Long, parts() As String, i As Long, nm As String, wsb As Worksheet
    Dim nb As Long, k As Long, dup As Boolean, added As Long
    aid = SelAsId()
    If aid = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Gt("txtBloc") = "" Then
        StMsg "Scrie numele blocului (sau mai multe, separate prin virgula: A1, A2, A3).", False
        Exit Sub
    End If
    parts = Split(Gt("txtBloc"), ",")
    Set wsb = DbWb.Worksheets(SH_B)
    For i = 0 To UBound(parts)
        nm = Trim$(parts(i))
        If nm <> "" Then
            dup = False
            nb = LastRow(wsb)
            For k = 2 To nb
                If CellS(wsb, k, 1) = CStr(aid) Then
                    If Norm(CellS(wsb, k, 2)) = Norm(nm) Then dup = True
                End If
            Next k
            If Not dup Then
                wsb.Cells(nb + 1, 2).NumberFormat = "@"
                wsb.Cells(nb + 1, 1).Value = aid
                wsb.Cells(nb + 1, 2).Value = nm
                added = added + 1
            End If
        End If
    Next i
    SetT "txtBloc", ""
    RefreshSt
    If added > 0 Then
        StMsg added & " bloc(uri) adaugat(e).", True
    Else
        StMsg "Blocurile exista deja.", False
    End If
    FocusC "txtBloc"
End Sub

Public Sub Do_btnBlDel_Click()
    Dim aid As Long, i As Long, ws As Worksheet, r As Long, n As Long, nm As String
    i = Ctl("lstBl").ListIndex
    If i < 0 Then
        StMsg "Selecteaza un bloc din lista.", False
        Exit Sub
    End If
    aid = SelAsId()
    nm = Ctl("lstBl").List(i)
    Set ws = DbWb.Worksheets(SH_S)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(nm) Then
                StMsg "Blocul are scari. Sterge mai intai scarile lui.", False
                Exit Sub
            End If
        End If
    Next r
    If NrBl(aid) = 0 Then Exit Sub
    DbWb.Worksheets(SH_B).Rows(blRw(i)).Delete
    RefreshSt
    StMsg "Bloc sters.", True
End Sub

Public Sub Do_cboStBloc_Change()
    If busy Then Exit Sub
    SetPrimaDef
End Sub

' ------------------------------------------------------------
'  Generarea proprietatilor si a listei de plata
' ------------------------------------------------------------

Public Function KeyAp(ByVal aid As Long, ByVal bl As String, ByVal sc As String, ByVal ap As String) As String
    KeyAp = CStr(aid) & "|" & Norm(bl) & "|" & Norm(sc) & "|" & Norm(ap)
End Function

Public Function InKeys(ByVal keys As Collection, ByVal k As String) As Boolean
    Dim x As Variant
    On Error Resume Next
    x = keys(k)
    InKeys = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

Public Sub InitAptRow(ByVal ws As Worksheet, ByVal rr As Long, ByVal aid As Long, _
                       ByVal bl As String, ByVal sc As String, ByVal ap As String, ByVal tip As String)
    ws.Range(ws.Cells(rr, 3), ws.Cells(rr, 5)).NumberFormat = "@"
    ws.Range(ws.Cells(rr, 8), ws.Cells(rr, 9)).NumberFormat = "@"
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Formula = "=IFERROR(INDEX(" & SH_A & "!$B$2:$B$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0)),"""")"
    ws.Cells(rr, 3).Value = bl
    ws.Cells(rr, 4).Value = sc
    ws.Cells(rr, 5).Value = ap
    ws.Cells(rr, 12).Formula = "=IF(K" & rr & ">0,IFERROR(K" & rr & "/INDEX(" & SH_A & "!$M$2:$M$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0))*100,0),0)"
    ws.Cells(rr, 14).Formula = "=IF(M" & rr & "<>"""",M" & rr & ",L" & rr & ")"
    ws.Cells(rr, 16).Value = tip
    ws.Cells(rr, 18).Value = "Bransat"
    ws.Cells(rr, 11).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 12), ws.Cells(rr, 14)).NumberFormat = "0.0000"
End Sub

Public Sub Do_btnGen_Click()
    Dim aid As Long, ns As Long, i As Long, k As Long, wsS As Worksheet, wp As Worksheet
    Dim bl As String, sc As String, ap As String, tip As String, na As Long, nsc As Long, pr As Long, ng As Long
    Dim r As Long, n As Long, added As Long, keys As Collection, d As Date, ky As String, pv As Variant
    aid = SelAsId()
    If aid = 0 Then
        LpMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Not LunaOf(aid, d) Then
        If Not SaveMonth(True) Then
            LpMsg "Alege luna cu care incepe lista de plata ().", False
            Exit Sub
        End If
    End If
    ns = NrSt(aid)
    If ns = 0 Then
        LpMsg "Adauga mai intai cel putin o scara (tabul 2 Structura).", False
        Exit Sub
    End If
    Set wsS = DbWb.Worksheets(SH_S)
    Set wp = WsP()
    FastOn
    On Error GoTo eh
    Set keys = New Collection
    n = LastRow(wp)
    If n >= 2 Then
        pv = Blk(wp, n)
        For r = 2 To n
            If VS(pv, r, 1) = CStr(aid) Then
                ky = KeyAp(aid, VS(pv, r, 3), VS(pv, r, 4), VS(pv, r, 5))
                If Not InKeys(keys, ky) Then keys.Add 1, ky
            End If
        Next r
    End If
    For i = 0 To ns - 1
        bl = CellS(wsS, stRw(i), 2)
        sc = CellS(wsS, stRw(i), 3)
        na = CLng(CellD(wsS, stRw(i), 4))
        nsc = CLng(CellD(wsS, stRw(i), 5))
        pr = CLng(CellD(wsS, stRw(i), 6))
        ng = CLng(CellD(wsS, stRw(i), 7))
        For k = 1 To na + nsc + ng
            If k <= na Then
                ap = CStr(pr + k - 1)
                tip = "Apartament"
            ElseIf k <= na + nsc Then
                ap = "SC" & CStr(k - na)
                tip = "Spatiu comercial"
            Else
                ap = "G" & CStr(k - na - nsc)
                tip = "Garaj / boxa"
            End If
            ky = KeyAp(aid, bl, sc, ap)
            If Not InKeys(keys, ky) Then
                keys.Add 1, ky
                n = n + 1
                InitAptRow wp, n, aid, bl, sc, ap, tip
                added = added + 1
            End If
        Next k
    Next i
    RebuildLista aid
    On Error GoTo 0
    FastOff
    ListAp
    UpdateTot
    ReloadAsList
    busy = True
    FillBlocScara
    busy = False
    NewAp
    If added > 0 Then
        Msg added & " proprietati generate. Completeaza numele si suprafetele."
    Else
        Msg "Nicio proprietate noua. Lista de plata a fost actualizata."
    End If
    Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    Ctl("frLp").Visible = False
    Ctl("mpMain").Value = 2
    If apN > 0 Then
        i = NextIncomplete(-1)
        If i >= 0 Then ShowIdx i
    End If
    Exit Sub
eh:
    FastReset
    LpMsg "Eroare la generare: " & Err.Description, False
End Sub

Public Function SheetExists(ByVal nm As String) As Boolean
    Dim s As Object
    For Each s In DbWb.Worksheets
        If s.Name = nm Then
            SheetExists = True
            Exit Function
        End If
    Next s
End Function

Public Sub RebuildIfAny(ByVal aid As Long)
    If aid = 0 Then Exit Sub
    If SheetExists("LP_" & aid) Then RebuildLista aid
End Sub

Public Sub RebuildLista(ByVal aid As Long)
    Dim wl As Worksheet, wp As Worksheet, nm As String, i As Long, j As Long, m As Long, n As Long, r As Long
    Dim keys() As String, rws() As Long, tk As String, tr As Long
    Dim pv As Variant, arr() As Variant, d As Date, lunaTxt As String, prev As Object, ar As Long, last As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    nm = "LP_" & aid
    If Not SheetExists(nm) Then
        Set wl = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wl.Name = nm
    Else
        Set wl = DbWb.Worksheets(nm)
    End If
    wl.Cells.Clear
    Set wp = WsP()
    n = LastRow(wp)
    ReDim keys(0 To n)
    ReDim rws(0 To n)
    If n >= 2 Then pv = Blk(wp, n)
    For r = 2 To n
        If VS(pv, r, 1) = CStr(aid) Then
            keys(m) = SortKeyV(pv, r)
            rws(m) = r
            m = m + 1
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    ar = AsRowOf(aid)
    lunaTxt = ""
    If LunaOf(aid, d) Then lunaTxt = MonthNameRo(Month(d)) & " " & Year(d)
    wl.Cells(1, 1).Value = "LISTA DE PLATA - " & CellS(WsA(), ar, 2)
    wl.Cells(2, 1).Value = "Luna: " & lunaTxt
    wl.Cells(2, 4).Value = MbText(aid)
    wl.Cells(1, 1).Font.Bold = True
    wl.Cells(1, 1).Font.Size = 14
    wl.Cells(2, 1).Font.Bold = True
    If CellS(WsA(), ar, 15) <> "" Then
        wl.Cells(3, 1).Value = "Scadenta: " & CellS(WsA(), ar, 15) & " zile de la emitere   |   Perioada de gratie: " & _
            CellS(WsA(), ar, 16) & " zile   |   Penalitate restantieri: " & CellS(WsA(), ar, 17) & " % / zi"
    End If
    wl.Range("A4:S4").Value = Array("Nr.", "Bloc", "Scara", "Ap.", "Tip", "Proprietar", "Suprafata (mp)", _
        "Cota parte (%)", "Camere", "Incalzire", "Restanta preluata (lei)", "Penalitati preluate (lei)", _
        "Fond rulment achitat (lei)", "Fond reparatii achitat (lei)", "Alte fonduri achitate (lei)", "SET (mp)", _
        "Datorie luna curenta (lei)", "Fond rulment restant (lei)", "Fond reparatii restant (lei)")
    wl.Range("A4:S4").Font.Bold = True
    wl.Range("A4:S4").Interior.Color = RGB(31, 78, 121)
    wl.Range("A4:S4").Font.Color = RGB(255, 255, 255)
    wl.Range("A4:S4").WrapText = True
    wl.Range("B5:E" & (m + 5)).NumberFormat = "@"
    If m > 0 Then
        ReDim arr(1 To m, 1 To 19)
        For i = 1 To m
            r = rws(i - 1)
            arr(i, 1) = i
            arr(i, 2) = VS(pv, r, 3)
            arr(i, 3) = VS(pv, r, 4)
            arr(i, 4) = VS(pv, r, 5)
            arr(i, 5) = VS(pv, r, 16)
            arr(i, 6) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
            arr(i, 7) = VD(pv, r, 11)
            arr(i, 8) = VD(pv, r, 14)
            arr(i, 9) = VS(pv, r, 17)
            arr(i, 10) = VS(pv, r, 18)
            arr(i, 11) = VD(pv, r, 19)
            arr(i, 12) = VD(pv, r, 20)
            arr(i, 13) = VD(pv, r, 21)
            arr(i, 14) = VD(pv, r, 22)
            arr(i, 15) = VD(pv, r, 23)
            arr(i, 16) = VD(pv, r, 25)
            arr(i, 17) = VD(pv, r, 27)
            arr(i, 18) = VD(pv, r, 28)
            arr(i, 19) = VD(pv, r, 29)
        Next i
        wl.Range("A5").Resize(m, 19).Value = arr
        last = m + 4
        wl.Cells(last + 1, 6).Value = "TOTAL"
        wl.Cells(last + 1, 7).Formula = "=SUM(G5:G" & last & ")"
        wl.Cells(last + 1, 8).Formula = "=SUM(H5:H" & last & ")"
        For i = 11 To 15
            wl.Cells(last + 1, i).Formula = "=SUM(" & wl.Cells(5, i).Address(False, False) & ":" & _
                wl.Cells(last, i).Address(False, False) & ")"
        Next i
        wl.Cells(last + 1, 16).Formula = "=SUM(P5:P" & last & ")"
        For i = 17 To 19
            wl.Cells(last + 1, i).Formula = "=SUM(" & wl.Cells(5, i).Address(False, False) & ":" & _
                wl.Cells(last, i).Address(False, False) & ")"
        Next i
        wl.Range(wl.Cells(last + 1, 1), wl.Cells(last + 1, 19)).Font.Bold = True
        wl.Range("G5:G" & (last + 1)).NumberFormat = "0.00"
        wl.Range("H5:H" & (last + 1)).NumberFormat = "0.0000"
        wl.Range("K5:S" & (last + 1)).NumberFormat = "0.00"
        wl.Range("A4:S" & (last + 1)).Borders.LineStyle = 1
    End If
    wl.Columns(1).ColumnWidth = 6
    wl.Columns(2).ColumnWidth = 8
    wl.Columns(3).ColumnWidth = 8
    wl.Columns(4).ColumnWidth = 8
    wl.Columns(5).ColumnWidth = 17
    wl.Columns(6).ColumnWidth = 34
    wl.Columns(7).ColumnWidth = 14
    wl.Columns(8).ColumnWidth = 14
    wl.Columns(9).ColumnWidth = 9
    wl.Columns(10).ColumnWidth = 18
    wl.Range("K:O").ColumnWidth = 16
    wl.Columns(16).ColumnWidth = 12
    wl.Range("Q:S").ColumnWidth = 16
    DbWb.Activate: prev.Activate
    FastOff
    Exit Sub
eh:
    FastReset
    MsgRo "Eroare la refacerea listei de plata: " & Err.Description, vbExclamation
End Sub

' ------------------------------------------------------------
'  Completare rapida: urmatoarea proprietate necompletata
' ------------------------------------------------------------

Public Sub SetTip(ByVal v As String)
    Dim i As Long, old As Boolean
    old = busy
    busy = True
    Ctl("cboTip").ListIndex = 0
    For i = 0 To Ctl("cboTip").ListCount - 1
        If Norm(Ctl("cboTip").List(i)) = Norm(v) Then Ctl("cboTip").ListIndex = i
    Next i
    busy = old
End Sub

'  Ce lipseste unei proprietati (gol = completa). Pentru apartamente se cer si prenumele, numarul de camere
'  si numarul de persoane; la spatii comerciale / garaje doar numele si suprafata utila.
Public Function ApMissingV(ByRef v As Variant, ByVal r As Long) As String
    Dim s As String, ap As Boolean
    ap = (Norm(VS(v, r, 16)) = "apartament" Or VS(v, r, 16) = "")
    If VS(v, r, 6) = "" Then s = s & ", nume"
    If ap And VS(v, r, 7) = "" Then s = s & ", prenume"
    If VD(v, r, 11) <= 0 And Norm(VS(v, r, 16)) <> "garaj / boxa" Then s = s & ", suprafata utila"
    If ap And VS(v, r, 17) = "" Then s = s & ", numar camere"
    If ap And VS(v, r, 26) = "" Then s = s & ", numar persoane"
    If s <> "" Then s = Mid$(s, 3)
    ApMissingV = s
End Function

Public Function NextIncomplete(ByVal fromPos As Long) As Long
    Dim ws As Worksheet, i As Long, k As Long, v As Variant
    NextIncomplete = -1
    If apN = 0 Then Exit Function
    Set ws = WsP()
    v = Blk(ws, LastRow(ws))
    For k = 1 To apN
        i = (fromPos + k) Mod apN
        If ApMissingV(v, apRow(i)) <> "" Then
            NextIncomplete = i
            Exit Function
        End If
    Next k
End Function

Public Sub ShowIdx(ByVal i As Long)
    busy = True
    Ctl("lstAp").ListIndex = i
    busy = False
    ShowAp apRow(i)
    FocusC "txtNume"
End Sub

Public Sub GoNext(ByVal rr As Long)
    Dim p As Long, i As Long, nx As Long
    p = -1
    For i = 0 To apN - 1
        If apRow(i) = rr Then p = i
    Next i
    nx = NextIncomplete(p)
    If nx >= 0 Then
        ShowIdx nx
        Msg "Salvat. Urmatorul: bloc " & CellS(WsP(), apRow(nx), 3) & ", scara " & CellS(WsP(), apRow(nx), 4) & _
            ", apartament " & CellS(WsP(), apRow(nx), 5)
        Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    Else
        Msg "Salvat. Toate proprietatile sunt completate."
        Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    End If
End Sub

Public Sub Do_btnUrm_Click()
    Dim i As Long
    Dim ws As Worksheet, v As Variant, miss As String
    i = NextIncomplete(Ctl("lstAp").ListIndex)
    If i < 0 Then
        Msg "Nu exista proprietati necompletate (in lista afisata): toate au nume, prenume, suprafata utila, numar camere si numar persoane."
        Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    Else
        ShowIdx i
        Set ws = WsP()
        v = Blk(ws, LastRow(ws))
        miss = ApMissingV(v, apRow(i))
        Msg "De completat: " & miss & "."
        Select Case Split(miss, ",")(0)
            Case "prenume": FocusC "txtPren"
            Case "suprafata utila": FocusC "txtSup"
            Case "numar camere": FocusC "txtCam"
            Case "numar persoane": FocusC "txtPers"
        End Select
    End If
End Sub

' ------------------------------------------------------------
'  Date suplimentare: ajutatoare si setari de scadenta
' ------------------------------------------------------------

Public Sub SetInc(ByVal v As String)
    Dim i As Long, old As Boolean
    old = busy
    busy = True
    Ctl("cboInc").ListIndex = 0
    For i = 0 To Ctl("cboInc").ListCount - 1
        If Norm(Ctl("cboInc").List(i)) = Norm(v) Then Ctl("cboInc").ListIndex = i
    Next i
    busy = old
End Sub

Public Sub SetN(ByVal nm As String, ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    If CellS(ws, r, c) = "" Then
        SetT nm, ""
    Else
        SetT nm, NumTxt(CellD(ws, r, c))
    End If
End Sub

Public Function FinOk(ByVal nm As String, ByVal lbl As String) As Boolean
    If Gt(nm) = "" Then
        FinOk = True
    ElseIf IsNum(Gt(nm)) Then
        FinOk = True
    Else
        Msg lbl & ": introdu o suma (numar pozitiv, de exemplu 125.50 sau 125,50)."
    End If
End Function

Public Sub PutNum(ByVal ws As Worksheet, ByVal rr As Long, ByVal c As Long, ByVal nm As String)
    If Gt(nm) = "" Then
        ws.Cells(rr, c).ClearContents
    Else
        ws.Cells(rr, c).Value = ToD(Gt(nm))
    End If
End Sub

Public Sub Do_btnSet_Click()
    Dim aid As Long, ar As Long, g As Long, p As Double
    aid = SelAsId()
    If aid = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStGr")) Then
        StMsg "Perioada de gratie: introdu un numar intreg de zile (0 daca nu exista).", False
        Exit Sub
    End If
    g = CLng(Gt("txtStGr"))
    If g > 365 Then
        StMsg "Perioada de gratie este prea mare (maxim 365 zile).", False
        Exit Sub
    End If
    If Not IsNum(Gt("txtStPct")) Then
        StMsg "Penalitatea: introdu un procent pe zi (de exemplu 0.02).", False
        Exit Sub
    End If
    p = ToD(Gt("txtStPct"))
    If p > 0.2 Then
        StMsg "Penalitatea pe zi poate fi cel mult 0.2 % (limita legala).", False
        Exit Sub
    End If
    If Not IsNum(Gt("txtStCap")) Then
        StMsg TextC("Do_btnSet_Click_001"), False
        Exit Sub
    End If
    If ToD(Gt("txtStCap")) < 1 Or ToD(Gt("txtStCap")) > 100 Then
        StMsg "Plafonul penalizarii trebuie sa fie intre 1 si 100 % din datorie.", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStStop")) Then
        StMsg "Oprirea penalizarii: introdu un numar intreg de zile (0 = fara oprire).", False
        Exit Sub
    End If
    If CLng(Gt("txtStStop")) < 0 Or CLng(Gt("txtStStop")) > 3650 Then
        StMsg "Oprirea penalizarii trebuie sa fie intre 0 si 3650 de zile.", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStVr")) Or Not IsInt(Gt("txtStVc")) Or Not IsInt(Gt("txtStAv")) Then
        StMsg TextC("Do_btnSet_Click_002"), False
        Exit Sub
    End If
    If CLng(Gt("txtStVr")) < 1 Or CLng(Gt("txtStVr")) > 20 Or CLng(Gt("txtStVc")) < 1 Or CLng(Gt("txtStVc")) > 20 Then
        StMsg "Valabilitatea verificarii trebuie sa fie intre 1 si 20 ani.", False
        Exit Sub
    End If
    ar = AsRowOf(aid)
    WsA().Cells(ar, 22).Value = CLng(Gt("txtStVr"))
    WsA().Cells(ar, 23).Value = CLng(Gt("txtStVc"))
    WsA().Cells(ar, 24).Value = CLng(Gt("txtStAv"))
    WsA().Cells(ar, 16).Value = g
    WsA().Cells(ar, 17).Value = p
    WsA().Cells(ar, 17).NumberFormat = "0.0000"
    SetPut aid, "pen_fr", IIf(Ctl("chkPenFr").Value, "1", "0")
    SetPut aid, "pen_cap", Replace(CStr(ToD(Gt("txtStCap"))), ",", ".")
    SetPut aid, "pen_stop", CStr(CLng(Gt("txtStStop")))
    RebuildIfAny aid
    RefreshSt
    RefreshIn
    StMsg "Setari salvate: gratie " & g & " zile, penalitate " & p & " % / zi" & PenRuleTxt(aid) & "; verificare apometre " & Gt("txtStVr") & " / " & Gt("txtStVc") & " ani. Scadenta si termenele legale se seteaza in Avizier > Setari lista de plata.", True
End Sub

' ------------------------------------------------------------
'  CUI, IBAN, banci
' ------------------------------------------------------------

Public Function CuiOk(ByVal cui As String) As Boolean
    Dim body As String, i As Long, tot As Long, k As Variant, c As Long
    cui = CuiClean(cui)
    If Len(cui) < 2 Or Len(cui) > 10 Then Exit Function
    c = CLng(Right$(cui, 1))
    body = Right$("000000000" & Left$(cui, Len(cui) - 1), 9)
    k = Array(7, 5, 3, 2, 1, 7, 5, 3, 2)
    For i = 1 To 9
        tot = tot + CLng(Mid$(body, i, 1)) * CLng(k(i - 1))
    Next i
    tot = (tot * 10) Mod 11
    If tot = 10 Then tot = 0
    CuiOk = (tot = c)
End Function

Public Sub ShowCui()
    Dim s As String
    s = CuiClean(Gt("txtAsCui"))
    If Len(s) < 2 Then
        Ctl("lblCuiSt").Caption = ""
    ElseIf CuiOk(s) Then
        Ctl("lblCuiSt").ForeColor = RGB(0, 120, 0)
        Ctl("lblCuiSt").Caption = "Codul unic de inregistrare este valid (cifra de control corecta)"
    Else
        Ctl("lblCuiSt").ForeColor = RGB(190, 0, 0)
        Ctl("lblCuiSt").Caption = "ATENTIE: codul unic este invalid (cifra de control gresita)"
    End If
End Sub

Public Sub Do_txtAsCui_Change()
    If busy Then Exit Sub
    ShowCui
End Sub

Public Function IbClean(ByVal s As String) As String
    s = UCase$(Trim$(s))
    s = Replace(s, " ", "")
    s = Replace(s, "-", "")
    s = Replace(s, ".", "")
    IbClean = s
End Function

Public Function IbanOk(ByVal s As String) As Boolean
    Dim t As String, i As Long, ch As String, r As Long, v As String
    s = IbClean(s)
    If Len(s) < 15 Or Len(s) > 34 Then Exit Function
    If Left$(s, 2) = "RO" And Len(s) <> 24 Then Exit Function
    t = Mid$(s, 5) & Left$(s, 4)
    r = 0
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch >= "0" And ch <= "9" Then
            r = (r * 10 + CLng(ch)) Mod 97
        ElseIf ch >= "A" And ch <= "Z" Then
            v = CStr(Asc(ch) - 55)
            r = (r * 10 + CLng(Left$(v, 1))) Mod 97
            r = (r * 10 + CLng(Right$(v, 1))) Mod 97
        Else
            Exit Function
        End If
    Next i
    IbanOk = (r = 1)
End Function

Public Function BancaOf(ByVal iban As String) As String
    Dim cod As String
    iban = IbClean(iban)
    If Len(iban) < 8 Then Exit Function
    cod = Mid$(iban, 5, 4)
    Select Case cod
        Case "BTRL": BancaOf = "Banca Transilvania"
        Case "BRDE": BancaOf = "BRD - Groupe Societe Generale"
        Case "RNCB": BancaOf = "Banca Comerciala Romana (BCR)"
        Case "INGB": BancaOf = "ING Bank"
        Case "RZBR": BancaOf = "Raiffeisen Bank"
        Case "BACX": BancaOf = "UniCredit Bank"
        Case "CECE": BancaOf = "CEC Bank"
        Case "TREZ": BancaOf = "Trezoreria Statului"
        Case "PIRB": BancaOf = "First Bank"
        Case "BREL": BancaOf = "Libra Internet Bank"
        Case "OTPV": BancaOf = "OTP Bank Romania"
        Case "CARP": BancaOf = "Patria Bank"
        Case "BUCU": BancaOf = "Alpha Bank Romania"
        Case "UGBI": BancaOf = "Garanti BBVA"
        Case "BPOR": BancaOf = "Banca Romaneasca"
        Case "CITI": BancaOf = "Citibank Europe"
        Case Else: BancaOf = ""
    End Select
End Function

Public Sub IbMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblIbSt").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblIbSt").ForeColor = RGB(190, 0, 0)
    End If
    Ctl("lblIbSt").Caption = t
End Sub

Public Function AsIdCur() As String
    Dim a As Long
    a = SelAsId()
    If a = 0 Then
        AsIdCur = ""
    Else
        AsIdCur = CStr(a)
    End If
End Function

Public Function FirstIban(ByVal aid As Long) As String
    Dim ws As Worksheet, r As Long, n As Long
    Set ws = DbWb.Worksheets(SH_I)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            FirstIban = CellS(ws, r, 2)
            Exit Function
        End If
    Next r
End Function

Public Sub SyncFirstIban()
    Dim a As Long, ar As Long
    a = SelAsId()
    If a = 0 Then Exit Sub
    ar = AsRowOf(a)
    If ar = 0 Then Exit Sub
    WsA().Cells(ar, 10).Value = FirstIban(a)
End Sub

Public Sub DelRowsOf(ByVal shName As String, ByVal id As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(shName)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 1) = id Then ws.Rows(r).Delete
    Next r
End Sub

Public Function IbShort(ByVal s As String) As String
    If Len(s) > 12 Then
        IbShort = Left$(s, 4) & ".." & Right$(s, 6)
    Else
        IbShort = s
    End If
End Function

Public Sub RefreshIban()
    Dim old As Boolean, ws As Worksheet, r As Long, n As Long, m As Long, aid As String
    old = busy
    busy = True
    Ctl("lstIb").Clear
    ReDim ibRw(0 To 0)
    curIb = 0
    SetT "txtIban", ""
    SetT "txtIbBanca", ""
    SetT "txtIbDesc", ""
    SetT "txtCtSum", ""
    ibAuto = ""
    Ctl("lblIbSt").Caption = ""
    aid = AsIdCur()
    If aid <> "" Then
        Set ws = DbWb.Worksheets(SH_I)
        n = LastRow(ws)
        For r = 2 To n
            If CellS(ws, r, 1) = aid Then
                ReDim Preserve ibRw(0 To m)
                ibRw(m) = r
                Ctl("lstIb").AddItem CellS(ws, r, 3)
                Ctl("lstIb").List(m, 1) = IbShort(CellS(ws, r, 2))
                If CellS(ws, r, 5) <> "" Then Ctl("lstIb").List(m, 2) = Format$(CellD(ws, r, 5), "0.00")
                m = m + 1
            End If
        Next r
    End If
    ShowMb
    busy = old
End Sub

Public Sub ShowMb()
    Dim aid As String, ws As Worksheet, r As Long, n As Long, b As Double, c As Double, ar As Long
    aid = AsIdCur()
    If aid = "" Then
        Ctl("lblMb").Caption = ""
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_I)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = aid Then b = b + CellD(ws, r, 5)
    Next r
    ar = AsRowOf(SelAsId())
    If ar > 0 Then c = CellD(WsA(), ar, 21)
    Ctl("lblMb").Caption = "Banca: " & Format$(b, "0.00") & " | Casa: " & Format$(c, "0.00") & vbCr & _
        "TOTAL: " & Format$(b + c, "0.00") & " lei"
    OpRefresh
End Sub

Public Function MbText(ByVal aid As Long) As String
    Dim ws As Worksheet, r As Long, n As Long, b As Double, c As Double, ar As Long
    Set ws = DbWb.Worksheets(SH_I)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then b = b + CellD(ws, r, 5)
    Next r
    ar = AsRowOf(aid)
    If ar > 0 Then c = CellD(WsA(), ar, 21)
    MbText = "Mijloace banesti la inceput: banca " & Format$(b, "0.00") & " lei | casa " & _
        Format$(c, "0.00") & " lei | total " & Format$(b + c, "0.00") & " lei"
End Function

Public Sub SelIbRow(ByVal r As Long)
    Dim i As Long, old As Boolean
    For i = 0 To UBound(ibRw)
        If ibRw(i) = r Then
            old = busy
            busy = True
            Ctl("lstIb").ListIndex = i
            busy = False
            Do_lstIb_Click
            busy = old
            Exit For
        End If
    Next i
End Sub

Public Sub ShowIbSt()
    Dim s As String, b As String
    s = IbClean(Gt("txtIban"))
    If s = "" Then
        Ctl("lblIbSt").Caption = ""
    ElseIf Left$(s, 2) = "RO" And Len(s) < 24 Then
        IbMsg Len(s) & " / 24 caractere", True
        Ctl("lblIbSt").ForeColor = RGB(89, 89, 89)
    ElseIf IbanOk(s) Then
        b = BancaOf(s)
        If b <> "" Then
            IbMsg "IBAN valid - " & b, True
        Else
            IbMsg "IBAN valid - banca necunoscuta, completeaz-o manual", True
        End If
    Else
        IbMsg "ATENTIE: IBAN invalid (format sau cifra de control gresita)", False
    End If
End Sub

Public Sub Do_txtIban_Change()
    Dim s As String, b As String
    If busy Then Exit Sub
    ShowIbSt
    s = IbClean(Gt("txtIban"))
    If Len(s) >= 8 Then
        b = BancaOf(s)
        If Gt("txtIbBanca") = "" Or Gt("txtIbBanca") = ibAuto Then
            busy = True
            SetT "txtIbBanca", b
            busy = False
            ibAuto = b
        End If
    End If
End Sub

Public Sub Do_lstIb_Click()
    Dim i As Long, r As Long, ws As Worksheet
    If busy Then Exit Sub
    i = Ctl("lstIb").ListIndex
    If i < 0 Then Exit Sub
    r = ibRw(i)
    Set ws = DbWb.Worksheets(SH_I)
    curIb = r
    busy = True
    SetT "txtIban", CellS(ws, r, 2)
    SetT "txtIbBanca", CellS(ws, r, 3)
    SetT "txtIbDesc", CellS(ws, r, 4)
    If CellS(ws, r, 5) <> "" Then
        SetT "txtCtSum", Format$(CellD(ws, r, 5), "0.00")
    Else
        SetT "txtCtSum", ""
    End If
    ibAuto = BancaOf(CellS(ws, r, 2))
    busy = False
    ShowIbSt
End Sub

Public Function IbCheck(ByVal exceptRow As Long) As Boolean
    Dim s As String, ws As Worksheet, r As Long, n As Long, aid As String
    aid = AsIdCur()
    If aid = "" Then
        IbMsg "Selecteaza mai intai asociatia (pasul 1).", False
        Exit Function
    End If
    s = IbClean(Gt("txtIban"))
    If s = "" Then
        IbMsg "Introdu IBAN-ul.", False
        Exit Function
    End If
    If Not IbanOk(s) Then
        If MsgRo("ATENTIE: IBAN-ul " & s & " pare invalid (format sau cifra de control)." & vbCr & _
                  "Il salvezi oricum?", vbYesNo + vbExclamation, "IBAN invalid") = vbNo Then Exit Function
    End If
    Set ws = DbWb.Worksheets(SH_I)
    n = LastRow(ws)
    For r = 2 To n
        If r <> exceptRow And CellS(ws, r, 1) = aid Then
            If IbClean(CellS(ws, r, 2)) = s Then
                IbMsg "Acest IBAN exista deja la aceasta asociatie.", False
                Exit Function
            End If
        End If
    Next r
    IbCheck = True
End Function

Public Sub Do_btnIbAdd_Click()
    Dim ws As Worksheet, rr As Long
    If Not IbCheck(0) Then Exit Sub
    Set ws = DbWb.Worksheets(SH_I)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 2).NumberFormat = "@"
    ws.Cells(rr, 1).Value = CLng(AsIdCur())
    ws.Cells(rr, 2).Value = IbClean(Gt("txtIban"))
    ws.Cells(rr, 3).Value = Gt("txtIbBanca")
    ws.Cells(rr, 4).Value = Gt("txtIbDesc")
    SyncFirstIban
    RefreshIban
    IbMsg "IBAN adaugat. Poti adauga alt cont.", True
    FocusC "txtIban"
End Sub

Public Sub Do_btnIbUpd_Click()
    Dim ws As Worksheet
    If curIb = 0 Then
        IbMsg "Selecteaza mai intai un cont din lista.", False
        Exit Sub
    End If
    If Not IbCheck(curIb) Then Exit Sub
    Set ws = DbWb.Worksheets(SH_I)
    ws.Cells(curIb, 2).NumberFormat = "@"
    ws.Cells(curIb, 2).Value = IbClean(Gt("txtIban"))
    ws.Cells(curIb, 3).Value = Gt("txtIbBanca")
    ws.Cells(curIb, 4).Value = Gt("txtIbDesc")
    SyncFirstIban
    RefreshIban
    IbMsg "Cont modificat.", True
End Sub

Public Sub Do_btnIbDel_Click()
    If curIb = 0 Then
        IbMsg "Selecteaza mai intai un cont din lista.", False
        Exit Sub
    End If
    If MsgRo("Stergi contul " & Gt("txtIban") & "?", vbYesNo + vbQuestion, "Stergere cont") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_I).Rows(curIb).Delete
    SyncFirstIban
    RefreshIban
    IbMsg "Cont sters.", True
End Sub

Public Sub Do_btnCtSum_Click()
    Dim ws As Worksheet, r As Long
    If curIb = 0 Then
        IbMsg "Selecteaza mai intai un cont din lista.", False
        Exit Sub
    End If
    If Gt("txtCtSum") <> "" Then
        If Not IsNum(Gt("txtCtSum")) Then
            IbMsg "Introdu o suma (numar pozitiv, de exemplu 1250.50).", False
            Exit Sub
        End If
    End If
    If OpLocked(SelAsId()) Then
        IbMsg "Deschiderea este validata: sumele din conturi nu mai pot fi modificate.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_I)
    If Gt("txtCtSum") = "" Then
        ws.Cells(curIb, 5).ClearContents
    Else
        ws.Cells(curIb, 5).Value = ToD(Gt("txtCtSum"))
        ws.Cells(curIb, 5).NumberFormat = "0.00"
    End If
    r = curIb
    RefreshIban
    SelIbRow r
    IbMsg "Suma salvata pentru contul selectat.", True
    RebuildIfAny SelAsId()
End Sub

Public Sub Do_btnCasa_Click()
    Dim aid As Long, ar As Long
    aid = SelAsId()
    If aid = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    If Gt("txtCasa") <> "" Then
        If Not IsNum(Gt("txtCasa")) Then
            StMsg "Banii din casa: introdu o suma (numar pozitiv, 0 daca nu exista).", False
            Exit Sub
        End If
    End If
    If OpLocked(aid) Then
        StMsg "Deschiderea este validata: banii din casa nu mai pot fi modificati.", False
        Exit Sub
    End If
    ar = AsRowOf(aid)
    WsA().Cells(ar, 21).Value = ToD(Gt("txtCasa"))
    WsA().Cells(ar, 21).NumberFormat = "0.00"
    RebuildIfAny aid
    RefreshSt
    StMsg "Mijloace banesti salvate. Banii din casa: " & Format$(ToD(Gt("txtCasa")), "0.00") & " lei.", True
End Sub

' ------------------------------------------------------------
'  Contoare generale (panou in pagina Structura)
' ------------------------------------------------------------

Public Sub SnapNames(ByVal pg As Object, ByRef col As Collection)
    Dim c As Object
    Set col = New Collection
    For Each c In pg.Controls
        col.Add c.Name
    Next c
End Sub

Public Sub PageVis(ByVal col As Collection, ByVal vis As Boolean)
    Dim i As Long
    If col Is Nothing Then Exit Sub
    For i = 1 To col.Count
        Ctl(col(i)).Visible = vis
    Next i
End Sub

Public Function NrContoare(ByVal aid As Long) As Long
    Dim ws As Worksheet, r As Long, n As Long, m As Long
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then m = m + 1
    Next r
    NrContoare = m
End Function

Public Sub McMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblMcMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblMcMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblMcMsg").Caption = t
End Sub

Public Sub SetUm(ByVal tip As String)
    Dim u As String, i As Long, old As Boolean
    Select Case tip
        Case "Caldura": u = "Gcal"
        Case "Energie electrica": u = "kWh"
        Case "Apa rece", "Apa calda", "Gaz": u = "mc"
        Case Else: Exit Sub
    End Select
    old = busy
    busy = True
    For i = 0 To Ctl("cboMcUm").ListCount - 1
        If Ctl("cboMcUm").List(i) = u Then Ctl("cboMcUm").ListIndex = i
    Next i
    busy = old
End Sub

Public Sub SelCombo(ByVal nm As String, ByVal v As String, ByVal addIfMissing As Boolean)
    Dim i As Long, found As Boolean, old As Boolean
    old = busy
    busy = True
    For i = 0 To Ctl(nm).ListCount - 1
        If Norm(Ctl(nm).List(i)) = Norm(v) Then
            Ctl(nm).ListIndex = i
            found = True
        End If
    Next i
    If Not found And addIfMissing And v <> "" Then
        Ctl(nm).AddItem v
        Ctl(nm).ListIndex = Ctl(nm).ListCount - 1
    End If
    busy = old
End Sub

Public Sub AddUniq(ByVal nm As String, ByVal v As String)
    Dim i As Long
    If Trim$(v) = "" Then Exit Sub
    For i = 0 To Ctl(nm).ListCount - 1
        If Norm(Ctl(nm).List(i)) = Norm(v) Then Exit Sub
    Next i
    Ctl(nm).AddItem v
End Sub

Public Sub RefreshMc()
    Dim old As Boolean, aid As Long, ws As Worksheet, r As Long, n As Long, m As Long, i As Long
    Dim ns As Long, keepZ As String
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lstMcZ").Clear
    Ctl("lstMc").Clear
    ReDim mcRw(0 To 0)
    curMc = 0
    SetT "txtMcSerie", ""
    SetT "txtMcIdx", ""
    SetT "txtMcZ2", ""
    Ctl("lblMcMsg").Caption = ""
    If aid = 0 Then
        Ctl("lblMcTitle").Caption = "Contoare generale - selecteaza mai intai asociatia"
        busy = old
        Exit Sub
    End If
    Ctl("lblMcTitle").Caption = "Contoare generale - " & CellS(WsA(), AsRowOf(aid), 2)
    ns = NrSt(aid)
    Set ws = DbWb.Worksheets(SH_S)
    Ctl("lstMcZ").AddItem "Toata asociatia"
    For i = 0 To ns - 1
        Ctl("lstMcZ").AddItem "Bloc " & CellS(ws, stRw(i), 2) & " / Scara " & CellS(ws, stRw(i), 3)
    Next i
    Ctl("lstMcZ").AddItem "Spatii comune"
    Ctl("lstMcZ").AddItem "Garaje / boxe"
    Ctl("lstMcZ").Selected(0) = True
    zPrevAll = True
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            ReDim Preserve mcRw(0 To m)
            mcRw(m) = r
            Ctl("lstMc").AddItem CellS(ws, r, 2)
            Ctl("lstMc").List(m, 1) = CellS(ws, r, 3)
            Ctl("lstMc").List(m, 2) = CellS(ws, r, 4)
            Ctl("lstMc").List(m, 3) = CellS(ws, r, 5)
            Ctl("lstMc").List(m, 4) = CellS(ws, r, 6)
            AddUniq "cboMcTip", CellS(ws, r, 2)
            AddUniq "cboMcUm", CellS(ws, r, 5)
            m = m + 1
        End If
    Next r
    busy = old
End Sub

Public Sub SnapDiff(ByVal pg As Object, ByVal base As Collection, ByRef out As Collection)
    Dim c As Object, i As Long, f As Boolean
    Set out = New Collection
    For Each c In pg.Controls
        f = False
        For i = 1 To base.Count
            If base(i) = c.Name Then
                f = True
                Exit For
            End If
        Next i
        If Not f Then out.Add c.Name
    Next c
End Sub

Public Sub StViewBtns()
    If stView = 2 Then
        Ctl("btnStB").BackColor = RGB(31, 78, 121)
        Ctl("btnStB").ForeColor = RGB(255, 255, 255)
        Ctl("btnStA").BackColor = RGB(217, 217, 217)
        Ctl("btnStA").ForeColor = RGB(0, 0, 0)
    Else
        Ctl("btnStA").BackColor = RGB(31, 78, 121)
        Ctl("btnStA").ForeColor = RGB(255, 255, 255)
        Ctl("btnStB").BackColor = RGB(217, 217, 217)
        Ctl("btnStB").ForeColor = RGB(0, 0, 0)
    End If
End Sub

Public Sub SetStView(ByVal k As Long)
    If k = 2 And SelAsId() = 0 Then
        StMsg "Selecteaza mai intai asociatia (tabul 1, Asociatie).", False
        Exit Sub
    End If
    stView = k
    StViewBtns
    If k = 2 Then
        RefreshMc
        PageVis ncSt, False
        Ctl("frMc").Visible = True
        Ctl("frMc").ZOrder 0
    Else
        Ctl("frMc").Visible = False
        PageVis ncSt, True
        RefreshSt
    End If
End Sub

Public Sub Do_btnStA_Click()
    SetStView 1
End Sub

Public Sub Do_btnStB_Click()
    SetStView 2
End Sub

Public Function ZonaGet() As String
    Dim i As Long, t As String, lb As Object
    Set lb = Ctl("lstMcZ")
    If lb.ListCount = 0 Then Exit Function
    For i = 1 To lb.ListCount - 1
        If lb.Selected(i) Then
            If t <> "" Then t = t & "; "
            t = t & lb.List(i)
        End If
    Next i
    If Trim$(Gt("txtMcZ2")) <> "" Then
        If t <> "" Then t = t & "; "
        t = t & Trim$(Gt("txtMcZ2"))
    End If
    If t = "" And lb.Selected(0) Then t = "Toata asociatia"
    ZonaGet = t
End Function

Public Sub ZonaSet(ByVal z As String)
    Dim p() As String, i As Long, j As Long, found As Boolean, lb As Object, extra As String, old As Boolean
    old = busy
    busy = True
    Set lb = Ctl("lstMcZ")
    For i = 0 To lb.ListCount - 1
        lb.Selected(i) = False
    Next i
    p = Split(z, ";")
    For i = 0 To UBound(p)
        If Trim$(p(i)) <> "" Then
            found = False
            For j = 0 To lb.ListCount - 1
                If Norm(lb.List(j)) = Norm(Trim$(p(i))) Then
                    lb.Selected(j) = True
                    found = True
                End If
            Next j
            If Not found Then
                If extra <> "" Then extra = extra & "; "
                extra = extra & Trim$(p(i))
            End If
        End If
    Next i
    SetT "txtMcZ2", extra
    zPrevAll = lb.Selected(0)
    busy = old
End Sub

Public Sub ZonaFix()
    Dim i As Long, lb As Object, others As Boolean
    If busy Then Exit Sub
    Set lb = Ctl("lstMcZ")
    If lb.ListCount = 0 Then Exit Sub
    For i = 1 To lb.ListCount - 1
        If lb.Selected(i) Then others = True
    Next i
    If lb.Selected(0) And others Then
        busy = True
        If zPrevAll Then
            lb.Selected(0) = False
        Else
            For i = 1 To lb.ListCount - 1
                lb.Selected(i) = False
            Next i
        End If
        busy = False
    End If
    zPrevAll = lb.Selected(0)
End Sub

Public Sub Do_lstMcZ_Click()
    ZonaFix
End Sub

Public Sub Do_lstMcZ_Change()
    ZonaFix
End Sub

Public Sub Do_cboMcTip_Change()
    If busy Then Exit Sub
    SetUm Ctl("cboMcTip").Text
End Sub

Public Sub Do_lstMc_Click()
    Dim i As Long, r As Long, ws As Worksheet
    If busy Then Exit Sub
    i = Ctl("lstMc").ListIndex
    If i < 0 Then Exit Sub
    r = mcRw(i)
    Set ws = DbWb.Worksheets(SH_M)
    curMc = r
    SelCombo "cboMcTip", CellS(ws, r, 2), True
    ZonaSet CellS(ws, r, 3)
    SelCombo "cboMcUm", CellS(ws, r, 5), True
    busy = True
    SetT "txtMcSerie", CellS(ws, r, 4)
    SetT "txtMcIdx", CellS(ws, r, 6)
    busy = False
    McMsg "", True
End Sub

Public Function McCheck(ByVal exceptRow As Long) As Boolean
    Dim ws As Worksheet, r As Long, n As Long, aid As Long
    aid = SelAsId()
    If aid = 0 Then
        McMsg "Selecteaza mai intai asociatia.", False
        Exit Function
    End If
    If Trim$(Ctl("cboMcTip").Text) = "" Or ZonaGet() = "" Or Trim$(Ctl("cboMcUm").Text) = "" Then
        McMsg TextC("McCheck_001"), False
        Exit Function
    End If
    If Gt("txtMcIdx") <> "" Then
        If Not IsNum(Gt("txtMcIdx")) Then
            McMsg "Indexul initial trebuie sa fie un numar (de exemplu 1234.567).", False
            Exit Function
        End If
    End If
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    For r = 2 To n
        If r <> exceptRow And CellS(ws, r, 1) = CStr(aid) Then
            If Norm(CellS(ws, r, 2)) = Norm(Ctl("cboMcTip").Text) And _
               Norm(CellS(ws, r, 3)) = Norm(ZonaGet()) And _
               Norm(CellS(ws, r, 4)) = Norm(Gt("txtMcSerie")) Then
                McMsg "Exista deja un contor cu acelasi tip, zona si serie.", False
                Exit Function
            End If
        End If
    Next r
    McCheck = True
End Function

Public Sub McWrite(ByVal rr As Long)
    Dim ws As Worksheet
    Set ws = DbWb.Worksheets(SH_M)
    ws.Cells(rr, 4).NumberFormat = "@"
    ws.Cells(rr, 1).Value = SelAsId()
    ws.Cells(rr, 2).Value = Ctl("cboMcTip").Text
    ws.Cells(rr, 3).Value = ZonaGet()
    ws.Cells(rr, 4).Value = Gt("txtMcSerie")
    ws.Cells(rr, 5).Value = Ctl("cboMcUm").Text
    If Gt("txtMcIdx") = "" Then
        ws.Cells(rr, 6).ClearContents
    Else
        ws.Cells(rr, 6).Value = ToD(Gt("txtMcIdx"))
    End If
End Sub

Public Sub Do_btnMcAdd_Click()
    Dim ws As Worksheet
    If Not McCheck(0) Then Exit Sub
    Set ws = DbWb.Worksheets(SH_M)
    McWrite LastRow(ws) + 1
    RefreshMc
    McMsg "Contor adaugat. Poti adauga altul.", True
    FocusC "txtMcSerie"
End Sub

Public Sub Do_btnMcUpd_Click()
    If curMc = 0 Then
        McMsg "Selecteaza mai intai un contor din lista.", False
        Exit Sub
    End If
    If Not McCheck(curMc) Then Exit Sub
    McWrite curMc
    RefreshMc
    McMsg "Contor modificat.", True
End Sub

Public Sub Do_btnMcDel_Click()
    If curMc = 0 Then
        McMsg "Selecteaza mai intai un contor din lista.", False
        Exit Sub
    End If
    If MsgRo("Stergi contorul selectat?", vbYesNo + vbQuestion, "Stergere contor") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_M).Rows(curMc).Delete
    RefreshMc
    McMsg "Contor sters.", True
End Sub

Public Function ParseDt(ByVal t As String, ByRef d As Date) As Boolean
    Dim p() As String, dd As Long, mm As Long, yy As Long
    t = Replace(Replace(Replace(Trim$(t), "/", "."), "-", "."), ",", ".")
    p = Split(t, ".")
    If UBound(p) <> 2 Then Exit Function
    If Not IsInt(p(0)) Then Exit Function
    If Not IsInt(p(1)) Then Exit Function
    If Not IsInt(p(2)) Then Exit Function
    dd = CLng(p(0))
    mm = CLng(p(1))
    yy = CLng(p(2))
    If yy < 100 Then yy = yy + 2000
    If yy < 1990 Or yy > 2100 Or mm < 1 Or mm > 12 Or dd < 1 Or dd > 31 Then Exit Function
    d = DateSerial(yy, mm, dd)
    If Day(d) <> dd Then Exit Function
    ParseDt = True
End Function

Public Function CellDt(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByRef d As Date) As Boolean
    Dim v As Variant
    v = ws.Cells(r, c).Value
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        d = v
        CellDt = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 30000 Then
            d = CDate(CDbl(v))
            CellDt = True
        End If
    Else
        CellDt = ParseDt(CStr(v), d)
    End If
End Function

Public Function AoAni(ByVal aid As Long, ByVal tip As String) As Long
    Dim ar As Long, v As Long
    ar = AsRowOf(aid)
    If Norm(tip) = "apa calda" Then
        v = 4
        If ar > 0 Then
            If CellD(WsA(), ar, 23) > 0 Then v = CLng(CellD(WsA(), ar, 23))
        End If
    Else
        v = 5
        If ar > 0 Then
            If CellD(WsA(), ar, 22) > 0 Then v = CLng(CellD(WsA(), ar, 22))
        End If
    End If
    AoAni = v
End Function

Public Function AoAv(ByVal aid As Long) As Long
    Dim ar As Long
    AoAv = 90
    ar = AsRowOf(aid)
    If ar > 0 Then
        If CellS(WsA(), ar, 24) <> "" Then AoAv = CLng(CellD(WsA(), ar, 24))
    End If
End Function

Public Sub AoClass(ByVal aid As Long, ByVal nxt As Date, ByRef cls As Long, ByRef txt As String)
    Dim dz As Long
    dz = CLng(nxt - Date)
    If dz < 0 Then
        cls = 2
        txt = "EXPIRAT de " & (-dz) & " zile"
    ElseIf dz <= AoAv(aid) Then
        cls = 1
        txt = "scadent in " & dz & " zile"
    Else
        cls = 0
        txt = "OK (" & dz & " zile)"
    End If
End Sub

Public Sub AoRowInfo(ByVal aid As Long, ByVal ws As Worksheet, ByVal r As Long, ByRef lastD As Date, _
                      ByRef nxt As Date, ByRef cls As Long, ByRef txt As String)
    If Not CellDt(ws, r, 8, lastD) Then
        cls = 3
        txt = "fara data"
        nxt = 0
        Exit Sub
    End If
    nxt = DateAdd("yyyy", AoAni(aid, CellS(ws, r, 6)), lastD)
    AoClass aid, nxt, cls, txt
End Sub

Public Function KeyHit(ByVal ws As Worksheet, ByVal r As Long, ByVal aid As Long, _
                        ByVal b As String, ByVal sc As String, ByVal a As String) As Boolean
    If CellS(ws, r, 1) <> CStr(aid) Then Exit Function
    If Norm(CellS(ws, r, 2)) <> Norm(b) Then Exit Function
    If Norm(CellS(ws, r, 3)) <> Norm(sc) Then Exit Function
    If Norm(CellS(ws, r, 4)) <> Norm(a) Then Exit Function
    KeyHit = True
End Function

Public Sub AoStats(ByVal aid As Long, ByVal filt As Boolean, ByVal b As String, ByVal sc As String, ByVal a As String, _
                    ByRef n As Long, ByRef e As Long, ByRef w As Long, ByRef nd As Long)
    Dim ws As Worksheet, r As Long, m As Long, lastD As Date, nxt As Date, cls As Long, txt As String
    n = 0
    e = 0
    w = 0
    nd = 0
    Set ws = DbWb.Worksheets(SH_O)
    m = LastRow(ws)
    For r = 2 To m
        If CellS(ws, r, 1) = CStr(aid) Then
            If Not filt Or KeyHit(ws, r, aid, b, sc, a) Then
                n = n + 1
                AoRowInfo aid, ws, r, lastD, nxt, cls, txt
                If cls = 2 Then e = e + 1
                If cls = 1 Then w = w + 1
                If cls = 3 Then nd = nd + 1
            End If
        End If
    Next r
End Sub

Public Sub ShowApInfo()
    Dim n As Long, e As Long, w As Long, nd As Long, t As String, aid As Long, wp As Worksheet
    If curAp = 0 Then
        Ctl("lblApInfo").Caption = ""
        Exit Sub
    End If
    aid = SelAsId()
    Set wp = WsP()
    AoStats aid, True, CellS(wp, curAp, 3), CellS(wp, curAp, 4), CellS(wp, curAp, 5), n, e, w, nd
    If n = 0 Then
        Ctl("lblApInfo").ForeColor = RGB(89, 89, 89)
        Ctl("lblApInfo").Caption = "Fara apometre introduse"
        Exit Sub
    End If
    t = n & " apometre"
    If e > 0 Then t = t & " - " & e & " EXPIRAT(E)"
    If w > 0 Then t = t & " - " & w & " scadent(e) curand"
    If nd > 0 Then t = t & " - " & nd & " fara data"
    If e > 0 Then
        Ctl("lblApInfo").ForeColor = RGB(190, 0, 0)
    ElseIf w > 0 Then
        Ctl("lblApInfo").ForeColor = RGB(200, 110, 0)
    Else
        Ctl("lblApInfo").ForeColor = RGB(0, 120, 0)
        If nd = 0 Then t = t & " - verificari OK"
    End If
    Ctl("lblApInfo").Caption = t
End Sub

Public Sub AoMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblAoMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblAoMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblAoMsg").Caption = t
End Sub

Public Sub ShowAoUrm()
    Dim d As Date, nxt As Date, cls As Long, txt As String, aid As Long, ani As Long
    aid = SelAsId()
    If Gt("txtAoData") = "" Then
        Ctl("lblAoUrm").ForeColor = RGB(89, 89, 89)
        Ctl("lblAoUrm").Caption = "Introdu data ultimei verificari metrologice pentru a vedea scadenta urmatoarei."
        Exit Sub
    End If
    If Not ParseDt(Gt("txtAoData"), d) Then
        Ctl("lblAoUrm").ForeColor = RGB(190, 0, 0)
        Ctl("lblAoUrm").Caption = "Data invalida (foloseste formatul zz.ll.aaaa, de exemplu 15.03.2024)."
        Exit Sub
    End If
    ani = AoAni(aid, Ctl("cboAoTip").Text)
    nxt = DateAdd("yyyy", ani, d)
    AoClass aid, nxt, cls, txt
    Ctl("lblAoUrm").Caption = "Urmatoarea verificare: " & Format$(nxt, "dd.mm.yyyy") & " (valabilitate " & ani & " ani)" & vbCr & txt
    If cls = 2 Then
        Ctl("lblAoUrm").ForeColor = RGB(190, 0, 0)
    ElseIf cls = 1 Then
        Ctl("lblAoUrm").ForeColor = RGB(200, 110, 0)
    Else
        Ctl("lblAoUrm").ForeColor = RGB(0, 120, 0)
    End If
End Sub

Public Sub Do_txtAoData_Change()
    If busy Then Exit Sub
    ShowAoUrm
End Sub

Public Sub Do_cboAoTip_Change()
    If busy Then Exit Sub
    ShowAoUrm
End Sub

Public Sub RefreshAo()
    Dim old As Boolean, aid As Long, ws As Worksheet, r As Long, n As Long, m As Long
    Dim lastD As Date, nxt As Date, cls As Long, txt As String, wp As Worksheet
    old = busy
    busy = True
    aid = SelAsId()
    Set wp = WsP()
    aoB = CellS(wp, curAp, 3)
    aoS = CellS(wp, curAp, 4)
    aoA = CellS(wp, curAp, 5)
    ' apartamentul si proprietarul se vad in cele doua liste de alegere din dreapta
    Ctl("lblAoTitle").Caption = "Apometrele apartamentului " & aoA
    Dim dL As Date, cv As Variant, nc As Long, vV As Double, hV As Boolean, vN As Double, hN As Boolean
    AoEnsureIds
    If Ctl("cboAoLuna").ListCount = 0 Then AoLunaFill
    If Not ParseMon(Ctl("cboAoLuna").Text, dL) Then dL = DateSerial(Year(Date), Month(Date) - 1, 1)
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    Ctl("lstAo").Clear
    ReDim aoRw(0 To 0)
    curAo = 0
    SetT "txtAoNume", ""
    SetT "txtAoSerie", ""
    SetT "txtAoData", ""
    SetT "txtAoIdx", ""
    Ctl("lblAoMsg").Caption = ""
    Set ws = DbWb.Worksheets(SH_O)
    n = LastRow(ws)
    For r = 2 To n
        If KeyHit(ws, r, aid, aoB, aoS, aoA) Then
            ReDim Preserve aoRw(0 To m)
            aoRw(m) = r
            AoRowInfo aid, ws, r, lastD, nxt, cls, txt
            Ctl("lstAo").AddItem CellS(ws, r, 5)
            Ctl("lstAo").List(m, 1) = CellS(ws, r, 6)
            Ctl("lstAo").List(m, 2) = CellS(ws, r, 7)
            If cls <> 3 Then
                Ctl("lstAo").List(m, 3) = Format$(lastD, "dd.mm.yyyy")
                Ctl("lstAo").List(m, 4) = Format$(nxt, "dd.mm.yyyy")
            End If
            AoIdx cv, nc, aid, "M" & CellS(ws, r, 10), dL, CellS(ws, r, 9), vV, hV, vN, hN
            If hV Then Ctl("lstAo").List(m, 5) = Format$(vV, "0.000")
            If hN Then
                Ctl("lstAo").List(m, 6) = Format$(vN, "0.000")
                If hV Then Ctl("lstAo").List(m, 7) = Format$(vN - vV, "0.000")
            End If
            Ctl("lstAo").List(m, 8) = txt
            m = m + 1
        End If
    Next r
    ShowAoUrm
    busy = old
End Sub

Public Sub Do_btnApo_Click()
    If curAp = 0 Then
        Msg "Selecteaza sau salveaza mai intai apartamentul, apoi adauga apometrele."
        Exit Sub
    End If
    RefreshAo
    PageVis ncPr, False
    Ctl("frAo").Visible = True
    Ctl("frAo").ZOrder 0
End Sub

Public Sub Do_btnAoClose_Click()
    prSub = 1
    PrPaint
    Ctl("frAo").Visible = False
    PageVis ncPr, True
    Ctl("txtAsF").Visible = False
    SoldVis
    ShowApInfo
    UpdateTot
End Sub

Public Sub Do_lstAo_Click()
    Dim i As Long, r As Long, ws As Worksheet, d As Date
    If busy Then Exit Sub
    i = Ctl("lstAo").ListIndex
    If i < 0 Then Exit Sub
    r = aoRw(i)
    Set ws = DbWb.Worksheets(SH_O)
    curAo = r
    SelCombo "cboAoTip", CellS(ws, r, 6), False
    busy = True
    SetT "txtAoNume", CellS(ws, r, 5)
    SetT "txtAoSerie", CellS(ws, r, 7)
    If CellDt(ws, r, 8, d) Then
        SetT "txtAoData", Format$(d, "dd.mm.yyyy")
    Else
        SetT "txtAoData", ""
    End If
    SetT "txtAoIdx", CellS(ws, r, 9)
    busy = False
    ShowAoUrm
    AoMsg "", True
End Sub

Public Function AoCheck(ByVal exceptRow As Long) As Boolean
    Dim ws As Worksheet, r As Long, n As Long, aid As Long, d As Date
    aid = SelAsId()
    If Gt("txtAoNume") = "" Then
        AoMsg "Scrie o denumire pentru apometru (de exemplu Baie).", False
        Exit Function
    End If
    If Gt("txtAoData") <> "" Then
        If Not ParseDt(Gt("txtAoData"), d) Then
            AoMsg "Data ultimei verificari este invalida (zz.ll.aaaa).", False
            Exit Function
        End If
        If d > Date Then
            AoMsg "Data ultimei verificari nu poate fi in viitor.", False
            Exit Function
        End If
    End If
    If Gt("txtAoIdx") <> "" Then
        If Not IsNum(Gt("txtAoIdx")) Then
            AoMsg "Indexul initial trebuie sa fie un numar (de exemplu 125.340).", False
            Exit Function
        End If
    End If
    If Gt("txtAoSerie") <> "" Then
        Set ws = DbWb.Worksheets(SH_O)
        n = LastRow(ws)
        For r = 2 To n
            If r <> exceptRow And CellS(ws, r, 1) = CStr(aid) Then
                If Norm(CellS(ws, r, 7)) = Norm(Gt("txtAoSerie")) Then
                    AoMsg "Seria exista deja la un apometru (bloc " & CellS(ws, r, 2) & ", apartament " & CellS(ws, r, 4) & ").", False
                    Exit Function
                End If
            End If
        Next r
    End If
    AoCheck = True
End Function

Public Sub AoWrite(ByVal rr As Long)
    Dim ws As Worksheet, d As Date
    Set ws = DbWb.Worksheets(SH_O)
    ws.Range(ws.Cells(rr, 2), ws.Cells(rr, 4)).NumberFormat = "@"
    ws.Cells(rr, 7).NumberFormat = "@"
    ws.Cells(rr, 1).Value = SelAsId()
    ws.Cells(rr, 2).Value = aoB
    ws.Cells(rr, 3).Value = aoS
    ws.Cells(rr, 4).Value = aoA
    ws.Cells(rr, 5).Value = Gt("txtAoNume")
    ws.Cells(rr, 6).Value = Ctl("cboAoTip").Text
    ws.Cells(rr, 7).Value = Gt("txtAoSerie")
    If ParseDt(Gt("txtAoData"), d) Then
        ws.Cells(rr, 8).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rr, 8).Value = d
    Else
        ws.Cells(rr, 8).ClearContents
    End If
    If Gt("txtAoIdx") = "" Then
        ws.Cells(rr, 9).ClearContents
    Else
        ws.Cells(rr, 9).Value = ToD(Gt("txtAoIdx"))
    End If
    If CellS(ws, rr, 10) = "" Then ws.Cells(rr, 10).Value = AoNextId(ws)
End Sub

Public Sub Do_btnAoAdd_Click()
    If Not AoCheck(0) Then Exit Sub
    AoWrite LastRow(DbWb.Worksheets(SH_O)) + 1
    RefreshAo
    AoMsg "Apometru adaugat. Poti adauga altul.", True
    FocusC "txtAoNume"
End Sub

Public Sub Do_btnAoUpd_Click()
    If curAo = 0 Then
        AoMsg "Selecteaza mai intai un apometru din lista.", False
        Exit Sub
    End If
    If Not AoCheck(curAo) Then Exit Sub
    AoWrite curAo
    RefreshAo
    AoMsg "Apometru modificat.", True
End Sub

Public Sub Do_btnAoDel_Click()
    If curAo = 0 Then
        AoMsg "Selecteaza mai intai un apometru din lista.", False
        Exit Sub
    End If
    If MsgRo("Stergi apometrul selectat?", vbYesNo + vbQuestion, "Stergere apometru") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_O).Rows(curAo).Delete
    RefreshAo
    AoMsg "Apometru sters.", True
End Sub

Public Sub AoAddRow(ByVal ws As Worksheet, ByVal aid As Long, ByVal b As String, ByVal sc As String, ByVal a As String, ByVal nm As String, ByVal tip As String)
    Dim rr As Long
    rr = LastRow(ws) + 1
    ws.Range(ws.Cells(rr, 2), ws.Cells(rr, 4)).NumberFormat = "@"
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Value = b
    ws.Cells(rr, 3).Value = sc
    ws.Cells(rr, 4).Value = a
    ws.Cells(rr, 5).Value = nm
    ws.Cells(rr, 6).Value = tip
End Sub

Public Function AoDefName(ByVal k As Long, ByVal tot As Long) As String
    Select Case k
        Case 1
            AoDefName = "Baie"
        Case 2
            AoDefName = "Bucatarie"
        Case Else
            AoDefName = "Apometru " & k
    End Select
End Function

Public Sub Do_btnAoCreate_Click()
    Dim nr As Long, nc As Long, i As Long, ws As Worksheet, aid As Long
    If Gt("txtAoNR") <> "" Then
        If Not IsInt(Gt("txtAoNR")) Then
            AoMsg "Numarul de apometre de apa rece trebuie sa fie un numar intreg (0-10).", False
            Exit Sub
        End If
        nr = CLng(Gt("txtAoNR"))
    End If
    If Gt("txtAoNC") <> "" Then
        If Not IsInt(Gt("txtAoNC")) Then
            AoMsg "Numarul de apometre de apa calda trebuie sa fie un numar intreg (0-10).", False
            Exit Sub
        End If
        nc = CLng(Gt("txtAoNC"))
    End If
    If nr < 0 Or nr > 10 Or nc < 0 Or nc > 10 Then
        AoMsg "Numerele de apometre trebuie sa fie intre 0 si 10.", False
        Exit Sub
    End If
    If nr + nc = 0 Then
        AoMsg TextC("Do_btnAoCreate_Click_001"), False
        Exit Sub
    End If
    If Ctl("lstAo").ListCount > 0 Then
        If MsgRo("Apartamentul are deja " & Ctl("lstAo").ListCount & " apometre. Creez inca " & (nr + nc) & "?", vbYesNo + vbQuestion, "Creeaza apometre") = vbNo Then Exit Sub
    End If
    aid = SelAsId()
    Set ws = DbWb.Worksheets(SH_O)
    For i = 1 To nr
        AoAddRow ws, aid, aoB, aoS, aoA, AoDefName(i, nr), "Apa rece"
    Next i
    For i = 1 To nc
        AoAddRow ws, aid, aoB, aoS, aoA, AoDefName(i, nc), "Apa calda"
    Next i
    RefreshAo
    SetT "txtAoNR", ""
    SetT "txtAoNC", ""
    AoMsg (nr + nc) & TextC("Do_btnAoCreate_Click_002"), True
End Sub

Public Sub Do_btnAoCopy_Click()
    Dim n As Long, i As Long, aid As Long, ws As Worksheet, wp As Worksheet, v As Variant, np As Long, r As Long
    Dim nm() As String, tp() As String, has As Collection, ky As String, copied As Long, wo As Worksheet, mo As Long
    n = Ctl("lstAo").ListCount
    If n = 0 Then
        AoMsg "Apartamentul acesta nu are apometre de copiat. Creeaza-le mai intai.", False
        Exit Sub
    End If
    aid = SelAsId()
    Set wo = DbWb.Worksheets(SH_O)
    ReDim nm(0 To n - 1)
    ReDim tp(0 To n - 1)
    For i = 0 To n - 1
        nm(i) = CellS(wo, aoRw(i), 5)
        tp(i) = CellS(wo, aoRw(i), 6)
    Next i
    If MsgRo("Copiez cele " & n & TextC("Do_btnAoCopy_Click_001"), vbYesNo + vbQuestion, "Copiaza apometre") = vbNo Then Exit Sub
    Set has = New Collection
    mo = LastRow(wo)
    On Error Resume Next
    For r = 2 To mo
        If CellS(wo, r, 1) = CStr(aid) Then
            ky = Norm(CellS(wo, r, 2)) & "|" & Norm(CellS(wo, r, 3)) & "|" & Norm(CellS(wo, r, 4))
            has.Add 1, ky
        End If
    Next r
    On Error GoTo 0
    Set wp = WsP()
    np = LastRow(wp)
    FastOn
    For r = 2 To np
        If CellS(wp, r, 1) = CStr(aid) Then
            ky = Norm(CellS(wp, r, 3)) & "|" & Norm(CellS(wp, r, 4)) & "|" & Norm(CellS(wp, r, 5))
            If ky <> Norm(aoB) & "|" & Norm(aoS) & "|" & Norm(aoA) Then
                If Not InKeys(has, ky) Then
                    For i = 0 To n - 1
                        AoAddRow wo, aid, CellS(wp, r, 3), CellS(wp, r, 4), CellS(wp, r, 5), nm(i), tp(i)
                    Next i
                    copied = copied + 1
                End If
            End If
        End If
    Next r
    FastOff
    RefreshAo
    If copied = 0 Then
        AoMsg "Toate celelalte apartamente au deja apometre; nu am copiat nimic.", True
    Else
        AoMsg "Apometrele au fost copiate la " & copied & " apartamente. Completeaza apoi seria si indexul initial pentru fiecare.", True
    End If
End Sub

Public Sub RenameApo(ByVal aid As Long, ByVal ob As String, ByVal os As String, ByVal oa As String, _
                      ByVal nb As String, ByVal ns As String, ByVal na As String)
    Dim ws As Worksheet, r As Long, n As Long
    Set ws = DbWb.Worksheets(SH_O)
    n = LastRow(ws)
    For r = 2 To n
        If KeyHit(ws, r, aid, ob, os, oa) Then
            ws.Range(ws.Cells(r, 2), ws.Cells(r, 4)).NumberFormat = "@"
            ws.Cells(r, 2).Value = nb
            ws.Cells(r, 3).Value = ns
            ws.Cells(r, 4).Value = na
        End If
    Next r
End Sub

Public Sub DelApoOf(ByVal aid As Long, ByVal b As String, ByVal sc As String, ByVal a As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_O)
    For r = LastRow(ws) To 2 Step -1
        If KeyHit(ws, r, aid, b, sc, a) Then ws.Rows(r).Delete
    Next r
End Sub

Public Sub Do_btnAoRap_Click()
    Dim aid As Long, ws As Worksheet, wp As Worksheet, wr As Worksheet, r As Long, n As Long, m As Long, i As Long, j As Long
    Dim keys() As Double, rws() As Long, tk As Double, tr As Long, lastD As Date, nxt As Date, cls As Long, txt As String
    Dim arr() As Variant, rp As Long, np As Long, own As String, nE As Long, nW As Long, ar As Long, prev As Object
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    Application.ScreenUpdating = False
    DbWb.Activate
    Set prev = ActiveSheet
    Set ws = DbWb.Worksheets(SH_O)
    Set wp = WsP()
    n = LastRow(ws)
    np = LastRow(wp)
    ReDim keys(0 To 0)
    ReDim rws(0 To 0)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            ReDim Preserve keys(0 To m)
            ReDim Preserve rws(0 To m)
            AoRowInfo aid, ws, r, lastD, nxt, cls, txt
            If cls = 3 Then
                keys(m) = 1000000#
            Else
                keys(m) = CDbl(nxt)
            End If
            rws(m) = r
            m = m + 1
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    If Not SheetExists("RAPORT_APOMETRE") Then
        Set wr = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wr.Name = "RAPORT_APOMETRE"
    Else
        Set wr = DbWb.Worksheets("RAPORT_APOMETRE")
    End If
    wr.Cells.Clear
    ar = AsRowOf(aid)
    wr.Cells(1, 1).Value = "RAPORT VERIFICARI METROLOGICE APOMETRE - " & CellS(WsA(), ar, 2)
    wr.Cells(1, 1).Font.Bold = True
    wr.Cells(1, 1).Font.Size = 14
    wr.Range("A4:K4").Value = Array("Bloc", "Scara", "Ap.", "Proprietar", "Apometru", "Tip", "Serie", _
        "Ultima verificare", "Urmatoarea verificare", "Zile ramase", "Stare")
    wr.Range("A4:K4").Font.Bold = True
    wr.Range("A4:K4").Interior.Color = RGB(31, 78, 121)
    wr.Range("A4:K4").Font.Color = RGB(255, 255, 255)
    wr.Range("A5:C" & (m + 5)).NumberFormat = "@"
    wr.Range("G5:G" & (m + 5)).NumberFormat = "@"
    If m > 0 Then
        ReDim arr(1 To m, 1 To 11)
        For i = 1 To m
            r = rws(i - 1)
            AoRowInfo aid, ws, r, lastD, nxt, cls, txt
            own = ""
            For rp = 2 To np
                If KeyHit(wp, rp, aid, CellS(ws, r, 2), CellS(ws, r, 3), CellS(ws, r, 4)) Then
                    own = Trim$(CellS(wp, rp, 6) & " " & CellS(wp, rp, 7))
                    Exit For
                End If
            Next rp
            arr(i, 1) = CellS(ws, r, 2)
            arr(i, 2) = CellS(ws, r, 3)
            arr(i, 3) = CellS(ws, r, 4)
            arr(i, 4) = own
            arr(i, 5) = CellS(ws, r, 5)
            arr(i, 6) = CellS(ws, r, 6)
            arr(i, 7) = CellS(ws, r, 7)
            If cls <> 3 Then
                arr(i, 8) = Format$(lastD, "dd.mm.yyyy")
                arr(i, 9) = Format$(nxt, "dd.mm.yyyy")
                arr(i, 10) = CLng(nxt - Date)
            End If
            arr(i, 11) = txt
            If cls = 2 Then
                nE = nE + 1
                wr.Range(wr.Cells(i + 4, 1), wr.Cells(i + 4, 11)).Interior.Color = RGB(255, 199, 206)
            ElseIf cls = 1 Then
                nW = nW + 1
                wr.Range(wr.Cells(i + 4, 1), wr.Cells(i + 4, 11)).Interior.Color = RGB(255, 235, 156)
            End If
        Next i
        wr.Range("A5").Resize(m, 11).Value = arr
        wr.Range("A4:K" & (m + 4)).Borders.LineStyle = 1
    End If
    wr.Cells(2, 1).Value = "Generat la " & Format$(Date, "dd.mm.yyyy") & "   |   Apometre: " & m & "   |   Expirate: " & nE & _
        "   |   Scadente in " & AoAv(aid) & " zile: " & nW
    wr.Cells(2, 1).Font.Bold = True
    wr.Columns(1).ColumnWidth = 8
    wr.Columns(2).ColumnWidth = 8
    wr.Columns(3).ColumnWidth = 8
    wr.Columns(4).ColumnWidth = 30
    wr.Columns(5).ColumnWidth = 20
    wr.Columns(6).ColumnWidth = 12
    wr.Columns(7).ColumnWidth = 18
    wr.Columns(8).ColumnWidth = 16
    wr.Columns(9).ColumnWidth = 20
    wr.Columns(10).ColumnWidth = 12
    wr.Columns(11).ColumnWidth = 22
    DbWb.Activate: prev.Activate
    Application.ScreenUpdating = True
    AoMsg "Raport generat in foaia RAPORT_APOMETRE (" & nE & " expirate, " & nW & " scadente curand)" & PrTail(PrintDirect(wr)) & ".", (nE = 0)
End Sub

' ============================================================
'  Indexuri pe apometru (citire lunara): CITIRI, Id ap. = -4
'  col.4 index nou, col.5 index vechi, col.6 "M<id apometru>", col.7 consum (mc)
'  APOMETRE col.10 = id stabil al apometrului
' ============================================================

Public Function AoNextId(ByVal ws As Worksheet) As Long
    Dim n As Long, r As Long, mx As Long, x As Double
    n = LastRow(ws)
    For r = 2 To n
        x = CellD(ws, r, 10)
        If x > mx Then mx = CLng(x)
    Next r
    AoNextId = mx + 1
End Function

Public Sub AoEnsureIds()
    Dim ws As Worksheet, n As Long, r As Long, mx As Long
    Set ws = DbWb.Worksheets(SH_O)
    If CellS(ws, 1, 10) = "" Then ws.Cells(1, 10).Value = "Id apometru"
    n = LastRow(ws)
    mx = AoNextId(ws) - 1
    For r = 2 To n
        If CellS(ws, r, 1) <> "" And CellS(ws, r, 10) = "" Then
            mx = mx + 1
            ws.Cells(r, 10).Value = mx
        End If
    Next r
End Sub

' index vechi / index nou pentru apometrul mk in luna d (din CITIRI incarcate in cv)
Public Sub AoIdx(ByRef cv As Variant, ByVal nc As Long, ByVal aid As Long, ByVal mk As String, ByVal d As Date, ByVal ini As String, _
                 ByRef vechi As Double, ByRef hasV As Boolean, ByRef nou As Double, ByRef hasN As Boolean)
    Dim r As Long, dd As Date, best As Date, mS As Date, hasB As Boolean
    hasV = False: hasN = False: vechi = 0: nou = 0
    mS = DateSerial(Year(d), Month(d), 1)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VS(cv, r, 3) = "-4" And VS(cv, r, 6) = mk Then
            If VDt(cv, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    nou = VD(cv, r, 4)
                    hasN = True
                ElseIf dd < mS Then
                    If Not hasB Or dd >= best Then
                        best = dd
                        hasB = True
                        vechi = VD(cv, r, 4)
                    End If
                End If
            End If
        End If
    Next r
    If hasB Then
        hasV = True
    ElseIf ini <> "" Then
        vechi = ToD(ini)
        hasV = True
    End If
End Sub

' indexurile apometrelor pe apartament in luna d, ca text pentru lista de plata:
' tp 1 apa rece, 2 apa calda; mai multe apometre de acelasi tip se scriu despartite prin " / "
Public Sub AoAptIdx(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long, _
                    ByRef txV() As String, ByRef txN() As String)
    Dim wo As Worksheet, ov As Variant, no As Long, r As Long, i As Long, k As Long, tp As Long, cv As Variant, nc As Long
    Dim idx As Collection, vV As Double, hV As Boolean, vN As Double, hN As Boolean
    ReDim txV(1 To m, 1 To 2)
    ReDim txN(1 To m, 1 To 2)
    Set wo = DbWb.Worksheets(SH_O)
    no = LastRow(wo)
    If no < 2 Then Exit Sub
    AoEnsureIds
    ov = wo.Range(wo.Cells(1, 1), wo.Cells(no, 10)).Value
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    Set idx = New Collection
    On Error Resume Next
    For i = 1 To m
        idx.Add i, "k" & Norm(AptKey(pv, rws(i - 1)))
    Next i
    On Error GoTo 0
    For r = 2 To no
        If CStr(ov(r, 1)) = CStr(aid) Then
            k = 0
            On Error Resume Next
            k = idx("k" & Norm(CStr(ov(r, 2)) & "|" & CStr(ov(r, 3)) & "|" & CStr(ov(r, 4))))
            On Error GoTo 0
            If k > 0 Then
                tp = IIf(Norm(CStr(ov(r, 6))) = "apa calda", 2, 1)
                AoIdx cv, nc, aid, "M" & CStr(ov(r, 10)), d, CStr(ov(r, 9)), vV, hV, vN, hN
                txV(k, tp) = txV(k, tp) & IIf(txV(k, tp) <> "", " / ", "") & IIf(hV, Format$(vV, "0.000"), "-")
                txN(k, tp) = txN(k, tp) & IIf(txN(k, tp) <> "", " / ", "") & IIf(hN, Format$(vN, "0.000"), "-")
            End If
        End If
    Next r
End Sub

' lunile din lista din Apometre (pastreaza alegerea; implicit ultima luna cu citiri pe apometre)
Public Sub AoLunaFill()
    Dim old As Boolean, keep As String, b As Date, i As Long, aid As Long, wc As Worksheet, cv As Variant, nc As Long, r As Long
    Dim dd As Date, last As Date, hasL As Boolean
    old = busy
    busy = True
    keep = Ctl("cboAoLuna").Text
    Ctl("cboAoLuna").Clear
    b = DateSerial(Year(Date), Month(Date), 1)
    For i = -24 To 1
        Ctl("cboAoLuna").AddItem LunaTxt(DateAdd("m", i, b))
    Next i
    If keep = "" Then
        aid = SelAsId()
        Set wc = DbWb.Worksheets(SH_CT)
        nc = LoadBlk(wc, cv, 7)
        For r = 2 To nc
            If VS(cv, r, 1) = CStr(aid) And VS(cv, r, 3) = "-4" Then
                If VDt(cv, r, 2, dd) Then
                    If Not hasL Or dd > last Then
                        last = dd
                        hasL = True
                    End If
                End If
            End If
        Next r
        If hasL Then keep = LunaTxt(last) Else keep = LunaTxt(DateAdd("m", -1, b))
    End If
    SelCombo "cboAoLuna", keep, True
    busy = old
End Sub

Public Sub Do_cboAoLuna_Change()
    If busy Then Exit Sub
    If curAp = 0 Then Exit Sub
    RefreshAo
End Sub
