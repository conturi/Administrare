Attribute VB_Name = "modFacturi"
Option Explicit
Option Private Module

' ============================================================
'  Facturi lunare, furnizori, plati, repartizare, citiri, import
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

' ------------------------------------------------------------
'  Facturi lunare, furnizori, plati, repartizare
' ------------------------------------------------------------

Public Function CatList() As Variant
    CatList = Array("Administrare / contabilitate", "Curatenie", "Energie electrica spatii comune", _
        "Lift", "Apa rece", "Apa calda", "Agent termic apa calda", "Caldura", "Gaz", "Salubrizare", "Deratizare / dezinsectie", _
        "Reparatii", "Fond rulment", "Fond reparatii", "Servicii (interfon, antena, alte)", "Altele")
End Function

Public Function ModList() As Variant
    ModList = Array("Cota parte indiviza", "Suprafata utila", "SET (energo-termica)", "Pe persoana", _
        "Pe apartament", "Nr. camere", "Consum apa rece", "Consum apa calda", "Consum agent termic", "Incalzire (pe tip)", _
        "Din fond de reparatii", "Din fond de rulment")
End Function

Public Function CatDefMode(ByVal cat As String) As String
    Select Case Norm(cat)
        Case "administrare / contabilitate", "curatenie", "gaz", "servicii (interfon, antena, alte)"
            CatDefMode = "Pe apartament"
        Case "energie electrica spatii comune", "lift", "salubrizare"
            CatDefMode = "Pe persoana"
        Case "apa rece"
            CatDefMode = "Consum apa rece"
        Case "apa calda"
            CatDefMode = "Consum apa calda"
        Case "agent termic apa calda"
            CatDefMode = "Consum agent termic"
        Case "caldura"
            CatDefMode = "Incalzire (pe tip)"
        Case Else
            CatDefMode = "Cota parte indiviza"
    End Select
End Function

Public Function BlkC(ByVal ws As Worksheet, ByVal n As Long, ByVal nc As Long) As Variant
    BlkC = ws.Range(ws.Cells(1, 1), ws.Cells(n, nc)).Value
End Function

Public Function LoadBlk(ByVal ws As Worksheet, ByRef v As Variant, ByVal nc As Long) As Long
    Dim n As Long
    n = LastRow(ws)
    If n >= 2 Then v = BlkC(ws, n, nc)
    LoadBlk = n
End Function

Public Function VDt(ByRef v As Variant, ByVal r As Long, ByVal c As Long, ByRef d As Date) As Boolean
    Dim x As Variant
    x = v(r, c)
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    If VarType(x) = vbDate Then
        d = x
        VDt = True
    ElseIf IsNumeric(x) Then
        If CDbl(x) > 30000 Then
            d = CDate(CDbl(x))
            VDt = True
        End If
    End If
End Function

Public Function ParseMon(ByVal t As String, ByRef d As Date) As Boolean
    Dim p() As String, mm As Long, yy As Long
    t = Replace(Replace(Trim$(t), "/", "."), "-", ".")
    p = Split(t, ".")
    If UBound(p) <> 1 Then Exit Function
    If Not IsInt(p(0)) Then Exit Function
    If Not IsInt(p(1)) Then Exit Function
    mm = CLng(p(0))
    yy = CLng(p(1))
    If yy < 100 Then yy = yy + 2000
    If mm < 1 Or mm > 12 Or yy < 2000 Or yy > 2100 Then Exit Function
    d = DateSerial(yy, mm, 1)
    ParseMon = True
End Function

Public Function NewId(ByVal ws As Worksheet) As Long
    Dim n As Long
    n = LastRow(ws)
    If n < 2 Then
        NewId = 1
    Else
        NewId = CLng(Application.WorksheetFunction.Max(ws.Range(ws.Cells(2, 1), ws.Cells(n, 1)))) + 1
    End If
End Function

Public Sub EnsureSheet(ByVal nm As String, ByVal hdr As Variant, ByVal wid As Variant)
    Dim ws As Worksheet, i As Long
    If SheetExists(nm) Then Exit Sub
    Set ws = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
    ws.Name = nm
    For i = 0 To UBound(hdr)
        ws.Cells(1, i + 1).Value = hdr(i)
        ws.Columns(i + 1).ColumnWidth = wid(i)
    Next i
    ws.Rows(1).Font.Bold = True
    ws.Rows(1).Interior.Color = RGB(31, 78, 121)
    ws.Rows(1).Font.Color = RGB(255, 255, 255)
End Sub

Public Sub EnsureFa()
    Dim prev As Object
    DbWb.Activate
    Set prev = ActiveSheet
    Application.ScreenUpdating = False
    EnsureSheet SH_FZ, Array("Id", "Denumire furnizor", "CUI", "IBAN", "Banca", "Telefon", "Email", "Categorie implicita", "Observatii", "Adresa", "Stare ANAF", "Detalii stare", "Verificat la"), _
        Array(7, 36, 14, 28, 18, 14, 26, 28, 30, 36, 14, 40, 12)
    EnsureSheet SH_FA, Array("Id", "Id asoc.", "Luna", "Id furnizor", "Nr. factura", "Data factura", "Scadenta", "Categorie", _
        "Suma (lei)", "Mod repartizare", "Observatii", "Repartizata in lista (luna)"), Array(7, 9, 10, 10, 16, 14, 14, 30, 14, 24, 30, 16)
    EnsureSheet SH_PL, Array("Id", "Id factura", "Data platii", "Suma (lei)", "Sursa", "Document", "Observatii"), _
        Array(7, 10, 14, 14, 36, 20, 30)
    EnsureSheet SH_RP, Array("Id asoc.", "Categorie", "Mod repartizare"), Array(9, 36, 26)
    EnsureSheet SH_MJ, Array("Id", "Id asoc.", "Fond", "Denumire", "Hotarare AG", "Prima luna", "Nr. rate", "Suma rata fixa (lei)", "Domeniu", "Lista domeniu", "Tarife (camere=lei)", "Anulata", "Creat la"), Array(7, 9, 16, 30, 24, 12, 9, 14, 14, 40, 30, 10, 16)
    EnsureSheet SH_CT, Array("Id asoc.", "Luna", "Id ap. (-1=procente, -2=contor general, -3=setari)", "Apa rece mc / consum gen. / % debransat", "Apa calda mc / % coloane", "Cheie contor general / setari", "Nelocuit"), Array(9, 12, 22, 22, 22, 36, 10)
    EnsureSheet SH_SE, Array("Id asoc.", "Cheie", "Valoare"), Array(9, 40, 40)
    EnsureSheet SH_MD, Array("Data si ora", "Id asoc.", "Luna", "Motiv", "Lista anterioara din", "Apartamente modificate", "Total inainte (lei)", "Total dupa (lei)", "Diferenta (lei)"), Array(17, 9, 10, 44, 18, 14, 16, 16, 14)
    EnsureSheet SH_LG, Array("Id asoc.", "Luna", "Cheie ap. (bloc|scara|ap)", "Suma luna (lei)", "Din care fond rulment (lei)"), Array(9, 12, 26, 16, 16)
    EnsureSheet SH_IN, Array("Id", "Id asoc.", "Cheie ap. (bloc|scara|ap)", "Data", "Suma (lei)", "Se plateste", "Document", "Modalitate", "Observatii"), Array(7, 9, 26, 12, 14, 14, 18, 12, 30)
    EnsureSheet SH_CH, Array("Id", "Id asoc.", "Tip", "Nr.", "An", "Data", "Cheie ap.", "Platitor", "Total (lei)", "Suma in litere", "Intretinere", "Fond rulment", "Fond reparatii", "Penalizari", "Modalitate", "Anulata", "Observatii", "Nr. chitanta", "Reprezentand (detaliu)"), _
        Array(7, 9, 6, 6, 6, 12, 18, 28, 12, 40, 12, 12, 12, 12, 12, 9, 24, 14, 60)
    EnsureSheet SH_DP, Array("Id", "Id asoc.", "Tip", "Serie", "Nr.", "An", "Data", "Beneficiar / platitor", "CUI / CNP", "Suma (lei)", "Suma in litere", "Explicatie", "Id factura", "Modalitate", "Din fond", "Destinatie fond", "Intocmit", "Presedinte", "Anulata", "Nr. dispozitie", "Functia / calitatea", "Act identitate"), _
        Array(7, 9, 9, 6, 6, 6, 12, 30, 14, 12, 40, 36, 10, 12, 16, 28, 14, 20, 9, 14, 24, 18)
    EnsurePers
    If CellS(WsP(), 1, 26) = "" Then WsP().Cells(1, 26).Value = "Nr. persoane"
    If CellS(DbWb.Worksheets(SH_CH), 1, 19) = "" Then DbWb.Worksheets(SH_CH).Cells(1, 19).Value = "Reprezentand (detaliu)"
    If CellS(DbWb.Worksheets(SH_LG), 1, 5) = "" Then DbWb.Worksheets(SH_LG).Cells(1, 5).Value = "Din care fond rulment (lei)"
    If CellS(DbWb.Worksheets(SH_FZ), 1, 13) = "" Then
        DbWb.Worksheets(SH_FZ).Range("J1:M1").Value = Array("Adresa", "Stare ANAF", "Detalii stare", "Verificat la")
    End If
    DbWb.Activate: prev.Activate
    Application.ScreenUpdating = True
End Sub

Public Function ModeW(ByRef v As Variant, ByVal r As Long, ByVal md As String) As Double
    Select Case Norm(md)
        Case "suprafata utila"
            ModeW = VD(v, r, 11)
        Case "set (energo-termica)"
            ModeW = VD(v, r, 25)
        Case "pe persoana"
            ModeW = VD(v, r, 26)
        Case "nr. camere"
            ModeW = VD(v, r, 17)
        Case "pe apartament"
            If Norm(VS(v, r, 16)) <> "garaj / boxa" Then ModeW = 1
        Case Else
            ModeW = VD(v, r, 14)
    End Select
End Function

Public Function ModeOf(ByVal aid As Long, ByVal cat As String, ByRef src As String) As String
    Dim ws As Worksheet, v As Variant, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_RP)
    n = LoadBlk(ws, v, 3)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) And Norm(VS(v, r, 2)) = Norm(cat) Then
            ModeOf = VS(v, r, 3)
            src = "setat pentru asociatie"
            Exit Function
        End If
    Next r
    ModeOf = CatDefMode(cat)
    src = "implicit"
End Function

Public Function EffMode(ByVal aid As Long, ByVal cat As String, ByVal invMode As String) As String
    Dim src As String
    If Trim$(invMode) <> "" Then
        EffMode = invMode
    Else
        EffMode = ModeOf(aid, cat, src)
    End If
End Function

Public Function PaidArr(ByRef fv As Variant, ByVal nf As Long, ByRef pv As Variant, ByVal np As Long) As Double()
    Dim a() As Double, idx As Collection, r As Long, k As Long
    ReDim a(0 To nf)
    Set idx = New Collection
    For r = 2 To nf
        idx.Add r, "k" & VS(fv, r, 1)
    Next r
    On Error Resume Next
    For r = 2 To np
        k = 0
        k = idx("k" & VS(pv, r, 2))
        If k > 0 Then a(k) = a(k) + VD(pv, r, 4)
    Next r
    On Error GoTo 0
    PaidArr = a
End Function

Public Function FzNames() As Collection
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, c As Collection
    Set c = New Collection
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 9)
    For r = 2 To n
        c.Add VS(v, r, 2), "k" & VS(v, r, 1)
    Next r
    Set FzNames = c
End Function

Public Function FzNm(ByVal c As Collection, ByVal id As String) As String
    On Error Resume Next
    FzNm = ""
    FzNm = c("k" & id)
    On Error GoTo 0
End Function

Public Function FzIdOf(ByVal nm As String, ByVal create As Boolean) As Long
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, rr As Long
    nm = Trim$(nm)
    If nm = "" Then Exit Function
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 9)
    For r = 2 To n
        If Norm(VS(v, r, 2)) = Norm(nm) Then
            FzIdOf = CLng(VD(v, r, 1))
            Exit Function
        End If
    Next r
    If Not create Then Exit Function
    rr = n + 1
    FzIdOf = NewId(ws)
    ws.Cells(rr, 1).Value = FzIdOf
    ws.Cells(rr, 2).Value = nm
End Function

Public Function FrameOver(ByVal pg As Object, ByVal nm As String) As Object
    Dim f As Object
    Set f = pg.Controls.Add("Forms.Frame.1", nm, True)
    f.Left = 2
    f.Top = 2
    f.Width = 834
    f.Height = 414
    f.Caption = ""
    f.BackColor = &H8000000F
    f.SpecialEffect = 0
    f.BorderStyle = 0
    reg.Add f, nm
    Set FrameOver = f
End Function

' lista facturilor din sub-tabul de plata; ramane selectata factura curenta
Public Sub PlFactFill()
    Dim old As Boolean, aid As Long, ws As Worksheet, v As Variant, n As Long, r As Long, pv As Variant, np As Long
    Dim dic As Object, fid As String, paid As Double, sold As Double, fn As Collection, d As Date, only As Boolean, k As Long, sel As Long, c As Object, lt As String
    old = busy
    busy = True
    aid = SelAsId()
    Set c = Ctl("cboPlFact")
    c.Clear
    ReDim plFaRw(0 To 0)
    sel = -1
    If aid > 0 Then
        only = Ctl("chkPlAll").Value
        Set dic = CreateObject("Scripting.Dictionary")
        np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
        For r = 2 To np
            fid = VS(pv, r, 2)
            dic(fid) = dic(fid) + VD(pv, r, 4)
        Next r
        Set fn = FzNames()
        Set ws = DbWb.Worksheets(SH_FA)
        n = LoadBlk(ws, v, 12)
        ReDim plFaRw(0 To IIf(n > 1, n, 1))
        For r = 2 To n
            If VS(v, r, 2) = CStr(aid) Then
                fid = VS(v, r, 1)
                paid = 0
                If dic.Exists(fid) Then paid = dic(fid)
                sold = VD(v, r, 9) - paid
                If Not only Or sold > 0.005 Or r = curFa Then
                    lt = ""
                    If VDt(v, r, 3, d) Then lt = Format$(d, "mm.yyyy")
                    c.AddItem FzNm(fn, VS(v, r, 4)) & "  |  " & VS(v, r, 5) & "  |  " & lt & "  |  " & Format$(VD(v, r, 9), "0.00") & " lei  |  sold " & Format$(sold, "0.00")
                    plFaRw(k) = r
                    If r = curFa Then sel = k
                    k = k + 1
                End If
            End If
        Next r
    End If
    If sel >= 0 Then c.ListIndex = sel
    busy = old
End Sub

' corectarea platilor unei facturi (ecranul se deschide din Facturi / Bon fiscal)
Public Sub Do_btnFpFix_Click()
    Dim l As Object, i As Long, n As Long, ix As Long
    Set l = Ctl("lstFp")
    For i = 0 To l.ListCount - 1
        If l.Selected(i) Then
            n = n + 1
            ix = i
        End If
    Next i
    If n <> 1 Then
        FpMsg "Bifeaza o singura factura, apoi apasa Corecteaza platile facturii.", False
        Exit Sub
    End If
    curFa = fpRw(ix)
    Ctl("frFp").Visible = False
    Ctl("frPl").Visible = True
    Ctl("frPl").ZOrder 0
    PlFactFill
    RefreshPl
End Sub

Public Sub Do_cboPlFact_Change()
    Dim i As Long
    If busy Then Exit Sub
    i = Ctl("cboPlFact").ListIndex
    If i < 0 Then Exit Sub
    curFa = plFaRw(i)
    RefreshPl
End Sub

Public Sub Do_chkPlAll_Click()
    If busy Then Exit Sub
    PlFactFill
End Sub

Public Sub FaMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblFaMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblFaMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblFaMsg").Caption = t
    Ctl("lblCtMsg").ForeColor = Ctl("lblFaMsg").ForeColor
    Ctl("lblCtMsg").Caption = t
End Sub

Public Sub FaLoadCombos(ByVal aid As Long)
    Dim old As Boolean, ws As Worksheet, v As Variant, n As Long, r As Long, i As Long, d As Date, b As Date
    Dim keep As String, cats As Variant, md As Variant, fv As Variant, nf As Long
    old = busy
    busy = True
    Ctl("cboFaFz").Clear
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 9)
    For r = 2 To n
        Ctl("cboFaFz").AddItem VS(v, r, 2)
    Next r
    Ctl("cboFaCat").Clear
    cats = CatList()
    For i = 0 To UBound(cats)
        Ctl("cboFaCat").AddItem cats(i)
    Next i
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then AddUniq "cboFaCat", VS(fv, r, 8)
    Next r
    Ctl("cboFaMod").Clear
    Ctl("cboFaMod").AddItem "(implicit asociatie)"
    md = ModList()
    For i = 0 To UBound(md)
        Ctl("cboFaMod").AddItem md(i)
    Next i
    Ctl("cboFaMod").ListIndex = 0
    If faAid <> aid Then
        faAid = aid
        keep = ""
        Ctl("cboFaLuna").Clear
        If Not LunaOf(aid, b) Then b = DateSerial(Year(Date), Month(Date), 1)
        b = DateSerial(Year(b), Month(b), 1)
        If DateAdd("m", 35, b) < DateSerial(Year(Date), Month(Date), 1) Then b = DateAdd("m", -11, DateSerial(Year(Date), Month(Date), 1))
        For i = 0 To 35
            Ctl("cboFaLuna").AddItem Format$(DateAdd("m", i, b), "mm.yyyy")
        Next i
        d = DateSerial(Year(Date), Month(Date), 1)
        Ctl("cboFaLuna").ListIndex = 0
        SelCombo "cboFaLuna", Format$(d, "mm.yyyy"), False
    End If
    busy = old
End Sub

Public Sub FaClearForm()
    Dim old As Boolean
    old = busy
    busy = True
    SetT "txtFaNr", ""
    SetT "txtFaData", ""
    SetT "txtFaScad", ""
    SetT "txtFaSuma", ""
    SetT "txtFaObs", ""
    Ctl("cboFaFz").Text = ""
    SetT "txtFaFzCui", ""
    Ctl("cboFaCat").Text = ""
    Ctl("cboFaMod").ListIndex = 0
    curFa = 0
    busy = old
    ShowFaMode
End Sub

Public Sub ShowFaMode()
    Dim src As String, m As String
    If Trim$(Ctl("cboFaCat").Text) = "" Then
        Ctl("lbFa7").Caption = "Mod repartizare"
        Exit Sub
    End If
    m = ModeOf(SelAsId(), Ctl("cboFaCat").Text, src)
    Ctl("lbFa7").Caption = "Mod repartizare (pentru categorie: " & m & " - " & src & ")"
End Sub

Public Sub RefreshFa()
    Dim aid As Long, old As Boolean, d As Date, fv As Variant, pv As Variant, nf As Long, np As Long, r As Long, m As Long
    Dim paid() As Double, arr() As String, rws() As Long, fn As Collection, dd As Date
    Dim tot As Double, pd As Double, sd As Double, nh As Long, showAll As Boolean
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lstFa").Clear
    ReDim faRw(0 To 0)
    curFa = 0
    If aid = 0 Then
        Ctl("lblFaAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia din bara de sus)."
        Ctl("lblFaTot").Caption = ""
        busy = old
        Exit Sub
    End If
    Ctl("lblFaAs").Caption = "Asociatia: " & CellS(WsA(), AsRowOf(aid), 2)
    FaLoadCombos aid
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        Ctl("lblFaTot").Caption = "Luna invalida (foloseste ll.aaaa, ex. 03.2026)."
        busy = old
        Exit Sub
    End If
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    ReDim rws(0 To IIf(nf > 1, nf, 1))
    nh = 0
    showAll = CBool(Ctl("chkFaAll").Value)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    If VS(fv, r, 12) <> "" And Not showAll Then
                        nh = nh + 1
                    Else
                        rws(m) = r
                        m = m + 1
                    End If
                End If
            End If
        End If
    Next r
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 6)
        ReDim faRw(0 To m - 1)
        For r = 0 To m - 1
            faRw(r) = rws(r)
            arr(r, 0) = FzNm(fn, VS(fv, rws(r), 4))
            If VS(fv, rws(r), 12) <> "" Then arr(r, 0) = arr(r, 0) & " [in lista]"
            arr(r, 1) = VS(fv, rws(r), 5)
            If VDt(fv, rws(r), 6, dd) Then arr(r, 2) = Format$(dd, "dd.mm.yy")
            arr(r, 3) = VS(fv, rws(r), 8)
            arr(r, 4) = Format$(VD(fv, rws(r), 9), "0.00")
            arr(r, 5) = Format$(paid(rws(r)), "0.00")
            arr(r, 6) = Format$(VD(fv, rws(r), 9) - paid(rws(r)), "0.00")
            tot = tot + VD(fv, rws(r), 9)
            pd = pd + paid(rws(r))
        Next r
        Ctl("lstFa").List = arr
    End If
    Ctl("lblFaTot").Caption = "Facturi nerepartizate: " & m & "   |   Total: " & Format$(tot, "0.00") & " lei   |   Achitat: " & _
        Format$(pd, "0.00") & "   |   Sold: " & Format$(tot - pd, "0.00")
    If nh > 0 Then Ctl("lblFaTot").Caption = Ctl("lblFaTot").Caption & "   |   " & nh & " repartizate in lista (ascunse)"
    Ctl("lblFaNote").Caption = "Selecteaza o factura din lista ca sa o modifici (platile se inregistreaza in Contabilitate > Facturi / Bon fiscal). 'Repartizeaza luna' creeaza foaia CH_" & aid & " cu cheltuielile pe fiecare apartament."
    busy = old
    ShowFaMode
End Sub

Public Sub Do_chkFaAll_Click()
    If busy Then Exit Sub
    RefreshFa
End Sub

Public Sub Do_cboFaLuna_Change()
    If busy Then Exit Sub
    Dim d As Date
    If ParseMon(Ctl("cboFaLuna").Text, d) Then
        RefreshFa
        FaClearForm
    End If
End Sub

Public Sub Do_cboFaCat_Change()
    If busy Then Exit Sub
    ShowFaMode
End Sub

Public Sub Do_cboFaFz_Change()
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, t As String, c As String, hit As Long
    If busy Then Exit Sub
    t = Trim$(Ctl("cboFaFz").Text)
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 13)
    c = CuiClean(t)
    If Len(c) >= 6 And c = Replace(Replace(UCase$(t), "RO", ""), " ", "") Then
        For r = 2 To n
            If CuiClean(VS(v, r, 3)) = c Then
                hit = r
                Exit For
            End If
        Next r
        If hit > 0 Then
            busy = True
            Ctl("cboFaFz").Text = VS(v, hit, 2)
            SetT "txtFaFzCui", c
            busy = False
            t = VS(v, hit, 2)
        End If
    End If
    hit = 0
    For r = 2 To n
        If Norm(VS(v, r, 2)) = Norm(t) Then
            hit = r
            Exit For
        End If
    Next r
    If hit = 0 Then
        FaFzFilter t, v, n
        Exit Sub
    End If
    If Norm(VS(v, hit, 2)) <> Norm(t) Then
        FaFzFilter t, v, n
        Exit Sub
    End If
    busy = True
    SetT "txtFaFzCui", VS(v, hit, 3)
    busy = False
    If Trim$(Ctl("cboFaCat").Text) = "" And VS(v, hit, 8) <> "" Then
        busy = True
        Ctl("cboFaCat").Text = VS(v, hit, 8)
        busy = False
        ShowFaMode
    End If
    If VS(v, hit, 11) <> "" Then
        FaMsg "Furnizor: stare ANAF " & VS(v, hit, 11) & IIf(VS(v, hit, 12) <> "", " - " & VS(v, hit, 12), ""), (VS(v, hit, 11) = "ACTIVA")
    End If
End Sub

Public Sub FaFzFilter(ByVal t As String, ByRef v As Variant, ByVal n As Long)
    Dim old As Boolean, r As Long, c As String, cb As Object, k As Long
    old = busy
    busy = True
    Set cb = Ctl("cboFaFz")
    cb.Clear
    c = CuiClean(t)
    For r = 2 To n
        If t = "" Then
            cb.AddItem VS(v, r, 2)
        ElseIf InStr(1, Norm(VS(v, r, 2)), Norm(t), vbTextCompare) > 0 Then
            cb.AddItem VS(v, r, 2)
        ElseIf c <> "" Then
            If InStr(CuiClean(VS(v, r, 3)), c) > 0 Then cb.AddItem VS(v, r, 2)
        End If
    Next r
    cb.Text = t
    cb.SelStart = Len(t)
    If t <> "" And cb.ListCount > 0 Then cb.DropDown
    busy = old
End Sub

Public Sub Do_btnFaCui_Click()
    Dim cui As String, ws As Worksheet, v As Variant, n As Long, r As Long, hit As Long
    Dim den As String, adr As String, loc As String, jud As String, tel As String, cls As String, det As String, er As String, rr As Long
    cui = CuiClean(Gt("txtFaFzCui"))
    If cui = "" Then cui = CuiClean(Ctl("cboFaFz").Text)
    If cui = "" Then
        FaMsg "Scrie CUI-ul furnizorului (in campul CUI).", False
        Exit Sub
    End If
    If Not CuiOk(cui) Then
        FaMsg "CUI invalid (cifra de control nu corespunde). Verifica numarul.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 13)
    For r = 2 To n
        If CuiClean(VS(v, r, 3)) = cui Then
            hit = r
            Exit For
        End If
    Next r
    If hit > 0 Then
        busy = True
        Ctl("cboFaFz").Text = VS(v, hit, 2)
        SetT "txtFaFzCui", cui
        busy = False
        FaMsg "Furnizor existent in registru: " & VS(v, hit, 2) & IIf(VS(v, hit, 11) <> "", " (stare ANAF: " & VS(v, hit, 11) & ")", ""), True
        Exit Sub
    End If
    FaMsg "Se interogheaza ANAF...", True
    DoEvents
    If Not AnafLookup(cui, den, adr, loc, jud, tel, cls, det, er) Then
        FaMsg er, False
        Exit Sub
    End If
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = NewId(ws)
    ws.Cells(rr, 2).Value = den
    ws.Cells(rr, 3).NumberFormat = "@"
    ws.Cells(rr, 3).Value = cui
    ws.Cells(rr, 6).NumberFormat = "@"
    ws.Cells(rr, 6).Value = tel
    ws.Cells(rr, 10).Value = Trim$(adr & IIf(loc <> "", ", " & loc, ""))
    ws.Cells(rr, 11).Value = cls
    ws.Cells(rr, 12).Value = det
    ws.Cells(rr, 13).Value = Date
    ws.Cells(rr, 13).NumberFormat = "dd.mm.yyyy"
    busy = True
    Ctl("cboFaFz").AddItem den
    Ctl("cboFaFz").Text = den
    SetT "txtFaFzCui", cui
    busy = False
    If cls = "ACTIVA" Then
        FaMsg "Furnizor adaugat din ANAF: " & den & " (stare ACTIVA).", True
    Else
        FaMsg "ATENTIE - " & den & ": stare ANAF " & cls & ". " & det, False
    End If
End Sub

Public Sub Do_btnFzAnaf_Click()
    Dim cui As String, den As String, adr As String, loc As String, jud As String, tel As String
    Dim cls As String, det As String, er As String
    cui = CuiClean(Gt("txtFzCui"))
    If cui = "" Then
        FzMsg "Introdu mai intai CUI-ul.", False
        Exit Sub
    End If
    If Not CuiOk(cui) Then
        FzMsg "CUI invalid (cifra de control nu corespunde); nu am interogat ANAF.", False
        Exit Sub
    End If
    FzMsg "Se interogheaza ANAF...", True
    DoEvents
    If Not AnafLookup(cui, den, adr, loc, jud, tel, cls, det, er) Then
        FzMsg er, False
        Exit Sub
    End If
    busy = True
    SetT "txtFzNume", den
    SetT "txtFzAdr", Trim$(adr & IIf(loc <> "", ", " & loc, ""))
    If tel <> "" And Gt("txtFzTel") = "" Then SetT "txtFzTel", tel
    SetT "txtFzStare", cls
    SetT "txtFzStareD", det
    busy = False
    fzAnafD = Date
    If cls = "ACTIVA" Then
        FzMsg "Date completate din ANAF. Stare: ACTIVA. Apasa Adauga / Salveaza.", True
    Else
        FzMsg "ATENTIE - stare ANAF: " & cls & ". " & det, False
    End If
End Sub

Public Function AnafLookup(ByVal cui As String, ByRef den As String, ByRef adr As String, ByRef loc As String, ByRef jud As String, _
                            ByRef tel As String, ByRef cls As String, ByRef det As String, ByRef er As String) As Boolean
    Dim resp As String, p As Long, p2 As Long, pin As Long, stz As String, nz As String
    Dim dIna As String, dRea As String, dRad As String, dPub As String, inactiv As Boolean
    If Not AnafGet(cui, resp) Then
        er = "Nu am putut contacta ANAF (internet / serviciu indisponibil). Completeaza manual."
        Exit Function
    End If
    p = InStr(resp, """date_generale""")
    If p = 0 Then
        er = "CUI negasit la ANAF. Verifica numarul sau completeaza manual."
        Exit Function
    End If
    den = JsonStr(resp, "denumire", p)
    adr = JsonStr(resp, "adresa", p)
    tel = JsonStr(resp, "telefon", p)
    stz = JsonStr(resp, "stare_inregistrare", p)
    p2 = InStr(resp, """adresa_sediu_social""")
    If p2 > 0 Then
        loc = JsonStr(resp, "sdenumire_Localitate", p2)
        jud = JsonStr(resp, "sdenumire_Judet", p2)
    End If
    pin = InStr(resp, """stare_inactiv""")
    If pin > 0 Then
        dIna = JsonStr(resp, "dataInactivare", pin)
        dRea = JsonStr(resp, "dataReactivare", pin)
        dPub = JsonStr(resp, "dataPublicare", pin)
        dRad = JsonStr(resp, "dataRadiere", pin)
        inactiv = (InStr(pin, resp, """statusInactivi"":true") > 0)
    End If
    If den = "" Then
        er = "ANAF nu a returnat date pentru acest CUI."
        Exit Function
    End If
    nz = Norm(stz)
    det = stz
    If dRad <> "" Then
        cls = "RADIATA"
        det = "Radiata din " & dRad
        If stz <> "" Then det = det & " - " & stz
    ElseIf InStr(nz, "radiat") > 0 Then
        cls = "RADIATA"
    ElseIf InStr(nz, "suspend") > 0 Then
        cls = "SUSPENDATA"
    ElseIf inactiv Then
        cls = "INACTIVA"
        det = "Inactiv fiscal"
        If dIna <> "" Then det = det & " din " & dIna
        If stz <> "" Then det = det & " - " & stz
    ElseIf InStr(nz, "inregistrat") > 0 Then
        cls = "ACTIVA"
        If dRea <> "" Then det = det & " (reactivat " & dRea & ")"
    Else
        cls = "DE VERIFICAT"
        If det = "" Then det = "ANAF nu a precizat starea"
    End If
    AnafLookup = True
End Function

Public Sub Do_lstFa_Click()
    Dim i As Long, r As Long, ws As Worksheet, d As Date, fv As Variant, n As Long, fn As Collection
    If busy Then Exit Sub
    i = Ctl("lstFa").ListIndex
    If i < 0 Then Exit Sub
    r = faRw(i)
    Set ws = DbWb.Worksheets(SH_FA)
    curFa = r
    Set fn = FzNames()
    busy = True
    Ctl("cboFaFz").Text = FzNm(fn, CellS(ws, r, 4))
    SetT "txtFaNr", CellS(ws, r, 5)
    If CellDt(ws, r, 6, d) Then SetT "txtFaData", Format$(d, "dd.mm.yyyy") Else SetT "txtFaData", ""
    If CellDt(ws, r, 7, d) Then SetT "txtFaScad", Format$(d, "dd.mm.yyyy") Else SetT "txtFaScad", ""
    SetT "txtFaSuma", CellS(ws, r, 9)
    SetT "txtFaObs", CellS(ws, r, 11)
    Ctl("cboFaCat").Text = CellS(ws, r, 8)
    If CellS(ws, r, 10) = "" Then
        Ctl("cboFaMod").ListIndex = 0
    Else
        SelCombo "cboFaMod", CellS(ws, r, 10), False
    End If
    busy = False
    ShowFaMode
    FaMsg "", True
End Sub

Public Function FaCheck(ByVal exceptRow As Long) As Boolean
    Dim d As Date, ws As Worksheet, v As Variant, n As Long, r As Long, fid As Long, aid As Long
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Function
    End If
    Dim fm As String, cn As String
    If Ctl("cboFaMod").ListIndex > 0 Then
        fm = FondOfMode(Ctl("cboFaMod").Text)
    Else
        fm = FondOfMode(EffMode(aid, Trim$(Ctl("cboFaCat").Text), ""))
    End If
    If fm <> "" Then
        cn = Norm(Trim$(Ctl("cboFaCat").Text))
        If cn = "fond rulment" Or cn = "fond reparatii" Then
            FaMsg "Pentru categoriile 'Fond rulment' / 'Fond reparatii' (constituirea fondului) nu se poate alege 'Din fond'. Foloseste Majorari de fonduri sau repartizare normala.", False
            Exit Function
        End If
        If fm = "Fond reparatii" And cn <> "reparatii" Then
            FaMsg "Fondul de reparatii se foloseste numai pentru consolidare, reabilitare si repararea proprietatii comune (art. 71 din Legea 196/2018). Alege categoria 'Reparatii' sau alt mod de repartizare.", False
            Exit Function
        End If
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna cheltuielilor (ll.aaaa).", False
        Exit Function
    End If
    If Trim$(Ctl("cboFaCat").Text) = "" Then
        FaMsg "Alege sau scrie categoria cheltuielii.", False
        Exit Function
    End If
    If Gt("txtFaSuma") = "" Then
        FaMsg "Introdu suma facturii.", False
        Exit Function
    End If
    If Not IsNum(Gt("txtFaSuma")) Or ToD(Gt("txtFaSuma")) <= 0 Then
        FaMsg "Suma trebuie sa fie un numar pozitiv (ex. 1250.50).", False
        Exit Function
    End If
    If Gt("txtFaData") <> "" Then
        If Not ParseDt(Gt("txtFaData"), d) Then
            FaMsg "Data facturii este invalida (zz.ll.aaaa).", False
            Exit Function
        End If
    End If
    If Gt("txtFaScad") <> "" Then
        If Not ParseDt(Gt("txtFaScad"), d) Then
            FaMsg "Scadenta este invalida (zz.ll.aaaa).", False
            Exit Function
        End If
    End If
    If Gt("txtFaNr") <> "" And Trim$(Ctl("cboFaFz").Text) <> "" Then
        fid = FzIdOf(Ctl("cboFaFz").Text, False)
        If fid > 0 Then
            Set ws = DbWb.Worksheets(SH_FA)
            n = LoadBlk(ws, v, 11)
            For r = 2 To n
                If r <> exceptRow And VS(v, r, 2) = CStr(aid) And VS(v, r, 4) = CStr(fid) Then
                    If Norm(VS(v, r, 5)) = Norm(Gt("txtFaNr")) Then
                        FaMsg "Exista deja factura " & Gt("txtFaNr") & " la acest furnizor.", False
                        Exit Function
                    End If
                End If
            Next r
        End If
    End If
    If fm <> "" And exceptRow = 0 Then
        AutoReg
        If fm = "Fond rulment" And ToD(Gt("txtFaSuma")) > gFr + 0.005 Then
            FaMsg "Sold insuficient in fondul de rulment: " & Format$(gFr, "0.00") & " lei disponibili; factura de " & Format$(ToD(Gt("txtFaSuma")), "0.00") & " lei ar duce fondul pe minus.", False
            Exit Function
        End If
        If fm = "Fond reparatii" And ToD(Gt("txtFaSuma")) > gFrep + 0.005 Then
            FaMsg "Sold insuficient in fondul de reparatii: " & Format$(gFrep, "0.00") & " lei disponibili; factura de " & Format$(ToD(Gt("txtFaSuma")), "0.00") & " lei ar duce fondul pe minus.", False
            Exit Function
        End If
    End If
    FaCheck = True
End Function

Public Sub FaWrite(ByVal rr As Long)
    Dim ws As Worksheet, d As Date, mo As Date, fid As Long
    Set ws = DbWb.Worksheets(SH_FA)
    ParseMon Ctl("cboFaLuna").Text, mo
    fid = FzIdOf(Ctl("cboFaFz").Text, True)
    If rr = 0 Then
        rr = LastRow(ws) + 1
        ws.Cells(rr, 1).Value = NewId(ws)
    End If
    ws.Cells(rr, 2).Value = SelAsId()
    ws.Cells(rr, 3).NumberFormat = "mm.yyyy"
    ws.Cells(rr, 3).Value = mo
    If fid > 0 Then ws.Cells(rr, 4).Value = fid Else ws.Cells(rr, 4).ClearContents
    ws.Cells(rr, 5).NumberFormat = "@"
    ws.Cells(rr, 5).Value = Gt("txtFaNr")
    If ParseDt(Gt("txtFaData"), d) Then
        ws.Cells(rr, 6).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rr, 6).Value = d
    Else
        ws.Cells(rr, 6).ClearContents
    End If
    If ParseDt(Gt("txtFaScad"), d) Then
        ws.Cells(rr, 7).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rr, 7).Value = d
    Else
        ws.Cells(rr, 7).ClearContents
    End If
    ws.Cells(rr, 8).Value = Trim$(Ctl("cboFaCat").Text)
    ws.Cells(rr, 9).NumberFormat = "0.00"
    ws.Cells(rr, 9).Value = ToD(Gt("txtFaSuma"))
    If Ctl("cboFaMod").ListIndex <= 0 Then
        ws.Cells(rr, 10).ClearContents
    Else
        ws.Cells(rr, 10).Value = Ctl("cboFaMod").Text
    End If
    ws.Cells(rr, 11).Value = Gt("txtFaObs")
End Sub

Public Sub Do_btnFaAdd_Click()
    If Not FaCheck(0) Then Exit Sub
    FaWrite 0
    RefreshFa
    FaClearForm
    FaMsg "Factura adaugata. Poti introduce urmatoarea.", True
    FocusC "txtFaNr"
End Sub

Public Sub Do_btnFaUpd_Click()
    If curFa = 0 Then
        FaMsg "Selecteaza mai intai o factura din lista.", False
        Exit Sub
    End If
    If Not FaCheck(curFa) Then Exit Sub
    FaWrite curFa
    If CellS(DbWb.Worksheets(SH_FA), curFa, 12) <> "" Then
        DbWb.Worksheets(SH_FA).Cells(curFa, 12).ClearContents
        RefreshFa
        FaClearForm
        FaMsg "Factura modificata si readusa in centralizator: regenereaza lista cu '4. Repartizeaza luna'.", True
        Exit Sub
    End If
    RefreshFa
    FaClearForm
    FaMsg "Factura modificata.", True
End Sub

Public Sub DelPaymentsOf(ByVal fid As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_PL)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 2) = fid Then ws.Rows(r).Delete
    Next r
End Sub

Public Sub Do_btnFaDel_Click()
    Dim ws As Worksheet, fid As String
    If curFa = 0 Then
        FaMsg "Selecteaza mai intai o factura din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi factura selectata (si platile ei)?", vbYesNo + vbQuestion, "Stergere factura") = vbNo Then Exit Sub
    Set ws = DbWb.Worksheets(SH_FA)
    fid = CellS(ws, curFa, 1)
    DelPaymentsOf fid
    ws.Rows(curFa).Delete
    RefreshFa
    FaClearForm
    FaMsg "Factura stearsa.", True
End Sub

Public Sub FaDelAssoc(ByVal aid As Long)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_FA)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 2) = CStr(aid) Then
            DelPaymentsOf CellS(ws, r, 1)
            ws.Rows(r).Delete
        End If
    Next r
    DelRowsOf SH_RP, aid
End Sub

' ---------------- plati ----------------

Public Sub PlMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblPlMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblPlMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblPlMsg").Caption = t
End Sub

Public Function PlSold(ByRef paidOut As Double) As Double
    Dim ws As Worksheet, pv As Variant, np As Long, r As Long, s As Double, fid As String
    fid = CellS(DbWb.Worksheets(SH_FA), curFa, 1)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    For r = 2 To np
        If VS(pv, r, 2) = fid Then s = s + VD(pv, r, 4)
    Next r
    paidOut = s
    PlSold = CellD(DbWb.Worksheets(SH_FA), curFa, 9) - s
End Function

Public Sub RefreshPl()
    Dim old As Boolean, ws As Worksheet, pv As Variant, np As Long, r As Long, m As Long, fid As String, d As Date
    Dim arr() As String, aid As Long, wi As Worksheet, i As Long, fn As Collection, paid As Double, sold As Double
    old = busy
    busy = True
    aid = SelAsId()
    If curFa = 0 Then
        Ctl("lblPlTitle").Caption = "Corectarea platilor facturii"
        Ctl("lblPlSold").Caption = "Alege factura din lista de mai jos."
        Ctl("lblPlSold").ForeColor = RGB(0, 0, 160)
        Ctl("lstPl").Clear
        ReDim plRw(0 To 0)
        curPl = 0
        SetT "txtPlSuma", ""
        SetT "txtPlDoc", ""
        SetT "txtPlObs", ""
        PlMsg "", True
        busy = old
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FA)
    fid = CellS(ws, curFa, 1)
    Set fn = FzNames()
    Ctl("lblPlTitle").Caption = "Plati - " & FzNm(fn, CellS(ws, curFa, 4)) & " - factura " & CellS(ws, curFa, 5) & " - " & CellS(ws, curFa, 8)
    sold = PlSold(paid)
    Ctl("lblPlSold").Caption = "Suma facturii: " & Format$(CellD(ws, curFa, 9), "0.00") & " lei   |   Achitat: " & _
        Format$(paid, "0.00") & "   |   Sold de plata: " & Format$(sold, "0.00")
    Ctl("lblPlSold").ForeColor = IIf(sold > 0.005, RGB(190, 0, 0), RGB(0, 120, 0))
    Ctl("cboPlSursa").Clear
    Ctl("cboPlSursa").AddItem "Casa"
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) Then Ctl("cboPlSursa").AddItem "Banca " & CellS(wi, r, 3) & " " & CellS(wi, r, 2)
    Next r
    Ctl("cboPlSursa").ListIndex = 0
    Ctl("lstPl").Clear
    ReDim plRw(0 To 0)
    curPl = 0
    SetT "txtPlData", Format$(Date, "dd.mm.yyyy")
    SetT "txtPlSuma", ""
    SetT "txtPlDoc", ""
    SetT "txtPlObs", ""
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    For r = 2 To np
        If VS(pv, r, 2) = fid Then m = m + 1
    Next r
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 3)
        ReDim plRw(0 To m - 1)
        i = 0
        For r = 2 To np
            If VS(pv, r, 2) = fid Then
                plRw(i) = r
                If VDt(pv, r, 3, d) Then arr(i, 0) = Format$(d, "dd.mm.yyyy")
                arr(i, 1) = Format$(VD(pv, r, 4), "0.00")
                arr(i, 2) = VS(pv, r, 5)
                arr(i, 3) = VS(pv, r, 6)
                i = i + 1
            End If
        Next r
        Ctl("lstPl").List = arr
    End If
    PlMsg "", True
    busy = old
End Sub

Public Sub Do_lstPl_Click()
    Dim i As Long, r As Long, ws As Worksheet, d As Date
    If busy Then Exit Sub
    i = Ctl("lstPl").ListIndex
    If i < 0 Then Exit Sub
    r = plRw(i)
    Set ws = DbWb.Worksheets(SH_PL)
    curPl = r
    busy = True
    If CellDt(ws, r, 3, d) Then SetT "txtPlData", Format$(d, "dd.mm.yyyy") Else SetT "txtPlData", ""
    SetT "txtPlSuma", CellS(ws, r, 4)
    Ctl("cboPlSursa").Text = CellS(ws, r, 5)
    SetT "txtPlDoc", CellS(ws, r, 6)
    SetT "txtPlObs", CellS(ws, r, 7)
    busy = False
    PlMsg "", True
End Sub

Public Function PlCheck(ByVal exceptRow As Long) As Boolean
    Dim d As Date, sold As Double, paid As Double, cur As Double, ws As Worksheet, plCash As Boolean, plAv As Double
    If Not ParseDt(Gt("txtPlData"), d) Then
        PlMsg "Data platii este invalida (zz.ll.aaaa).", False
        Exit Function
    End If
    If Gt("txtPlSuma") = "" Or Not IsNum(Gt("txtPlSuma")) Then
        PlMsg "Introdu suma platii (numar pozitiv).", False
        Exit Function
    End If
    If ToD(Gt("txtPlSuma")) <= 0 Then
        PlMsg "Suma platii trebuie sa fie pozitiva.", False
        Exit Function
    End If
    sold = PlSold(paid)
    If exceptRow > 0 Then
        Set ws = DbWb.Worksheets(SH_PL)
        cur = CellD(ws, exceptRow, 4)
        sold = sold + cur
    End If
    If ToD(Gt("txtPlSuma")) > sold + 0.005 Then
        PlMsg "Suma depaseste soldul facturii (" & Format$(sold, "0.00") & " lei).", False
        Exit Function
    End If
    plCash = (Norm(Trim$(Ctl("cboPlSursa").Text)) = "casa")
    plAv = FpAvail(SelAsId(), d, plCash)
    If exceptRow > 0 Then
        If (Norm(CellS(DbWb.Worksheets(SH_PL), exceptRow, 5)) = "casa") = plCash Then plAv = plAv + CellD(DbWb.Worksheets(SH_PL), exceptRow, 4)
    End If
    If ToD(Gt("txtPlSuma")) > plAv + 0.005 Then
        PlMsg "Fonduri insuficiente in " & IIf(plCash, "casa", "banca") & ": disponibil " & Format$(plAv, "0.00") & " lei.", False
        Exit Function
    End If
    PlCheck = True
End Function

Public Sub PlWrite(ByVal rr As Long)
    Dim ws As Worksheet, d As Date
    Set ws = DbWb.Worksheets(SH_PL)
    If rr = 0 Then
        rr = LastRow(ws) + 1
        ws.Cells(rr, 1).Value = NewId(ws)
    End If
    ParseDt Gt("txtPlData"), d
    ws.Cells(rr, 2).Value = CLng(CellD(DbWb.Worksheets(SH_FA), curFa, 1))
    ws.Cells(rr, 3).NumberFormat = "dd.mm.yyyy"
    ws.Cells(rr, 3).Value = d
    ws.Cells(rr, 4).NumberFormat = "0.00"
    ws.Cells(rr, 4).Value = ToD(Gt("txtPlSuma"))
    ws.Cells(rr, 5).Value = Trim$(Ctl("cboPlSursa").Text)
    ws.Cells(rr, 6).NumberFormat = "@"
    ws.Cells(rr, 6).Value = Gt("txtPlDoc")
    ws.Cells(rr, 7).Value = Gt("txtPlObs")
End Sub

Public Sub Do_btnPlAdd_Click()
    If curFa = 0 Then
        PlMsg "Alege mai intai factura din lista.", False
        Exit Sub
    End If
    If Not PlCheck(0) Then Exit Sub
    PlWrite 0
    RefreshPl
    PlFactFill
    AutoReg
    PlMsg "Plata inregistrata.", True
End Sub

Public Sub Do_btnPlUpd_Click()
    If curPl = 0 Then
        PlMsg "Selecteaza mai intai o plata din lista.", False
        Exit Sub
    End If
    If Not PlCheck(curPl) Then Exit Sub
    PlWrite curPl
    RefreshPl
    PlFactFill
    AutoReg
    PlMsg "Plata modificata.", True
End Sub

Public Sub Do_btnPlDel_Click()
    If curPl = 0 Then
        PlMsg "Selecteaza mai intai o plata din lista.", False
        Exit Sub
    End If
    If MsgBox("Stergi plata selectata?", vbYesNo + vbQuestion, "Stergere plata") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_PL).Rows(curPl).Delete
    RefreshPl
    PlFactFill
    AutoReg
    PlMsg "Plata stearsa.", True
End Sub

Public Sub Do_btnPlTot_Click()
    Dim paid As Double, sold As Double
    If curFa = 0 Then
        PlMsg "Alege mai intai factura din lista.", False
        Exit Sub
    End If
    sold = PlSold(paid)
    If sold <= 0.005 Then
        PlMsg "Factura este deja achitata integral.", True
        Exit Sub
    End If
    SetT "txtPlSuma", Format$(sold, "0.00")
End Sub

' ---------------- furnizori ----------------

Public Sub FzMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblFzMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblFzMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblFzMsg").Caption = t
End Sub

Public Sub RefreshFz()
    Dim old As Boolean, zv As Variant, nz As Long, fv As Variant, nf As Long, pv As Variant, np As Long
    Dim r As Long, k As Long, aid As Long, paid() As Double, cnt() As Long, sd() As Double, idx As Collection
    Dim arr() As String, m As Long
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lstFz").Clear
    curFz = 0
    ReDim fzRw(0 To 0)
    SetT "txtFzNume", ""
    SetT "txtFzCui", ""
    SetT "txtFzTel", ""
    SetT "txtFzIban", ""
    SetT "txtFzBanca", ""
    SetT "txtFzEmail", ""
    SetT "txtFzObs", ""
    SetT "txtFzAdr", ""
    SetT "txtFzStare", ""
    SetT "txtFzStareD", ""
    fzAnafD = 0
    Ctl("cboFzCat").Clear
    Dim cats As Variant, i As Long
    cats = CatList()
    For i = 0 To UBound(cats)
        Ctl("cboFzCat").AddItem cats(i)
    Next i
    Ctl("cboFzCat").Text = ""
    nz = LoadBlk(DbWb.Worksheets(SH_FZ), zv, 13)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    ReDim cnt(0 To nz)
    ReDim sd(0 To nz)
    Set idx = New Collection
    For r = 2 To nz
        idx.Add r, "k" & VS(zv, r, 1)
    Next r
    On Error Resume Next
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            k = 0
            k = idx("k" & VS(fv, r, 4))
            If k > 0 Then
                cnt(k) = cnt(k) + 1
                sd(k) = sd(k) + VD(fv, r, 9) - paid(r)
            End If
        End If
    Next r
    On Error GoTo 0
    If nz >= 2 Then
        ReDim arr(0 To nz - 2, 0 To 4)
        ReDim fzRw(0 To nz - 2)
        For r = 2 To nz
            fzRw(r - 2) = r
            arr(r - 2, 0) = VS(zv, r, 2)
            arr(r - 2, 1) = VS(zv, r, 3)
            arr(r - 2, 2) = VS(zv, r, 11)
            arr(r - 2, 3) = CStr(cnt(r))
            arr(r - 2, 4) = Format$(sd(r), "0.00")
        Next r
        Ctl("lstFz").List = arr
    End If
    FzMsg "", True
    busy = old
End Sub

Public Sub Do_lstFz_Click()
    Dim i As Long, r As Long, ws As Worksheet
    If busy Then Exit Sub
    i = Ctl("lstFz").ListIndex
    If i < 0 Then Exit Sub
    r = fzRw(i)
    Set ws = DbWb.Worksheets(SH_FZ)
    curFz = r
    busy = True
    SetT "txtFzNume", CellS(ws, r, 2)
    SetT "txtFzCui", CellS(ws, r, 3)
    SetT "txtFzIban", CellS(ws, r, 4)
    SetT "txtFzBanca", CellS(ws, r, 5)
    SetT "txtFzTel", CellS(ws, r, 6)
    SetT "txtFzEmail", CellS(ws, r, 7)
    Ctl("cboFzCat").Text = CellS(ws, r, 8)
    SetT "txtFzObs", CellS(ws, r, 9)
    SetT "txtFzAdr", CellS(ws, r, 10)
    SetT "txtFzStare", CellS(ws, r, 11)
    SetT "txtFzStareD", CellS(ws, r, 12)
    fzAnafD = 0
    If IsDate(ws.Cells(r, 13).Value) Then fzAnafD = CDate(ws.Cells(r, 13).Value)
    busy = False
    FzMsg "", True
End Sub

Public Function FzCheck(ByVal exceptRow As Long) As Boolean
    Dim ws As Worksheet, v As Variant, n As Long, r As Long
    If Gt("txtFzNume") = "" Then
        FzMsg "Scrie denumirea furnizorului.", False
        Exit Function
    End If
    If Gt("txtFzCui") <> "" Then
        If Not CuiOk(Gt("txtFzCui")) Then
            FzMsg "Atentie: CUI-ul pare invalid (cifra de control). Verifica-l.", False
            If MsgBox("CUI-ul pare invalid. Il salvezi oricum?", vbYesNo + vbQuestion, "CUI") = vbNo Then Exit Function
        End If
    End If
    If Gt("txtFzIban") <> "" Then
        If Not IbanOk(Gt("txtFzIban")) Then
            If MsgBox("IBAN-ul pare invalid. Il salvezi oricum?", vbYesNo + vbQuestion, "IBAN") = vbNo Then Exit Function
        End If
    End If
    Set ws = DbWb.Worksheets(SH_FZ)
    n = LoadBlk(ws, v, 9)
    For r = 2 To n
        If r <> exceptRow And Norm(VS(v, r, 2)) = Norm(Gt("txtFzNume")) Then
            FzMsg "Exista deja un furnizor cu aceasta denumire.", False
            Exit Function
        End If
    Next r
    FzCheck = True
End Function

Public Sub FzWrite(ByVal rr As Long)
    Dim ws As Worksheet, ib As String
    Set ws = DbWb.Worksheets(SH_FZ)
    If rr = 0 Then
        rr = LastRow(ws) + 1
        ws.Cells(rr, 1).Value = NewId(ws)
    End If
    ws.Cells(rr, 2).Value = Gt("txtFzNume")
    ws.Cells(rr, 3).NumberFormat = "@"
    ws.Cells(rr, 3).Value = Gt("txtFzCui")
    ib = UCase$(Replace(Gt("txtFzIban"), " ", ""))
    ws.Cells(rr, 4).Value = ib
    If Gt("txtFzBanca") <> "" Then
        ws.Cells(rr, 5).Value = Gt("txtFzBanca")
    ElseIf ib <> "" Then
        ws.Cells(rr, 5).Value = BancaOf(ib)
    End If
    ws.Cells(rr, 6).NumberFormat = "@"
    ws.Cells(rr, 6).Value = Gt("txtFzTel")
    ws.Cells(rr, 7).Value = Gt("txtFzEmail")
    ws.Cells(rr, 8).Value = Trim$(Ctl("cboFzCat").Text)
    ws.Cells(rr, 9).Value = Gt("txtFzObs")
    ws.Cells(rr, 10).Value = Gt("txtFzAdr")
    ws.Cells(rr, 11).Value = Gt("txtFzStare")
    ws.Cells(rr, 12).Value = Gt("txtFzStareD")
    If fzAnafD <> 0 Then
        ws.Cells(rr, 13).Value = fzAnafD
        ws.Cells(rr, 13).NumberFormat = "dd.mm.yyyy"
    End If
End Sub

Public Sub Do_btnFzAdd_Click()
    If Not FzCheck(0) Then Exit Sub
    FzWrite 0
    RefreshFz
    FzMsg "Furnizor adaugat.", True
End Sub

Public Sub Do_btnFzUpd_Click()
    If curFz = 0 Then
        FzMsg "Selecteaza mai intai un furnizor din lista.", False
        Exit Sub
    End If
    If Not FzCheck(curFz) Then Exit Sub
    FzWrite curFz
    RefreshFz
    FzMsg "Furnizor modificat.", True
End Sub

Public Sub Do_btnFzDel_Click()
    Dim fid As String, fv As Variant, nf As Long, r As Long
    If curFz = 0 Then
        FzMsg "Selecteaza mai intai un furnizor din lista.", False
        Exit Sub
    End If
    fid = CellS(DbWb.Worksheets(SH_FZ), curFz, 1)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 4) = fid Then
            FzMsg "Furnizorul are facturi inregistrate si nu poate fi sters.", False
            Exit Sub
        End If
    Next r
    If MsgBox("Stergi furnizorul selectat?", vbYesNo + vbQuestion, "Stergere furnizor") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_FZ).Rows(curFz).Delete
    RefreshFz
    FzMsg "Furnizor sters.", True
End Sub

Public Sub Do_btnFzRap_Click()
    Dim aid As Long, fv As Variant, nf As Long, pv As Variant, np As Long, fn As Collection, paid() As Double
    Dim r As Long, m As Long, i As Long, j As Long, keys() As String, rws() As Long, tk As String, tr As Long
    Dim wr As Worksheet, prev As Object, d As Date, rw As Long, cur As String, sT As Double, aT As Double
    Dim gT As Double, gA As Double, nm As String
    aid = SelAsId()
    If aid = 0 Then
        FzMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    ReDim keys(0 To IIf(nf > 1, nf, 1))
    ReDim rws(0 To IIf(nf > 1, nf, 1))
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            nm = FzNm(fn, VS(fv, r, 4))
            If nm = "" Then nm = "(fara furnizor)"
            keys(m) = Norm(nm) & "|"
            If VDt(fv, r, 6, d) Then keys(m) = keys(m) & Format$(d, "yyyymmdd") Else keys(m) = keys(m) & "00000000"
            keys(m) = keys(m) & "|" & Format$(r, "000000")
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
    If Not SheetExists("RAPORT_FURNIZORI") Then
        Set wr = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wr.Name = "RAPORT_FURNIZORI"
    Else
        Set wr = DbWb.Worksheets("RAPORT_FURNIZORI")
    End If
    wr.Cells.Clear
    wr.Cells(1, 1).Value = "REGISTRU FURNIZORI - FACTURI SI PLATI - " & CellS(WsA(), AsRowOf(aid), 2)
    wr.Cells(1, 1).Font.Bold = True
    wr.Cells(1, 1).Font.Size = 14
    wr.Cells(2, 1).Value = "Generat la " & Format$(Date, "dd.mm.yyyy")
    wr.Range("A4:I4").Value = Array("Furnizor", "Nr. factura", "Data factura", "Luna", "Categorie", "Suma (lei)", "Achitat (lei)", "Sold (lei)", "Status")
    wr.Range("A4:I4").Font.Bold = True
    wr.Range("A4:I4").Interior.Color = RGB(31, 78, 121)
    wr.Range("A4:I4").Font.Color = RGB(255, 255, 255)
    wr.Range("B5:B" & (m * 2 + 10)).NumberFormat = "@"
    rw = 5
    cur = ""
    For i = 0 To m - 1
        r = rws(i)
        nm = FzNm(fn, VS(fv, r, 4))
        If nm = "" Then nm = "(fara furnizor)"
        If cur <> "" And Norm(nm) <> cur Then
            wr.Cells(rw, 1).Value = "Total " & sNameShown(wr, rw)
            wr.Cells(rw, 6).Value = sT
            wr.Cells(rw, 7).Value = aT
            wr.Cells(rw, 8).Value = sT - aT
            wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Font.Bold = True
            wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Interior.Color = RGB(221, 235, 247)
            rw = rw + 1
            sT = 0
            aT = 0
        End If
        cur = Norm(nm)
        wr.Cells(rw, 1).Value = nm
        wr.Cells(rw, 2).Value = VS(fv, r, 5)
        If VDt(fv, r, 6, d) Then wr.Cells(rw, 3).Value = Format$(d, "dd.mm.yyyy")
        If VDt(fv, r, 3, d) Then wr.Cells(rw, 4).Value = Format$(d, "mm.yyyy")
        wr.Cells(rw, 5).Value = VS(fv, r, 8)
        wr.Cells(rw, 6).Value = VD(fv, r, 9)
        wr.Cells(rw, 7).Value = paid(r)
        wr.Cells(rw, 8).Value = VD(fv, r, 9) - paid(r)
        If VD(fv, r, 9) - paid(r) <= 0.005 Then
            wr.Cells(rw, 9).Value = "Achitata"
        ElseIf paid(r) > 0.005 Then
            wr.Cells(rw, 9).Value = "Achitata partial"
            wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Interior.Color = RGB(255, 235, 156)
        Else
            wr.Cells(rw, 9).Value = "Neachitata"
            wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Interior.Color = RGB(255, 199, 206)
        End If
        sT = sT + VD(fv, r, 9)
        aT = aT + paid(r)
        gT = gT + VD(fv, r, 9)
        gA = gA + paid(r)
        wr.Cells(rw, 10).Value = nm
        rw = rw + 1
    Next i
    If m > 0 Then
        wr.Cells(rw, 1).Value = "Total " & wr.Cells(rw - 1, 10).Value
        wr.Cells(rw, 6).Value = sT
        wr.Cells(rw, 7).Value = aT
        wr.Cells(rw, 8).Value = sT - aT
        wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Font.Bold = True
        wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Interior.Color = RGB(221, 235, 247)
        rw = rw + 1
        wr.Cells(rw, 1).Value = "TOTAL GENERAL"
        wr.Cells(rw, 6).Value = gT
        wr.Cells(rw, 7).Value = gA
        wr.Cells(rw, 8).Value = gT - gA
        wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 9)).Font.Bold = True
        wr.Range(wr.Cells(5, 10), wr.Cells(rw, 10)).ClearContents
        wr.Range("A4:I" & rw).Borders.LineStyle = 1
        wr.Range("F5:H" & rw).NumberFormat = "0.00"
    End If
    rw = rw + 3
    wr.Cells(rw - 1, 1).Value = "PLATI EFECTUATE"
    wr.Cells(rw - 1, 1).Font.Bold = True
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 6)).Value = Array("Data platii", "Furnizor", "Factura", "Suma (lei)", "Sursa", "Document")
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 6)).Font.Bold = True
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 6)).Interior.Color = RGB(31, 78, 121)
    wr.Range(wr.Cells(rw, 1), wr.Cells(rw, 6)).Font.Color = RGB(255, 255, 255)
    Dim pr0 As Long, fk As Collection, fr As Long, pdt As Date
    pr0 = rw + 1
    Set fk = New Collection
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then fk.Add r, "k" & VS(fv, r, 1)
    Next r
    rw = pr0
    On Error Resume Next
    For r = 2 To np
        fr = 0
        fr = fk("k" & VS(pv, r, 2))
        If fr > 0 Then
            If VDt(pv, r, 3, pdt) Then wr.Cells(rw, 1).Value = Format$(pdt, "dd.mm.yyyy")
            wr.Cells(rw, 2).Value = FzNm(fn, VS(fv, fr, 4))
            wr.Cells(rw, 3).NumberFormat = "@"
            wr.Cells(rw, 3).Value = VS(fv, fr, 5)
            wr.Cells(rw, 4).Value = VD(pv, r, 4)
            wr.Cells(rw, 5).Value = VS(pv, r, 5)
            wr.Cells(rw, 6).NumberFormat = "@"
            wr.Cells(rw, 6).Value = VS(pv, r, 6)
            rw = rw + 1
        End If
    Next r
    On Error GoTo eh
    If rw > pr0 Then
        wr.Range(wr.Cells(pr0 - 1, 1), wr.Cells(rw - 1, 6)).Borders.LineStyle = 1
        wr.Range(wr.Cells(pr0, 4), wr.Cells(rw - 1, 4)).NumberFormat = "0.00"
    End If
    wr.Columns(1).ColumnWidth = 34
    wr.Columns(2).ColumnWidth = 24
    wr.Columns(3).ColumnWidth = 14
    wr.Columns(4).ColumnWidth = 12
    wr.Columns(5).ColumnWidth = 30
    wr.Columns(6).ColumnWidth = 18
    wr.Columns(7).ColumnWidth = 14
    wr.Columns(8).ColumnWidth = 14
    wr.Columns(9).ColumnWidth = 18
    wr.Columns(10).ColumnWidth = 2
    DbWb.Activate: prev.Activate
    FastOff
    FzMsg "Raport generat in foaia RAPORT_FURNIZORI" & PrTail(PrintDirect(wr)) & ".", True
    Exit Sub
eh:
    FastReset
    FzMsg "Eroare la raport: " & Err.Description, False
End Sub

Public Function sNameShown(ByVal wr As Worksheet, ByVal rw As Long) As String
    sNameShown = wr.Cells(rw - 1, 10).Value
End Function

' ============================================================
'  Contabilitate > Facturi neachitate: plata facturilor selectate + fisa furnizor
' ============================================================

Public Function SubFrame(ByVal host As Object, ByVal nm As String, ByVal t As Single, ByVal h As Single) As Object
    Dim f As Object
    Set f = host.Controls.Add("Forms.Frame.1", nm, True)
    f.Left = 2
    f.Top = t
    f.Width = 830
    f.Height = h
    f.Caption = ""
    f.BackColor = &H8000000F
    f.SpecialEffect = 0
    f.BorderStyle = 0
    reg.Add f, nm
    Set SubFrame = f
End Function

Public Sub FpMsg(ByVal t As String, ByVal ok As Boolean)
    Dim col As Long
    If ok Then col = RGB(0, 120, 0) Else col = RGB(160, 0, 0)
    Ctl("lblFpMsg").ForeColor = col
    Ctl("lblFpMsg").Caption = t
    Ctl("lblFpMsg2").ForeColor = col
    Ctl("lblFpMsg2").Caption = t
End Sub

Public Function FpSupName(ByVal fn As Collection, ByVal id As String) As String
    FpSupName = FzNm(fn, id)
    If FpSupName = "" Then FpSupName = "(fara furnizor)"
End Function

Public Function FpSupList(ByVal aid As Long, ByRef fv As Variant, ByVal nf As Long, ByVal fn As Collection, ByRef ids() As String) As Long
    Dim seen As Collection, r As Long, m As Long, k() As String, i As Long, j As Long
    Dim tk As String, ti As String, id As String, dup As Boolean
    Set seen = New Collection
    ReDim ids(0 To nf + 1)
    ReDim k(0 To nf + 1)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            id = VS(fv, r, 4)
            dup = False
            On Error Resume Next
            seen.Add id, "k" & id
            If Err.Number <> 0 Then dup = True
            Err.Clear
            On Error GoTo 0
            If Not dup Then
                m = m + 1
                ids(m) = id
                k(m) = Norm(FpSupName(fn, id))
            End If
        End If
    Next r
    For i = 2 To m
        tk = k(i)
        ti = ids(i)
        j = i - 1
        Do While j >= 1
            If k(j) <= tk Then Exit Do
            k(j + 1) = k(j)
            ids(j + 1) = ids(j)
            j = j - 1
        Loop
        k(j + 1) = tk
        ids(j + 1) = ti
    Next i
    FpSupList = m
End Function

Public Function FpSelFid(ByRef isAll As Boolean) As String
    Dim t As String
    t = Ctl("cboFpFz").Text
    isAll = (Ctl("cboFpFz").ListIndex <= 0)
    If isAll Then Exit Function
    If t = "(fara furnizor)" Then Exit Function
    FpSelFid = CStr(FzIdOf(t, False))
End Function

Public Function FpStare(ByVal so As Double, ByVal pd As Double, ByVal sc As Date) As String
    If so <= 0.005 Then
        FpStare = "Achitata"
    ElseIf sc <> 0 And sc < Date Then
        FpStare = "Scadenta depasita " & CStr(CLng(Date - sc)) & " zile"
        If pd > 0.005 Then FpStare = FpStare & " (partial)"
    ElseIf pd > 0.005 Then
        FpStare = "Achitata partial"
    Else
        FpStare = "Neachitata"
    End If
End Function

Public Sub FpFillFz(ByVal aid As Long)
    Dim old As Boolean, fv As Variant, nf As Long, fn As Collection, ids() As String, n As Long, i As Long, keep As String
    old = busy
    busy = True
    keep = Ctl("cboFpFz").Text
    Ctl("cboFpFz").Clear
    Ctl("cboFpFz").AddItem "(Toti furnizorii)"
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    Set fn = FzNames()
    n = FpSupList(aid, fv, nf, fn, ids)
    For i = 1 To n
        Ctl("cboFpFz").AddItem FpSupName(fn, ids(i))
    Next i
    Ctl("cboFpFz").ListIndex = 0
    For i = 0 To Ctl("cboFpFz").ListCount - 1
        If Ctl("cboFpFz").List(i) = keep Then Ctl("cboFpFz").ListIndex = i
    Next i
    busy = old
End Sub

Public Sub FpFillSursa(ByVal aid As Long)
    Dim wi As Worksheet, r As Long, old As Boolean
    old = busy
    busy = True
    Ctl("cboFpSursa").Clear
    Ctl("cboFpSursa").AddItem "Casa"
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) Then Ctl("cboFpSursa").AddItem "Banca " & CellS(wi, r, 3) & " " & CellS(wi, r, 2)
    Next r
    Ctl("cboFpSursa").ListIndex = 0
    busy = old
End Sub

Public Sub FpBal(ByVal aid As Long, ByVal asOf As Date, ByRef casa As Double, ByRef banca As Double)
    Dim cv As Variant, nc As Long, dv As Variant, nd As Long, pv As Variant, np As Long, fv As Variant, nf As Long
    Dim r As Long, dd As Date, fa As Collection, fr As Long, wi As Worksheet, ar As Long, isC As Boolean
    ar = AsRowOf(aid)
    casa = CellD(WsA(), ar, 21)
    banca = 0
    Set wi = DbWb.Worksheets(SH_I)
    For r = 2 To LastRow(wi)
        If CellS(wi, r, 1) = CStr(aid) Then banca = banca + CellD(wi, r, 5)
    Next r
    nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 18)
    For r = 2 To nc
        If VS(cv, r, 2) = CStr(aid) And VS(cv, r, 16) = "" Then
            If VDt(cv, r, 6, dd) Then
                If dd <= asOf Then
                    If Norm(VS(cv, r, 15)) = "numerar" Then casa = casa + VD(cv, r, 9) Else banca = banca + VD(cv, r, 9)
                End If
            End If
        End If
    Next r
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For r = 2 To nd
        If VS(dv, r, 2) = CStr(aid) And VS(dv, r, 19) = "" Then
            If VDt(dv, r, 7, dd) Then
                If dd <= asOf Then
                    isC = (VS(dv, r, 14) = "Numerar")
                    If VS(dv, r, 23) = "Depunere" Then
                        casa = casa - VD(dv, r, 10)
                        banca = banca + VD(dv, r, 10)
                    ElseIf VS(dv, r, 23) = "Ridicare" Then
                        casa = casa + VD(dv, r, 10)
                        banca = banca - VD(dv, r, 10)
                    ElseIf VS(dv, r, 3) = "Incasare" Then
                        If isC Then casa = casa + VD(dv, r, 10) Else banca = banca + VD(dv, r, 10)
                    ElseIf VS(dv, r, 13) = "" Then
                        If isC Then casa = casa - VD(dv, r, 10) Else banca = banca - VD(dv, r, 10)
                    End If
                End If
            End If
        End If
    Next r
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    If nf >= 2 And np >= 2 Then
        Set fa = New Collection
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then fa.Add r, "k" & VS(fv, r, 1)
        Next r
        On Error Resume Next
        For r = 2 To np
            fr = 0
            fr = fa("k" & VS(pv, r, 2))
            If fr > 0 Then
                If VDt(pv, r, 3, dd) Then
                    If dd <= asOf Then
                        If Norm(VS(pv, r, 5)) = "casa" Then casa = casa - VD(pv, r, 4) Else banca = banca - VD(pv, r, 4)
                    End If
                End If
            End If
        Next r
        On Error GoTo 0
    End If
    casa = Round(casa, 2)
    banca = Round(banca, 2)
End Sub

' disponibil pentru o plata la data d: minimul dintre soldul la acea data si soldul final (dupa toate miscarile)
Public Function FpAvail(ByVal aid As Long, ByVal d As Date, ByVal cash As Boolean) As Double
    Dim c1 As Double, b1 As Double, c2 As Double, b2 As Double
    FpBal aid, d, c1, b1
    FpBal aid, DateSerial(2099, 12, 31), c2, b2
    If cash Then
        FpAvail = c1
        If c2 < FpAvail Then FpAvail = c2
    Else
        FpAvail = b1
        If b2 < FpAvail Then FpAvail = b2
    End If
End Function

Public Sub FpShowBal(ByVal aid As Long)
    Dim c As Double, b As Double
    FpBal aid, Date, c, b
    Ctl("lblFpBal").Caption = "Disponibil azi:  Casa " & Format$(c, "0.00") & " lei   |   Banca " & Format$(b, "0.00") & " lei"
    If c < -0.005 Or b < -0.005 Then
        Ctl("lblFpBal").ForeColor = RGB(190, 0, 0)
    Else
        Ctl("lblFpBal").ForeColor = RGB(0, 100, 0)
    End If
End Sub

Public Sub FpLoad()
    Dim aid As Long, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double, fn As Collection
    Dim r As Long, m As Long, i As Long, j As Long, keys() As String, rws() As Long, tk As String, tr As Long
    Dim fsel As String, fil As Boolean, d As Date, sd As Date, so As Double, sc As Date, nm As String
    Dim sT As Double, nT As Long, dT As Double, old As Boolean, arr() As String, isAll As Boolean, showAll As Boolean
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lblFpTitle").Caption = "Facturi / Bon fiscal - " & CellS(WsA(), AsRowOf(aid), 2)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    fsel = FpSelFid(isAll)
    fil = Not isAll
    showAll = CBool(Ctl("chkFpAll").Value)
    ReDim keys(0 To nf + 1)
    ReDim rws(0 To nf + 1)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            If (Not fil) Or VS(fv, r, 4) = fsel Then
                so = Round(VD(fv, r, 9) - paid(r), 2)
                If so > 0.005 Or showAll Then
                    nm = FpSupName(fn, VS(fv, r, 4))
                    sd = 0
                    VDt fv, r, 6, sd
                    keys(m) = Norm(nm) & "|" & Format$(sd, "yyyymmdd") & "|" & Format$(r, "000000")
                    rws(m) = r
                    m = m + 1
                End If
            End If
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
    fpN = m
    ReDim fpRw(0 To IIf(m > 0, m - 1, 0))
    ReDim fpSo(0 To IIf(m > 0, m - 1, 0))
    ReDim fpFz(0 To IIf(m > 0, m - 1, 0))
    ReDim fpSc(0 To IIf(m > 0, m - 1, 0))
    Ctl("lstFp").Clear
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 7)
        For i = 0 To m - 1
            r = rws(i)
            fpRw(i) = r
            fpFz(i) = VS(fv, r, 4)
            so = Round(VD(fv, r, 9) - paid(r), 2)
            fpSo(i) = so
            arr(i, 0) = FpSupName(fn, VS(fv, r, 4))
            arr(i, 1) = VS(fv, r, 5)
            d = 0
            If VDt(fv, r, 6, d) Then arr(i, 2) = Format$(d, "dd.mm.yyyy")
            sc = 0
            If VDt(fv, r, 7, sc) Then arr(i, 3) = Format$(sc, "dd.mm.yyyy")
            fpSc(i) = sc
            arr(i, 4) = Format$(VD(fv, r, 9), "0.00")
            arr(i, 5) = Format$(paid(r), "0.00")
            arr(i, 6) = Format$(so, "0.00")
            arr(i, 7) = FpStare(so, paid(r), sc)
            If so > 0.005 Then
                sT = sT + so
                nT = nT + 1
                If sc <> 0 And sc < Date Then dT = dT + so
            End If
        Next i
        Ctl("lstFp").List = arr
    End If
    If nT = 0 Then
        Ctl("lblFpTot").ForeColor = RGB(0, 120, 0)
        Ctl("lblFpTot").Caption = "Nu exista facturi neachitate" & IIf(fil, " la furnizorul ales.", ".")
    Else
        Ctl("lblFpTot").ForeColor = RGB(190, 0, 0)
        Ctl("lblFpTot").Caption = "De platit: " & Format$(sT, "0.00") & " lei in " & CStr(nT) & " facturi   |   din care cu scadenta depasita: " & Format$(dT, "0.00") & " lei"
    End If
    busy = old
    FpShowBal aid
    FpSel
End Sub

Public Sub FpSel()
    Dim i As Long, n As Long, s As Double
    If Not Ctl("fraFpA").Visible Then Exit Sub
    For i = 0 To fpN - 1
        If Ctl("lstFp").Selected(i) Then
            n = n + 1
            s = s + fpSo(i)
        End If
    Next i
    If n = 0 Then
        Ctl("lblFpSel").Caption = "Bifeaza (click) facturile pe care le platesti, apoi alege data, sursa si apasa 'Pune plata'."
        Ctl("lblFpSel").ForeColor = RGB(89, 89, 89)
    Else
        Ctl("lblFpSel").Caption = "Selectate: " & CStr(n) & " facturi   |   sold de achitat: " & Format$(s, "0.00") & " lei"
        Ctl("lblFpSel").ForeColor = RGB(31, 78, 121)
    End If
End Sub

Public Sub Do_lstFp_Click()
    If busy Then Exit Sub
    FpSel
End Sub

Public Sub Do_lstFp_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If busy Then Exit Sub
    FpSel
End Sub

Public Sub Do_lstFp_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If busy Then Exit Sub
    FpSel
End Sub

Public Sub Do_btnFpAll_Click()
    Dim i As Long
    For i = 0 To fpN - 1
        Ctl("lstFp").Selected(i) = (fpSo(i) > 0.005)
    Next i
    FpSel
End Sub

Public Sub Do_btnFpNone_Click()
    Dim i As Long
    For i = 0 To fpN - 1
        Ctl("lstFp").Selected(i) = False
    Next i
    FpSel
End Sub

Public Sub Do_btnFpDue_Click()
    Dim i As Long
    For i = 0 To fpN - 1
        Ctl("lstFp").Selected(i) = (fpSo(i) > 0.005 And fpSc(i) <> 0 And fpSc(i) < Date)
    Next i
    FpSel
End Sub

Public Sub FpShow()
    Dim aid As Long
    aid = SelAsId()
    fpMode = 0
    Ctl("fraFpA").Visible = True
    Ctl("fraFpB").Visible = False
    Ctl("chkFpAll").Visible = True
    Ctl("btnFpMode").Caption = "Fisa furnizor (facturi, plati, sold) >>"
    FpFillFz aid
    FpFillSursa aid
    SetT "txtFpData", Format$(Date, "dd.mm.yyyy")
    SetT "txtFpSuma", ""
    SetT "txtFpDoc", ""
    SetT "txtFpObs", ""
    FpMsg "", True
    FpLoad
    PageVis ncIn, False
    Ctl("frFp").Visible = True
    Ctl("frFp").ZOrder 0
End Sub

Public Sub FpView()
    Dim isAll As Boolean, fid As String
    fid = FpSelFid(isAll)
    If fpMode = 1 Then
        If isAll Then
            fpMode = 0
            Ctl("fraFpB").Visible = False
            Ctl("fraFpA").Visible = True
            Ctl("chkFpAll").Visible = True
            Ctl("btnFpMode").Caption = "Fisa furnizor (facturi, plati, sold) >>"
            FpLoad
        Else
            FpLedger
        End If
    Else
        FpLoad
    End If
End Sub

Public Sub Do_cboFpFz_Change()
    If busy Then Exit Sub
    FpView
End Sub

Public Sub Do_chkFpAll_Click()
    If busy Then Exit Sub
    If fpMode = 0 Then FpLoad
End Sub

Public Sub Do_btnFpMode_Click()
    Dim isAll As Boolean, fid As String
    If fpMode = 0 Then
        fid = FpSelFid(isAll)
        If isAll Then
            FpMsg "Alege mai intai un furnizor din lista de sus, ca sa-i vezi fisa.", False
            Exit Sub
        End If
        fpMode = 1
        Ctl("fraFpA").Visible = False
        Ctl("fraFpB").Visible = True
        Ctl("chkFpAll").Visible = False
        Ctl("btnFpMode").Caption = "<< Inapoi la facturi neachitate"
        FpMsg "", True
        FpLedger
    Else
        fpMode = 0
        Ctl("fraFpB").Visible = False
        Ctl("fraFpA").Visible = True
        Ctl("chkFpAll").Visible = True
        Ctl("btnFpMode").Caption = "Fisa furnizor (facturi, plati, sold) >>"
        FpMsg "", True
        FpLoad
    End If
End Sub

Public Sub Do_btnFpPay_Click()
    Dim aid As Long, i As Long, k As Long, n As Long, tot As Double, d As Date, amt As Double, full As Boolean
    Dim ws As Worksheet, rr As Long, pay As Double, rest As Double, sel() As Long, multi As Boolean, src As String
    Dim fn As Collection, wf As Worksheet, nPl As Long, txt As String, av As Double
    aid = SelAsId()
    If aid = 0 Then
        FpMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtFpData"), d) Then
        FpMsg "Data platii este invalida (zz.ll.aaaa).", False
        Exit Sub
    End If
    src = Trim$(Ctl("cboFpSursa").Text)
    If src = "" Then
        FpMsg "Alege sursa platii (Casa sau cont bancar).", False
        Exit Sub
    End If
    ReDim sel(0 To IIf(fpN > 0, fpN - 1, 0))
    For i = 0 To fpN - 1
        If Ctl("lstFp").Selected(i) And fpSo(i) > 0.005 Then
            sel(n) = i
            n = n + 1
            tot = tot + fpSo(i)
            If fpFz(i) <> fpFz(sel(0)) Then multi = True
        End If
    Next i
    If n = 0 Then
        FpMsg "Bifeaza cel putin o factura neachitata din lista.", False
        Exit Sub
    End If
    tot = Round(tot, 2)
    full = True
    If Gt("txtFpSuma") <> "" Then
        If Not IsNum(Gt("txtFpSuma")) Then
            FpMsg "Suma de achitat este invalida.", False
            Exit Sub
        End If
        amt = Round(ToD(Gt("txtFpSuma")), 2)
        If amt <= 0 Then
            FpMsg "Suma de achitat trebuie sa fie pozitiva.", False
            Exit Sub
        End If
        If amt > tot + 0.005 Then
            FpMsg "Suma depaseste soldul facturilor selectate (" & Format$(tot, "0.00") & " lei).", False
            Exit Sub
        End If
        If Abs(amt - tot) > 0.005 Then
            If multi Then
                FpMsg "O plata partiala se poate imparti doar facturilor aceluiasi furnizor. Selecteaza facturile unui singur furnizor sau lasa suma goala.", False
                Exit Sub
            End If
            full = False
        End If
    End If
    If full Then
        rest = tot
    Else
        rest = amt
    End If
    av = FpAvail(aid, d, (Norm(src) = "casa"))
    If rest > av + 0.005 Then
        FpMsg "Fonduri insuficiente in " & IIf(Norm(src) = "casa", "casa", "banca") & ": disponibil " & Format$(av, "0.00") & " lei, iar plata este de " & Format$(rest, "0.00") & " lei. Alege alta sursa, o suma mai mica sau inregistreaza intai incasarile.", False
        Exit Sub
    End If
    txt = "Inregistrez plata de " & Format$(rest, "0.00") & " lei pe " & CStr(n) & " factura(i)"
    If Not full Then txt = txt & " (partial, de la cea mai veche)"
    txt = txt & vbCrLf & "Sursa: " & src & ", data " & Format$(d, "dd.mm.yyyy") & ". Continui?"
    If MsgBox(txt, vbYesNo + vbQuestion, "Plata facturi") = vbNo Then Exit Sub
    Set ws = DbWb.Worksheets(SH_PL)
    Set wf = DbWb.Worksheets(SH_FA)
    For k = 0 To n - 1
        If full Then
            pay = fpSo(sel(k))
        Else
            pay = fpSo(sel(k))
            If rest < pay Then pay = rest
        End If
        pay = Round(pay, 2)
        If pay > 0.004 Then
            rr = LastRow(ws) + 1
            ws.Cells(rr, 1).Value = NewId(ws)
            ws.Cells(rr, 2).Value = CLng(CellD(wf, fpRw(sel(k)), 1))
            ws.Cells(rr, 3).NumberFormat = "dd.mm.yyyy"
            ws.Cells(rr, 3).Value = d
            ws.Cells(rr, 4).NumberFormat = "0.00"
            ws.Cells(rr, 4).Value = pay
            ws.Cells(rr, 5).Value = src
            ws.Cells(rr, 6).NumberFormat = "@"
            ws.Cells(rr, 6).Value = Gt("txtFpDoc")
            ws.Cells(rr, 7).Value = Gt("txtFpObs")
            rest = Round(rest - pay, 2)
            nPl = nPl + 1
        End If
    Next k
    AutoReg
    SetT "txtFpSuma", ""
    SetT "txtFpDoc", ""
    SetT "txtFpObs", ""
    FpLoad
    FpMsg "Plata inregistrata: " & CStr(nPl) & " inregistrari, total " & Format$(IIf(full, tot, amt), "0.00") & " lei din " & src & ". Registrul de " & IIf(Left$(src, 5) = "Banca", "banca", "casa") & " s-a actualizat.", True
End Sub

' --- fisa furnizor: miscari ordonate cronologic (facturi = datorie, plati = scadere) ---
Public Function FpLed(ByVal aid As Long, ByVal fid As String, ByRef fv As Variant, ByVal nf As Long, _
                       ByRef pv As Variant, ByVal np As Long, ByRef lt() As Long, ByRef lr() As Long) As Long
    Dim fk As Collection, r As Long, m As Long, d As Date, k() As String, i As Long, j As Long
    Dim tk As String, tt As Long, tr As Long, fr As Long
    ReDim k(0 To nf + np + 1)
    ReDim lt(0 To nf + np + 1)
    ReDim lr(0 To nf + np + 1)
    Set fk = New Collection
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And VS(fv, r, 4) = fid Then
            fk.Add r, "k" & VS(fv, r, 1)
            d = 0
            If Not VDt(fv, r, 6, d) Then
                d = 0
                VDt fv, r, 3, d
            End If
            lt(m) = 0
            lr(m) = r
            k(m) = Format$(d, "yyyymmdd") & "0" & Format$(r, "000000")
            m = m + 1
        End If
    Next r
    On Error Resume Next
    For r = 2 To np
        fr = 0
        fr = fk("k" & VS(pv, r, 2))
        If fr > 0 Then
            d = 0
            VDt pv, r, 3, d
            lt(m) = 1
            lr(m) = r
            k(m) = Format$(d, "yyyymmdd") & "1" & Format$(r, "000000")
            m = m + 1
        End If
    Next r
    On Error GoTo 0
    For i = 1 To m - 1
        tk = k(i)
        tt = lt(i)
        tr = lr(i)
        j = i - 1
        Do While j >= 0
            If k(j) <= tk Then Exit Do
            k(j + 1) = k(j)
            lt(j + 1) = lt(j)
            lr(j + 1) = lr(j)
            j = j - 1
        Loop
        k(j + 1) = tk
        lt(j + 1) = tt
        lr(j + 1) = tr
    Next i
    FpLed = m
End Function

Public Sub FpLedger()
    Dim aid As Long, fid As String, isAll As Boolean, fv As Variant, nf As Long, pv As Variant, np As Long
    Dim paid() As Double, fk As Collection, n As Long, i As Long, r As Long, fr As Long, arr() As String
    Dim cumF As Double, cumP As Double, d As Date, sc As Date, so As Double, scT As Double, fn As Collection
    Dim old As Boolean, s As String, ob As String
    old = busy
    busy = True
    aid = SelAsId()
    fid = FpSelFid(isAll)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    n = FpLed(aid, fid, fv, nf, pv, np, fpLt, fpLr)
    fpLn = n
    Set fk = New Collection
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And VS(fv, r, 4) = fid Then fk.Add r, "k" & VS(fv, r, 1)
    Next r
    Ctl("lstFpL").Clear
    If n > 0 Then
        ReDim arr(0 To n - 1, 0 To 6)
        For i = 0 To n - 1
            r = fpLr(i)
            If fpLt(i) = 0 Then
                cumF = cumF + VD(fv, r, 9)
                d = 0
                If Not VDt(fv, r, 6, d) Then
                    d = 0
                    VDt fv, r, 3, d
                End If
                If d <> 0 Then arr(i, 0) = Format$(d, "dd.mm.yyyy")
                arr(i, 1) = "Factura " & VS(fv, r, 5)
                s = VS(fv, r, 8)
                d = 0
                If VDt(fv, r, 3, d) Then s = s & " (luna " & Format$(d, "mm.yyyy") & ")"
                arr(i, 2) = s
                arr(i, 3) = Format$(VD(fv, r, 9), "0.00")
                sc = 0
                VDt fv, r, 7, sc
                so = Round(VD(fv, r, 9) - paid(r), 2)
                arr(i, 6) = FpStare(so, paid(r), sc)
                If so > 0.005 Then arr(i, 6) = arr(i, 6) & " - sold " & Format$(so, "0.00")
                If so > 0.005 And sc <> 0 And sc < Date Then scT = scT + so
            Else
                cumP = cumP + VD(pv, r, 4)
                d = 0
                If VDt(pv, r, 3, d) Then arr(i, 0) = Format$(d, "dd.mm.yyyy")
                ob = VS(pv, r, 6)
                If ob = "" Then ob = "Plata"
                arr(i, 1) = ob
                fr = 0
                On Error Resume Next
                fr = fk("k" & VS(pv, r, 2))
                On Error GoTo 0
                s = "Plata"
                If fr > 0 Then s = s & " factura " & VS(fv, fr, 5)
                s = s & " din " & VS(pv, r, 5)
                If VS(pv, r, 7) <> "" Then s = s & " - " & VS(pv, r, 7)
                arr(i, 2) = s
                arr(i, 4) = Format$(VD(pv, r, 4), "0.00")
            End If
            arr(i, 5) = Format$(cumF - cumP, "0.00")
        Next i
        Ctl("lstFpL").List = arr
    End If
    If Abs(cumF - cumP) <= 0.005 Then
        Ctl("lblFpLSum").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblFpLSum").ForeColor = RGB(190, 0, 0)
    End If
    Ctl("lblFpLSum").Caption = Ctl("cboFpFz").Text & ":  facturat " & Format$(cumF, "0.00") & "  |  achitat " & _
        Format$(cumP, "0.00") & "  |  SOLD DE PLATA " & Format$(cumF - cumP, "0.00") & " lei" & _
        IIf(scT > 0.005, "  (din care scadent: " & Format$(scT, "0.00") & ")", "")
    busy = old
End Sub

Public Sub Do_btnFpDelPl_Click()
    Dim i As Long
    i = Ctl("lstFpL").ListIndex
    If i < 0 Or i >= fpLn Then
        FpMsg "Selecteaza mai intai o plata din lista (randurile cu 'Plata ...').", False
        Exit Sub
    End If
    If fpLt(i) <> 1 Then
        FpMsg "Randul ales este o factura. Selecteaza un rand de plata ca sa-l poti sterge.", False
        Exit Sub
    End If
    If MsgBox("Stergi plata selectata? Soldul facturii creste cu suma ei, iar registrul de casa/banca se reface.", vbYesNo + vbQuestion, "Stergere plata") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_PL).Rows(fpLr(i)).Delete
    AutoReg
    FpLedger
    FpMsg "Plata a fost stearsa.", True
End Sub

Public Sub Do_btnFpFisa_Click()
    Dim aid As Long, fid As String, isAll As Boolean
    aid = SelAsId()
    fid = FpSelFid(isAll)
    If isAll Then
        FpMsg "Alege un furnizor.", False
        Exit Sub
    End If
    FpFisaSheet aid, fid, False
End Sub

Public Sub Do_btnFpFisaAll_Click()
    FpFisaSheet SelAsId(), "", True
End Sub

Public Sub FpFisaSheet(ByVal aid As Long, ByVal onlyFid As String, ByVal doAll As Boolean)
    Dim wt As Worksheet, prev As Object, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double
    Dim fn As Collection, ids() As String, ns As Long, k As Long, i As Long, n As Long, rw As Long, r As Long
    Dim zv As Variant, nz As Long, z As Long, fr As Long, fk As Collection, lt() As Long, lr() As Long
    Dim cumF As Double, cumP As Double, d As Date, sc As Date, so As Double, scT As Double, fid As String
    Dim nmS As String, cui As String, ib As String, s As String, r0 As Long, ob As String, nsh As Long
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    If SheetExists("FISA_FURNIZOR") Then
        Set wt = DbWb.Worksheets("FISA_FURNIZOR")
        wt.Cells.Clear
        wt.ResetAllPageBreaks
    Else
        Set wt = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        wt.Name = "FISA_FURNIZOR"
    End If
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    nz = LoadBlk(DbWb.Worksheets(SH_FZ), zv, 13)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    If doAll Then
        ns = FpSupList(aid, fv, nf, fn, ids)
    Else
        ns = 1
        ReDim ids(0 To 1)
        ids(1) = onlyFid
    End If
    wt.Columns(1).ColumnWidth = 11
    wt.Columns(2).ColumnWidth = 18
    wt.Columns(3).ColumnWidth = 46
    wt.Columns(4).ColumnWidth = 13
    wt.Columns(5).ColumnWidth = 13
    wt.Columns(6).ColumnWidth = 17
    wt.Columns(7).ColumnWidth = 30
    rw = 1
    For k = 1 To ns
        fid = ids(k)
        nmS = FpSupName(fn, fid)
        cui = ""
        ib = ""
        For z = 2 To nz
            If VS(zv, z, 1) = fid And fid <> "" Then
                cui = VS(zv, z, 3)
                ib = VS(zv, z, 4)
            End If
        Next z
        n = FpLed(aid, fid, fv, nf, pv, np, lt, lr)
        If n > 0 Then
            If nsh > 0 Then
                On Error Resume Next
                wt.HPageBreaks.Add Before:=wt.Cells(rw, 1)
                On Error GoTo eh
            End If
            nsh = nsh + 1
            wt.Cells(rw, 1).Value = "FISA FURNIZOR"
            wt.Cells(rw, 1).Font.Bold = True
            wt.Cells(rw, 1).Font.Size = 14
            rw = rw + 1
            wt.Cells(rw, 1).Value = "Asociatia: " & CellS(WsA(), AsRowOf(aid), 2)
            rw = rw + 1
            s = "Furnizor: " & nmS
            If cui <> "" Then s = s & "   CUI: " & cui
            If ib <> "" Then s = s & "   IBAN: " & ib
            wt.Cells(rw, 1).Value = s
            wt.Cells(rw, 1).Font.Bold = True
            rw = rw + 1
            wt.Cells(rw, 1).Value = "Situatia la data de " & Format$(Date, "dd.mm.yyyy")
            rw = rw + 2
            r0 = rw
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Value = Array("Data", "Document", "Explicatii", "Facturat (lei)", "Achitat (lei)", "Sold curent (lei)", "Stare factura")
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Font.Bold = True
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(31, 78, 121)
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Font.Color = RGB(255, 255, 255)
            rw = rw + 1
            Set fk = New Collection
            For r = 2 To nf
                If VS(fv, r, 2) = CStr(aid) And VS(fv, r, 4) = fid Then fk.Add r, "k" & VS(fv, r, 1)
            Next r
            cumF = 0
            cumP = 0
            scT = 0
            For i = 0 To n - 1
                r = lr(i)
                wt.Cells(rw, 2).NumberFormat = "@"
                If lt(i) = 0 Then
                    cumF = cumF + VD(fv, r, 9)
                    d = 0
                    If Not VDt(fv, r, 6, d) Then
                        d = 0
                        VDt fv, r, 3, d
                    End If
                    If d <> 0 Then
                        wt.Cells(rw, 1).NumberFormat = "dd.mm.yyyy"
                        wt.Cells(rw, 1).Value = d
                    End If
                    wt.Cells(rw, 2).Value = "Factura " & VS(fv, r, 5)
                    s = VS(fv, r, 8)
                    d = 0
                    If VDt(fv, r, 3, d) Then s = s & " (luna " & Format$(d, "mm.yyyy") & ")"
                    wt.Cells(rw, 3).Value = s
                    wt.Cells(rw, 4).Value = VD(fv, r, 9)
                    sc = 0
                    VDt fv, r, 7, sc
                    so = Round(VD(fv, r, 9) - paid(r), 2)
                    s = FpStare(so, paid(r), sc)
                    If so > 0.005 Then s = s & " - sold " & Format$(so, "0.00")
                    wt.Cells(rw, 7).Value = s
                    If so > 0.005 Then
                        wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(255, 235, 156)
                        If sc <> 0 And sc < Date Then
                            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(255, 199, 206)
                            scT = scT + so
                        End If
                    End If
                Else
                    cumP = cumP + VD(pv, r, 4)
                    d = 0
                    If VDt(pv, r, 3, d) Then
                        wt.Cells(rw, 1).NumberFormat = "dd.mm.yyyy"
                        wt.Cells(rw, 1).Value = d
                    End If
                    ob = VS(pv, r, 6)
                    If ob = "" Then ob = "Plata"
                    wt.Cells(rw, 2).Value = ob
                    fr = 0
                    On Error Resume Next
                    fr = fk("k" & VS(pv, r, 2))
                    On Error GoTo eh
                    s = "Plata"
                    If fr > 0 Then s = s & " factura " & VS(fv, fr, 5)
                    s = s & " din " & VS(pv, r, 5)
                    If VS(pv, r, 7) <> "" Then s = s & " - " & VS(pv, r, 7)
                    wt.Cells(rw, 3).Value = s
                    wt.Cells(rw, 5).Value = VD(pv, r, 4)
                End If
                wt.Cells(rw, 6).Value = Round(cumF - cumP, 2)
                rw = rw + 1
            Next i
            wt.Cells(rw, 1).Value = "TOTAL"
            wt.Cells(rw, 4).Value = cumF
            wt.Cells(rw, 5).Value = cumP
            wt.Cells(rw, 6).Value = Round(cumF - cumP, 2)
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Font.Bold = True
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(221, 235, 247)
            wt.Range(wt.Cells(r0, 1), wt.Cells(rw, 7)).Borders.LineStyle = 1
            wt.Range(wt.Cells(r0 + 1, 4), wt.Cells(rw, 6)).NumberFormat = "0.00"
            rw = rw + 2
            wt.Cells(rw, 1).Value = "SOLD DE PLATA: " & Format$(cumF - cumP, "0.00") & " lei"
            If scT > 0.005 Then wt.Cells(rw, 1).Value = wt.Cells(rw, 1).Value & "   (din care cu scadenta depasita: " & Format$(scT, "0.00") & " lei)"
            wt.Cells(rw, 1).Font.Bold = True
            rw = rw + 4
        End If
    Next k
    If nsh = 0 Then
        wt.Cells(1, 1).Value = "Nu exista facturi inregistrate pentru furnizorul / asociatia aleasa."
    End If
    PSetup wt, False, True
    FastOff
    PShow wt
    FpMsg "Fisa a fost generata in foaia FISA_FURNIZOR (" & CStr(nsh) & " furnizor/i) si previzualizata pentru tiparire (Shift = doar afisare).", True
    Exit Sub
eh:
    FastReset
    FpMsg "Eroare la fisa furnizor: " & Err.Description, False
End Sub

' ---------------- mod repartizare ----------------

Public Sub RpMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblRpMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblRpMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblRpMsg").Caption = t
End Sub

Public Sub RefreshRp()
    Dim old As Boolean, cats As Variant, i As Long, aid As Long, src As String, md As String, cnt As Long
    Dim fv As Variant, nf As Long, r As Long, arr() As String, md2 As Variant, keep As String
    old = busy
    busy = True
    aid = SelAsId()
    keep = Ctl("lblRpCat").Caption
    Ctl("lstRp").Clear
    Ctl("cboRpMod").Clear
    md2 = ModList()
    For i = 0 To UBound(md2)
        Ctl("cboRpMod").AddItem md2(i)
    Next i
    Ctl("cboRpMod").ListIndex = 0
    Ctl("lblRpTitle").Caption = "Mod de repartizare a cheltuielilor - " & CellS(WsA(), AsRowOf(aid), 2)
    cats = CatList()
    ReDim rpCat(0 To UBound(cats) + 40)
    cnt = UBound(cats) + 1
    For i = 0 To UBound(cats)
        rpCat(i) = cats(i)
    Next i
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 12)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            For i = 0 To cnt - 1
                If Norm(rpCat(i)) = Norm(VS(fv, r, 8)) Then Exit For
            Next i
            If i >= cnt And cnt <= UBound(rpCat) Then
                rpCat(cnt) = VS(fv, r, 8)
                cnt = cnt + 1
            End If
        End If
    Next r
    rpN = cnt
    ReDim arr(0 To cnt - 1, 0 To 2)
    For i = 0 To cnt - 1
        md = ModeOf(aid, rpCat(i), src)
        arr(i, 0) = rpCat(i)
        arr(i, 1) = md
        arr(i, 2) = src
    Next i
    Ctl("lstRp").List = arr
    RpMsg "", True
    busy = old
End Sub

Public Sub Do_btnFaRp_Click()
    If SelAsId() = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    RefreshRp
    Ctl("lblRpCat").Caption = "(alege din lista)"
    SetT "txtRpOrar", SetFrom(SetAll(SelAsId()), "orar_inc", "")
    PageVis ncFa, False
    Ctl("frRp").Visible = True
    Ctl("frRp").ZOrder 0
End Sub

Public Sub Do_btnRpOrar_Click()
    Dim aid As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    SetPut aid, "orar_inc", Trim$(Gt("txtRpOrar"))
    Ctl("lblRpMsg").ForeColor = RGB(0, 120, 0)
    If Trim$(Gt("txtRpOrar")) = "" Then
        Ctl("lblRpMsg").Caption = "Program de incasare sters; nu se mai tipareste."
    Else
        Ctl("lblRpMsg").Caption = "Program de incasare salvat; apare la urmatoarea repartizare a lunii (lista de plata si centralizator)."
    End If
End Sub

Public Sub Do_btnRpClose_Click()
    Ctl("frRp").Visible = False
    PageVis ncFa, True
    RefreshFa
End Sub

Public Sub Do_lstRp_Click()
    Dim i As Long, src As String
    If busy Then Exit Sub
    i = Ctl("lstRp").ListIndex
    If i < 0 Then Exit Sub
    Ctl("lblRpCat").Caption = rpCat(i)
    SelCombo "cboRpMod", ModeOf(SelAsId(), rpCat(i), src), False
End Sub

Public Sub RpDelRow(ByVal aid As Long, ByVal cat As String)
    Dim ws As Worksheet, r As Long
    Set ws = DbWb.Worksheets(SH_RP)
    For r = LastRow(ws) To 2 Step -1
        If CellS(ws, r, 1) = CStr(aid) And Norm(CellS(ws, r, 2)) = Norm(cat) Then ws.Rows(r).Delete
    Next r
End Sub

Public Sub Do_btnRpSet_Click()
    Dim ws As Worksheet, aid As Long, cat As String, rr As Long
    cat = Ctl("lblRpCat").Caption
    If Ctl("lstRp").ListIndex < 0 Then
        RpMsg "Alege mai intai o categorie din lista.", False
        Exit Sub
    End If
    aid = SelAsId()
    RpDelRow aid, cat
    Set ws = DbWb.Worksheets(SH_RP)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Value = cat
    ws.Cells(rr, 3).Value = Ctl("cboRpMod").Text
    RefreshRp
    RpMsg "Salvat: " & cat & " -> " & Ctl("cboRpMod").Text, True
End Sub

Public Sub Do_btnRpReset_Click()
    If Ctl("lstRp").ListIndex < 0 Then
        RpMsg "Alege mai intai o categorie din lista.", False
        Exit Sub
    End If
    RpDelRow SelAsId(), Ctl("lblRpCat").Caption
    RefreshRp
    RpMsg "Categoria foloseste din nou modul implicit.", True
End Sub

' ---------------- repartizarea lunii pe apartamente ----------------

' categoria dintr-un antet de coloana "cat - ..." sau "cat (lei)" ("" daca nu e coloana de categorie)
'  Programul de incasare (setat in Mod repartizare), tiparit sus in dreapta pe lista de plata si pe centralizator
Public Sub OrarPut(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal aid As Long)
    Dim t As String
    t = Trim$(SetFrom(SetAll(aid), "orar_inc", ""))
    If t = "" Then Exit Sub
    Do While c > 1
        If Not ws.Columns(c).Hidden Then Exit Do
        c = c - 1
    Loop
    ws.Cells(r, c).Value = "Program incasare: " & t
    ws.Cells(r, c).HorizontalAlignment = -4152
    ws.Cells(r, c).Font.Bold = True
    ws.Cells(r, c).Font.Size = 10
End Sub

'  Soldul fondului de rulment al fiecarui apartament inainte de data dLim (deschidere + incasari - plati din fond),
'  aceeasi regula ca in registrul fondului de rulment
Public Sub FondAptStart(ByVal aid As Long, ByRef pv As Variant, ByRef rws() As Long, ByVal m As Long, ByVal dLim As Date, ByRef sold() As Double)
    Dim iv As Variant, ni As Long, dv As Variant, nd As Long, i As Long, ii As Long, r As Long, k As String, dd As Date
    ReDim sold(1 To m)
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For i = 1 To m
        r = rws(i - 1)
        k = AptKey(pv, r)
        sold(i) = VD(pv, r, 21)
        For ii = 2 To ni
            If VS(iv, ii, 2) = CStr(aid) And VS(iv, ii, 3) = k Then
                If Norm(VS(iv, ii, 6)) = "fond rulment" And VDt(iv, ii, 4, dd) Then
                    If dd < dLim Then sold(i) = sold(i) + VD(iv, ii, 5)
                End If
            End If
        Next ii
        For ii = 2 To nd
            If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 3) = "Plata" And VS(dv, ii, 15) = "Fond rulment" And VS(dv, ii, 24) = k Then
                If VDt(dv, ii, 7, dd) Then
                    If dd < dLim Then sold(i) = sold(i) - VD(dv, ii, 10)
                End If
            End If
        Next ii
        sold(i) = Round(sold(i), 2)
    Next i
End Sub

Public Function HdrCat(ByVal h As String) As String
    Dim p As Long
    p = InStr(h, " - ")
    If p > 0 Then
        HdrCat = Left$(h, p - 1)
    ElseIf Right$(h, 6) = " (lei)" Then
        HdrCat = Left$(h, Len(h) - 6)
    End If
End Function

' ------------------------------------------------------------
'  Citiri lunare (apa rece / calda), incalzire pe tip
' ------------------------------------------------------------

Public Function WOf(ByVal i As Long, ByRef pv As Variant, ByVal r As Long, ByVal md As String) As Double
    Select Case Norm(md)
        Case "consum apa rece"
            WOf = cwAR(i)
        Case "consum apa calda"
            WOf = cwAC(i)
        Case "consum agent termic"
            WOf = cwAG(i)
        Case Else
            WOf = ModeW(pv, r, md)
    End Select
End Function

Public Function HTip(ByVal s As String) As Long
    Select Case Norm(s)
        Case "debransat"
            HTip = 2
        Case "partial debransat"
            HTip = 3
        Case "centrala proprie", "contract furnizor"
            HTip = 0
        Case Else
            HTip = 1
    End Select
End Function

Public Function SortedApts(ByVal aid As Long, ByRef pv As Variant, ByRef rws() As Long) As Long
    Dim wp As Worksheet, np As Long, r As Long, m As Long, i As Long, j As Long
    Dim keys() As String, tk As String, tr As Long
    Set wp = WsP()
    np = LastRow(wp)
    If np < 2 Then Exit Function
    pv = Blk(wp, np)
    ReDim rws(0 To np)
    ReDim keys(0 To np)
    For r = 2 To np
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
    SortedApts = m
End Function

Public Function AptKey(ByRef pv As Variant, ByVal r As Long) As String
    AptKey = VS(pv, r, 3) & "|" & VS(pv, r, 4) & "|" & VS(pv, r, 5)
End Function

Public Function ZoneHas(ByVal zone As String, ByVal bloc As String, ByVal sc As String) As Boolean
    Dim p() As String, i As Long, t As String
    p = Split(zone, ";")
    For i = 0 To UBound(p)
        t = Norm(Trim$(p(i)))
        If t = "toata asociatia" Or t = Norm("Bloc " & bloc & " / Scara " & sc) Then
            ZoneHas = True
            Exit Function
        End If
    Next i
End Function

Public Function GenList(ByVal aid As Long, ByRef gTip() As Long, ByRef gZone() As String, ByRef gKey() As String, ByRef gLbl() As String) As Long
    Dim ws As Worksheet, n As Long, r As Long, k As Long, t As Long
    Set ws = DbWb.Worksheets(SH_M)
    n = LastRow(ws)
    ReDim gTip(0 To n + 1)
    ReDim gZone(0 To n + 1)
    ReDim gKey(0 To n + 1)
    ReDim gLbl(0 To n + 1)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            t = 0
            Select Case Norm(CellS(ws, r, 2))
                Case "apa rece"
                    t = 1
                Case "apa calda"
                    t = 2
            End Select
            If t > 0 Then
                k = k + 1
                gTip(k) = t
                gZone(k) = CellS(ws, r, 3)
                gKey(k) = CellS(ws, r, 2) & "|" & CellS(ws, r, 3) & "|" & CellS(ws, r, 4)
                gLbl(k) = CellS(ws, r, 2) & " - " & CellS(ws, r, 3)
                If CellS(ws, r, 4) <> "" Then gLbl(k) = gLbl(k) & " (" & CellS(ws, r, 4) & ")"
            End If
        End If
    Next r
    GenList = k
End Function

Public Sub CtImport(ByVal aid As Long, ByVal d As Date)
    Dim nm As String, wg As Worksheet, wc As Worksheet, cv As Variant, nc As Long, gv As Variant, n As Long
    Dim out() As Variant, no As Long, r As Long, dd As Date, c As Long, hr As Long
    nm = "CT_" & aid
    If Not SheetExists(nm) Then Exit Sub
    Set wg = DbWb.Worksheets(nm)
    If Not ParseMon(CStr(wg.Cells(2, 2).Value), d) Then Exit Sub
    n = wg.Cells(wg.Rows.Count, 10).End(-4162).Row
    If n < 14 Then n = 14
    gv = wg.Range(wg.Cells(1, 1), wg.Cells(n, 12)).Value
    For r = 6 To n
        If CStr(gv(r, 1)) = "Nr." Then
            hr = r
            Exit For
        End If
    Next r
    If hr = 0 Then Exit Sub
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    ReDim out(1 To nc + n + 4, 1 To 7)
    For r = 2 To nc
        If VDt(cv, r, 2, dd) And VS(cv, r, 1) = CStr(aid) And Year(dd) = Year(d) And Month(dd) = Month(d) Then
            ' inlocuit
        Else
            no = no + 1
            For c = 1 To 7
                out(no, c) = cv(r, c)
            Next c
        End If
    Next r
    no = no + 1
    out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -1
    out(no, 4) = Val(CStr(gv(3, 5)))
    out(no, 5) = Val(CStr(gv(4, 5)))
    no = no + 1
    out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -3
    out(no, 4) = CStr(gv(5, 5))
    out(no, 5) = CStr(gv(6, 5))
    out(no, 6) = IIf(Norm(CStr(gv(7, 5))) = "da", "1", "0") & "|" & IIf(Norm(CStr(gv(8, 5))) = "da", "1", "0") & "|" & IIf(Norm(CStr(gv(9, 5))) = "da", "1", "0")
    For r = 12 To hr - 1
        If CStr(gv(r, 10)) = "G" Then
            If IsNumeric(gv(r, 5)) And Not IsEmpty(gv(r, 5)) Then
                no = no + 1
                out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -2
                out(no, 4) = gv(r, 5)
                If IsNumeric(gv(r, 3)) And Not IsEmpty(gv(r, 3)) Then out(no, 5) = gv(r, 3)
                If IsNumeric(gv(r, 2)) And Not IsEmpty(gv(r, 2)) Then out(no, 7) = gv(r, 2)
                out(no, 6) = gv(r, 11)
            End If
        End If
    Next r
    For r = hr + 1 To n
        If CStr(gv(r, 10)) <> "" Then
            If Not IsEmpty(gv(r, 8)) Or Not IsEmpty(gv(r, 9)) Or Norm(CStr(gv(r, 12))) = "da" Then
                no = no + 1
                out(no, 1) = aid: out(no, 2) = d: out(no, 3) = 1
                out(no, 6) = gv(r, 10)
                If Not IsEmpty(gv(r, 8)) Then out(no, 4) = gv(r, 8)
                If Not IsEmpty(gv(r, 9)) Then out(no, 5) = gv(r, 9)
                If Norm(CStr(gv(r, 12))) = "da" Then out(no, 7) = "Da"
            End If
        End If
    Next r
    If nc >= 2 Then wc.Range(wc.Cells(2, 1), wc.Cells(nc, 7)).ClearContents
    If no > 0 Then wc.Range("A2").Resize(no, 7).Value = out
    wc.Range(wc.Cells(2, 2), wc.Cells(no + 1, 2)).NumberFormat = "mm.yyyy"
End Sub

Public Function DiffW(ByRef pv As Variant, ByVal r As Long, ByVal md As String, ByVal c As Double, _
    ByVal fC As Boolean, ByVal fP As Boolean, ByVal fN As Boolean, ByVal nel As Boolean) As Double
    Dim pers As Double
    pers = VD(pv, r, 26)
    If c <= 0 And Not fC Then Exit Function
    If pers <= 0 And Not fP Then Exit Function
    If nel And Not fN Then Exit Function
    Select Case Norm(md)
        Case "pe apartament (egal)"
            DiffW = 1
        Case "proportional cu consumul"
            DiffW = c
        Case "cota parte indiviza"
            DiffW = VD(pv, r, 14)
        Case "suprafata utila"
            DiffW = VD(pv, r, 11)
        Case "set (energo-termica)"
            DiffW = VD(pv, r, 25)
        Case "nr. camere"
            DiffW = VD(pv, r, 17)
        Case Else
            If pers > 0 Then
                DiffW = pers
            Else
                DiffW = 1
            End If
    End Select
End Function

Public Sub ParseFlags(ByVal t As String, ByRef fC As Boolean, ByRef fP As Boolean, ByRef fN As Boolean)
    Dim p() As String
    fC = False
    fP = True
    fN = True
    p = Split(t, "|")
    If UBound(p) = 2 Then
        fC = (p(0) = "1")
        fP = (p(1) = "1")
        fN = (p(2) = "1")
    End If
End Sub

Public Sub CtPrepare(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long)
    Dim wc As Worksheet, cv As Variant, nc As Long, r As Long, i As Long, k As Long, g As Long, dd As Date, bestD As Date, hasP As Boolean
    Dim idx As Collection, rdR() As Double, rdC() As Double, sumR As Double, sw As Double, w As Double, wa() As Double
    Dim df As Double, id As Long, ng As Long, kk As String, bestS As Date, hasS As Boolean
    Dim gTip() As Long, gZone() As String, gKey() As String, gLbl() As String, gVal() As Double
    Dim claimR() As Boolean, claimC() As Boolean, nelA() As Boolean, nelD() As Date
    Dim mdR As String, mdC As String, fC As Boolean, fP As Boolean, fN As Boolean, md As String, c As Double
    CtImport aid, d
    ReDim cwAR(1 To m)
    ReDim cwAC(1 To m)
    ReDim cwAG(1 To m)
    ReDim cTip(1 To m)
    ReDim cSU(1 To m)
    ReDim rdR(1 To m)
    ReDim rdC(1 To m)
    ReDim claimR(1 To m)
    ReDim claimC(1 To m)
    ReDim cRdR(1 To m)
    ReDim cRdC(1 To m)
    ReDim nelA(1 To m)
    ReDim nelD(1 To m)
    ReDim wa(1 To m)
    cPDeb = 0
    cPCol = 0
    cHeatGap = 0
    mdR = "Pe persoana"
    mdC = "Pe persoana"
    ParseFlags "", fC, fP, fN
    ng = GenList(aid, gTip, gZone, gKey, gLbl)
    ReDim gVal(0 To ng + 1)
    Set idx = New Collection
    For i = 1 To m
        idx.Add i, "k" & Norm(AptKey(pv, rws(i - 1)))
    Next i
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VDt(cv, r, 2, dd) Then
            id = CLng(VD(cv, r, 3))
            If id = -1 Then
                If dd <= d And (Not hasP Or dd >= bestD) Then
                    bestD = dd
                    hasP = True
                    cPDeb = VD(cv, r, 4)
                    cPCol = VD(cv, r, 5)
                End If
            ElseIf id = -3 Then
                If dd <= d And (Not hasS Or dd >= bestS) Then
                    bestS = dd
                    hasS = True
                    If VS(cv, r, 4) <> "" Then mdR = VS(cv, r, 4)
                    If VS(cv, r, 5) <> "" Then mdC = VS(cv, r, 5)
                    ParseFlags VS(cv, r, 6), fC, fP, fN
                End If
            ElseIf id = -2 Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    kk = VS(cv, r, 6)
                    For g = 1 To ng
                        If gKey(g) = kk Then gVal(g) = VD(cv, r, 4)
                    Next g
                End If
            ElseIf id > 0 Then
                k = 0
                On Error Resume Next
                k = idx("k" & Norm(VS(cv, r, 6)))
                On Error GoTo 0
                If k > 0 Then
                    If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                        rdR(k) = VD(cv, r, 4)
                        rdC(k) = VD(cv, r, 5)
                    End If
                    If dd <= d And dd >= nelD(k) Then
                        nelD(k) = dd
                        nelA(k) = (Norm(VS(cv, r, 7)) = "da")
                    End If
                End If
            End If
        End If
    Next r
    For i = 1 To m
        cTip(i) = HTip(VS(pv, rws(i - 1), 18))
        cSU(i) = VD(pv, rws(i - 1), 25)
        If cSU(i) <= 0 Then cSU(i) = VD(pv, rws(i - 1), 11)
        cwAR(i) = rdR(i)
        cwAC(i) = rdC(i)
        cRdR(i) = rdR(i)
        cRdC(i) = rdC(i)
    Next i
    For g = 1 To ng
        If gVal(g) > 0 Then
            sumR = 0
            sw = 0
            If gTip(g) = 1 Then
                md = mdR
            Else
                md = mdC
            End If
            For i = 1 To m
                wa(i) = 0
                If ZoneHas(gZone(g), VS(pv, rws(i - 1), 3), VS(pv, rws(i - 1), 4)) Then
                    If gTip(g) = 1 Then
                        c = rdR(i)
                        If Not claimR(i) Then sumR = sumR + c
                        If Not claimR(i) Then wa(i) = DiffW(pv, rws(i - 1), md, c, fC, fP, fN, nelA(i))
                    Else
                        c = rdC(i)
                        If Not claimC(i) Then sumR = sumR + c
                        If Not claimC(i) And (cTip(i) = 1 Or cTip(i) = 2) Then wa(i) = DiffW(pv, rws(i - 1), md, c, fC, fP, fN, nelA(i))
                    End If
                    sw = sw + wa(i)
                End If
            Next i
            df = gVal(g) - sumR
            If df > 0 And sw > 0 Then
                For i = 1 To m
                    If wa(i) > 0 Then
                        If gTip(g) = 1 Then
                            cwAR(i) = cwAR(i) + df * wa(i) / sw
                        Else
                            cwAC(i) = cwAC(i) + df * wa(i) / sw
                        End If
                    End If
                Next i
            End If
            For i = 1 To m
                If ZoneHas(gZone(g), VS(pv, rws(i - 1), 3), VS(pv, rws(i - 1), 4)) Then
                    If gTip(g) = 1 Then
                        claimR(i) = True
                    Else
                        claimC(i) = True
                    End If
                End If
            Next i
        End If
    Next g
    For i = 1 To m
        If cTip(i) = 1 Or cTip(i) = 2 Then cwAG(i) = cwAC(i)
    Next i
End Sub

Public Function HeatAlloc(ByVal amt As Double, ByVal m As Long, ByRef mat() As Double, ByVal ci As Long, ByRef warn As String, ByVal cat As String) As Double
    Dim i As Long, sb As Double, sd As Double, sc As Double, d10 As Double, f9 As Double, f10 As Double
    Dim x As Double, tot As Double, sumB As Double, bigI As Long, bigS As Double
    For i = 1 To m
        Select Case cTip(i)
            Case 1
                sb = sb + cSU(i)
            Case 2
                sd = sd + cSU(i)
            Case 3
                sc = sc + cSU(i)
        End Select
    Next i
    If sb <= 0 Then
        warn = warn & vbLf & cat & " (" & Format$(amt, "0.00") & " lei) - nu exista apartamente 'Bransat' cu suprafata/SET completata"
        cHeatGap = cHeatGap + amt
        Exit Function
    End If
    If sd + sc > 0 Then d10 = Round(amt * cPCol / 100, 2)
    f9 = (amt - d10) / sb
    If sd + sc > 0 Then f10 = d10 / (sd + sc)
    For i = 1 To m
        x = 0
        Select Case cTip(i)
            Case 1
                x = Round(cSU(i) * f9, 2)
                sumB = sumB + x
                If cSU(i) > bigS Then
                    bigS = cSU(i)
                    bigI = i
                End If
            Case 2
                x = Round(cSU(i) * f10 * cPDeb / 100, 2)
            Case 3
                x = Round(cSU(i) * f10, 2)
        End Select
        mat(i, ci) = mat(i, ci) + x
        tot = tot + x
    Next i
    x = Round((amt - d10) - sumB, 2)
    If bigI > 0 And x <> 0 Then
        mat(bigI, ci) = mat(bigI, ci) + x
        tot = tot + x
    End If
    If amt - tot > 0.005 Then cHeatGap = cHeatGap + (amt - tot)
    HeatAlloc = tot
End Function

Public Function SumFormula(ByVal zone As String, ByVal colL As String, ByVal r1 As Long, ByVal r2 As Long) As String
    Dim p() As String, i As Long, f As String, t As String, bl As String, sc As String, q As Long, a As String
    p = Split(zone, ";")
    For i = 0 To UBound(p)
        t = Trim$(p(i))
        If Norm(t) = "toata asociatia" Then
            SumFormula = "=SUM($" & colL & "$" & r1 & ":$" & colL & "$" & r2 & ")"
            Exit Function
        End If
        If Left$(Norm(t), 5) = "bloc " Then
            q = InStr(1, t, " / Scara ", vbTextCompare)
            If q > 0 Then
                bl = Trim$(Mid$(t, 6, q - 6))
                sc = Trim$(Mid$(t, q + 9))
                a = "SUMIFS($" & colL & "$" & r1 & ":$" & colL & "$" & r2 & ",$B$" & r1 & ":$B$" & r2 & ",""" & bl & """,$C$" & r1 & ":$C$" & r2 & ",""" & sc & """)"
                If f <> "" Then f = f & "+"
                f = f & a
            End If
        End If
    Next i
    If f = "" Then Exit Function
    SumFormula = "=" & f
End Function

Public Sub Do_btnFaCt_Click()
    Dim aid As Long, d As Date, pv As Variant, rws() As Long, m As Long, i As Long, r As Long
    Dim wc As Worksheet, cv As Variant, nc As Long, nm As String, ws As Worksheet, prev As Object
    Dim arr() As Variant, dd As Date, k As Long, id As Long, idx As Collection, bestD As Date, hasP As Boolean
    Dim pD As Variant, pC As Variant, ng As Long, g As Long, hr As Long, r1 As Long, r2 As Long, kk As String, fm As String
    Dim gTip() As Long, gZone() As String, gKey() As String, gLbl() As String, gv() As Variant
    Dim nelD() As Date, nelV() As String, mdR As String, mdC As String, fl As String, bestS As Date, hasS As Boolean, q As Long
    Dim gPrev() As Double, gPrevOk() As Boolean, gPd() As Date, gIdx() As Variant, gPa() As Variant, ini As Double, mStart As Date
    CtLunaSync
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna cheltuielilor (ll.aaaa).", False
        Exit Sub
    End If
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set prev = ActiveSheet
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        FastOff
        FaMsg "Asociatia nu are apartamente.", False
        Exit Sub
    End If
    CtImport aid, d
    nm = "CT_" & aid
    If Not SheetExists(nm) Then
        Set ws = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
        ws.Name = nm
    Else
        Set ws = DbWb.Worksheets(nm)
    End If
    ws.Cells.Clear
    ng = GenList(aid, gTip, gZone, gKey, gLbl)
    ReDim gv(0 To ng + 1)
    ReDim gIdx(0 To ng + 1)
    ReDim gPa(0 To ng + 1)
    ReDim gPrev(0 To ng + 1)
    ReDim gPrevOk(0 To ng + 1)
    ReDim gPd(0 To ng + 1)
    mStart = DateSerial(Year(d), Month(d), 1)
    Set idx = New Collection
    For i = 1 To m
        idx.Add i, "k" & Norm(AptKey(pv, rws(i - 1)))
    Next i
    ReDim arr(1 To m, 1 To 12)
    ReDim nelD(1 To m)
    ReDim nelV(1 To m)
    mdR = "Pe persoana"
    mdC = "Pe persoana"
    fl = "0|1|1"
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VDt(cv, r, 2, dd) Then
            id = CLng(VD(cv, r, 3))
            If id = -1 Then
                If dd <= d And (Not hasP Or dd >= bestD) Then
                    bestD = dd
                    hasP = True
                    pD = cv(r, 4)
                    pC = cv(r, 5)
                End If
            ElseIf id = -3 Then
                If dd <= d And (Not hasS Or dd >= bestS) Then
                    bestS = dd
                    hasS = True
                    If VS(cv, r, 4) <> "" Then mdR = VS(cv, r, 4)
                    If VS(cv, r, 5) <> "" Then mdC = VS(cv, r, 5)
                    If VS(cv, r, 6) <> "" Then fl = VS(cv, r, 6)
                End If
            ElseIf id = -2 Then
                kk = VS(cv, r, 6)
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    For g = 1 To ng
                        If gKey(g) = kk Then
                            gv(g) = cv(r, 4)
                            gIdx(g) = cv(r, 5)
                            gPa(g) = cv(r, 7)
                        End If
                    Next g
                ElseIf dd < mStart Then
                    If Not IsEmpty(cv(r, 5)) Then
                        If IsNumeric(cv(r, 5)) Then
                            For g = 1 To ng
                                If gKey(g) = kk Then
                                    If Not gPrevOk(g) Or dd >= gPd(g) Then
                                        gPrev(g) = CDbl(cv(r, 5))
                                        gPd(g) = dd
                                        gPrevOk(g) = True
                                    End If
                                End If
                            Next g
                        End If
                    End If
                End If
            ElseIf id > 0 Then
                k = 0
                On Error Resume Next
                k = idx("k" & Norm(VS(cv, r, 6)))
                On Error GoTo eh
                If k > 0 Then
                    If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                        arr(k, 8) = cv(r, 4)
                        arr(k, 9) = cv(r, 5)
                    End If
                    If dd <= d And dd >= nelD(k) Then
                        nelD(k) = dd
                        nelV(k) = VS(cv, r, 7)
                    End If
                End If
            End If
        End If
    Next r
    For i = 1 To m
        r = rws(i - 1)
        arr(i, 1) = i
        arr(i, 2) = VS(pv, r, 3)
        arr(i, 3) = VS(pv, r, 4)
        arr(i, 4) = VS(pv, r, 5)
        arr(i, 5) = Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
        arr(i, 6) = VD(pv, r, 26)
        arr(i, 7) = VS(pv, r, 18)
        arr(i, 10) = AptKey(pv, r)
        arr(i, 12) = IIf(Norm(nelV(i)) = "da", "Da", "Nu")
    Next i
    hr = 13 + ng
    r1 = hr + 1
    r2 = hr + m
    ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 4)).NumberFormat = "@"
    ws.Cells(1, 1).Value = "CITIRE INDEX LUNAR - " & CellS(WsA(), AsRowOf(aid), 2)
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(2, 1).Value = "Luna:"
    ws.Cells(2, 2).NumberFormat = "@"
    ws.Cells(2, 2).Value = Format$(d, "mm.yyyy")
    ws.Cells(3, 1).Value = "% din costul incalzirii platit de debransati (din costul /mp al celor bransati)"
    ws.Cells(4, 1).Value = "% din cost pentru debransati+coloane (la partial debransat = coloane)"
    If hasP Then
        ws.Cells(3, 5).Value = pD
        ws.Cells(4, 5).Value = pC
    Else
        ws.Cells(3, 5).Value = 0
        ws.Cells(4, 5).Value = 0
    End If
    ws.Range("E3:E4").Interior.Color = RGB(255, 242, 204)
    ws.Cells(5, 1).Value = "Mod impartire diferenta APA RECE"
    ws.Cells(6, 1).Value = "Mod impartire diferenta APA CALDA"
    ws.Cells(7, 1).Value = "Apartamentul cu consum ZERO primeste diferenta? (Da/Nu)"
    ws.Cells(8, 1).Value = "Apartamentul cu ZERO persoane primeste diferenta? (Da/Nu)"
    ws.Cells(9, 1).Value = "Apartamentul NELOCUIT primeste diferenta? (Da/Nu)"
    ws.Cells(5, 5).Value = mdR
    ws.Cells(6, 5).Value = mdC
    q = InStr(fl, "|")
    ws.Cells(7, 5).Value = IIf(Left$(fl, 1) = "1", "Da", "Nu")
    ws.Cells(8, 5).Value = IIf(Mid$(fl, 3, 1) = "1", "Da", "Nu")
    ws.Cells(9, 5).Value = IIf(Right$(fl, 1) = "1", "Da", "Nu")
    ws.Range("E5:E9").Interior.Color = RGB(255, 242, 204)
    With ws.Range("E5:E6").Validation
        .Delete
        .Add 3, 1, 1, "Pe persoana,Pe apartament (egal),Proportional cu consumul,Cota parte indiviza,Suprafata utila,SET (energo-termica),Nr. camere"
    End With
    With ws.Range("E7:E9").Validation
        .Delete
        .Add 3, 1, 1, "Da,Nu"
    End With
    ws.Cells(11, 1).Value = "CONTOARE GENERALE (indexul de la furnizor): consum = index nou - index anterior; diferenta = consum contor general - suma apometrelor din zona deservita"
    ws.Cells(11, 1).Font.Bold = True
    If ng = 0 Then
        ws.Cells(12, 1).Value = "Nu exista contoare generale de apa rece / calda in Structura - diferentele nu se calculeaza."
    End If
    For g = 1 To ng
        r = 11 + g
        ws.Cells(r, 1).Value = gLbl(g)
        If gPrevOk(g) Then
            ws.Cells(r, 2).Value = gPrev(g)
        ElseIf McInit(aid, gKey(g), ini) Then
            ws.Cells(r, 2).Value = ini
        ElseIf Not IsEmpty(gPa(g)) Then
            ws.Cells(r, 2).Value = gPa(g)
            ws.Cells(r, 2).Interior.Color = RGB(255, 242, 204)
        Else
            ws.Cells(r, 2).Interior.Color = RGB(255, 242, 204)
        End If
        If Not IsEmpty(gIdx(g)) Then ws.Cells(r, 3).Value = gIdx(g)
        ws.Cells(r, 3).Interior.Color = RGB(255, 242, 204)
        If IsEmpty(gIdx(g)) And Not IsEmpty(gv(g)) Then
            ws.Cells(r, 5).Value = gv(g)
            ws.Cells(r, 5).Interior.Color = RGB(255, 242, 204)
        Else
            ws.Cells(r, 5).Formula = "=IF(OR(C" & r & "="""",B" & r & "=""""),"""",C" & r & "-B" & r & ")"
        End If
        ws.Cells(r, 10).Value = "G"
        ws.Cells(r, 11).Value = gKey(g)
        fm = SumFormula(gZone(g), IIf(gTip(g) = 1, "H", "I"), r1, r2)
        If fm <> "" Then
            ws.Cells(r, 6).Formula = fm
            ws.Cells(r, 7).Formula = "=IF(E" & r & "="""","""",E" & r & "-F" & r & ")"
        End If
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 3)).NumberFormat = "0.000"
        ws.Range(ws.Cells(r, 5), ws.Cells(r, 7)).NumberFormat = "0.000"
    Next g
    If ng > 0 Then
        ws.Cells(11, 2).Value = "Index anterior"
        ws.Cells(11, 3).Value = "Index nou"
        ws.Cells(11, 5).Value = "Consum (mc)"
        ws.Cells(11, 6).Value = "Suma apometre"
        ws.Cells(11, 7).Value = "Diferenta"
        ws.Range("B11:G11").Font.Bold = True
    End If
    ws.Range(ws.Cells(hr, 1), ws.Cells(hr, 10)).Value = Array("Nr.", "Bloc", "Scara", "Ap.", "Proprietar", "Pers.", "Tip incalzire", "Apa rece (mc)", "Apa calda (mc)", "Id")
    ws.Cells(hr, 12).Value = "Nelocuit (Da/Nu)"
    ws.Range(ws.Cells(hr, 1), ws.Cells(hr, 12)).Font.Bold = True
    ws.Range(ws.Cells(hr, 1), ws.Cells(hr, 12)).Interior.Color = RGB(31, 78, 121)
    ws.Range(ws.Cells(hr, 1), ws.Cells(hr, 12)).Font.Color = RGB(255, 255, 255)
    ws.Cells(r1, 1).Resize(m, 12).Value = arr
    ws.Cells(r1, 11).Resize(m, 1).ClearContents
    ws.Range(ws.Cells(r1, 12), ws.Cells(r2, 12)).Interior.Color = RGB(255, 242, 204)
    With ws.Range(ws.Cells(r1, 12), ws.Cells(r2, 12)).Validation
        .Delete
        .Add 3, 1, 1, "Da,Nu"
    End With
    ws.Range(ws.Cells(r1, 8), ws.Cells(r2, 9)).Interior.Color = RGB(255, 242, 204)
    ws.Range(ws.Cells(r1, 8), ws.Cells(r2, 9)).NumberFormat = "0.000"
    ws.Range(ws.Cells(hr, 1), ws.Cells(r2, 12)).Borders.LineStyle = 1
    ws.Columns(1).ColumnWidth = 60
    ws.Columns(2).ColumnWidth = 14
    ws.Columns(3).ColumnWidth = 14
    ws.Columns(4).ColumnWidth = 7
    ws.Columns(5).ColumnWidth = 28
    ws.Columns(6).ColumnWidth = 14
    ws.Columns(7).ColumnWidth = 18
    ws.Columns(8).ColumnWidth = 14
    ws.Columns(9).ColumnWidth = 14
    ws.Columns(10).ColumnWidth = 6
    ws.Columns(11).ColumnWidth = 10
    ws.Columns(11).Hidden = True
    ws.Columns(12).ColumnWidth = 16
    DbWb.Activate: ws.Activate
    ws.Cells(r1, 8).Select
    FastOff
    FaMsg "Completeaza indexurile in foaia " & nm & " (celulele galbene), apoi apasa 'Repartizeaza luna'.", True
    Exit Sub
eh:
    FastReset
    FaMsg "Eroare la pregatirea citirilor: " & Err.Description, False
End Sub

' ------------------------------------------------------------
'  Import consumuri furnizate de un tert (fisier Excel / CSV)
' ------------------------------------------------------------

Public Function ImpNum(ByVal x As Variant, ByRef ok As Boolean) As Double
    Dim t As String
    ok = False
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    If VarType(x) = vbString Then
        t = Trim$(Replace(CStr(x), ",", "."))
        If t = "" Then Exit Function
        If Not IsNumeric(t) Then Exit Function
        ImpNum = Val(t)
        ok = True
    ElseIf IsNumeric(x) Then
        ImpNum = CDbl(x)
        ok = True
    End If
End Function

Public Function ImpTxt(ByVal x As Variant) As String
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    ImpTxt = Trim$(CStr(x))
    If InStr(ImpTxt, ".") > 0 And IsNumeric(ImpTxt) Then
        If CDbl(ImpTxt) = Int(CDbl(ImpTxt)) Then ImpTxt = CStr(CLng(CDbl(ImpTxt)))
    End If
End Function

Public Function ImpS(ByVal x As Variant) As String
    Dim t As String
    t = Norm(ImpTxt(x))
    t = Replace(Replace(Replace(t, ".", ""), " ", ""), "_", "")
    ImpS = t
End Function

Public Sub Do_btnFaIm_Click()
    Dim aid As Long, d As Date, fn As Variant, wb As Workbook, ws As Worksheet, v As Variant, nr As Long, nc As Long
    Dim hr As Long, r As Long, c As Long, cAp As Long, cSc As Long, cBl As Long, cAR As Long, cAC As Long, sRa As Long, sCa As Long
    Dim t As String, tp As String, pv As Variant, rws() As Long, m As Long, i As Long, k As Long, bl As String, sc As String, ap As String
    Dim mF As Collection, mS As Collection, mA As Collection, qS As Collection, qA As Collection
    Dim resR() As Double, resC() As Double, hasR() As Boolean, hasC() As Boolean, x As Double, ok As Boolean, okc As Boolean
    Dim nOk As Long, nBad As Long, nMiss As Long, bad As String, found As Boolean, idxOnly As Boolean
    Dim wc As Worksheet, cv As Variant, nq As Long, dd As Date, idr As Collection, ext() As Variant, ne As Long, key As String, wr As Worksheet, rr As Long
    Dim sh As Worksheet
    CtLunaSync
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia din bara de sus).", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna cheltuielilor (ll.aaaa), apoi importa citirile.", False
        Exit Sub
    End If
    m = SortedApts(aid, pv, rws)
    If m = 0 Then
        FaMsg "Asociatia nu are apartamente.", False
        Exit Sub
    End If
    fn = Application.GetOpenFilename("Fisiere Excel / CSV (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", , "Alege fisierul cu consumurile (mc) pe apartament")
    If VarType(fn) = vbBoolean Then Exit Sub
    FastOn
    On Error GoTo eh
    Set wb = Workbooks.Open(CStr(fn), 0, True)
    For Each sh In wb.Worksheets
        If sh.Visible = -1 Then
            If Application.WorksheetFunction.CountA(sh.UsedRange) > 3 Then
                v = sh.UsedRange.Value
                If IsArray(v) Then
                    nr = UBound(v, 1)
                    nc = UBound(v, 2)
                    If nc > 60 Then nc = 60
                    hr = 0
                    For r = 1 To IIf(nr > 30, 30, nr)
                        cAp = 0: cSc = 0: cBl = 0: cAR = 0: cAC = 0: sRa = -1: sCa = -1: idxOnly = False
                        For c = 1 To nc
                            t = ImpS(v(r, c))
                            tp = ""
                            If r > 1 Then tp = Norm(ImpTxt(v(r - 1, c)))
                            Select Case t
                                Case "ap", "nrap", "apartament", "nrapartament", "apart", "nrapart", "numarapartament"
                                    If cAp = 0 Then cAp = c
                                Case "sc", "scara", "nrscara"
                                    If cSc = 0 Then cSc = c
                                Case "bl", "bloc", "nrbloc"
                                    If cBl = 0 Then cBl = c
                            End Select
                            t = Norm(ImpTxt(v(r, c)) & " " & tp)
                            If InStr(t, "rece") > 0 And InStr(t, "total") = 0 Then
                                k = 0
                                If InStr(t, "consum") > 0 Then k = k + 3
                                If InStr(t, "mc") > 0 Or InStr(t, "m3") > 0 Then k = k + 1
                                If InStr(t, "index") > 0 Or InStr(t, "vechi") > 0 Or InStr(t, "nou") > 0 Then k = k - 2
                                If k > sRa Then
                                    sRa = k
                                    cAR = c
                                End If
                            End If
                            If InStr(t, "calda") > 0 And InStr(t, "total") = 0 Then
                                k = 0
                                If InStr(t, "consum") > 0 Then k = k + 3
                                If InStr(t, "mc") > 0 Or InStr(t, "m3") > 0 Then k = k + 1
                                If InStr(t, "index") > 0 Or InStr(t, "vechi") > 0 Or InStr(t, "nou") > 0 Then k = k - 2
                                If k > sCa Then
                                    sCa = k
                                    cAC = c
                                End If
                            End If
                        Next c
                        If cAp > 0 And (cAR > 0 Or cAC > 0) Then
                            hr = r
                            Exit For
                        End If
                    Next r
                    If hr > 0 Then Exit For
                End If
            End If
        End If
    Next sh
    If hr = 0 Then
        wb.Close False
        FastOff
        FaMsg "Nu am gasit antetul: fisierul trebuie sa aiba coloanele 'Ap.' (si optional 'Bloc', 'Scara') plus 'Apa rece' si/sau 'Apa calda' (consum mc).", False
        Exit Sub
    End If
    If (cAR > 0 And sRa < 0) Or (cAC > 0 And sCa < 0) Then
        wb.Close False
        FastOff
        FaMsg "Coloanele de apa par a contine indexuri, nu consum (mc). Cere consumul pe apartament sau pune in fisier coloane 'Consum apa rece / calda (mc)'.", False
        Exit Sub
    End If
    Set mF = New Collection
    Set mS = New Collection
    Set mA = New Collection
    Set qS = New Collection
    Set qA = New Collection
    For i = 1 To m
        r = rws(i - 1)
        On Error Resume Next
        Err.Clear
        mF.Add i, "k" & Norm(VS(pv, r, 3)) & "|" & Norm(VS(pv, r, 4)) & "|" & Norm(VS(pv, r, 5))
        Err.Clear
        mS.Add i, "k" & Norm(VS(pv, r, 4)) & "|" & Norm(VS(pv, r, 5))
        If Err.Number <> 0 Then
            Err.Clear
            qS.Add 1, "k" & Norm(VS(pv, r, 4)) & "|" & Norm(VS(pv, r, 5))
            Err.Clear
        End If
        Err.Clear
        mA.Add i, "k" & Norm(VS(pv, r, 5))
        If Err.Number <> 0 Then
            Err.Clear
            qA.Add 1, "k" & Norm(VS(pv, r, 5))
            Err.Clear
        End If
        On Error GoTo eh
    Next i
    ReDim resR(1 To m)
    ReDim resC(1 To m)
    ReDim hasR(1 To m)
    ReDim hasC(1 To m)
    Set wr = Nothing
    For r = hr + 1 To nr
        ap = ImpTxt(v(r, cAp))
        If ap <> "" And Norm(ap) <> "total" Then
            sc = ""
            bl = ""
            If cSc > 0 Then sc = ImpTxt(v(r, cSc))
            If cBl > 0 Then bl = ImpTxt(v(r, cBl))
            k = 0
            On Error Resume Next
            If cBl > 0 And cSc > 0 Then
                k = mF("k" & Norm(bl) & "|" & Norm(sc) & "|" & Norm(ap))
            ElseIf cSc > 0 Then
                k = mS("k" & Norm(sc) & "|" & Norm(ap))
            Else
                k = mA("k" & Norm(ap))
            End If
            On Error GoTo eh
            If k > 0 And cBl = 0 Or k > 0 And cSc = 0 Then
                found = False
                On Error Resume Next
                If cSc > 0 Then
                    found = (qS("k" & Norm(sc) & "|" & Norm(ap)) = 1)
                Else
                    found = (qA("k" & Norm(ap)) = 1)
                End If
                On Error GoTo eh
                If found Then k = 0
            End If
            If k = 0 Then
                nBad = nBad + 1
                If nBad <= 6 Then bad = bad & " " & ap & IIf(sc <> "", "/sc." & sc, "") & ";"
            Else
                nOk = nOk + 1
                If cAR > 0 Then
                    x = ImpNum(v(r, cAR), ok)
                    If ok Then
                        resR(k) = resR(k) + x
                        hasR(k) = True
                    End If
                End If
                If cAC > 0 Then
                    x = ImpNum(v(r, cAC), ok)
                    If ok Then
                        resC(k) = resC(k) + x
                        hasC(k) = True
                    End If
                End If
            End If
        End If
    Next r
    wb.Close False
    Set wb = Nothing
    DbWb.Activate
    If nOk = 0 Then
        FastOff
        FaMsg "Niciun rand din fisier nu s-a potrivit cu apartamentele asociatiei (" & nBad & " negasite:" & bad & ").", False
        Exit Sub
    End If
    CtImport aid, d
    Set wc = DbWb.Worksheets(SH_CT)
    nq = LoadBlk(wc, cv, 7)
    Set idr = New Collection
    For r = 2 To nq
        If VS(cv, r, 1) = CStr(aid) And VDt(cv, r, 2, dd) Then
            If Year(dd) = Year(d) And Month(dd) = Month(d) And VD(cv, r, 3) > 0 Then
                On Error Resume Next
                idr.Add r, "k" & Norm(VS(cv, r, 6))
                On Error GoTo eh
            End If
        End If
    Next r
    ReDim ext(1 To m + 1, 1 To 7)
    For i = 1 To m
        If hasR(i) Or hasC(i) Then
            key = AptKey(pv, rws(i - 1))
            k = 0
            On Error Resume Next
            k = idr("k" & Norm(key))
            On Error GoTo eh
            If k > 0 Then
                If hasR(i) Then cv(k, 4) = resR(i)
                If hasC(i) Then cv(k, 5) = resC(i)
            Else
                ne = ne + 1
                ext(ne, 1) = aid
                ext(ne, 2) = d
                ext(ne, 3) = 1
                If hasR(i) Then ext(ne, 4) = resR(i)
                If hasC(i) Then ext(ne, 5) = resC(i)
                ext(ne, 6) = key
            End If
        Else
            nMiss = nMiss + 1
        End If
    Next i
    If nq >= 2 Then wc.Range(wc.Cells(2, 1), wc.Cells(nq, 7)).Value = cv
    If ne > 0 Then
        wc.Range(wc.Cells(nq + 1, 1), wc.Cells(nq + ne, 7)).Value = ext
        wc.Range(wc.Cells(nq + 1, 2), wc.Cells(nq + ne, 2)).NumberFormat = "mm.yyyy"
    End If
    If nBad > 0 Or nMiss > 0 Then
        If SheetExists("RAPORT_IMPORT") Then
            Set wr = DbWb.Worksheets("RAPORT_IMPORT")
            wr.Cells.Clear
        Else
            Set wr = DbWb.Worksheets.Add(After:=DbWb.Worksheets(DbWb.Worksheets.Count))
            wr.Name = "RAPORT_IMPORT"
        End If
        wr.Cells(1, 1).Value = "RAPORT IMPORT CITIRI - " & CellS(WsA(), AsRowOf(aid), 2) & " - " & Format$(d, "mm.yyyy")
        wr.Cells(1, 1).Font.Bold = True
        wr.Cells(2, 1).Value = "Importate: " & nOk & " randuri | negasite in asociatie: " & nBad & " | apartamente fara citire in fisier: " & nMiss
        rr = 4
        wr.Cells(rr, 1).Value = "Apartamente din asociatie FARA citire in fisier:"
        wr.Cells(rr, 1).Font.Bold = True
        For i = 1 To m
            If Not (hasR(i) Or hasC(i)) Then
                rr = rr + 1
                wr.Cells(rr, 1).Value = "Bloc " & VS(pv, rws(i - 1), 3) & " / Scara " & VS(pv, rws(i - 1), 4) & " / Ap. " & VS(pv, rws(i - 1), 5) & " - " & Trim$(VS(pv, rws(i - 1), 6) & " " & VS(pv, rws(i - 1), 7))
            End If
        Next i
        wr.Columns(1).ColumnWidth = 70
    End If
    Application.DisplayAlerts = False
    If SheetExists("CT_" & aid) Then DbWb.Worksheets("CT_" & aid).Delete
    Application.DisplayAlerts = True
    FastOff
    Do_btnFaCt_Click
    FaMsg "Import: " & nOk & " randuri potrivite" & IIf(nBad > 0, ", " & nBad & " negasite (" & Trim$(bad) & ")", "") & IIf(nMiss > 0, ", " & nMiss & " apartamente fara citire", "") & IIf(nBad + nMiss > 0, " - vezi foaia RAPORT_IMPORT.", "."), (nBad + nMiss = 0)
    Exit Sub
eh:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    Application.DisplayAlerts = True
    FastReset
    FaMsg "Eroare la import: " & Err.Description, False
End Sub

' ------------------------------------------------------------
'  Inchidere
' ------------------------------------------------------------

' ============================================================
'  Faza 5: setari, jurnal intretinere, incasari, restante, penalizari
' ============================================================

Public Function SetAll(ByVal aid As Long) As Collection
    Dim c As Collection, v As Variant, n As Long, r As Long
    Set c = New Collection
    n = LoadBlk(DbWb.Worksheets(SH_SE), v, 3)
    On Error Resume Next
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then c.Add VS(v, r, 3), "k" & VS(v, r, 2)
    Next r
    On Error GoTo 0
    Set SetAll = c
End Function

Public Function SetFrom(ByVal c As Collection, ByVal k As String, ByVal def As String) As String
    SetFrom = def
    On Error Resume Next
    SetFrom = c("k" & k)
    On Error GoTo 0
End Function

Public Sub SetPut(ByVal aid As Long, ByVal k As String, ByVal sv As String)
    Dim ws As Worksheet, n As Long, r As Long
    Set ws = DbWb.Worksheets(SH_SE)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) And CellS(ws, r, 2) = k Then
            ws.Cells(r, 3).NumberFormat = "@"
            ws.Cells(r, 3).Value = sv
            Exit Sub
        End If
    Next r
    r = n + 1
    ws.Cells(r, 1).Value = aid
    ws.Cells(r, 2).NumberFormat = "@"
    ws.Cells(r, 2).Value = k
    ws.Cells(r, 3).NumberFormat = "@"
    ws.Cells(r, 3).Value = sv
End Sub

Public Function ListaExista(ByVal aid As Long, ByVal d As Date) As Boolean
    Dim v As Variant, n As Long, r As Long, dd As Date
    n = LoadBlk(DbWb.Worksheets(SH_LG), v, 5)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    ListaExista = True
                    Exit Function
                End If
            End If
        End If
    Next r
End Function

' noteaza in jurnal refacerea listei (totaluri inainte / dupa) si memoreaza data emiterii; apelat inainte de LedgerPut
Public Function ListaJurnal(ByVal aid As Long, ByVal d As Date, ByRef lk() As String, ByRef lt() As Double, ByVal m As Long, ByVal motiv As String, ByVal oldDt As String) As String
    Dim v As Variant, n As Long, r As Long, i As Long, dd As Date, dic As Object, oldT As Double, newT As Double, nCh As Long, w As Worksheet, o As Double
    If motiv <> "" Then
        Set dic = CreateObject("Scripting.Dictionary")
        n = LoadBlk(DbWb.Worksheets(SH_LG), v, 5)
        For r = 2 To n
            If VS(v, r, 1) = CStr(aid) Then
                If VDt(v, r, 2, dd) Then
                    If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                        dic(VS(v, r, 3)) = VD(v, r, 4)
                        oldT = oldT + VD(v, r, 4)
                    End If
                End If
            End If
        Next r
        For i = 1 To m
            newT = newT + lt(i)
            o = 0
            If dic.Exists(lk(i)) Then o = dic(lk(i))
            If Abs(o - lt(i)) > 0.005 Then nCh = nCh + 1
        Next i
        Set w = DbWb.Worksheets(SH_MD)
        r = LastRow(w) + 1
        w.Cells(r, 1).Value = Format$(Now, "dd.mm.yyyy hh:nn")
        w.Cells(r, 2).Value = aid
        w.Cells(r, 3).NumberFormat = "@"
        w.Cells(r, 3).Value = Format$(d, "mm.yyyy")
        w.Cells(r, 4).Value = motiv
        w.Cells(r, 5).NumberFormat = "@"
        w.Cells(r, 5).Value = oldDt
        w.Cells(r, 6).Value = nCh
        w.Cells(r, 7).Value = oldT
        w.Cells(r, 8).Value = newT
        w.Cells(r, 9).Value = newT - oldT
        w.Range(w.Cells(r, 7), w.Cells(r, 9)).NumberFormat = "0.00"
        ListaJurnal = " Lista reemisa: " & nCh & " apartamente cu total schimbat, diferenta " & Format$(newT - oldT, "0.00") & " lei (jurnal: foaia " & SH_MD & ")."
    End If
    SetPut aid, "lista_" & Format$(d, "yyyymm"), Format$(Date, "dd.mm.yyyy")
End Function

Public Sub LedgerPut(ByVal aid As Long, ByVal d As Date, ByRef lk() As String, ByRef lt() As Double, ByRef lf() As Double, ByVal m As Long)
    Dim ws As Worksheet, v As Variant, n As Long, r As Long, k As Long, o() As Variant, dd As Date, i As Long
    Dim skip As Boolean, keep As Long
    Set ws = DbWb.Worksheets(SH_LG)
    n = LastRow(ws)
    If n >= 2 Then v = BlkC(ws, n, 5)
    For r = 2 To n
        skip = False
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then skip = True
            End If
        End If
        If Not skip Then keep = keep + 1
    Next r
    ReDim o(1 To keep + m, 1 To 5)
    k = 0
    For r = 2 To n
        skip = False
        If VS(v, r, 1) = CStr(aid) Then
            If VDt(v, r, 2, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then skip = True
            End If
        End If
        If Not skip Then
            k = k + 1
            o(k, 1) = v(r, 1)
            o(k, 2) = v(r, 2)
            o(k, 3) = v(r, 3)
            o(k, 4) = v(r, 4)
            o(k, 5) = v(r, 5)
        End If
    Next r
    For i = 1 To m
        k = k + 1
        o(k, 1) = aid
        o(k, 2) = DateSerial(Year(d), Month(d), 1)
        o(k, 3) = lk(i)
        o(k, 4) = lt(i)
        o(k, 5) = lf(i)
    Next i
    If n >= 2 Then ws.Range(ws.Cells(2, 1), ws.Cells(n, 5)).ClearContents
    If k > 0 Then
        ws.Range(ws.Cells(2, 3), ws.Cells(k + 1, 3)).NumberFormat = "@"
        ws.Range(ws.Cells(2, 2), ws.Cells(k + 1, 2)).NumberFormat = "mm.yyyy"
        ws.Range(ws.Cells(2, 4), ws.Cells(k + 1, 5)).NumberFormat = "0.00"
        ws.Cells(2, 1).Resize(k, 5).Value = o
    End If
End Sub

Public Sub CalcRest(ByVal aid As Long, ByVal dLim As Date, ByVal asOf As Date, ByRef pv As Variant, ByRef rws() As Long, _
                     ByVal m As Long, ByRef rest() As Double, ByRef pen() As Double, ByRef tChg() As Double, ByRef tPay() As Double)
    Dim rate As Double, grace As Long, zs As Long, ds As Date, hasDs As Boolean, ar As Long
    Dim lv As Variant, nl As Long, iv As Variant, ni As Long, dl As Object, dp As Object, dq As Object
    Dim i As Long, r As Long, q As Long, j As Long, t As Long, k As String, dd As Date, parts() As String
    Dim cD() As Date, cA() As Double, cP() As Double, cN() As Double, nC As Long, cF() As Double, fct As Double, frIn As Boolean
    Dim pD() As Date, pA() As Double, nP As Long, rmn As Double, take As Double, late As Long, ptr As Long
    Dim credit As Double, payTot As Double, sumU As Double, sumPen As Double, sumC As Double, u As Double, capP As Double, stopD As Long
    ReDim rest(1 To m)
    ReDim pen(1 To m)
    ReDim tChg(1 To m)
    ReDim tPay(1 To m)
    ar = AsRowOf(aid)
    rate = ToD(CellS(WsA(), ar, 17)) / 100
    grace = CLng(ToD(CellS(WsA(), ar, 16)))
    zs = CLng(ToD(CellS(WsA(), ar, 15)))
    hasDs = LunaOf(aid, ds)
    frIn = PenFrIn(aid)
    capP = PenCapPct(aid) / 100
    stopD = PenStopD(aid)
    Set dl = CreateObject("Scripting.Dictionary")
    Set dp = CreateObject("Scripting.Dictionary")
    Set dq = CreateObject("Scripting.Dictionary")
    dl.CompareMode = 1
    dp.CompareMode = 1
    dq.CompareMode = 1
    nl = LoadBlk(DbWb.Worksheets(SH_LG), lv, 5)
    For r = 2 To nl
        If VS(lv, r, 1) = CStr(aid) Then
            If VDt(lv, r, 2, dd) Then
                If dd < dLim Then
                    k = VS(lv, r, 3)
                    If dl.Exists(k) Then
                        dl(k) = dl(k) & "," & CStr(r)
                    Else
                        dl.Add k, CStr(r)
                    End If
                End If
            End If
        End If
    Next r
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    For r = 2 To ni
        If VS(iv, r, 2) = CStr(aid) Then
            If VDt(iv, r, 4, dd) Then
                If dd <= asOf Then
                    k = VS(iv, r, 3)
                    If Norm(VS(iv, r, 6)) = "penalizari" Then
                        If dq.Exists(k) Then
                            dq(k) = dq(k) + VD(iv, r, 5)
                        Else
                            dq.Add k, VD(iv, r, 5)
                        End If
                    ElseIf Norm(VS(iv, r, 6)) = "intretinere" Then
                        If dp.Exists(k) Then
                            dp(k) = dp(k) & "," & CStr(r)
                        Else
                            dp.Add k, CStr(r)
                        End If
                    End If
                End If
            End If
        End If
    Next r
    For i = 1 To m
        r = rws(i - 1)
        k = AptKey(pv, r)
        nC = 0
        nP = 0
        ReDim cD(0 To 300)
        ReDim cA(0 To 300)
        ReDim cP(0 To 300)
        ReDim cN(0 To 300)
        ReDim cF(0 To 300)
        ReDim pD(0 To 300)
        ReDim pA(0 To 300)
        If hasDs Then
            If dLim >= ds And VD(pv, r, 19) > 0 Then
                cD(0) = ds
                cA(0) = VD(pv, r, 19)
                nC = 1
            End If
        End If
        If dl.Exists(k) Then
            parts = Split(CStr(dl(k)), ",")
            For q = 0 To UBound(parts)
                j = CLng(parts(q))
                If VDt(lv, j, 2, dd) And nC < 300 Then
                    dd = DateSerial(Year(dd), Month(dd) + 1, 1) + zs
                    t = nC
                    Do While t > 0
                        If cD(t - 1) <= dd Then Exit Do
                        cD(t) = cD(t - 1)
                        cA(t) = cA(t - 1)
                        cF(t) = cF(t - 1)
                        t = t - 1
                    Loop
                    cD(t) = dd
                    cA(t) = VD(lv, j, 4)
                    cF(t) = IIf(frIn, 0, VD(lv, j, 5))
                    nC = nC + 1
                End If
            Next q
        End If
        If dp.Exists(k) Then
            parts = Split(CStr(dp(k)), ",")
            For q = 0 To UBound(parts)
                j = CLng(parts(q))
                If VDt(iv, j, 4, dd) And nP < 300 Then
                    t = nP
                    Do While t > 0
                        If pD(t - 1) <= dd Then Exit Do
                        pD(t) = pD(t - 1)
                        pA(t) = pA(t - 1)
                        t = t - 1
                    Loop
                    pD(t) = dd
                    pA(t) = VD(iv, j, 5)
                    nP = nP + 1
                End If
            Next q
        End If
        ptr = 0
        credit = 0
        payTot = 0
        For q = 0 To nP - 1
            rmn = pA(q)
            payTot = payTot + rmn
            Do While rmn > 0.005 And ptr < nC
                take = cA(ptr) - cP(ptr)
                If take > rmn Then take = rmn
                late = CLng(pD(q) - cD(ptr)) - grace
                fct = 1
                If cA(ptr) > 0.005 Then fct = (cA(ptr) - cF(ptr)) / cA(ptr)
                If late > 0 Then cN(ptr) = cN(ptr) + take * fct * rate * PenDays(late, stopD)
                cP(ptr) = cP(ptr) + take
                rmn = rmn - take
                If cA(ptr) - cP(ptr) <= 0.005 Then ptr = ptr + 1
            Loop
            If rmn > 0.005 Then credit = credit + rmn
        Next q
        sumU = 0
        sumPen = 0
        sumC = 0
        For q = 0 To nC - 1
            u = cA(q) - cP(q)
            If u < 0.005 Then u = 0
            late = CLng(asOf - cD(q)) - grace
            fct = 1
            If cA(q) > 0.005 Then fct = (cA(q) - cF(q)) / cA(q)
            If late > 0 And u > 0 Then cN(q) = cN(q) + u * fct * rate * PenDays(late, stopD)
            If cN(q) > (cA(q) - cF(q)) * capP Then cN(q) = (cA(q) - cF(q)) * capP
            sumU = sumU + u
            sumPen = sumPen + cN(q)
            sumC = sumC + cA(q)
        Next q
        If hasDs Then
            If dLim >= ds Then sumPen = sumPen + VD(pv, r, 20)
        End If
        If dq.Exists(k) Then sumPen = sumPen - dq(k)
        If sumPen < 0 Then sumPen = 0
        rest(i) = Round(sumU - credit, 2)
        pen(i) = Round(sumPen, 2)
        tChg(i) = Round(sumC, 2)
        tPay(i) = Round(payTot, 2)
    Next i
End Sub
