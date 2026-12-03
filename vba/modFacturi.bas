Attribute VB_Name = "modFacturi"
Option Explicit

Private rfRow As Long
Option Private Module

' ============================================================
'  Facturi lunare, furnizori, plati, repartizare, citiri, import
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

' ------------------------------------------------------------
'  Facturi lunare, furnizori, plati, repartizare
' ------------------------------------------------------------

Public Function CatList() As Variant
    Dim b As Variant, a() As String, i As Long, n As Long, it As Variant, dup As Boolean, j As Long, cs As Variant
    b = Array("Administrare / contabilitate", "Curatenie", "Energie electrica spatii comune", _
        "Lift", "Apa rece", "Apa calda", "Agent termic apa calda", "Caldura", "Gaz", "Salubrizare", "Deratizare / dezinsectie", _
        "Reparatii", "Fond rulment", "Fond reparatii", "Servicii (interfon, antena, alte)", "Citire apometre / repartitoare", _
        "Indemnizatii (presedinte, cenzor, comitet)", "Cheltuieli asociatie (consumabile, transport, comision banca)", "Penalizari furnizor", CAT_GAR, "Altele")
    cs = CatNoi(SelAsId())
    ReDim a(0 To UBound(b) + UBound(cs) + 2)
    For i = 0 To UBound(b)
        a(i) = b(i)
    Next i
    n = UBound(b) + 1
    For Each it In cs
        dup = (Trim$(CStr(it)) = "")
        For j = 0 To n - 1
            If Norm(a(j)) = Norm(CStr(it)) Then dup = True
        Next j
        If Not dup Then
            a(n) = Trim$(CStr(it))
            n = n + 1
        End If
    Next it
    ReDim Preserve a(0 To n - 1)
    CatList = a
End Function

' categoriile create de utilizator pentru o asociatie (SETARI, cheia cat_noi, separate prin "|");
' modul lor de repartizare se pastreaza ca orice mod setat pe categorie (foaia MOD_REPARTIZARE)
' textul unei liste de categorii: "(fara categorie ...)" inseamna nicio categorie
Public Function CatTxt(ByVal t As String) As String
    t = Trim$(t)
    If t = CAT_NONE Then t = ""
    CatTxt = t
End Function

Public Function CatNoi(ByVal aid As Long) As Variant
    CatNoi = Split(SetFrom(SetAll(aid), "cat_noi", ""), "|")
    If UBound(CatNoi) < 0 Then CatNoi = Array("")
End Function

Public Function ModList() As Variant
    ModList = Array("Cota parte indiviza", "Suprafata utila", "SET (energo-termica)", "Pe persoana", _
        "Pe apartament", "Nr. camere", "Consum apa rece", "Consum apa calda", "Consum agent termic", "Incalzire (pe tip)", MD_RES, _
        "Din fond de reparatii", "Din fond de rulment", "Din fond de penalizari")
End Function

Public Function CatDefMode(ByVal cat As String) As String
    ' Garaj / Boxa: modul spune cum platesc garajele curentul (Cheltuieli Garaj / Boxa)
    If Norm(cat) = Norm(CAT_GAR) Then
        CatDefMode = GM_NU
        Exit Function
    End If
    Select Case Norm(cat)
        Case "administrare / contabilitate", "curatenie", "gaz", "servicii (interfon, antena, alte)", "citire apometre / repartitoare"
            CatDefMode = "Pe apartament"
        Case "energie electrica spatii comune", "lift", "salubrizare"
            CatDefMode = "Pe persoana"
        Case "penalizari furnizor"
            CatDefMode = MD_RES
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

' Luna: "Decembrie 2026" (cum se afiseaza in program) sau "12.2026" / "12/2026" / "12-2026"
Public Function ParseMon(ByVal t As String, ByRef d As Date) As Boolean
    Dim p() As String, mm As Long, yy As Long, q() As String, i As Long
    t = Trim$(t)
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    q = Split(t, " ")
    If UBound(q) = 1 Then
        If IsInt(q(1)) Then
            yy = CLng(q(1))
            For i = 1 To 12
                If Norm(MonRo(i)) = Norm(q(0)) Then
                    If yy >= 2000 And yy <= 2100 Then
                        d = DateSerial(yy, i, 1)
                        ParseMon = True
                    End If
                    Exit Function
                End If
            Next i
        End If
        Exit Function
    End If
    t = Replace(Replace(t, "/", "."), "-", ".")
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
        "Suma (lei)", "Mod repartizare", "Observatii", "Repartizata in lista (luna)", "Se aplica la"), Array(7, 9, 10, 10, 16, 14, 14, 30, 14, 24, 30, 16, 22)
    If CellS(DbWb.Worksheets(SH_FA), 1, 13) = "" Then
        DbWb.Worksheets(SH_FA).Cells(1, 13).Value = "Se aplica la"
        DbWb.Worksheets(SH_FA).Cells(1, 13).Font.Bold = True
    End If
    If CellS(DbWb.Worksheets(SH_FA), 1, 14) = "" Then
        DbWb.Worksheets(SH_FA).Cells(1, 14).Value = "Din care penalitati (lei)"
        DbWb.Worksheets(SH_FA).Cells(1, 14).Font.Bold = True
        DbWb.Worksheets(SH_FA).Columns(14).ColumnWidth = 14
    End If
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
    EnsureSheet SH_SL, Array("Id asoc.", "Data situatiei", "A1 casa", "A2 banci", "A3 lista curenta", "A4 restante", "A5 debitori", "A6 nerepartizate", "A7 acte fonduri", _
        "P1 fond rulment", "P2 fond reparatii", "P3 sume speciale", "P4 alte fonduri", "P5 furnizori", "P6 creditori", "Validata la", "Extrase de cont"), _
        Array(9, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 12, 16, 40)
    EnsureSheet SH_FR, Array("Id dispozitie", "Id asoc.", "Fond", "Cheie ap. (bloc|scara|ap)", "Suma (lei)"), Array(12, 9, 16, 26, 14)
    EnsureDbt
    EnsurePers
    If CellS(WsP(), 1, 26) = "" Then WsP().Cells(1, 26).Value = "Nr. persoane"
    If CellS(WsP(), 1, 27) = "" Then WsP().Cells(1, 27).Value = "Datorie luna curenta (lei)"
    If CellS(WsP(), 1, 28) = "" Then WsP().Cells(1, 28).Value = "Fond rulment restant (lei)"
    If CellS(WsP(), 1, 29) = "" Then WsP().Cells(1, 29).Value = "Fond reparatii restant (lei)"
    If CellS(WsP(), 1, 30) = "" Then WsP().Cells(1, 30).Value = "Apartamentul proprietarului (garaj / boxa)"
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
        Case "nr. camere", "numar de camere"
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
    If Norm(cat) = Norm(CAT_GAR) Then
        EffMode = MD_GAR
    ElseIf Trim$(invMode) <> "" Then
        EffMode = invMode
    Else
        EffMode = ModeOf(aid, cat, src)
    End If
End Function

' modul de repartizare afisat in lista facturilor; ok = False daca nu e stabilit (nici pe factura, nici pe categorie)
Public Function FaModeTxt(ByVal aid As Long, ByVal cat As String, ByVal invMode As String, ByRef ok As Boolean) As String
    Dim m As String, src As String
    ok = True
    If Trim$(invMode) <> "" Or Norm(cat) = Norm(CAT_GAR) Then
        FaModeTxt = EffMode(aid, cat, invMode)
        Exit Function
    End If
    If Trim$(cat) = "" Then
        ok = False
        FaModeTxt = "NESTABILIT: fara categorie"
        Exit Function
    End If
    m = ModeOf(aid, cat, src)
    If src = "implicit" Then
        ok = False
        FaModeTxt = "NESTABILIT: " & m
    Else
        FaModeTxt = m
    End If
End Function

' facturile lunii d nerepartizate (raman in Facturi de repartizat si nu intra in lista): "furnizor numar", separate prin virgula
Public Function FaPendList(ByVal aid As Long, ByVal d As Date, ByRef cnt As Long) As String
    Dim fv As Variant, nf As Long, r As Long, dd As Date, s As String, fn As Collection
    cnt = 0
    nf = FaSplitLoad(fv)
    If nf < 2 Then Exit Function
    Set fn = FzNames()
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And FaRealRow(fv, r) = r Then
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) And Not FaDone(fv, r) Then
                    cnt = cnt + 1
                    If cnt <= 6 Then s = s & IIf(s = "", "", ", ") & FzNm(fn, VS(fv, r, 4)) & " " & VS(fv, r, 5)
                End If
            End If
        End If
    Next r
    If cnt > 6 Then s = s & " si inca " & CStr(cnt - 6)
    FaPendList = s
End Function

' factura (randul r din FaSplitLoad) este repartizata: are categorie si modul scris pe ea (Repartizeaza) sau este deja in lista;
' partile fara rand propriu (penalitati, garaje) urmeaza factura lor
Public Function FaDone(ByRef fv As Variant, ByVal r As Long) As Boolean
    Dim p As Long
    p = FaRealRow(fv, r)
    FaDone = (Trim$(VS(fv, p, 8)) <> "" And (VS(fv, p, 12) <> "" Or Trim$(VS(fv, p, 10)) <> ""))
End Function

'  partea de penalitati a facturii de pe randul r (col. 14), intre 0 si suma facturii
Public Function FaPenV(ByRef v As Variant, ByVal r As Long) As Double
    Dim p As Double, s As Double
    On Error Resume Next
    p = VD(v, r, 14)
    On Error GoTo 0
    s = VD(v, r, 9)
    If p <= 0 Or s <= 0 Then Exit Function
    If p > s Then p = s
    FaPenV = Round(p, 2)
End Function

'  facturile pentru repartizare si afisare in Avizier: partea de penalitati (col. 14) devine un rand separat,
'  cu categoria Penalizari furnizor si modul acestei categorii; randul facturii pastreaza restul sumei.
'  col. 16 = randul real din foaia FACTURI (aceeasi factura pentru ambele randuri).
Public Function FaSplitLoad(ByRef fv As Variant) As Long
    Dim v As Variant, n As Long, r As Long, k As Long, c As Long, p As Double, t As Long, o() As Variant
    n = LoadBlk(DbWb.Worksheets(SH_FA), v, 14)
    If n < 2 Then
        fv = v
        FaSplitLoad = n
        Exit Function
    End If
    For r = 2 To n
        If FaPenV(v, r) > 0 Then k = k + 1
        If Norm(VS(v, r, 8)) = Norm(CAT_EEL) Then k = k + 1
    Next r
    ReDim o(1 To n + k, 1 To 16)
    For r = 1 To n
        For c = 1 To 14
            o(r, c) = v(r, c)
        Next c
        o(r, 16) = r
    Next r
    t = n
    For r = 2 To n
        p = FaPenV(v, r)
        If p > 0 Then
            t = t + 1
            For c = 1 To 14
                o(t, c) = v(r, c)
            Next c
            o(r, 9) = Round(VD(v, r, 9) - p, 2)
            o(t, 1) = VS(v, r, 1) & "P"
            o(t, 5) = VS(v, r, 5)
            o(t, 8) = CAT_PEN
            o(t, 9) = p
            o(t, 10) = ""
            o(t, 13) = ""
            o(t, 14) = ""
            o(t, 16) = r
        End If
    Next r
    ' partea garajelor din facturile de energie electrica si facturile puse pe Garaj / Boxa (modGaraje)
    GarSplit o, t
    GarDirect o, t
    If t < n + k Then
        Dim o2() As Variant
        ReDim o2(1 To t, 1 To 16)
        For r = 1 To t
            For c = 1 To 16
                o2(r, c) = o(r, c)
            Next c
        Next r
        fv = o2
    Else
        fv = o
    End If
    FaSplitLoad = t
End Function

' randul real din foaia FACTURI pentru un rand din FaSplitLoad
Public Function FaRealRow(ByRef fv As Variant, ByVal r As Long) As Long
    FaRealRow = r
    On Error Resume Next
    If UBound(fv, 2) >= 16 Then FaRealRow = CLng(fv(r, 16))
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
    ' factura cu penalitati pe rand separat: platile acopera intai penalitatile
    Dim x As Double
    For r = 2 To nf
        k = FaRealRow(fv, r)
        If k <> r And k > 1 Then
            x = a(k)
            If x > VD(fv, r, 9) Then x = VD(fv, r, 9)
            If x < 0 Then x = 0
            a(r) = x
            a(k) = a(k) - x
        End If
    Next r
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
                    If VDt(v, r, 3, d) Then lt = LunaTxt(d)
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
    Ctl("lblFaMsgA").ForeColor = Ctl("lblFaMsg").ForeColor
    Ctl("lblFaMsgA").Caption = t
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
    Ctl("cboRfCat").Clear
    Ctl("cboFaCat").AddItem CAT_NONE
    cats = CatList()
    For i = 0 To UBound(cats)
        Ctl("cboFaCat").AddItem cats(i)
        Ctl("cboRfCat").AddItem cats(i)
    Next i
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            AddUniq "cboFaCat", VS(fv, r, 8)
            AddUniq "cboRfCat", VS(fv, r, 8)
        End If
    Next r
    Ctl("cboFaMod").Clear
    Ctl("cboFaMod").AddItem "(implicit asociatie)"
    md = ModList()
    For i = 0 To UBound(md)
        Ctl("cboFaMod").AddItem md(i)
    Next i
    Ctl("cboFaMod").ListIndex = 0
    ScopeFill "cboFaZona", aid
    If Gt("txtFaAfis") = "" Then SetT "txtFaAfis", Format$(Date, "dd.mm.yyyy")
    ' lista lunilor incepe cu prima luna a programului; se reface si cand se schimba luna soldurilor
    If Not LunaOf(aid, b) Then b = DateSerial(Year(Date), Month(Date), 1)
    b = DateSerial(Year(b), Month(b), 1)
    If DateAdd("m", 35, b) < DateSerial(Year(Date), Month(Date), 1) Then b = DateAdd("m", -11, DateSerial(Year(Date), Month(Date), 1))
    If Ctl("cboFaLuna").ListCount > 0 Then
        If Ctl("cboFaLuna").List(0) <> LunaTxt(b) Then faAid = 0
    End If
    If faAid <> aid Then
        faAid = aid
        keep = ""
        Ctl("cboFaLuna").Clear
        For i = 0 To 35
            Ctl("cboFaLuna").AddItem LunaTxt(DateAdd("m", i, b))
        Next i
        d = DateSerial(Year(Date), Month(Date), 1)
        Ctl("cboFaLuna").ListIndex = 0
        SelCombo "cboFaLuna", LunaTxt(d), False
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
    SetT "txtFaPen", ""
    SetT "txtFaObs", ""
    Ctl("cboFaFz").Text = ""
    SetT "txtFaFzCui", ""
    Ctl("cboFaCat").Text = ""
    curFa = 0
    busy = old
End Sub

' Mod repartizare > factura aleasa: modul implicit al categoriei ei apare in primul rand al listei
Public Sub ShowFaMode()
    Dim src As String, m As String, cat As String
    If Ctl("cboFaMod").ListCount = 0 Then Exit Sub
    cat = Trim$(Ctl("cboRfCat").Text)
    If cat = "" And rfRow > 1 Then cat = CellS(DbWb.Worksheets(SH_FA), rfRow, 8)
    If Trim$(cat) = "" Then
        Ctl("cboFaMod").List(0) = "(implicit asociatie)"
        If Ctl("cboFaMod").ListIndex = 0 Then Ctl("cboFaMod").Text = Ctl("cboFaMod").List(0)
        Exit Sub
    End If
    m = EffMode(SelAsId(), cat, "")
    Ctl("cboFaMod").List(0) = "(implicit: " & m & ")"
    If Ctl("cboFaMod").ListIndex = 0 Then Ctl("cboFaMod").Text = Ctl("cboFaMod").List(0)
End Sub

Public Sub RefreshFa()
    Dim aid As Long, old As Boolean, d As Date, fv As Variant, pv As Variant, nf As Long, np As Long, r As Long, rw As Long
    Dim paid() As Double, aL() As String, aD() As String, nL As Long, nD As Long, nIn As Long, fn As Collection, dd As Date
    Dim tot As Double, pd As Double, mOk As Boolean, nBad As Long, sBad As String, mt As String, isReal As Boolean, k As Long
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("lstFa").Clear
    Ctl("lstFaD").Clear
    Ctl("lblFaWarn").Caption = ""
    ReDim faRw(0 To 0)
    ReDim faRwD(0 To 0)
    curFa = 0
    If aid = 0 Then
        Ctl("lblFaAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia in tabul 1. Asociatie)."
        Ctl("lblFaTot").Caption = ""
        busy = old
        Exit Sub
    End If
    Ctl("lblFaAs").Caption = "Asociatia: " & CellS(WsA(), AsRowOf(aid), 2)
    FaLoadCombos aid
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        Ctl("lblFaTot").Caption = "Luna invalida (alege din lista, de exemplu Martie 2026)."
        busy = old
        Exit Sub
    End If
    nf = FaSplitLoad(fv)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    ReDim aL(0 To IIf(nf > 1, nf, 1), 0 To 3)
    ReDim aD(0 To IIf(nf > 1, nf, 1), 0 To 3)
    ReDim faRw(0 To IIf(nf > 1, nf, 1))
    ReDim faRwD(0 To IIf(nf > 1, nf, 1))
    ' partile de factura fara rand propriu (penalitati, garaje) au codul -2 / -1: nu se editeaza aici
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And VDt(fv, r, 3, dd) Then
            If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                isReal = (FaRealRow(fv, r) = r)
                If isReal Then rw = r Else rw = IIf(VS(fv, r, 8) = CAT_GAR, -1, -2)
                mt = FaModeTxt(aid, VS(fv, r, 8), VS(fv, r, 10), mOk)
                If Not FaDone(fv, r) Then
                    faRw(nL) = rw
                    aL(nL, 0) = FpSupName(fn, VS(fv, r, 4)) & " " & VS(fv, r, 5)
                    aL(nL, 1) = Format$(VD(fv, r, 9), "0.00")
                    aL(nL, 2) = IIf(VS(fv, r, 8) = "", "(fara categorie)", VS(fv, r, 8))
                    aL(nL, 3) = mt
                    nL = nL + 1
                Else
                    faRwD(nD) = rw
                    aD(nD, 0) = FpSupName(fn, VS(fv, r, 4)) & " " & VS(fv, r, 5)
                    aD(nD, 1) = Format$(VD(fv, r, 9), "0.00")
                    If mOk Then aD(nD, 2) = mt Else aD(nD, 2) = EffMode(aid, VS(fv, r, 8), "") & " (implicit)"
                    If VS(fv, r, 12) <> "" Then
                        aD(nD, 3) = "Da"
                        nIn = nIn + 1
                    Else
                        aD(nD, 3) = "NU, refa lista"
                    End If
                    nD = nD + 1
                End If
                If isReal Then
                    tot = tot + VD(fv, r, 9)
                    pd = pd + paid(r)
                End If
            End If
        End If
    Next r
    FaListPut "lstFa", aL, nL
    FaListPut "lstFaD", aD, nD
    Ctl("lblFaTot").Caption = "De repartizat: " & nL & "   |   Repartizate: " & nD & " (in lista: " & nIn & ")" & vbLf & _
        "Total: " & Format$(tot, "0.00") & " lei   |   Achitat: " & Format$(pd, "0.00") & "   |   Sold: " & Format$(tot - pd, "0.00")
    Ctl("lblFaNote").Caption = TextC("RefreshFa_001") & aid & " cu cheltuielile pe fiecare apartament."
    If nD > nIn Then Ctl("lblFaWarn").Caption = "ATENTIE: " & IIf(nD - nIn = 1, "o factura repartizata nu apare", CStr(nD - nIn) & " facturi repartizate nu apar") & _
        " in lista de plata. Apasa Intocmeste Lista de Plata."
    If nL > 0 Then Ctl("lblFaWarn").Caption = Ctl("lblFaWarn").Caption & IIf(Ctl("lblFaWarn").Caption = "", "ATENTIE: ", " ") & _
        IIf(nL = 1, "O factura nu este repartizata", nL & " facturi nu sunt repartizate") & " si nu intra in lista de plata."
    sBad = GarIssue(aid, d)
    If sBad <> "" Then Ctl("lblFaWarn").Caption = "ATENTIE garaje: " & sBad & "." & IIf(Ctl("lblFaWarn").Caption <> "", " " & Ctl("lblFaWarn").Caption, "")
    busy = old
    FaEdReset
End Sub

' copiaza primele n randuri din a (n x 4) in lista
Private Sub FaListPut(ByVal nm As String, ByRef a() As String, ByVal n As Long)
    Dim res() As String, i As Long, j As Long
    If n = 0 Then Exit Sub
    ReDim res(0 To n - 1, 0 To 3)
    For i = 0 To n - 1
        For j = 0 To 3
            res(i, j) = a(i, j)
        Next j
    Next i
    Ctl(nm).List = res
End Sub

Public Sub Do_cboFaLuna_Change()
    If busy Then Exit Sub
    Dim d As Date
    If ParseMon(Ctl("cboFaLuna").Text, d) Then
        RefreshFa
        FaClearForm
    End If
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
    If CatTxt(Ctl("cboFaCat").Text) = "" And VS(v, hit, 8) <> "" Then
        busy = True
        Ctl("cboFaCat").Text = VS(v, hit, 8)
        busy = False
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
        er = TextC("AnafLookup_001")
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

' incarca factura de pe randul r (foaia FACTURI) in formularul din Contabilitate > Facturi / Bon fiscal
Public Sub FaLoadRow(ByVal r As Long)
    Dim ws As Worksheet, d As Date, fn As Collection
    If r < 2 Then Exit Sub
    Set ws = DbWb.Worksheets(SH_FA)
    curFa = r
    Set fn = FzNames()
    busy = True
    Ctl("cboFaFz").Text = FzNm(fn, CellS(ws, r, 4))
    SetT "txtFaNr", CellS(ws, r, 5)
    If CellDt(ws, r, 6, d) Then SetT "txtFaData", Format$(d, "dd.mm.yyyy") Else SetT "txtFaData", ""
    If CellDt(ws, r, 7, d) Then SetT "txtFaScad", Format$(d, "dd.mm.yyyy") Else SetT "txtFaScad", ""
    SetT "txtFaSuma", CellS(ws, r, 9)
    SetT "txtFaPen", IIf(CellD(ws, r, 14) > 0, CellS(ws, r, 14), "")
    SetT "txtFaObs", CellS(ws, r, 11)
    Ctl("cboFaCat").Text = CellS(ws, r, 8)
    busy = False
    FaMsg "", True
End Sub

Public Function FaCheck(ByVal exceptRow As Long) As Boolean
    Dim d As Date, ws As Worksheet, v As Variant, n As Long, r As Long, fid As Long, aid As Long
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Function
    End If
    Dim fm As String, cn As String
    cn = ""
    If exceptRow > 0 Then cn = CellS(DbWb.Worksheets(SH_FA), exceptRow, 10)
    fm = FondOfMode(EffMode(aid, CatTxt(Ctl("cboFaCat").Text), cn))
    If fm <> "" Then
        cn = Norm(CatTxt(Ctl("cboFaCat").Text))
        If cn = "fond rulment" Or cn = "fond reparatii" Then
            FaMsg TextC("FaCheck_001"), False
            Exit Function
        End If
        If fm = "Fond reparatii" And cn <> "reparatii" Then
            FaMsg TextC("FaCheck_002"), False
            Exit Function
        End If
    End If
    If Gt("txtFaSuma") = "" Then
        FaMsg "Introdu suma facturii.", False
        Exit Function
    End If
    If Not IsNum(Mid$(Gt("txtFaSuma"), IIf(Left$(Gt("txtFaSuma"), 1) = "-", 2, 1))) Or ToD(Gt("txtFaSuma")) = 0 Then
        FaMsg "Suma trebuie sa fie un numar diferit de zero (de exemplu 1250.50; cu minus pentru nota de credit).", False
        Exit Function
    End If
    If Gt("txtFaPen") <> "" Then
        If Not IsNum(Gt("txtFaPen")) Then
            FaMsg "Din care penalitati: scrie suma penalitatilor din factura (de exemplu 27.01) sau lasa gol.", False
            Exit Function
        End If
        If ToD(Gt("txtFaPen")) < 0 Or ToD(Gt("txtFaPen")) > ToD(Gt("txtFaSuma")) Then
            FaMsg "Penalitatile nu pot fi negative si nici mai mari decat suma facturii.", False
            Exit Function
        End If
    End If
    If ToD(Gt("txtFaSuma")) < 0 Then
        If MsgRo("Suma este negativa: o inregistrez ca nota de credit (factura storno)?" & vbCrLf & _
                  "Banii de primit inapoi se incaseaza din Dispozitii, tip Restituire de la furnizor.", vbYesNo + vbQuestion, "Nota de credit") = vbNo Then Exit Function
    End If
    If Gt("txtFaData") <> "" Then
        If Not ParseDt(Gt("txtFaData"), d) Then
            FaMsg "Data facturii este invalida (zz.ll.aaaa).", False
            Exit Function
        End If
        If PerLockMsg(SelAsId(), d) <> "" Then
            FaMsg PerLockMsg(SelAsId(), d), False
            Exit Function
        End If
    End If
    If exceptRow > 0 Then
        If FaLockMsg(exceptRow) <> "" Then
            FaMsg FaLockMsg(exceptRow), False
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
                        If MsgRo("Exista deja factura " & Gt("txtFaNr") & IIf(IsDate(v(r, 6)), " din " & Format$(v(r, 6), "dd.mm.yyyy"), "") & " de " & Format$(VD(v, r, 9), "0.00") & " lei la acest furnizor." & vbCrLf & _
                                  "O inregistrez ca factura separata (cea existenta ramane neschimbata)?", vbYesNo + vbQuestion, "Factura cu acelasi numar") = vbNo Then
                            FaMsg "Factura nu a fost salvata.", False
                            Exit Function
                        End If
                        Exit For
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
    Dim d As Date, dd As Date, ws As Worksheet
    If Not ParseDt(Gt("txtFaData"), d) Then d = 0
    If Not ParseDt(Gt("txtFaScad"), dd) Then dd = 0
    rr = FaSaveRow(rr, SelAsId(), FaMonth(), FzIdOf(Ctl("cboFaFz").Text, True), Gt("txtFaNr"), d, dd, CatTxt(Ctl("cboFaCat").Text), _
              ToD(Gt("txtFaSuma")), Gt("txtFaObs"))
    Set ws = DbWb.Worksheets(SH_FA)
    If Gt("txtFaPen") <> "" And ToD(Gt("txtFaPen")) > 0 Then
        ws.Cells(rr, 14).NumberFormat = "0.00"
        ws.Cells(rr, 14).Value = Round(ToD(Gt("txtFaPen")), 2)
    Else
        ws.Cells(rr, 14).ClearContents
    End If
End Sub

' scrie factura in foaia FACTURI (rr = 0: rand nou); data / scadenta 0 = necompletate; intoarce randul
Public Function FaSaveRow(ByVal rr As Long, ByVal aid As Long, ByVal mo As Date, ByVal fid As Long, ByVal nr As String, ByVal d As Date, _
                          ByVal due As Date, ByVal cat As String, ByVal sm As Double, ByVal obs As String) As Long
    Dim ws As Worksheet
    Set ws = DbWb.Worksheets(SH_FA)
    If rr = 0 Then
        rr = LastRow(ws) + 1
        ws.Cells(rr, 1).Value = NewId(ws)
    End If
    ws.Cells(rr, 2).Value = aid
    ws.Cells(rr, 3).NumberFormat = "[$-418]mmmm yyyy"
    ws.Cells(rr, 3).Value = mo
    If fid > 0 Then ws.Cells(rr, 4).Value = fid Else ws.Cells(rr, 4).ClearContents
    ws.Cells(rr, 5).NumberFormat = "@"
    ws.Cells(rr, 5).Value = nr
    If d > 0 Then
        ws.Cells(rr, 6).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rr, 6).Value = d
    Else
        ws.Cells(rr, 6).ClearContents
    End If
    If due > 0 Then
        ws.Cells(rr, 7).NumberFormat = "dd.mm.yyyy"
        ws.Cells(rr, 7).Value = due
    Else
        ws.Cells(rr, 7).ClearContents
    End If
    ws.Cells(rr, 8).Value = cat
    ws.Cells(rr, 9).NumberFormat = "0.00"
    ws.Cells(rr, 9).Value = sm
    ws.Cells(rr, 11).Value = obs
    FaSaveRow = rr
End Function

' luna cheltuielilor (lista de plata) a facturii: luna datei facturii; fara data, luna aleasa in Avizier sau luna curenta
Public Function FaMonth() As Date
    Dim d As Date
    If ParseDt(Gt("txtFaData"), d) Then
        FaMonth = DateSerial(Year(d), Month(d), 1)
    ElseIf ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMonth = DateSerial(Year(d), Month(d), 1)
    Else
        FaMonth = DateSerial(Year(Date), Month(Date), 1)
    End If
End Function

' furnizorul scris pe factura nu exista in Registru furnizor: avertizare; la confirmare se adauga in registru
Public Function FaFzNew(ByRef isNew As Boolean) As Boolean
    Dim nm As String
    nm = Trim$(Ctl("cboFaFz").Text)
    isNew = False
    FaFzNew = True
    If nm = "" Then Exit Function
    If FzIdOf(nm, False) > 0 Then Exit Function
    If MsgRo("Furnizorul '" & nm & "' nu este in Registru furnizor." & vbCrLf & _
              "Il adaug in registru si salvez factura?", vbYesNo + vbExclamation, "Furnizor nou") = vbNo Then
        FaMsg "Factura nu a fost salvata. Alege furnizorul din lista sau corecteaza denumirea.", False
        FaFzNew = False
        Exit Function
    End If
    isNew = True
End Function

' completeaza furnizorul nou adaugat in registru cu CUI-ul si categoria facturii
Public Sub FaFzFill()
    FzFillNew FzIdOf(Ctl("cboFaFz").Text, False), Gt("txtFaFzCui"), CatTxt(Ctl("cboFaCat").Text)
End Sub

' furnizor nou: CUI-ul si categoria implicita, doar unde sunt goale
Public Sub FzFillNew(ByVal fid As Long, ByVal cui As String, ByVal cat As String)
    Dim ws As Worksheet, r As Long, c As String
    If fid = 0 Then Exit Sub
    Set ws = DbWb.Worksheets(SH_FZ)
    For r = 2 To LastRow(ws)
        If CellS(ws, r, 1) = CStr(fid) Then
            c = CuiClean(cui)
            If c <> "" And CellS(ws, r, 3) = "" Then ws.Cells(r, 3).Value = c
            If CellS(ws, r, 8) = "" Then ws.Cells(r, 8).Value = cat
            Exit Sub
        End If
    Next r
End Sub

Public Sub Do_btnFaAdd_Click()
    Dim isNew As Boolean, nm As String
    If Not FaCheck(0) Then Exit Sub
    If Not FaFzNew(isNew) Then Exit Sub
    nm = Trim$(Ctl("cboFaFz").Text)
    FaWrite 0
    If isNew Then FaFzFill
    FaAfter
    FaMsg "Factura adaugata. Poti introduce urmatoarea." & IIf(isNew, " ATENTIE: furnizorul " & nm & " a fost adaugat in Registru furnizor - completeaza-i datele acolo.", ""), True
    FocusC "txtFaNr"
End Sub

Public Sub Do_btnFaUpd_Click()
    If curFa = 0 Then
        FaMsg "Selecteaza mai intai o factura din lista.", False
        Exit Sub
    End If
    Dim isNew As Boolean, nm As String
    If Not FaCheck(curFa) Then Exit Sub
    If Not FaFzNew(isNew) Then Exit Sub
    nm = Trim$(Ctl("cboFaFz").Text)
    FaWrite curFa
    If isNew Then FaFzFill
    If CellS(DbWb.Worksheets(SH_FA), curFa, 12) <> "" Then
        DbWb.Worksheets(SH_FA).Cells(curFa, 12).ClearContents
        FaAfter
        FaMsg TextC("Do_btnFaUpd_Click_001"), True
        Exit Sub
    End If
    FaAfter
    FaMsg "Factura modificata." & IIf(isNew, " ATENTIE: furnizorul " & nm & " a fost adaugat in Registru furnizor - completeaza-i datele acolo.", ""), True
End Sub

' factura inregistrata intr-o situatie a soldurilor validata (dupa data ei sau luna listei)
Public Function FaLockMsg(ByVal r As Long) As String
    Dim fv As Variant, d As Date, ws As Worksheet
    Set ws = DbWb.Worksheets(SH_FA)
    fv = ws.Range(ws.Cells(1, 1), ws.Cells(r, 12)).Value
    If SitInvDate(fv, r, d) Then FaLockMsg = PerLockMsg(SelAsId(), d)
    If FaLockMsg = "" And CellS(ws, r, 12) <> "" Then
        If ParseMon(CellS(ws, r, 12), d) Then FaLockMsg = PerLockMsg(SelAsId(), d)
    End If
End Function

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
    If FaLockMsg(curFa) <> "" Then
        FaMsg FaLockMsg(curFa), False
        Exit Sub
    End If
    If MsgRo("Stergi factura selectata (si platile ei)?", vbYesNo + vbQuestion, "Stergere factura") = vbNo Then Exit Sub
    Set ws = DbWb.Worksheets(SH_FA)
    fid = CellS(ws, curFa, 1)
    DelPaymentsOf fid
    ws.Rows(curFa).Delete
    FaAfter
    FaMsg "Factura stearsa.", True
End Sub

' dupa adaugare / modificare / stergere: se reimprospateaza lista din Avizier si lista din Contabilitate
Public Sub FaAfter()
    RefreshFa
    FpFillFz SelAsId()
    FpLoad
    FaClearForm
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
    AcctFill "cboPlSursa", aid, "Casa"
    DocTypesFill "cboPlDocT", Ctl("cboPlSursa").Text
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
    SetSrc "cboPlSursa", CellS(ws, r, 5)
    DocTypesFill "cboPlDocT", Ctl("cboPlSursa").Text
    DocSplitSet "cboPlDocT", "txtPlDoc", CellS(ws, r, 6)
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
    If PerLockMsg(SelAsId(), d) <> "" Then
        PlMsg PerLockMsg(SelAsId(), d), False
        Exit Function
    End If
    If exceptRow > 0 Then
        If PerLockMsg(SelAsId(), CellDate(DbWb.Worksheets(SH_PL), exceptRow, 3)) <> "" Then
            PlMsg PerLockMsg(SelAsId(), CellDate(DbWb.Worksheets(SH_PL), exceptRow, 3)), False
            Exit Function
        End If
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
    plAv = SrcAvail(SelAsId(), d, Ctl("cboPlSursa").Text)
    If exceptRow > 0 Then
        If AcctPick(CellS(DbWb.Worksheets(SH_PL), exceptRow, 5)) = AcctPick(Ctl("cboPlSursa").Text) Then plAv = plAv + CellD(DbWb.Worksheets(SH_PL), exceptRow, 4)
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
    ws.Cells(rr, 6).Value = DocJoin("cboPlDocT", "txtPlDoc")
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
    If PerLockMsg(SelAsId(), CellDate(DbWb.Worksheets(SH_PL), curPl, 3)) <> "" Then
        PlMsg PerLockMsg(SelAsId(), CellDate(DbWb.Worksheets(SH_PL), curPl, 3)), False
        Exit Sub
    End If
    If MsgRo("Stergi plata selectata?", vbYesNo + vbQuestion, "Stergere plata") = vbNo Then Exit Sub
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
    Dim arr() As String, m As Long, res() As String, p As Variant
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
    Ctl("cboFzCat").AddItem CAT_NONE
    Dim cats As Variant, i As Long
    cats = CatList()
    For i = 0 To UBound(cats)
        Ctl("cboFzCat").AddItem cats(i)
    Next i
    Ctl("cboFzCat").Text = ""
    nz = LoadBlk(DbWb.Worksheets(SH_FZ), zv, 13)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
    ' categoriile fiecarui furnizor: categoria implicita (col. 8) + categoriile facturilor lui din asociatie
    Dim fc() As String, flt As String, keepF As String, j As Long, t As String, nShow As Long, c8 As String
    ReDim fc(0 To nz)
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) Then
            k = 0
            k = idx("k" & VS(fv, r, 4))
            If k > 0 Then
                t = VS(fv, r, 8)
                If t <> "" And InStr(";" & Norm(fc(k)) & ";", ";" & Norm(t) & ";") = 0 Then
                    If fc(k) <> "" Then fc(k) = fc(k) & ";"
                    fc(k) = fc(k) & t
                End If
            End If
        End If
    Next r
    On Error GoTo 0
    ' lista de filtrare: toate categoriile cunoscute + cele folosite efectiv
    keepF = Ctl("cboFzFlt").Text
    Ctl("cboFzFlt").Clear
    Ctl("cboFzFlt").AddItem "(toate categoriile)"
    For i = 0 To UBound(cats)
        Ctl("cboFzFlt").AddItem cats(i)
    Next i
    For r = 2 To nz
        For Each p In Split(VS(zv, r, 8) & ";" & fc(r), ";")
            If Trim$(CStr(p)) <> "" Then AddUniq "cboFzFlt", Trim$(CStr(p))
        Next p
    Next r
    If keepF = "" Then keepF = "(toate categoriile)"
    SelCombo "cboFzFlt", keepF, False
    If Ctl("cboFzFlt").ListIndex < 0 Then Ctl("cboFzFlt").ListIndex = 0
    flt = ""
    If Ctl("cboFzFlt").ListIndex > 0 Then flt = Norm(Ctl("cboFzFlt").Text)
    If nz >= 2 Then
        ReDim arr(0 To nz - 2, 0 To 5)
        ReDim fzRw(0 To nz - 2)
        For r = 2 To nz
            c8 = VS(zv, r, 8)
            t = c8
            If t = "" Then t = Replace(fc(r), ";", ", ")
            If flt = "" Or Norm(c8) = flt Or InStr(";" & Norm(fc(r)) & ";", ";" & flt & ";") > 0 Then
                fzRw(nShow) = r
                arr(nShow, 0) = VS(zv, r, 2)
                arr(nShow, 1) = t
                arr(nShow, 2) = VS(zv, r, 3)
                arr(nShow, 3) = VS(zv, r, 11)
                arr(nShow, 4) = CStr(cnt(r))
                arr(nShow, 5) = Format$(sd(r), "0.00")
                nShow = nShow + 1
            End If
        Next r
        If nShow > 0 Then
            ReDim res(0 To nShow - 1, 0 To 5)
            For i = 0 To nShow - 1
                For j = 0 To 5
                    res(i, j) = arr(i, j)
                Next j
            Next i
            Ctl("lstFz").List = res
        End If
    End If
    FzMsg "", True
    If flt <> "" Then FzMsg "Categoria " & Ctl("cboFzFlt").Text & ": " & nShow & " furnizori.", True
    FzRpFill
    busy = old
End Sub

Public Sub Do_cboFzFlt_Change()
    If busy Then Exit Sub
    RefreshFz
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
    If IsDate(ws.Cells(r, 13).Value) Then fzAnafD = CellDate(ws, r, 13)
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
            If MsgRo("CUI-ul pare invalid. Il salvezi oricum?", vbYesNo + vbQuestion, "CUI") = vbNo Then Exit Function
        End If
    End If
    If Gt("txtFzIban") <> "" Then
        If Not IbanOk(Gt("txtFzIban")) Then
            If MsgRo("IBAN-ul pare invalid. Il salvezi oricum?", vbYesNo + vbQuestion, "IBAN") = vbNo Then Exit Function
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
    ws.Cells(rr, 8).Value = CatTxt(Ctl("cboFzCat").Text)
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
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
    For r = 2 To nf
        If VS(fv, r, 4) = fid Then
            FzMsg "Furnizorul are facturi inregistrate si nu poate fi sters.", False
            Exit Sub
        End If
    Next r
    If MsgRo("Stergi furnizorul selectat?", vbYesNo + vbQuestion, "Stergere furnizor") = vbNo Then Exit Sub
    DbWb.Worksheets(SH_FZ).Rows(curFz).Delete
    RefreshFz
    FzMsg "Furnizor sters.", True
End Sub

' Registru furnizor > Raport facturi si plati: furnizorii bifati, pe toata perioada sau pe un interval
Public Sub Do_btnFzRap_Click()
    Dim aid As Long, ids() As String, ns As Long, i As Long, d1 As Date, d2 As Date, m As String, l As Object
    aid = SelAsId()
    If aid = 0 Then
        FzMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    Set l = Ctl("lstFzRp")
    ReDim ids(0 To l.ListCount + 1)
    For i = 0 To l.ListCount - 1
        If l.Selected(i) Then
            ns = ns + 1
            ids(ns) = CStr(l.List(i, 1))
        End If
    Next i
    If ns = 0 Then
        FzMsg "Bifeaza cel putin un furnizor in lista de jos (sau apasa Toti).", False
        Exit Sub
    End If
    If Ctl("cboFzPer").ListIndex = 1 Then
        If Not ParseDt(Gt("txtFzD1"), d1) Or Not ParseDt(Gt("txtFzD2"), d2) Then
            FzMsg "Completeaza perioada: de la ... pana la ... (zz.ll.aaaa).", False
            Exit Sub
        End If
        If d2 < d1 Then
            FzMsg "Data de sfarsit a perioadei este inaintea datei de inceput.", False
            Exit Sub
        End If
    Else
        d1 = DateSerial(1900, 1, 1)
        d2 = DateSerial(2099, 12, 31)
    End If
    m = FpFisaSheet(aid, ids, ns, d1, d2)
    FzMsg m, (Left$(m, 6) <> "Eroare")
End Sub

' lista de bifat pentru raport: furnizorii aratati in registru (dupa filtrul de categorie)
Public Sub FzRpFill()
    Dim l As Object, ws As Worksheet, i As Long, keep As Collection, id As String, c As Object, v As Variant
    On Error Resume Next
    Set l = Ctl("lstFzRp")
    Set keep = New Collection
    For i = 0 To l.ListCount - 1
        If l.Selected(i) Then keep.Add 1, "k" & CStr(l.List(i, 1))
    Next i
    l.Clear
    Set ws = DbWb.Worksheets(SH_FZ)
    For i = 0 To Ctl("lstFz").ListCount - 1
        id = CellS(ws, fzRw(i), 1)
        l.AddItem CStr(Ctl("lstFz").List(i, 0))
        l.List(l.ListCount - 1, 1) = id
        Err.Clear
        v = keep("k" & id)
        If Err.Number = 0 Then l.Selected(l.ListCount - 1) = True
        Err.Clear
    Next i
    Set c = Ctl("cboFzPer")
    If c.ListCount = 0 Then
        c.AddItem "Toata perioada"
        c.AddItem "Interval de date"
        c.ListIndex = 0
    End If
    If Gt("txtFzD1") = "" Then SetT "txtFzD1", Format$(DateSerial(Year(Date), 1, 1), "dd.mm.yyyy")
    If Gt("txtFzD2") = "" Then SetT "txtFzD2", Format$(Date, "dd.mm.yyyy")
End Sub

Public Sub Do_btnFzRpAll_Click()
    Dim i As Long
    For i = 0 To Ctl("lstFzRp").ListCount - 1
        Ctl("lstFzRp").Selected(i) = True
    Next i
End Sub

Public Sub Do_btnFzRpNone_Click()
    Dim i As Long
    For i = 0 To Ctl("lstFzRp").ListCount - 1
        Ctl("lstFzRp").Selected(i) = False
    Next i
End Sub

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
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
    AcctFill "cboFpSursa", aid, "Casa"
    DocTypesFill "cboFpDocT", Ctl("cboFpSursa").Text
    busy = old
End Sub

' ---- tipul documentului de plata, dupa sursa (casa sau cont bancar) ----
Public Sub DocTypesFill(ByVal cn As String, ByVal src As String)
    Dim c As Object, a As Variant, i As Long, prv As String
    Set c = Ctl(cn)
    prv = c.Text
    c.Clear
    If IsCashTxt(src) Then
        a = Array("Chitanta furnizor", "Bon fiscal", "Dispozitie de plata", "Stat de salarii", "Proces verbal", "Nota contabila")
    Else
        a = Array("Ordin de plata", "Extras de cont", "Nota contabila")
    End If
    For i = 0 To UBound(a)
        c.AddItem a(i)
        If a(i) = prv Then c.ListIndex = i
    Next i
    If c.ListIndex < 0 Then c.ListIndex = 0
End Sub

' documentul salvat la plata: "tip nr. numar"
Public Function DocJoin(ByVal cn As String, ByVal tn As String) As String
    DocJoin = Trim$(Ctl(cn).Text & IIf(Gt(tn) <> "", " nr. " & Gt(tn), ""))
End Function

Public Sub DocSplitSet(ByVal cn As String, ByVal tn As String, ByVal doc As String)
    Dim i As Long, t As String
    For i = 0 To Ctl(cn).ListCount - 1
        t = Ctl(cn).List(i)
        If Left$(doc, Len(t)) = t Then
            Ctl(cn).ListIndex = i
            doc = Trim$(Mid$(doc, Len(t) + 1))
            If Left$(doc, 4) = "nr. " Then doc = Mid$(doc, 5)
            Exit For
        End If
    Next i
    SetT tn, doc
End Sub

' alege in lista sursa salvata (cont dupa IBAN; textele vechi "Banca" -> primul cont)
Public Sub SetSrc(ByVal cn As String, ByVal src As String)
    Dim i As Long, ib As String
    If IsCashTxt(src) Then
        Ctl(cn).ListIndex = 0
        Exit Sub
    End If
    ib = UCase$(Replace(src, " ", ""))
    For i = 0 To Ctl(cn).ListCount - 1
        If ib <> "" And InStr(UCase$(Replace(Ctl(cn).List(i), " ", "")), ib) > 0 Then
            Ctl(cn).ListIndex = i
            Exit Sub
        End If
    Next i
    If Ctl(cn).ListCount > 1 Then Ctl(cn).ListIndex = 1
End Sub

Public Sub FpShowBal(ByVal aid As Long)
    Dim c As Double, b As Double
    AcctBal aid, Date, c, b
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
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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

' fondul din care se plateste factura de pe randul i al listei (mod de repartizare "din fond"), altfel ""
Public Function FpFund(ByVal i As Long) As String
    Dim ws As Worksheet
    Set ws = DbWb.Worksheets(SH_FA)
    FpFund = FondOfMode(EffMode(SelAsId(), CellS(ws, fpRw(i), 8), CellS(ws, fpRw(i), 10)))
    If FpFund = "Fond penalizari" Then FpFund = ""
End Function

' suma platita din fond pentru facturile bifate (sau suma scrisa, daca e mai mica)
Public Function FpFundAmt() As Double
    Dim i As Long, s As Double, t As Double
    For i = 0 To fpN - 1
        If Ctl("lstFp").Selected(i) Then
            t = t + fpSo(i)
            If FpFund(i) <> "" Then s = s + fpSo(i)
        End If
    Next i
    If IsNum(Gt("txtFpSuma")) Then
        If ToD(Gt("txtFpSuma")) < t And t > 0 Then s = Round(s * ToD(Gt("txtFpSuma")) / t, 2)
    End If
    FpFundAmt = Round(s, 2)
End Function

Public Sub Do_btnFpAp_Click()
    Dim aid As Long
    aid = SelAsId()
    If FpFundAmt() <= 0 Then
        FpMsg "Bifeaza intai factura (facturile) cu mod de repartizare din fond.", False
        Exit Sub
    End If
    If dpApCtx <> "FP" Then dpApOn = False
    dpApCtx = "FP"
    dpPn = SortedApts(aid, dpPv, dpPr)
    Do_btnDpAp_Click
End Sub

Public Sub FpSel()
    Dim i As Long, n As Long, s As Double, fnd As Boolean
    If Not Ctl("fraFpA").Visible Then Exit Sub
    For i = 0 To fpN - 1
        If Ctl("lstFp").Selected(i) Then
            n = n + 1
            s = s + fpSo(i)
            If FpFund(i) <> "" Then fnd = True
        End If
    Next i
    Ctl("btnFpAp").Visible = fnd And fpPayOn
    If n = 0 Then
        Ctl("lblFpSel").Caption = TextC("FpSel_001")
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
    If Ctl("lstFp").ListIndex >= 0 And Ctl("lstFp").ListIndex < fpN Then
        FaLoadRow fpRw(Ctl("lstFp").ListIndex)
        FaMsg "Factura incarcata in formular: o poti modifica sau sterge.", True
    End If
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
    Ctl("fraFpA").Visible = True
    FpPayPanel False
    FpFillFz aid
    FpFillSursa aid
    FaLoadCombos aid
    FaClearForm
    FaMsg "", True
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

Public Sub Do_cboFpFz_Change()
    If busy Then Exit Sub
    FpLoad
End Sub

Public Sub Do_chkFpAll_Click()
    If busy Then Exit Sub
    FpLoad
End Sub

' "Pune plata pe facturile selectate": deschide sau inchide optiunile platii (lista se micsoreaza cat sunt deschise)
Public Sub FpPayPanel(ByVal onP As Boolean)
    Dim nm As Variant
    fpPayOn = onP
    For Each nm In Array("lbFp2", "txtFpData", "lbFp3", "txtFpSuma", "lbFp4", "cboFpSursa", "lbFp5", "cboFpDocT", "lbFp5b", "txtFpDoc", _
                         "lbFp6", "txtFpObs", "btnFpAll", "btnFpNone", "btnFpDue", "btnFpPayOk", "btnFpPayX")
        Ctl(nm).Visible = onP
    Next nm
    Ctl("btnFpPay").Visible = Not onP
    Ctl("btnFpFix").Visible = Not onP
    If onP Then
        Ctl("lstFp").Height = 150
        Ctl("lblFpSel").Top = 292
        Ctl("lblFpSel").Left = 4
        Ctl("lblFpSel").Width = 524
        Ctl("lblFpSel").Height = 14
        Ctl("lblFpMsg").Top = 308
        Ctl("lblFpMsg").Left = 4
        Ctl("lblFpMsg").Width = 524
        Ctl("lblFpMsg").Height = 22
    Else
        Ctl("lstFp").Height = 250
        Ctl("btnFpAp").Visible = False
        Ctl("lblFpSel").Top = 270
        Ctl("lblFpSel").Left = 260
        Ctl("lblFpSel").Width = 268
        Ctl("lblFpSel").Height = 28
        Ctl("lblFpMsg").Top = 300
        Ctl("lblFpMsg").Left = 260
        Ctl("lblFpMsg").Width = 268
        Ctl("lblFpMsg").Height = 30
    End If
End Sub

Public Sub Do_btnFpPayOpen_Click()
    FpPayPanel True
    FpSel
    FpMsg "Bifeaza facturile (sau foloseste butoanele de selectie), completeaza data, suma si sursa, apoi apasa Inregistreaza plata.", True
End Sub

Public Sub Do_btnFpPay_Click()
    Dim aid As Long, i As Long, k As Long, n As Long, tot As Double, d As Date, amt As Double, full As Boolean
    Dim ws As Worksheet, rr As Long, pay As Double, rest As Double, sel() As Long, multi As Boolean, src As String
    Dim fn As Collection, wf As Worksheet, nPl As Long, txt As String, av As Double, plId As Long
    aid = SelAsId()
    If aid = 0 Then
        FpMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Not ParseDt(Gt("txtFpData"), d) Then
        FpMsg "Data platii este invalida (zz.ll.aaaa).", False
        Exit Sub
    End If
    If PerLockMsg(aid, d) <> "" Then
        FpMsg PerLockMsg(aid, d), False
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
                FpMsg TextC("Do_btnFpPay_Click_001"), False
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
    av = SrcAvail(aid, d, src)
    If rest > av + 0.005 Then
        FpMsg "Fonduri insuficiente in " & IIf(IsCashTxt(src), "casa", src) & ": disponibil " & Format$(av, "0.00") & " lei, iar plata este de " & Format$(rest, "0.00") & " lei. Alege alta sursa, o suma mai mica sau inregistreaza intai incasarile.", False
        Exit Sub
    End If
    txt = "Inregistrez plata de " & Format$(rest, "0.00") & " lei pe " & CStr(n) & " factura(i)"
    If Not full Then txt = txt & " (partial, de la cea mai veche)"
    txt = txt & vbCrLf & "Sursa: " & src & ", data " & Format$(d, "dd.mm.yyyy") & ". Continui?"
    If MsgRo(txt, vbYesNo + vbQuestion, "Plata facturi") = vbNo Then Exit Sub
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
            plId = PlSave(CLng(CellD(wf, fpRw(sel(k)), 1)), d, pay, src, DocJoin("cboFpDocT", "txtFpDoc"), Gt("txtFpObs"))
            ' factura platita din fond: apartamentele alese suporta plata (fara alegere: toate, dupa cota parte)
            If dpApOn And dpApCtx = "FP" And FpFund(sel(k)) <> "" Then FondSplitWrite "P" & CStr(plId), aid, FpFund(sel(k)), pay
            rest = Round(rest - pay, 2)
            nPl = nPl + 1
        End If
    Next k
    If dpApCtx = "FP" Then dpApOn = False
    AutoReg
    SetT "txtFpSuma", ""
    SetT "txtFpDoc", ""
    SetT "txtFpObs", ""
    FpLoad
    FpPayPanel False
    FpMsg "Plata inregistrata: " & CStr(nPl) & " inregistrari, total " & Format$(IIf(full, tot, amt), "0.00") & " lei din " & src & ". Registrul de " & IIf(Left$(src, 5) = "Banca", "banca", "casa") & " s-a actualizat.", True
End Sub

' plata unei facturi (foaia PLATI); intoarce id-ul platii
Public Function PlSave(ByVal invId As Long, ByVal d As Date, ByVal pay As Double, ByVal src As String, ByVal doc As String, ByVal obs As String) As Long
    Dim ws As Worksheet, rr As Long
    Set ws = DbWb.Worksheets(SH_PL)
    rr = LastRow(ws) + 1
    PlSave = NewId(ws)
    ws.Cells(rr, 1).Value = PlSave
    ws.Cells(rr, 2).Value = invId
    ws.Cells(rr, 3).NumberFormat = "dd.mm.yyyy"
    ws.Cells(rr, 3).Value = d
    ws.Cells(rr, 4).NumberFormat = "0.00"
    ws.Cells(rr, 4).Value = pay
    ws.Cells(rr, 5).Value = src
    ws.Cells(rr, 6).NumberFormat = "@"
    ws.Cells(rr, 6).Value = doc
    ws.Cells(rr, 7).Value = obs
End Function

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

' data unei operatiuni din fisa furnizorului (factura: data facturii, altfel luna; plata: data platii)
Private Function FpEntDt(ByVal t As Long, ByVal r As Long, ByRef fv As Variant, ByRef pv As Variant) As Date
    Dim d As Date
    If t = 0 Then
        If Not VDt(fv, r, 6, d) Then
            d = 0
            VDt fv, r, 3, d
        End If
    Else
        VDt pv, r, 3, d
    End If
    FpEntDt = d
End Function

' Raport facturi si plati pe furnizor: cate o fisa pentru fiecare furnizor din ids(1..ns)
' (ns < 0 = toti furnizorii asociatiei), pentru perioada d1 - d2, cu soldul la inceputul perioadei.
' Intoarce mesajul pentru utilizator (incepe cu "Eroare" la esec).
Public Function FpFisaSheet(ByVal aid As Long, ByRef ids() As String, ByVal ns As Long, ByVal d1 As Date, ByVal d2 As Date) As String
    Dim wt As Worksheet, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double
    Dim fn As Collection, k As Long, i As Long, n As Long, rw As Long, r As Long
    Dim zv As Variant, nz As Long, z As Long, fr As Long, fk As Collection, lt() As Long, lr() As Long
    Dim cumF As Double, cumP As Double, d As Date, sc As Date, so As Double, scT As Double, fid As String
    Dim nmS As String, cui As String, ib As String, s As String, r0 As Long, ob As String, nsh As Long
    Dim op As Double, nIn As Long, per As String, allP As Boolean
    FastOn
    On Error GoTo eh
    DbWb.Activate
    Set wt = DocSheet("FISA_FURNIZOR", True)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    nz = LoadBlk(DbWb.Worksheets(SH_FZ), zv, 13)
    Set fn = FzNames()
    If nf >= 2 Then paid = PaidArr(fv, nf, pv, np)
    If ns < 0 Then ns = FpSupList(aid, fv, nf, fn, ids)
    allP = (d1 <= DateSerial(1900, 1, 2))
    If allP Then
        per = "Toata perioada (situatie la " & Format$(Date, "dd.mm.yyyy") & ")"
    Else
        per = "Perioada " & Format$(d1, "dd.mm.yyyy") & " - " & Format$(d2, "dd.mm.yyyy")
    End If
    wt.Columns(1).ColumnWidth = 11
    wt.Columns(2).ColumnWidth = 18
    wt.Columns(3).ColumnWidth = 52
    wt.Columns(4).ColumnWidth = 13
    wt.Columns(5).ColumnWidth = 13
    wt.Columns(6).ColumnWidth = 14
    wt.Columns(7).ColumnWidth = 30
    wt.Columns(3).WrapText = True
    wt.Columns(7).WrapText = True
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
        op = 0
        nIn = 0
        For i = 0 To n - 1
            d = FpEntDt(lt(i), lr(i), fv, pv)
            If d < d1 Then
                If lt(i) = 0 Then op = op + VD(fv, lr(i), 9) Else op = op - VD(pv, lr(i), 4)
            ElseIf d <= d2 Then
                nIn = nIn + 1
            End If
        Next i
        If nIn > 0 Or Abs(op) > 0.005 Then
            If nsh > 0 Then wt.HPageBreaks.Add Before:=wt.Cells(rw, 1)
            nsh = nsh + 1
            wt.Cells(rw, 1).Value = "FISA FURNIZOR - FACTURI SI PLATI"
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
            wt.Cells(rw, 1).Value = per
            rw = rw + 2
            r0 = rw
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Value = Array("Data", "Document", "Explicatii", "Facturat (lei)", "Achitat (lei)", "Sold (lei)", "Stare factura (azi)")
            TblHead wt, rw, 1, 7
            rw = rw + 1
            If Not allP Then
                wt.Cells(rw, 3).Value = "Sold la inceputul perioadei"
                wt.Cells(rw, 6).Value = Round(op, 2)
                wt.Cells(rw, 3).Font.Bold = True
                rw = rw + 1
            End If
            Set fk = New Collection
            For r = 2 To nf
                If VS(fv, r, 2) = CStr(aid) And VS(fv, r, 4) = fid Then fk.Add r, "k" & VS(fv, r, 1)
            Next r
            cumF = 0
            cumP = 0
            scT = 0
            For i = 0 To n - 1
                r = lr(i)
                d = FpEntDt(lt(i), r, fv, pv)
                If d >= d1 And d <= d2 Then
                    wt.Cells(rw, 2).NumberFormat = "@"
                    If d <> 0 Then
                        wt.Cells(rw, 1).NumberFormat = "dd.mm.yyyy"
                        wt.Cells(rw, 1).Value = d
                    End If
                    If lt(i) = 0 Then
                        cumF = cumF + VD(fv, r, 9)
                        wt.Cells(rw, 2).Value = "Factura " & VS(fv, r, 5)
                        s = VS(fv, r, 8)
                        d = 0
                        If VDt(fv, r, 3, d) Then s = s & " (luna " & LunaTxt(d) & ")"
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
                        ob = VS(pv, r, 6)
                        If ob = "" Then ob = "Plata"
                        wt.Cells(rw, 2).Value = ob
                        fr = 0
                        On Error Resume Next
                        fr = fk("k" & VS(pv, r, 2))
                        On Error GoTo eh
                        s = "Plata"
                        If fr > 0 Then s = s & " factura " & VS(fv, fr, 5)
                        s = s & " din " & Replace(VS(pv, r, 5), "Banca Banca", "Banca")
                        If VS(pv, r, 7) <> "" Then s = s & " - " & VS(pv, r, 7)
                        wt.Cells(rw, 3).Value = s
                        wt.Cells(rw, 5).Value = VD(pv, r, 4)
                    End If
                    wt.Cells(rw, 6).Value = Round(op + cumF - cumP, 2)
                    rw = rw + 1
                End If
            Next i
            wt.Cells(rw, 3).Value = IIf(allP, "TOTAL", "TOTAL PERIOADA")
            wt.Cells(rw, 4).Value = Round(cumF, 2)
            wt.Cells(rw, 5).Value = Round(cumP, 2)
            wt.Cells(rw, 6).Value = Round(op + cumF - cumP, 2)
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Font.Bold = True
            wt.Range(wt.Cells(rw, 1), wt.Cells(rw, 7)).Interior.Color = RGB(221, 235, 247)
            wt.Range(wt.Cells(r0, 1), wt.Cells(rw, 7)).Borders.LineStyle = 1
            wt.Range(wt.Cells(r0 + 1, 4), wt.Cells(rw, 6)).NumberFormat = "#,##0.00"
            wt.Range(wt.Cells(r0 + 1, 1), wt.Cells(rw, 7)).VerticalAlignment = -4160
            wt.Rows(CStr(r0 + 1) & ":" & CStr(rw)).AutoFit
            rw = rw + 2
            wt.Cells(rw, 1).Value = "SOLD DE PLATA LA SFARSITUL PERIOADEI: " & Format$(op + cumF - cumP, "0.00") & " lei"
            If scT > 0.005 Then wt.Cells(rw, 1).Value = wt.Cells(rw, 1).Value & "   (facturi din perioada cu scadenta depasita: " & Format$(scT, "0.00") & " lei)"
            wt.Cells(rw, 1).Font.Bold = True
            rw = rw + 2
            rw = SignBlock(wt, rw, aid) + 1
        End If
    Next k
    If nsh = 0 Then
        wt.Cells(1, 1).Value = "Nu exista facturi sau plati pentru furnizorii alesi in " & LCase$(Left$(per, 1)) & Mid$(per, 2) & "."
    End If
    PSetup wt, True, True
    On Error Resume Next
    wt.PageSetup.CenterFooter = "Pagina &P din &N"
    On Error GoTo eh
    FastOff
    PShow wt
    FpFisaSheet = "Raportul facturi si plati (" & CStr(nsh) & " furnizor/i) este in foaia FISA_FURNIZOR si a fost previzualizat pentru tiparire."
    Exit Function
eh:
    FastReset
    FpFisaSheet = "Eroare la raportul furnizorului: " & Err.Description
End Function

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
    RpModFill False
    md2 = ModList()
    Ctl("lblRpTitle").Caption = "Mod de repartizare a cheltuielilor - " & CellS(WsA(), AsRowOf(aid), 2)
    cats = CatList()
    ReDim rpCat(0 To UBound(cats) + 40)
    cnt = UBound(cats) + 1
    For i = 0 To UBound(cats)
        rpCat(i) = cats(i)
    Next i
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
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
    Ctl("cboRpCatNMod").Clear
    For i = 0 To UBound(md2)
        Ctl("cboRpCatNMod").AddItem md2(i)
    Next i
    Ctl("cboRpCatNMod").ListIndex = 0
    RpMsg "", True
    busy = old
    ' categoria aleasa ramane selectata (cu modurile ei, la Garaj / Boxa cele ale garajelor)
    For i = 0 To cnt - 1
        If rpCat(i) = keep Then
            Ctl("lstRp").ListIndex = i
            Exit For
        End If
    Next i
End Sub

' Facturi in curs de distribuire: apartamentele pentru "Apartamente alese" si formularul facturii golit
Public Sub FaEdReset()
    Dim aid As Long, old As Boolean, apv As Variant, rws() As Long, na As Long, i As Long, r As Long, l As Object
    old = busy
    busy = True
    aid = SelAsId()
    rfRow = 0
    Set l = Ctl("lstRpAp")
    l.Clear
    na = SortedApts(aid, apv, rws)
    For i = 1 To na
        r = rws(i - 1)
        l.AddItem VS(apv, r, 3) & "/" & VS(apv, r, 4) & "/" & VS(apv, r, 5) & " - " & Trim$(VS(apv, r, 6) & " " & VS(apv, r, 7))
        l.List(l.ListCount - 1, 1) = VS(apv, r, 3) & "/" & VS(apv, r, 4) & "/" & VS(apv, r, 5)
    Next i
    If Ctl("cboFaMod").ListCount > 0 Then Ctl("cboFaMod").ListIndex = 0
    If Ctl("cboFaZona").ListCount > 0 Then Ctl("cboFaZona").ListIndex = 0
    Ctl("cboRfCat").Text = ""
    busy = old
    ShowFaMode
    RpApVis
    RpNoteUpd
End Sub

Public Sub RpApVis()
    Dim on1 As Boolean
    on1 = (Ctl("cboFaZona").Text = SC_APS)
    Ctl("lbRpAp").Visible = on1
    Ctl("lstRpAp").Visible = on1
End Sub

Public Sub Do_cboFaZona_Change()
    If busy Then Exit Sub
    RpApVis
End Sub

' clic pe o factura (done = din tabelul Facturi repartizate): se incarca categoria, modul si la ce se aplica
Public Sub Do_lstFaPick(ByVal done As Boolean)
    Dim i As Long, ws As Worksheet, sc As String, l As Object, k As Long
    If busy Then Exit Sub
    busy = True
    If done Then
        i = Ctl("lstFaD").ListIndex
        Ctl("lstFa").ListIndex = -1
    Else
        i = Ctl("lstFa").ListIndex
        Ctl("lstFaD").ListIndex = -1
    End If
    busy = False
    If i < 0 Then Exit Sub
    If done Then rfRow = faRwD(i) Else rfRow = faRw(i)
    If rfRow = -1 Then
        FaMsg "Este partea garajelor din factura de curent: se calculeaza dupa modul categoriei Garaj / Boxa (Mod repartizare), din Setari lista de plata > Cheltuieli Garaj / Boxa si din Citire index lunar > Contoare garaje.", False
        Exit Sub
    End If
    If rfRow < 2 Then
        FaMsg "Este partea de penalitati a facturii: se repartizeaza dupa modul categoriei Penalizari furnizor (Mod repartizare >>, apoi Seteaza modul categoriei).", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FA)
    busy = True
    Ctl("cboRfCat").Text = CellS(ws, rfRow, 8)
    If CellS(ws, rfRow, 10) = "" Then
        Ctl("cboFaMod").ListIndex = 0
    Else
        SelCombo "cboFaMod", CellS(ws, rfRow, 10), False
    End If
    sc = CellS(ws, rfRow, 13)
    Set l = Ctl("lstRpAp")
    For k = 0 To l.ListCount - 1
        l.Selected(k) = False
    Next k
    If sc = "" Then
        Ctl("cboFaZona").ListIndex = 0
    ElseIf Left$(sc, 12) = "Apartamente:" Then
        SelCombo "cboFaZona", SC_APS, False
        For k = 0 To l.ListCount - 1
            If InStr(1, "," & Replace(Mid$(sc, 13), " ", "") & ",", "," & Replace(CStr(l.List(k, 1)), " ", "") & ",", vbTextCompare) > 0 Then l.Selected(k) = True
        Next k
    Else
        SelCombo "cboFaZona", sc, False
    End If
    busy = False
    ShowFaMode
    RpApVis
    FaMsg "", True
End Sub

' furnizorul fara categorie implicita o primeste de la prima factura careia i se alege categoria
Public Sub FzCatDefault(ByVal fid As String, ByVal cat As String)
    Dim ws As Worksheet, r As Long
    If fid = "" Or cat = "" Then Exit Sub
    Set ws = DbWb.Worksheets(SH_FZ)
    For r = 2 To LastRow(ws)
        If CellS(ws, r, 1) = fid Then
            If CellS(ws, r, 8) = "" Then ws.Cells(r, 8).Value = cat
            Exit Sub
        End If
    Next r
End Sub

Public Sub Do_cboRfCat_Change()
    If busy Then Exit Sub
    ShowFaMode
    RpNoteUpd
End Sub

Public Sub Do_cboFaMod_Change()
    If busy Then Exit Sub
    RpNoteUpd
End Sub

Public Sub Do_cboRpMod_Change()
    If busy Then Exit Sub
    RpNoteUpd
End Sub

' nota din stanga: explicatia modului "Incalzire (pe tip)" cand e ales (pe categorie sau pe factura), altfel nota generala
Public Sub RpNoteUpd()
    Dim h As Boolean, md As String
    If Norm(Ctl("cboRpMod").Text) = "incalzire (pe tip)" And Ctl("lstRp").ListIndex >= 0 Then h = True
    If rfRow > 1 Then
        If Ctl("cboFaMod").ListIndex > 0 Then
            md = Ctl("cboFaMod").Text
        Else
            md = EffMode(SelAsId(), Trim$(Ctl("cboRfCat").Text), "")
        End If
        If Norm(md) = "incalzire (pe tip)" Then h = True
    End If
    If Norm(md) = Norm(MD_RES) Or (Norm(Ctl("cboRpMod").Text) = Norm(MD_RES) And Ctl("lstRp").ListIndex >= 0) Then
        Ctl("lblRpNote").Caption = "RESTANTIERI (PONDERE RESTANTA): factura (de obicei penalitatile facturate de furnizor) se imparte doar apartamentelor cu restanta scadenta la sfarsitul lunii cheltuielilor, proportional cu restanta fiecaruia. Exemplu: restante 300 lei si 100 lei, penalitate 40 lei: 30 lei si 10 lei. Apartamentele fara restanta nu platesc nimic."
        Ctl("lblRpNote").ForeColor = RGB(0, 0, 160)
        Ctl("lblRpNote").Font.Size = 8
    ElseIf h Then
        Ctl("lblRpNote").Caption = HeatExplain(SelAsId())
        Ctl("lblRpNote").ForeColor = RGB(0, 0, 160)
        Ctl("lblRpNote").Font.Size = 7
    Else
        Ctl("lblRpNote").Caption = TextC("BuildRp_001")
        Ctl("lblRpNote").ForeColor = RGB(89, 89, 89)
        Ctl("lblRpNote").Font.Size = 8
    End If
End Sub

' cum imparte modul "Incalzire (pe tip)" factura, cu datele si procentele asociatiei
Public Function HeatExplain(ByVal aid As Long) As String
    Dim pv As Variant, rws() As Long, m As Long, i As Long, r As Long, t As Long, n(0 To 4) As Long, s(0 To 4) As Double, su As Double
    Dim cv As Variant, nc As Long, dd As Date, bd As Date, has As Boolean, pDeb As Double, pCol As Double, pCp As Double, x As String
    m = SortedApts(aid, pv, rws)
    For i = 1 To m
        r = rws(i - 1)
        t = HTip(VS(pv, r, 18))
        su = VD(pv, r, 25)
        If su <= 0 Then su = VD(pv, r, 11)
        n(t) = n(t) + 1
        s(t) = s(t) + su
    Next i
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VS(cv, r, 3) = "-1" Then
            If VDt(cv, r, 2, dd) Then
                If Not has Or dd >= bd Then
                    bd = dd
                    has = True
                    pDeb = VD(cv, r, 4)
                    pCol = VD(cv, r, 5)
                    pCp = VD(cv, r, 6)
                End If
            End If
        End If
    Next r
    x = "INCALZIRE (PE TIP): factura se imparte pe mp (SET; unde lipseste, suprafata utila), dupa tipul de incalzire din fisa apartamentului." & vbLf
    x = x & "1) Debransati (" & n(2) & " apartamente, " & Format$(s(2), "0.00") & " mp) si partial debransati (" & n(3) & " apartamente, " & Format$(s(3), "0.00") & " mp): din factura se ia " & CStr(Round(pCol, 2)) & "% (coloane, parti comune), impartit lor pe mp; debransatii platesc " & CStr(Round(pDeb, 2)) & "% din partea lor, partial debransatii toata partea." & vbLf
    x = x & "2) Bransati (" & n(1) & " apartamente, " & Format$(s(1), "0.00") & " mp): restul facturii, pe mp." & vbLf
    x = x & "3) Centrala proprie (" & n(4) & " apartamente): " & CStr(Round(pCp, 2)) & "% din costul pe mp al bransatilor." & vbLf
    x = x & "4) Contract direct cu furnizorul (" & n(0) & " apartamente): nu platesc." & vbLf
    x = x & "Procentele se schimba in Avizier > Setari lista de plata."
    HeatExplain = x
End Function

Public Sub Do_btnRpFSave_Click()
    Dim ws As Worksheet, md As String, sc As String, cn As String, fm As String, l As Object, k As Long, n As Long, cat As String
    If rfRow < 2 Then
        FaMsg "Selecteaza o factura din Facturi de repartizat (sau din Facturi repartizate, pentru modificare).", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FA)
    If FaRpLock(rfRow) <> "" Then
        FaMsg FaRpLock(rfRow), False
        Exit Sub
    End If
    cat = Trim$(Ctl("cboRfCat").Text)
    If cat = "" Then
        FaMsg "Alege categoria cheltuielii pentru factura (fara categorie factura nu se poate repartiza).", False
        Exit Sub
    End If
    ' modul ales (sau cel implicit al categoriei) se scrie pe factura: factura trece in Facturi repartizate
    If Ctl("cboFaMod").ListIndex > 0 Then md = Ctl("cboFaMod").Text Else md = EffMode(SelAsId(), cat, "")
    ' Garaj / Boxa: se imparte intotdeauna la garaje (curentul dupa modul categoriei, celelalte facturi in mod egal)
    If Norm(cat) = Norm(CAT_GAR) Then md = MD_GAR
    fm = FondOfMode(EffMode(SelAsId(), cat, md))
    If fm <> "" Then
        cn = Norm(cat)
        If cn = "fond rulment" Or cn = "fond reparatii" Then
            FaMsg TextC("FaCheck_001"), False
            Exit Sub
        End If
        If fm = "Fond reparatii" And cn <> "reparatii" Then
            FaMsg TextC("FaCheck_002"), False
            Exit Sub
        End If
    End If
    If Ctl("cboFaZona").Text = SC_APS Then
        Set l = Ctl("lstRpAp")
        For k = 0 To l.ListCount - 1
            If l.Selected(k) Then
                sc = sc & IIf(n > 0, ", ", "") & CStr(l.List(k, 1))
                n = n + 1
            End If
        Next k
        If n = 0 Then
            FaMsg "Bifeaza cel putin un apartament la care se aplica factura.", False
            Exit Sub
        End If
        sc = "Apartamente: " & sc
    ElseIf Ctl("cboFaZona").ListIndex > 0 Then
        sc = Ctl("cboFaZona").Text
    End If
    ws.Cells(rfRow, 8).Value = cat
    FzCatDefault CellS(ws, rfRow, 4), cat
    If md = "" Then ws.Cells(rfRow, 10).ClearContents Else ws.Cells(rfRow, 10).Value = md
    If sc = "" Then
        ws.Cells(rfRow, 13).ClearContents
    Else
        ws.Cells(rfRow, 13).NumberFormat = "@"
        ws.Cells(rfRow, 13).Value = sc
    End If
    ws.Cells(rfRow, 12).ClearContents
    RefreshFa
    FaMsg "Factura repartizata: " & md & ", se aplica la " & IIf(sc = "", "toata asociatia", sc) & ". Apare in lista de plata dupa Intocmeste Lista de Plata.", True
End Sub

' repartizarea facturii de pe randul rr nu se mai schimba daca lista lunii ei e intr-o situatie a soldurilor validata ("" = se poate)
Private Function FaRpLock(ByVal rr As Long) As String
    Dim dl As Date
    dl = CellDate(DbWb.Worksheets(SH_FA), rr, 3)
    dl = DateSerial(Year(dl), Month(dl), 1)
    If Not ListaExista(SelAsId(), dl) Then Exit Function
    If PerLockMsg(SelAsId(), ListIssue(SelAsId(), dl)) <> "" Then FaRpLock = "Lista lunii " & LunaTxt(dl) & " intra intr-o situatie a soldurilor validata: repartizarea facturii nu se mai poate schimba."
End Function

' Anuleaza repartizarea: factura revine in Facturi de repartizat si iese din lista la urmatoarea Intocmeste Lista de Plata
Public Sub Do_btnFaAnul_Click()
    Dim ws As Worksheet, inL As Boolean, nm As String
    If rfRow < 2 Then
        FaMsg "Selecteaza o factura din Facturi repartizate.", False
        Exit Sub
    End If
    Set ws = DbWb.Worksheets(SH_FA)
    If CellS(ws, rfRow, 12) = "" And CellS(ws, rfRow, 10) = "" Then
        FaMsg "Factura aleasa nu este repartizata.", False
        Exit Sub
    End If
    If FaRpLock(rfRow) <> "" Then
        FaMsg FaRpLock(rfRow), False
        Exit Sub
    End If
    inL = (CellS(ws, rfRow, 12) <> "")
    nm = FzNm(FzNames(), CellS(ws, rfRow, 4)) & " " & CellS(ws, rfRow, 5)
    If MsgRo("Anulezi repartizarea facturii " & nm & "?" & vbLf & vbLf & "Factura revine in Facturi de repartizat (categoria ramane)" & _
              IIf(inL, " si iese din lista de plata cand o intocmesti din nou.", "."), vbYesNo + vbQuestion, "Anulare repartizare") <> vbYes Then Exit Sub
    ws.Cells(rfRow, 10).ClearContents
    ws.Cells(rfRow, 12).ClearContents
    ws.Cells(rfRow, 13).ClearContents
    RefreshFa
    FaMsg "Repartizarea facturii " & nm & " a fost anulata." & IIf(inL, " Apasa Intocmeste Lista de Plata ca factura sa iasa din lista.", ""), True
End Sub

' categorie noua doar pentru asociatia curenta, cu modul ei de repartizare
Public Sub Do_btnRpCatAdd_Click()
    Dim aid As Long, nm As String, md As String, cats As Variant, i As Long, ws As Worksheet, rr As Long, lst As String, ex As Boolean
    aid = SelAsId()
    nm = Trim$(Replace(Gt("txtRpCatN"), "|", "/"))
    md = Ctl("cboRpCatNMod").Text
    If aid = 0 Then Exit Sub
    If nm = "" Then
        RpMsg "Scrie denumirea categoriei noi.", False
        Exit Sub
    End If
    If md = "" Then
        RpMsg "Alege modul de repartizare al categoriei.", False
        Exit Sub
    End If
    cats = CatList()
    For i = 0 To UBound(cats)
        If Norm(cats(i)) = Norm(nm) Then ex = True
    Next i
    If Not ex Then
        lst = SetFrom(SetAll(aid), "cat_noi", "")
        SetPut aid, "cat_noi", lst & IIf(lst <> "", "|", "") & nm
    End If
    RpDelRow aid, nm
    Set ws = DbWb.Worksheets(SH_RP)
    rr = LastRow(ws) + 1
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Value = nm
    ws.Cells(rr, 3).Value = md
    SetT "txtRpCatN", ""
    FaLoadCombos aid
    RefreshRp
    RpMsg IIf(ex, "Categoria " & nm & " exista deja; i s-a setat modul " & md & ".", "Categoria " & nm & " (mod " & md & ") a fost adaugata pentru aceasta asociatie."), True
End Sub

Public Sub Do_btnFaRp_Click()
    If SelAsId() = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    RefreshRp
    Ctl("lblRpCat").Caption = "(alege din lista)"
    PageVis ncFa, False
    Ctl("frRp").Visible = True
    Ctl("frRp").ZOrder 0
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
    busy = True
    RpModFill Norm(rpCat(i)) = Norm(CAT_GAR)
    SelCombo "cboRpMod", ModeOf(SelAsId(), rpCat(i), src), False
    busy = False
    RpNoteUpd
End Sub

' modurile din lista Mod repartizare: la Garaj / Boxa, cum platesc garajele curentul
Private Sub RpModFill(ByVal gar As Boolean)
    Dim md As Variant, i As Long
    If gar Then md = GarModes() Else md = ModList()
    Ctl("cboRpMod").Clear
    For i = 0 To UBound(md)
        Ctl("cboRpMod").AddItem md(i)
    Next i
    Ctl("cboRpMod").ListIndex = 0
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
    RpMsg "Salvat: " & cat & " -> " & ModeOf(aid, cat, ""), True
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
'  Programul de incasare (setat in Setari lista de plata), tiparit sus in dreapta pe lista de plata si pe centralizator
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
' soldul achitat la fond pe apartament inainte de dLim (fond = "Fond rulment" sau "Fond reparatii")
Public Sub FondAptStart(ByVal aid As Long, ByRef pv As Variant, ByRef rws() As Long, ByVal m As Long, ByVal dLim As Date, ByRef sold() As Double, _
                        Optional ByVal fond As String = "Fond rulment")
    Dim iv As Variant, ni As Long, dv As Variant, nd As Long, i As Long, ii As Long, r As Long, k As String, dd As Date
    ReDim sold(1 To m)
    ni = LoadBlk(DbWb.Worksheets(SH_IN), iv, 9)
    nd = LoadBlk(DbWb.Worksheets(SH_DP), dv, 24)
    For i = 1 To m
        r = rws(i - 1)
        k = AptKey(pv, r)
        sold(i) = VD(pv, r, IIf(fond = "Fond reparatii", 22, 21))
        For ii = 2 To ni
            If VS(iv, ii, 2) = CStr(aid) And VS(iv, ii, 3) = k Then
                If Norm(VS(iv, ii, 6)) = Norm(fond) And VDt(iv, ii, 4, dd) Then
                    If dd < dLim Then sold(i) = sold(i) + VD(iv, ii, 5)
                End If
            End If
        Next ii
        For ii = 2 To nd
            If VS(dv, ii, 2) = CStr(aid) And VS(dv, ii, 19) = "" And VS(dv, ii, 3) = "Plata" And VS(dv, ii, 15) = fond And VS(dv, ii, 24) = k Then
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

' factura care se aplica doar unui bloc / unei scari: celelalte apartamente au pondere 0
Public Function InScope(ByVal sc As String, ByRef pv As Variant, ByVal r As Long) As Boolean
    Dim p As Long, bl As String, scr As String
    sc = Trim$(sc)
    If sc = "" Or Norm(sc) = "toata asociatia" Then
        InScope = True
        Exit Function
    End If
    If Left$(sc, 12) = "Apartamente:" Then
        InScope = (InStr(1, "," & Replace(Mid$(sc, 13), " ", "") & ",", "," & Replace(VS(pv, r, 3) & "/" & VS(pv, r, 4) & "/" & VS(pv, r, 5), " ", "") & ",", vbTextCompare) > 0)
        Exit Function
    End If
    If Left$(sc, 5) <> "Bloc " Then
        InScope = True
        Exit Function
    End If
    p = InStr(sc, " / Scara ")
    If p > 0 Then
        bl = Trim$(Mid$(sc, 6, p - 6))
        scr = Trim$(Mid$(sc, p + 9))
        InScope = (VS(pv, r, 3) = bl And VS(pv, r, 4) = scr)
    Else
        bl = Trim$(Mid$(sc, 6))
        InScope = (VS(pv, r, 3) = bl)
    End If
End Function

' lista pentru "Se aplica la": toata asociatia, fiecare bloc, fiecare bloc / scara
Public Sub ScopeFill(ByVal cn As String, ByVal aid As Long)
    Dim ws As Worksheet, v As Variant, n As Long, r As Long
    Ctl(cn).Clear
    Ctl(cn).AddItem "Toata asociatia"
    Set ws = DbWb.Worksheets(SH_S)
    n = LoadBlk(ws, v, 3)
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then AddUniq cn, "Bloc " & VS(v, r, 2)
    Next r
    For r = 2 To n
        If VS(v, r, 1) = CStr(aid) Then AddUniq cn, "Bloc " & VS(v, r, 2) & " / Scara " & VS(v, r, 3)
    Next r
    Ctl(cn).AddItem SC_APS
    Ctl(cn).ListIndex = 0
End Sub

Public Function WOf(ByVal i As Long, ByRef pv As Variant, ByVal r As Long, ByVal md As String, Optional ByVal sc As String = "") As Double
    If Left$(sc, 7) = "Garaje:" Then
        WOf = GarW(sc, AptKey(pv, r))
        Exit Function
    End If
    If Not InScope(sc, pv, r) Then Exit Function
    Select Case Norm(md)
        Case "consum apa rece"
            WOf = cwAR(i)
        Case "consum apa calda"
            WOf = cwAC(i)
        Case "consum agent termic"
            WOf = cwAG(i)
        Case Norm(MD_RES)
            WOf = cwRs(i)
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
        Case "centrala proprie"
            HTip = 4
        Case "contract furnizor"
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
    Dim xg As Double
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
    ' contoarele generale cu consum completat in foaie (celelalte raman cum au fost salvate din formular)
    Dim gks As String
    gks = "|"
    For r = 12 To hr - 1
        If CStr(gv(r, 10)) = "G" Then
            If NumOf(gv(r, 5), xg) Then gks = gks & CStr(gv(r, 11)) & "|"
        End If
    Next r
    For r = 2 To nc
        If VDt(cv, r, 2, dd) And VS(cv, r, 1) = CStr(aid) And Year(dd) = Year(d) And Month(dd) = Month(d) _
           And Not (VS(cv, r, 3) = "-2" And InStr(gks, "|" & VS(cv, r, 6) & "|") = 0) And VS(cv, r, 3) <> "-5" Then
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
    If NumOf(gv(3, 5), xg) Then out(no, 4) = xg Else out(no, 4) = 0
    If NumOf(gv(4, 5), xg) Then out(no, 5) = xg Else out(no, 5) = 0
    If NumOf(gv(10, 5), xg) Then out(no, 6) = xg Else out(no, 6) = 0
    no = no + 1
    out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -3
    out(no, 4) = CStr(gv(5, 5))
    out(no, 5) = CStr(gv(6, 5))
    out(no, 6) = IIf(Norm(CStr(gv(7, 5))) = "da", "1", "0") & "|" & IIf(Norm(CStr(gv(8, 5))) = "da", "1", "0") & "|" & IIf(Norm(CStr(gv(9, 5))) = "da", "1", "0")
    For r = 12 To hr - 1
        If CStr(gv(r, 10)) = "G" Then
            If NumOf(gv(r, 5), xg) Then
                no = no + 1
                out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -2
                out(no, 4) = xg
                If NumOf(gv(r, 3), xg) Then out(no, 5) = xg
                If NumOf(gv(r, 2), xg) Then out(no, 7) = xg
                out(no, 6) = gv(r, 11)
            End If
        End If
    Next r
    Dim mb As Long, xv As Double, xo As Double
    mb = n + 1
    For r = hr + 1 To n
        If Left$(CStr(gv(r, 1)), 14) = "INDEX APOMETRE" Then
            mb = r
            Exit For
        End If
    Next r
    For r = hr + 1 To mb - 1
        If CStr(gv(r, 10)) <> "" Then
            ' randul se scrie mereu, ca bifa Nelocuit (Da sau Nu) sa ramana salvata si fara citiri
            no = no + 1
            out(no, 1) = aid: out(no, 2) = d: out(no, 3) = 1
            out(no, 6) = gv(r, 10)
            If Not CtBlank(gv(r, 8)) Then out(no, 4) = gv(r, 8)
            If Not CtBlank(gv(r, 9)) Then out(no, 5) = gv(r, 9)
            If Norm(CStr(gv(r, 12))) = "da" Then out(no, 7) = "Da" Else out(no, 7) = "Nu"
        End If
    Next r
    ' indexurile pe apometre (Id ap. = -4): index nou, index vechi, cheie apometru, consum
    For r = mb + 1 To n
        If CStr(gv(r, 10)) = "A" And CStr(gv(r, 11)) <> "" Then
            If NumOf(gv(r, 9), xg) Then
                no = no + 1
                out(no, 1) = aid: out(no, 2) = d: out(no, 3) = -4
                out(no, 4) = xg
                If NumOf(gv(r, 8), xo) Then
                    out(no, 5) = xo
                    out(no, 7) = Round(xg - xo, 3)
                End If
                out(no, 6) = CStr(gv(r, 11))
            End If
        End If
    Next r
    If nc >= 2 Then wc.Range(wc.Cells(2, 1), wc.Cells(nc, 7)).ClearContents
    If no > 0 Then wc.Range("A2").Resize(no, 7).Value = out
    wc.Range(wc.Cells(2, 2), wc.Cells(no + 1, 2)).NumberFormat = "[$-418]mmmm yyyy"
End Sub

Private Function CtBlank(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then
        CtBlank = True
    ElseIf IsError(v) Then
        CtBlank = True
    Else
        CtBlank = (Trim$(CStr(v)) = "")
    End If
End Function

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
        Case "nr. camere", "numar de camere"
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

' ponderea fiecarui apartament la facturile de penalizari ale furnizorilor: restanta scadenta (depasita)
' la sfarsitul lunii cheltuielilor; apartamentele fara restanta nu primesc nimic
Public Sub CwRest(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long)
    Dim rest() As Double, pen() As Double, tc() As Double, tp() As Double, i As Long
    ReDim cwRs(1 To m)
    On Error GoTo eh
    CalcRest aid, DateSerial(2100, 1, 1), DateSerial(Year(d), Month(d) + 1, 0), pv, rws, m, rest, pen, tc, tp, True
    For i = 1 To m
        If gRestOvd(i) > 0.005 Then cwRs(i) = gRestOvd(i)
    Next i
eh:
End Sub

Public Sub CtPrepare(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long)
    Dim wc As Worksheet, cv As Variant, nc As Long, r As Long, i As Long, k As Long, g As Long, dd As Date, bestD As Date, hasP As Boolean
    Dim idx As Collection, rdR() As Double, rdC() As Double, sumR As Double, sw As Double, w As Double, wa() As Double
    Dim df As Double, id As Long, ng As Long, kk As String, bestS As Date, hasS As Boolean
    Dim gTip() As Long, gZone() As String, gKey() As String, gLbl() As String, gVal() As Double
    Dim claimR() As Boolean, claimC() As Boolean, nelA() As Boolean, nelD() As Date
    Dim mdR As String, mdC As String, fC As Boolean, fP As Boolean, fN As Boolean, md As String, c As Double
    CtImport aid, d
    CwRest aid, d, m, pv, rws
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
    cPCp = 0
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
                    cPCp = VD(cv, r, 6)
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
    Dim x As Double, tot As Double, sumB As Double, bigI As Long, bigS As Double, sp As Double
    For i = 1 To m
        Select Case cTip(i)
            Case 1
                sb = sb + cSU(i)
            Case 2
                sd = sd + cSU(i)
            Case 3
                sc = sc + cSU(i)
            Case 4
                sp = sp + cSU(i)
        End Select
    Next i
    If sb <= 0 Then
        warn = warn & vbLf & cat & " (" & Format$(amt, "0.00") & " lei) - nu exista apartamente 'Bransat' cu suprafata/SET completata"
        cHeatGap = cHeatGap + amt
        Exit Function
    End If
    If sd + sc > 0 Then d10 = Round(amt * cPCol / 100, 2)
    ' cei cu centrala proprie platesc cPCp % din costul /mp al celor bransati (sb + sp*cPCp/100 suporta suma)
    f9 = (amt - d10) / (sb + sp * cPCp / 100)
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
            Case 4
                If cPCp > 0 Then
                    x = Round(cSU(i) * f9 * cPCp / 100, 2)
                    sumB = sumB + x
                End If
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
    Dim xg As Double
    Dim aid As Long, d As Date, pv As Variant, rws() As Long, m As Long, i As Long, r As Long
    Dim wc As Worksheet, cv As Variant, nc As Long, nm As String, ws As Worksheet, prev As Object
    Dim arr() As Variant, dd As Date, k As Long, id As Long, idx As Collection, bestD As Date, hasP As Boolean
    Dim pD As Variant, pC As Variant, pP As Variant, ng As Long, g As Long, hr As Long, r1 As Long, r2 As Long, kk As String, fm As String
    Dim gTip() As Long, gZone() As String, gKey() As String, gLbl() As String, gv() As Variant
    Dim nelD() As Date, nelV() As String, mdR As String, mdC As String, fl As String, bestS As Date, hasS As Boolean, q As Long
    Dim gPrev() As Double, gPrevOk() As Boolean, gPd() As Date, gIdx() As Variant, gPa() As Variant, ini As Double, mStart As Date
    CtLunaSync
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Not ParseMon(Ctl("cboFaLuna").Text, d) Then
        FaMsg "Alege luna cheltuielilor (de exemplu Noiembrie 2026).", False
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
                    pP = cv(r, 6)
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
                        If NumOf(cv(r, 5), xg) Then
                            For g = 1 To ng
                                If gKey(g) = kk Then
                                    If Not gPrevOk(g) Or dd >= gPd(g) Then
                                        gPrev(g) = xg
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
    ws.Cells(2, 2).Value = LunaTxt(d)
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
    ws.Cells(10, 1).Value = "% din costul /mp al celor bransati platit de cei cu centrala proprie"
    If hasP And Not IsEmpty(pP) Then ws.Cells(10, 5).Value = pP Else ws.Cells(10, 5).Value = 0
    ws.Cells(10, 5).Interior.Color = RGB(255, 242, 204)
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
        .Add 3, 1, 1, TextC("Do_btnFaCt_Click_001")
    End With
    With ws.Range("E7:E9").Validation
        .Delete
        .Add 3, 1, 1, "Da,Nu"
    End With
    ws.Cells(11, 1).Value = TextC("Do_btnFaCt_Click_002")
    ws.Cells(11, 1).Font.Bold = True
    If ng = 0 Then
        ws.Cells(12, 1).Value = TextC("Do_btnFaCt_Click_003")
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
    CtMeterBlock aid, d, ws, m, pv, rws, idx, r1, r2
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
    ws.Columns(13).Hidden = True
    DbWb.Activate: ws.Activate
    ws.Cells(r1, 8).Select
    FastOff
    FaMsg "Completeaza indexurile in foaia " & nm & " (celulele galbene), apoi apasa 'Intocmeste Lista de Plata'.", True
    If avSub = 4 And Not ciNoOpen Then
        FaMsg "Scrie citirile in formularul de mai jos (apartament cu apartament). Se salveaza in foaia " & nm & ".", True
        CiOpen
    End If
    Exit Sub
eh:
    FastReset
    FaMsg "Eroare la pregatirea citirilor: " & Err.Description, False
End Sub


' ------------------------------------------------------------
'  Inchidere
' ------------------------------------------------------------

' ============================================================
'  Faza 5: setari, jurnal intretinere, incasari, restante, penalizari
' ============================================================

' scadenta listei lunii d: data afisarii listei (salvata la repartizare) + zilele pana la scadenta;
' fara data salvata (luni preluate): 1 al lunii urmatoare + zilele pana la scadenta
Public Function ListDue(ByVal aid As Long, ByVal d As Date, ByVal zs As Long) As Date
    Dim e As Date
    If ListIssueKnown(aid, d, e) Then
        ListDue = e + zs
    Else
        ListDue = DateSerial(Year(d), Month(d) + 1, 1) + zs
    End If
End Function

' data afisarii listei lunii d (salvata la repartizare); False pentru lunile fara data (preluate)
Public Function ListIssueKnown(ByVal aid As Long, ByVal d As Date, ByRef e As Date) As Boolean
    Static cAid As Long, cT As Single, cS As Collection
    If cS Is Nothing Or cAid <> aid Or Abs(Timer - cT) > 2 Then
        Set cS = SetAll(aid)
        cAid = aid
        cT = Timer
    End If
    ListIssueKnown = ParseDt(SetFrom(cS, "lista_" & Format$(d, "yyyymm"), ""), e)
End Function

' data de la care lista lunii d exista (data afisarii; fara data salvata: 1 al lunii)
Public Function ListIssue(ByVal aid As Long, ByVal d As Date) As Date
    Dim e As Date
    If ListIssueKnown(aid, d, e) Then ListIssue = e Else ListIssue = DateSerial(Year(d), Month(d), 1)
End Function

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
        w.Cells(r, 3).Value = LunaTxt(d)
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
    SetPut aid, "lista_" & Format$(d, "yyyymm"), Format$(IIf(gListDt = 0, Date, gListDt), "dd.mm.yyyy")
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
        ws.Range(ws.Cells(2, 2), ws.Cells(k + 1, 2)).NumberFormat = "[$-418]mmmm yyyy"
        ws.Range(ws.Cells(2, 4), ws.Cells(k + 1, 5)).NumberFormat = "0.00"
        ws.Cells(2, 1).Resize(k, 5).Value = o
    End If
End Sub

Public Sub CalcRest(ByVal aid As Long, ByVal dLim As Date, ByVal asOf As Date, ByRef pv As Variant, ByRef rws() As Long, _
                     ByVal m As Long, ByRef rest() As Double, ByRef pen() As Double, ByRef tChg() As Double, ByRef tPay() As Double, _
                     Optional ByVal byIssue As Boolean = False)
    Dim rate As Double, grace As Long, zs As Long, ds As Date, hasDs As Boolean, ar As Long
    Dim lv As Variant, nl As Long, iv As Variant, ni As Long, dl As Object, dp As Object, dq As Object
    Dim i As Long, r As Long, q As Long, j As Long, t As Long, k As String, dd As Date, parts() As String
    Dim cD() As Date, cA() As Double, cP() As Double, cN() As Double, nC As Long, cF() As Double, fct As Double, frIn As Boolean
    Dim pD() As Date, pA() As Double, nP As Long, rmn As Double, take As Double, late As Long, ptr As Long
    Dim credit As Double, payTot As Double, sumU As Double, sumPen As Double, sumC As Double, u As Double, capP As Double, stopD As Long
    Dim cdLbl As String, sumO As Double
    ReDim rest(1 To m)
    ReDim pen(1 To m)
    ReDim gRestOvd(1 To m)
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
                ' byIssue: lista intra de la data afisarii ei (situatia soldurilor la o data); altfel dupa luna
                If IIf(byIssue, ListIssue(aid, dd), dd) < dLim Then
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
            If dLim >= ds Then
                cA(nC) = CurDebt(aid, pv, r, ds, cD(nC), cdLbl)
                If cA(nC) > 0 Then nC = nC + 1
            End If
        End If
        If dl.Exists(k) Then
            parts = Split(CStr(dl(k)), ",")
            For q = 0 To UBound(parts)
                j = CLng(parts(q))
                If VDt(lv, j, 2, dd) And nC < 300 Then
                    dd = ListDue(aid, dd, zs)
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
            ' restituire avans: incasare negativa, scade avansul
            If rmn < -0.005 Then credit = credit + rmn
        Next q
        sumU = 0
        sumO = 0
        sumPen = 0
        sumC = 0
        For q = 0 To nC - 1
            u = cA(q) - cP(q)
            If u < 0.005 Then u = 0
            If cD(q) < asOf Then sumO = sumO + u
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
        gRestOvd(i) = Round(sumO, 2)
        If gRestOvd(i) > rest(i) Then gRestOvd(i) = IIf(rest(i) > 0, rest(i), 0)
        pen(i) = Round(sumPen, 2)
        tChg(i) = Round(sumC, 2)
        tPay(i) = Round(payTot, 2)
    Next i
End Sub

' ------------------------------------------------------------
'  Foaia de citire lunara: blocul INDEX APOMETRE (index vechi -> index nou -> consum)
'  Consumul apartamentului (apa rece / calda) devine suma consumurilor apometrelor lui.
' ------------------------------------------------------------
Public Sub CtMeterBlock(ByVal aid As Long, ByVal d As Date, ByVal ws As Worksheet, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long, _
                        ByVal idx As Collection, ByVal r1 As Long, ByVal r2 As Long)
    Dim wo As Worksheet, ov As Variant, no As Long, r As Long, i As Long, k As Long, cv As Variant, nc As Long
    Dim b0 As Long, rr As Long, nm As Long, ord() As Long, ordR() As Long, j As Long, t As Long, tp As String
    Dim vV As Double, hV As Boolean, vN As Double, hN As Boolean, a1 As Long, a2 As Long
    Dim hasR() As Boolean, hasC() As Boolean, idxM() As Boolean, f As String, kk As String
    AoEnsureIds
    Set wo = DbWb.Worksheets(SH_O)
    no = LastRow(wo)
    If no < 2 Then Exit Sub
    ov = wo.Range(wo.Cells(1, 1), wo.Cells(no, 10)).Value
    ' apometrele asociatiei, in ordinea apartamentelor din lista
    ReDim ord(1 To no)
    ReDim ordR(1 To no)
    For r = 2 To no
        If CStr(ov(r, 1)) = CStr(aid) Then
            k = 0
            On Error Resume Next
            k = idx("k" & Norm(CStr(ov(r, 2)) & "|" & CStr(ov(r, 3)) & "|" & CStr(ov(r, 4))))
            On Error GoTo 0
            If k > 0 Then
                nm = nm + 1
                ord(nm) = k
                ordR(nm) = r
            End If
        End If
    Next r
    If nm = 0 Then Exit Sub
    For i = 2 To nm
        t = ordR(i): k = ord(i): j = i - 1
        Do While j >= 1
            If ord(j) <= k Then Exit Do
            ord(j + 1) = ord(j): ordR(j + 1) = ordR(j)
            j = j - 1
        Loop
        ord(j + 1) = k: ordR(j + 1) = t
    Next i
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    b0 = r2 + 3
    ws.Cells(b0, 1).Value = "INDEX APOMETRE - scrie indexul nou in coloana galbena; consumul apartamentului se calculeaza singur"
    ws.Cells(b0, 1).Font.Bold = True
    ws.Range(ws.Cells(b0 + 1, 1), ws.Cells(b0 + 1, 12)).Value = Array("Nr.", "Bloc", "Scara", "Ap.", "Proprietar", "Apometru", "Tip", "Index vechi", "Index nou", "", "", "Consum (mc)")
    ws.Range(ws.Cells(b0 + 1, 1), ws.Cells(b0 + 1, 12)).Font.Bold = True
    ws.Range(ws.Cells(b0 + 1, 1), ws.Cells(b0 + 1, 12)).Interior.Color = RGB(31, 78, 121)
    ws.Range(ws.Cells(b0 + 1, 1), ws.Cells(b0 + 1, 12)).Font.Color = RGB(255, 255, 255)
    a1 = b0 + 2
    a2 = b0 + 1 + nm
    ws.Range(ws.Cells(a1, 2), ws.Cells(a2, 4)).NumberFormat = "@"
    ReDim hasR(1 To m)
    ReDim hasC(1 To m)
    ReDim idxM(1 To m)
    For i = 1 To nm
        rr = b0 + 1 + i
        r = ordR(i)
        k = ord(i)
        If Norm(CStr(ov(r, 6))) = "apa calda" Then
            tp = "Apa calda"
            hasC(k) = True
        Else
            tp = "Apa rece"
            hasR(k) = True
        End If
        kk = "M" & CStr(ov(r, 10))
        AoIdx cv, nc, aid, kk, d, CStr(ov(r, 9)), vV, hV, vN, hN
        ws.Cells(rr, 1).Value = i
        ws.Cells(rr, 2).Value = CStr(ov(r, 2))
        ws.Cells(rr, 3).Value = CStr(ov(r, 3))
        ws.Cells(rr, 4).Value = CStr(ov(r, 4))
        ws.Cells(rr, 5).Value = Trim$(VS(pv, rws(k - 1), 6) & " " & VS(pv, rws(k - 1), 7))
        ws.Cells(rr, 6).Value = Trim$(CStr(ov(r, 5)) & IIf(CStr(ov(r, 7)) <> "", " (" & CStr(ov(r, 7)) & ")", ""))
        ws.Cells(rr, 7).Value = tp
        If hV Then ws.Cells(rr, 8).Value = vV
        If hN Then
            ws.Cells(rr, 9).Value = vN
            idxM(k) = True
        End If
        ws.Cells(rr, 10).Value = "A"
        ws.Cells(rr, 11).Value = kk
        ws.Cells(rr, 12).Formula = "=IF(OR(I" & rr & "="""",H" & rr & "=""""),"""",I" & rr & "-H" & rr & ")"
        ws.Cells(rr, 13).Value = AptKey(pv, rws(k - 1))
    Next i
    ws.Range(ws.Cells(a1, 8), ws.Cells(a2, 8)).Interior.Color = RGB(242, 242, 242)
    ws.Range(ws.Cells(a1, 9), ws.Cells(a2, 9)).Interior.Color = RGB(255, 242, 204)
    ws.Range(ws.Cells(a1, 8), ws.Cells(a2, 9)).NumberFormat = "0.000"
    ws.Range(ws.Cells(a1, 12), ws.Cells(a2, 12)).NumberFormat = "0.000"
    ws.Range(ws.Cells(b0 + 1, 1), ws.Cells(a2, 12)).Borders.LineStyle = 1
    ' consumul apartamentelor cu apometre = suma consumurilor apometrelor (gol pana se scriu toate indexurile)
    For i = 1 To m
        rr = r1 + i - 1
        If hasR(i) And (idxM(i) Or CtBlank(ws.Cells(rr, 8).Value)) Then
            ws.Cells(rr, 8).Formula = CtSumF("Apa rece", rr, a1, a2)
            ws.Cells(rr, 8).Interior.Color = RGB(226, 239, 218)
        End If
        If hasC(i) And (idxM(i) Or CtBlank(ws.Cells(rr, 9).Value)) Then
            ws.Cells(rr, 9).Formula = CtSumF("Apa calda", rr, a1, a2)
            ws.Cells(rr, 9).Interior.Color = RGB(226, 239, 218)
        End If
    Next i
End Sub

Public Function CtSumF(ByVal tp As String, ByVal rr As Long, ByVal a1 As Long, ByVal a2 As Long) As String
    Dim rM As String, rG As String, rI As String, rL As String
    rM = "$M$" & a1 & ":$M$" & a2
    rG = "$G$" & a1 & ":$G$" & a2
    rI = "$I$" & a1 & ":$I$" & a2
    rL = "$L$" & a1 & ":$L$" & a2
    CtSumF = "=IF(COUNTIFS(" & rM & ",$J" & rr & "," & rG & ",""" & tp & """," & rI & ","""")>0,"""",SUMIFS(" & rL & "," & rM & ",$J" & rr & "," & rG & ",""" & tp & """))"
End Function
