Attribute VB_Name = "modImport"
Option Explicit
Option Private Module

' ============================================================
'  Import date proprietari din Excel / CSV (tabul Proprietari, butonul "Import date")
'  Campuri: apartament, nume si prenume, suprafata utila, SET, camere, persoane,
'  restanta (datorie, penalitati), fond rulment, fond reparatii, bloc, scara,
'  datorie luna curenta (total cheltuieli luna), fond rulment restant, fond reparatii restant
'  Numele: primul cuvant = Nume, restul = Prenume
'  + 3 coloane in plus care se pot pune in orice alt camp (sau in Observatii)
' ============================================================

Private impFile As String
Private impV As Variant
Private impNR As Long
Private impNC As Long
Private impHr As Long
Private impAid As Long
Private impLock As Boolean
Private impMap(1 To 16) As Long
Private impCs(1 To 3) As Long
Private impCt(1 To 3) As Long
Private impPN As Long
Private impSt() As Long
Private impRw() As Long
Private impEx() As Long
Private impBl() As String
Private impSc() As String
Private impAp() As String
Private impNm() As String
Private impMs() As String
Private impVal() As Variant
Private impCu() As String
Private impHt() As String
Private impNNew As Long
Private impNUpd As Long
Private impNSkip As Long
Private impNErr As Long

' ------------------------------------------------------------
'  Texte si mici ajutatoare
' ------------------------------------------------------------

Private Function ImpFldShort(ByVal k As Long) As String
    Select Case k
        Case 3: ImpFldShort = "suprafata utila"
        Case 4: ImpFldShort = "SET"
        Case 5: ImpFldShort = "camere"
        Case 6: ImpFldShort = "persoane"
        Case 7: ImpFldShort = "restanta"
        Case 8: ImpFldShort = "penalitati"
        Case 9: ImpFldShort = "fond rulment"
        Case 10: ImpFldShort = "fond reparatii"
        Case 13: ImpFldShort = "tip incalzire"
        Case 14: ImpFldShort = "datorie luna curenta"
        Case 15: ImpFldShort = "fond rulment restant"
        Case 16: ImpFldShort = "fond reparatii restant"
        Case Else: ImpFldShort = "camp " & CStr(k)
    End Select
End Function

Private Function ImpColLetter(ByVal c As Long) As String
    ImpColLetter = FiCol(c)
End Function

Private Sub ImpMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblImpMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblImpMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblImpMsg").Caption = t
End Sub

' text curat dintr-o celula citita (numerele intregi fara zecimale, spatii multiple reduse)
Private Function ImpTxt(ByVal r As Long, ByVal c As Long) As String
    ImpTxt = FiTxt(impV, impNR, impNC, r, c)
End Function

' 0 = gol, 1 = numar, 2 = nu e numar
Private Function ImpNum(ByVal r As Long, ByVal c As Long, ByRef x As Double) As Long
    ImpNum = FiNum(impV, impNR, impNC, r, c, x)
End Function

' titlu normalizat: litere mici, fara diacritice, fara puncte
Private Function ImpTn(ByVal s As String) As String
    s = Norm(s)
    s = Replace(s, ".", "")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    ImpTn = Trim$(s)
End Function

Private Function ImpIsAp(ByVal t As String) As Boolean
    Dim tn As String
    tn = ImpTn(t)
    If tn = "ap" Or tn = "nr ap" Or tn = "apartament" Or tn = "nr apartament" Or tn = "ap nr" Or _
       tn = "numar apartament" Or tn = "nr crt ap" Or tn = "numar ap" Then
        ImpIsAp = True
    ElseIf InStr(tn, "apartament") > 0 Then
        ImpIsAp = True
    End If
End Function

' "POPESCU ION MARIA" -> nume "POPESCU", prenume "ION MARIA" (primul cuvant este numele)
Private Sub ImpSplitName(ByVal full As String, ByRef nm As String, ByRef pr As String)
    Dim p As Long
    full = Trim$(full)
    p = InStr(full, " ")
    If p > 0 Then
        nm = Left$(full, p - 1)
        pr = Trim$(Mid$(full, p + 1))
    Else
        nm = full
        pr = ""
    End If
End Sub

Private Function ImpColGet(ByVal col As Collection, ByVal key As String) As Long
    Dim x As Long
    On Error Resume Next
    x = col(key)
    If Err.Number <> 0 Then x = 0
    On Error GoTo 0
    ImpColGet = x
End Function

' ------------------------------------------------------------
'  Deschidere si inchidere ecran
' ------------------------------------------------------------

Private Sub ImpClearCombos()
    Dim k As Long, t As Long
    For k = 1 To 16
        Ctl("cboImpM" & CStr(k)).Clear
        Ctl("cboImpM" & CStr(k)).AddItem "(nu importa)"
        Ctl("cboImpM" & CStr(k)).ListIndex = 0
    Next k
    For t = 1 To 3
        Ctl("cboImpC" & CStr(t)).Clear
        Ctl("cboImpC" & CStr(t)).AddItem "(nu importa)"
        Ctl("cboImpC" & CStr(t)).ListIndex = 0
    Next t
End Sub

Private Sub ImpFillSuggest(ByVal aid As Long)
    Dim ws As Worksheet, r As Long, n As Long, v As String, k As Long, dup As Boolean
    Ctl("cboImpBl").Clear
    Ctl("cboImpSc").Clear
    Ctl("cboImpBl").Text = ""
    Ctl("cboImpSc").Text = ""
    Set ws = DbWb.Worksheets(SH_B)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            v = CellS(ws, r, 2)
            If v <> "" Then Ctl("cboImpBl").AddItem v
        End If
    Next r
    Set ws = DbWb.Worksheets(SH_S)
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            v = CellS(ws, r, 3)
            If v <> "" Then
                dup = False
                For k = 0 To Ctl("cboImpSc").ListCount - 1
                    If Ctl("cboImpSc").List(k) = v Then dup = True
                Next k
                If Not dup Then Ctl("cboImpSc").AddItem v
            End If
        End If
    Next r
    If Ctl("cboImpBl").ListCount = 1 Then Ctl("cboImpBl").Text = Ctl("cboImpBl").List(0)
    If Ctl("cboImpSc").ListCount = 1 Then Ctl("cboImpSc").Text = Ctl("cboImpSc").List(0)
End Sub

Public Sub Do_btnImp_Click()
    Dim aid As Long
    aid = SelAsId()
    If aid = 0 Then
        Msg "Selecteaza mai intai o asociatie."
        Exit Sub
    End If
    impAid = aid
    impFile = ""
    impNR = 0
    impNC = 0
    impHr = 0
    impPN = 0
    impLock = OpLocked(aid)
    Ctl("lblImpFile").Caption = "(niciun fisier ales)"
    busy = True
    Ctl("cboImpSh").Clear
    SetT "txtImpHr", ""
    ImpClearCombos
    ImpFillSuggest aid
    busy = False
    Ctl("lblImpMsg").Caption = ""
    If impLock Then
        ImpMsg "Deschiderea este validata: restantele si fondurile nu se pot importa (soldurile de inceput sunt blocate).", False
    End If
    Ctl("fraImpB").Visible = False
    Ctl("fraImpA").Visible = True
    PageVis ncPr, False
    Ctl("frImp").Visible = True
    Ctl("frImp").ZOrder 0
End Sub

Public Sub Do_btnImpClose_Click()
    prSub = 1
    PrPaint
    Ctl("frImp").Visible = False
    PageVis ncPr, True
    Ctl("txtAsF").Visible = False
    SoldVis
    ShowApInfo
    UpdateTot
End Sub

' ------------------------------------------------------------
'  Alegerea fisierului si a foii
' ------------------------------------------------------------

Private Function ImpSheetHasHdr(ByVal ws As Worksheet) As Boolean
    Dim a As Variant, nr As Long, nc As Long, r As Long, c As Long, hasAp As Boolean, hasNm As Boolean, t As String
    nr = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    nc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If nr > 25 Then nr = 25
    If nc > 40 Then nc = 40
    If nr < 2 Then nr = 2
    If nc < 2 Then nc = 2
    a = ws.Range(ws.Cells(1, 1), ws.Cells(nr, nc)).Value
    For r = 1 To nr
        hasAp = False
        hasNm = False
        For c = 1 To nc
            If Not IsError(a(r, c)) Then
                If Not IsEmpty(a(r, c)) Then
                    t = Trim$(CStr(a(r, c)))
                    If t <> "" Then
                        If ImpIsAp(t) Then hasAp = True
                        If InStr(ImpTn(t), "nume") > 0 Then hasNm = True
                    End If
                End If
            End If
        Next c
        If hasAp And hasNm Then
            ImpSheetHasHdr = True
            Exit Function
        End If
    Next r
End Function

Public Sub Do_btnImpFile_Click()
    Dim f As Variant, wb As Workbook, ws As Worksheet, best As Long, i As Long
    Dim ev As Boolean, sec As Long, bad As String
    f = OpenFileRo("Fisiere Excel si CSV (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", "Alege fisierul cu proprietari")
    If VarType(f) = vbBoolean Then Exit Sub
    ev = Application.EnableEvents
    sec = Application.AutomationSecurity
    Application.EnableEvents = False
    Application.AutomationSecurity = 3
    Application.ScreenUpdating = False
    On Error GoTo eh
    Set wb = Workbooks.Open(CStr(f), 0, True)
    busy = True
    Ctl("cboImpSh").Clear
    best = -1
    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then
            Ctl("cboImpSh").AddItem ws.Name
            If best < 0 Then
                If ImpSheetHasHdr(ws) Then best = Ctl("cboImpSh").ListCount - 1
            End If
        End If
    Next ws
    wb.Close False
    Set wb = Nothing
    GoTo fin
eh:
    bad = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    On Error GoTo 0
fin:
    On Error Resume Next
    Application.EnableEvents = ev
    Application.AutomationSecurity = sec
    Application.ScreenUpdating = True
    DbWb.Activate
    On Error GoTo 0
    busy = False
    If bad <> "" Then
        ImpMsg "Nu am putut deschide fisierul: " & bad, False
        Exit Sub
    End If
    If Ctl("cboImpSh").ListCount = 0 Then
        ImpMsg "Fisierul nu are nicio foaie vizibila.", False
        Exit Sub
    End If
    impFile = CStr(f)
    Ctl("lblImpFile").Caption = impFile
    If best < 0 Then best = 0
    busy = True
    Ctl("cboImpSh").ListIndex = best
    busy = False
    SetT "txtImpHr", ""
    ImpLoad False
End Sub

Public Sub Do_cboImpSh_Change()
    If busy Then Exit Sub
    SetT "txtImpHr", ""
    ImpLoad False
End Sub

Public Sub Do_btnImpRd_Click()
    ImpLoad True
End Sub

' citeste foaia aleasa in memorie, gaseste randul cu titluri si potriveste coloanele
Private Sub ImpLoad(ByVal keepHdr As Boolean)
    Dim bad As String, shn As String, h As Long
    shn = Ctl("cboImpSh").Text
    If impFile = "" Or shn = "" Then Exit Sub
    bad = FiRead(impFile, shn, impV, impNR, impNC)
    If bad <> "" Then
        ImpMsg "Nu am putut citi foaia: " & bad, False
        Exit Sub
    End If
    h = 0
    If keepHdr Then
        If IsNum(Gt("txtImpHr")) Then h = CLng(ToD(Gt("txtImpHr")))
        If h < 1 Or h >= impNR Then h = 0
    End If
    If h = 0 Then h = ImpDetectHdr()
    If h < 1 Then h = 1
    impHr = h
    SetT "txtImpHr", CStr(h)
    ImpGuessBlSc
    ImpFillMap
    ImpMsg "Foaia are " & CStr(impNR - impHr) & " randuri sub titluri. Verifica potrivirea coloanelor, apoi apasa Previzualizeaza.", True
End Sub

Private Function ImpDetectHdr() As Long
    Dim r As Long, c As Long, n As Long, lim As Long, best As Long, t As String, hasAp As Boolean, hasNm As Boolean
    lim = impNR
    If lim > 25 Then lim = 25
    For r = 1 To lim
        n = 0
        hasAp = False
        hasNm = False
        For c = 1 To impNC
            t = ImpTxt(r, c)
            If t <> "" Then
                If Not IsNumeric(t) Then n = n + 1
                If ImpIsAp(t) Then hasAp = True
                If InStr(ImpTn(t), "nume") > 0 Then hasNm = True
            End If
        Next c
        If hasAp And hasNm And n >= 3 Then
            ImpDetectHdr = r
            Exit Function
        End If
        If best = 0 And n >= 4 Then best = r
    Next r
    ImpDetectHdr = best
End Function

Private Function ImpWordAfter(ByVal s As String, ByVal p As Long) As String
    Dim i As Long, ch As String, w As String
    i = p
    Do While i <= Len(s)
        If Mid$(s, i, 1) <> " " Then Exit Do
        i = i + 1
    Loop
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = " " Or ch = "-" Or ch = "," Or ch = ";" Or ch = ChrW(8211) Or ch = ChrW(8212) Then Exit Do
        w = w & ch
        i = i + 1
    Loop
    ImpWordAfter = w
End Function

' bloc si scara scrise in titlul foii (de ex. "Bloc 7A - Scara A")
Private Sub ImpGuessBlSc()
    Dim r As Long, c As Long, s As String, n As String, p As Long, lim As Long, w As String
    lim = impNR
    If lim > 5 Then lim = 5
    For r = 1 To lim
        For c = 1 To impNC
            s = ImpTxt(r, c)
            If s <> "" Then
                n = Norm(s)
                p = InStr(n, "bloc ")
                If p > 0 Then
                    w = ImpWordAfter(s, p + 5)
                    If w <> "" Then Ctl("cboImpBl").Text = w
                End If
                p = InStr(n, "scara ")
                If p > 0 Then
                    w = ImpWordAfter(s, p + 6)
                    If w <> "" Then Ctl("cboImpSc").Text = w
                End If
            End If
        Next c
    Next r
End Sub

' ------------------------------------------------------------
'  Potrivirea coloanelor
' ------------------------------------------------------------

Private Function ImpMatch(ByVal k As Long, ByVal t As String, ByVal pass As Long) As Boolean
    Dim ex As Boolean
    ex = (InStr(t, "existent") > 0 Or InStr(t, "achitat") > 0 Or InStr(t, "sold") > 0)
    Select Case k
        Case 1
            ImpMatch = ImpIsAp(t)
        Case 2
            ImpMatch = (InStr(t, "nume") > 0 Or t = "proprietar")
        Case 3
            If (InStr(t, "suprafata") > 0 Or t = "su" Or t = "su mp" Or t = "mp") Then
                If InStr(t, "termic") = 0 And InStr(t, "energo") = 0 Then ImpMatch = True
            End If
        Case 4
            ImpMatch = (t = "set" Or Left$(t, 4) = "set " Or InStr(t, "energo") > 0 Or InStr(t, "termica") > 0)
        Case 5
            ImpMatch = (InStr(t, "camer") > 0)
        Case 6
            If InStr(t, "pers") > 0 And InStr(t, "total") = 0 Then ImpMatch = True
        Case 7
            If InStr(t, "restant") > 0 And InStr(t, "penal") = 0 And InStr(t, "fond") = 0 And InStr(t, "luna") = 0 Then ImpMatch = True
        Case 8
            If InStr(t, "penal") > 0 Then
                If pass = 1 Then
                    ImpMatch = (InStr(t, "asoc") > 0)
                Else
                    ImpMatch = True
                End If
            End If
        Case 9
            If InStr(t, "fond") > 0 And InStr(t, "rulment") > 0 And InStr(t, "restant") = 0 Then
                If pass = 1 Then
                    ImpMatch = ex
                Else
                    ImpMatch = True
                End If
            End If
        Case 10
            If InStr(t, "fond") > 0 And InStr(t, "repar") > 0 And InStr(t, "avans") = 0 And InStr(t, "restant") = 0 Then
                If pass = 1 Then
                    ImpMatch = ex
                Else
                    ImpMatch = True
                End If
            End If
        Case 11
            ImpMatch = (t = "bloc")
        Case 12
            ImpMatch = (t = "scara" Or t = "sc")
        Case 13
            ImpMatch = (InStr(t, "incalzire") > 0 Or InStr(t, "tip inc") > 0)
        Case 14
            ' total cheltuieli luna / total luna / cheltuieli luna curenta (nu restante, nu penalitati, nu fonduri)
            If InStr(t, "restant") = 0 And InStr(t, "penal") = 0 And InStr(t, "fond") = 0 Then
                If pass = 1 Then
                    ImpMatch = (InStr(t, "total") > 0 And InStr(t, "cheltuiel") > 0) Or (InStr(t, "cheltuiel") > 0 And InStr(t, "luna") > 0)
                Else
                    ImpMatch = (InStr(t, "total") > 0 And InStr(t, "luna") > 0) Or (InStr(t, "intretinere") > 0 And InStr(t, "luna") > 0) Or _
                               (InStr(t, "datori") > 0 And InStr(t, "luna") > 0)
                End If
            End If
        Case 15
            ImpMatch = (InStr(t, "fond") > 0 And InStr(t, "rulment") > 0 And InStr(t, "restant") > 0)
        Case 16
            ImpMatch = (InStr(t, "fond") > 0 And InStr(t, "repar") > 0 And InStr(t, "restant") > 0)
    End Select
End Function

Private Function ImpGuess(ByVal k As Long) As Long
    Dim pass As Long, c As Long, t As String
    For pass = 1 To 2
        For c = 1 To impNC
            t = ImpTn(ImpTxt(impHr, c))
            If t <> "" Then
                If ImpMatch(k, t, pass) Then
                    ImpGuess = c
                    Exit Function
                End If
            End If
        Next c
    Next pass
End Function

' potrivirea folosita ultima data pentru asociatie: "camp=titlu|camp=titlu"
Private Function ImpSavedCol(ByVal k As Long) As Long
    Dim s As String, p As Variant, q As Long, c As Long, tt As String
    s = SetFrom(SetAll(impAid), "imp_map", "")
    If s = "" Then Exit Function
    For Each p In Split(s, "|")
        q = InStr(CStr(p), "=")
        If q > 1 Then
            If CLng(Val(Left$(CStr(p), q - 1))) = k Then
                tt = ImpTn(Mid$(CStr(p), q + 1))
                If tt <> "" Then
                    For c = 1 To impNC
                        If ImpTn(ImpTxt(impHr, c)) = tt Then
                            ImpSavedCol = c
                            Exit Function
                        End If
                    Next c
                End If
            End If
        End If
    Next p
End Function

Private Sub ImpFillMap()
    Dim k As Long, t As Long, c As Long, ti As String, g As Long, nm As String
    For k = 1 To 16
        nm = "cboImpM" & CStr(k)
        Ctl(nm).Clear
        Ctl(nm).AddItem "(nu importa)"
        For c = 1 To impNC
            ti = ImpTxt(impHr, c)
            If ti = "" Then ti = "(fara titlu)"
            If Len(ti) > 40 Then ti = Left$(ti, 40)
            Ctl(nm).AddItem ImpColLetter(c) & ": " & ti
        Next c
        g = ImpSavedCol(k)
        If g = 0 Then g = ImpGuess(k)
        Ctl(nm).ListIndex = g
    Next k
    For t = 1 To 3
        nm = "cboImpC" & CStr(t)
        Ctl(nm).Clear
        Ctl(nm).AddItem "(nu importa)"
        For c = 1 To impNC
            ti = ImpTxt(impHr, c)
            If ti = "" Then ti = "(fara titlu)"
            If Len(ti) > 40 Then ti = Left$(ti, 40)
            Ctl(nm).AddItem ImpColLetter(c) & ": " & ti
        Next c
        Ctl(nm).ListIndex = 0
    Next t
End Sub

Private Sub ImpSaveMap()
    Dim k As Long, s As String, ix As Long, ti As String
    For k = 1 To 16
        ix = Ctl("cboImpM" & CStr(k)).ListIndex
        If ix > 0 Then
            ti = Replace(Replace(ImpTxt(impHr, ix), "|", " "), "=", " ")
            If ti <> "" Then
                If s <> "" Then s = s & "|"
                s = s & CStr(k) & "=" & ti
            End If
        End If
    Next k
    SetPut impAid, "imp_map", s
End Sub

' ------------------------------------------------------------
'  Validari pe tipuri
' ------------------------------------------------------------

Private Function ImpHeatTip(ByVal t As String) As String
    Dim n As String
    n = Norm(t)
    If InStr(n, "debran") > 0 Then
        If InStr(n, "part") > 0 Then
            ImpHeatTip = "Partial debransat"
        Else
            ImpHeatTip = "Debransat"
        End If
    ElseIf InStr(n, "bran") > 0 Then
        ImpHeatTip = "Bransat"
    ElseIf InStr(n, "central") > 0 Then
        ImpHeatTip = "Centrala proprie"
    ElseIf InStr(n, "furniz") > 0 Then
        ImpHeatTip = "Contract furnizor"
    End If
End Function

Private Function ImpPropTip(ByVal t As String) As String
    Dim n As String
    n = Norm(t)
    If InStr(n, "comer") > 0 Then
        ImpPropTip = "Spatiu comercial"
    ElseIf InStr(n, "gara") > 0 Or InStr(n, "boxa") > 0 Then
        ImpPropTip = "Garaj / boxa"
    ElseIf InStr(n, "apart") > 0 Then
        ImpPropTip = "Apartament"
    End If
End Function

Private Function ImpTargetCol(ByVal ix As Long) As Long
    Select Case ix
        Case 0: ImpTargetCol = 15
        Case 1: ImpTargetCol = 7
        Case 2: ImpTargetCol = 8
        Case 3: ImpTargetCol = 9
        Case 4: ImpTargetCol = 10
        Case 5: ImpTargetCol = 18
        Case 6: ImpTargetCol = 16
        Case 7: ImpTargetCol = 23
        Case 8: ImpTargetCol = 24
    End Select
End Function

' ------------------------------------------------------------
'  Previzualizare
' ------------------------------------------------------------

Private Function ImpShowV(ByVal v As Variant, ByVal fmt As String) As String
    If IsEmpty(v) Then
        ImpShowV = ""
    Else
        ImpShowV = Format$(CDbl(v), fmt)
    End If
End Function

Public Sub Do_btnImpPrev_Click()
    Dim k As Long, t As Long, ix As Long, bFix As String, sFix As String
    Dim ws As Worksheet, n As Long, r As Long, ex As Collection, seen As Collection, key As String
    Dim i As Long, ap As String, nm As String, bl As String, sc As String, q As Long, x As Double
    Dim er As String, wr As String, rr As Long, dupRow As Long, tx As String, tg As Long, vv As String
    Dim nmax As Long, newOn As Boolean, updOn As Boolean, pv As Variant, lockHit As Boolean
    If impNR = 0 Or impHr = 0 Then
        ImpMsg "Alege mai intai fisierul si foaia.", False
        Exit Sub
    End If
    If impHr >= impNR Then
        ImpMsg "Sub randul cu titluri nu exista date.", False
        Exit Sub
    End If
    For k = 1 To 16
        ix = Ctl("cboImpM" & CStr(k)).ListIndex
        If ix < 0 Then ix = 0
        impMap(k) = ix
    Next k
    If impMap(1) = 0 Then
        ImpMsg "Alege coloana pentru Apartament.", False
        Exit Sub
    End If
    If impMap(2) = 0 Then
        ImpMsg "Alege coloana pentru Nume si prenume.", False
        Exit Sub
    End If
    For t = 1 To 3
        impCs(t) = Ctl("cboImpC" & CStr(t)).ListIndex
        If impCs(t) < 0 Then impCs(t) = 0
        impCt(t) = -1
        If impCs(t) > 0 Then
            impCt(t) = Ctl("cboImpT" & CStr(t)).ListIndex
            If impCt(t) < 0 Then
                ImpMsg "Alege unde se pune coloana in plus " & CStr(t) & ".", False
                Exit Sub
            End If
        End If
    Next t
    bFix = Trim$(Ctl("cboImpBl").Text)
    sFix = Trim$(Ctl("cboImpSc").Text)
    newOn = CBool(Ctl("chkImpNew").Value)
    updOn = CBool(Ctl("chkImpUpd").Value)
    If Not newOn And Not updOn Then
        ImpMsg "Bifeaza cel putin una dintre optiuni: adaugare sau actualizare.", False
        Exit Sub
    End If
    ImpSaveMap

    ' apartamentele existente (cheie: bloc | scara | apartament)
    Set ex = New Collection
    Set seen = New Collection
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(impAid) Then
            key = Norm(CellS(ws, r, 3)) & "|" & Norm(CellS(ws, r, 4)) & "|" & Norm(CellS(ws, r, 5))
            If ImpColGet(ex, key) = 0 Then ex.Add r, key
        End If
    Next r

    nmax = impNR - impHr
    ReDim impSt(1 To nmax)
    ReDim impRw(1 To nmax)
    ReDim impEx(1 To nmax)
    ReDim impBl(1 To nmax)
    ReDim impSc(1 To nmax)
    ReDim impAp(1 To nmax)
    ReDim impNm(1 To nmax)
    ReDim impMs(1 To nmax)
    ReDim impVal(1 To nmax, 1 To 16)
    ReDim impCu(1 To nmax, 1 To 3)
    ReDim impHt(1 To nmax)
    impPN = 0
    impNNew = 0
    impNUpd = 0
    impNSkip = 0
    impNErr = 0

    For r = impHr + 1 To impNR
        ap = ImpTxt(r, impMap(1))
        nm = ImpTxt(r, impMap(2))
        If ap = "" And nm = "" Then GoTo nx
        If nm = "" And Not IsNumeric(ap) Then GoTo nx
        impPN = impPN + 1
        i = impPN
        er = ""
        wr = ""
        If ap = "" Then er = er & "lipseste apartamentul; "
        If nm = "" Then er = er & "lipseste numele; "
        bl = bFix
        If impMap(11) > 0 Then
            tx = ImpTxt(r, impMap(11))
            If tx <> "" Then bl = tx
        End If
        sc = sFix
        If impMap(12) > 0 Then
            tx = ImpTxt(r, impMap(12))
            If tx <> "" Then sc = tx
        End If
        impRw(i) = r
        impAp(i) = ap
        impNm(i) = nm
        impBl(i) = bl
        impSc(i) = sc
        For k = 3 To 16
            impVal(i, k) = Empty
            If impMap(k) > 0 And (k <= 10 Or k >= 14) Then
                q = ImpNum(r, impMap(k), x)
                If q = 2 Then
                    er = er & ImpFldShort(k) & " nu este numar; "
                ElseIf q = 1 Then
                    If k = 3 Then
                        If x <= 0 Then
                            wr = wr & "suprafata 0 ignorata; "
                        Else
                            impVal(i, k) = x
                        End If
                    ElseIf k = 4 Then
                        If x < 0 Then
                            er = er & "SET negativ; "
                        Else
                            impVal(i, k) = x
                        End If
                    ElseIf k = 5 Or k = 6 Then
                        If x < 0 Or Abs(x - Int(x)) > 0.0000001 Then
                            er = er & ImpFldShort(k) & " trebuie sa fie numar intreg; "
                        Else
                            impVal(i, k) = x
                        End If
                    Else
                        If impLock Then
                            lockHit = True
                        ElseIf x < 0 Then
                            wr = wr & ImpFldShort(k) & " negativa (avans) ignorata; "
                        Else
                            impVal(i, k) = x
                        End If
                    End If
                End If
            End If
        Next k
        impHt(i) = ""
        If impMap(13) > 0 Then
            tx = ImpTxt(r, impMap(13))
            If tx <> "" Then
                vv = ImpHeatTip(tx)
                If vv <> "" Then
                    impHt(i) = vv
                Else
                    wr = wr & "tip incalzire necunoscut ignorat; "
                End If
            End If
        End If
        For t = 1 To 3
            impCu(i, t) = ""
            If impCs(t) > 0 Then
                tx = ImpTxt(r, impCs(t))
                If tx <> "" Then
                    tg = ImpTargetCol(impCt(t))
                    Select Case tg
                        Case 15
                            impCu(i, t) = ImpTxt(impHr, impCs(t)) & ": " & tx
                        Case 7, 24
                            impCu(i, t) = tx
                        Case 8
                            impCu(i, t) = tx
                            If Not CnpOk(tx) Then wr = wr & "CNP pare invalid; "
                        Case 9
                            impCu(i, t) = tx
                        Case 10
                            If MailOk(tx) Then
                                impCu(i, t) = tx
                            Else
                                wr = wr & "email invalid ignorat; "
                            End If
                        Case 18
                            vv = ImpHeatTip(tx)
                            If vv <> "" Then
                                impCu(i, t) = vv
                            Else
                                wr = wr & "tip incalzire necunoscut ignorat; "
                            End If
                        Case 16
                            vv = ImpPropTip(tx)
                            If vv <> "" Then
                                impCu(i, t) = vv
                            Else
                                wr = wr & "tip proprietate necunoscut ignorat; "
                            End If
                        Case 23
                            If impLock Then
                                lockHit = True
                            ElseIf IsNum(tx) Then
                                impCu(i, t) = NumNorm(tx)
                            Else
                                wr = wr & "alte fonduri: nu e numar; "
                            End If
                    End Select
                End If
            End If
        Next t
        key = Norm(bl) & "|" & Norm(sc) & "|" & Norm(ap)
        rr = ImpColGet(ex, key)
        impEx(i) = rr
        dupRow = ImpColGet(seen, key)
        If dupRow > 0 Then
            er = er & "dublura in fisier (randul " & CStr(dupRow) & "); "
        ElseIf ap <> "" Then
            seen.Add r, key
        End If
        If er <> "" Then
            impSt(i) = 3
            impMs(i) = er
            impNErr = impNErr + 1
        ElseIf rr > 0 Then
            If updOn Then
                impSt(i) = 2
                impNUpd = impNUpd + 1
            Else
                impSt(i) = 0
                impMs(i) = "exista deja"
                impNSkip = impNSkip + 1
            End If
        Else
            If newOn Then
                If IsEmpty(impVal(i, 3)) Then
                    impSt(i) = 3
                    impMs(i) = "apartament nou fara suprafata utila; "
                    impNErr = impNErr + 1
                Else
                    impSt(i) = 1
                    impNNew = impNNew + 1
                End If
            Else
                impSt(i) = 0
                impMs(i) = "nu exista in registru"
                impNSkip = impNSkip + 1
            End If
        End If
        If wr <> "" Then
            If impMs(i) <> "" Then impMs(i) = impMs(i) & " "
            impMs(i) = impMs(i) & "(atentie: " & wr & ")"
        End If
nx:
    Next r

    If impPN = 0 Then
        ImpMsg "Nu am gasit randuri cu apartament si nume sub titluri.", False
        Exit Sub
    End If
    ImpShow lockHit
End Sub

Private Sub ImpShow(ByVal lockHit As Boolean)
    Dim lb As Object, i As Long, j As Long, s As String, sN As String, sP As String
    Set lb = Ctl("lstImp")
    lb.Clear
    ' Lista are 16 coloane: AddItem permite doar 10, deci se incarca dintr-un tablou
    If impPN > 0 Then
        Dim arr() As String
        ReDim arr(0 To impPN - 1, 0 To 15)
        For i = 1 To impPN
            j = i - 1
            arr(j, 0) = CStr(impRw(i))
            arr(j, 1) = impBl(i)
            arr(j, 2) = impSc(i)
            arr(j, 3) = impAp(i)
            ImpSplitName impNm(i), sN, sP
            arr(j, 4) = sN & IIf(sP <> "", " / " & sP, "")
            arr(j, 5) = ImpShowV(impVal(i, 3), "0.00")
            arr(j, 6) = ImpShowV(impVal(i, 4), "0.00")
            arr(j, 7) = ImpShowV(impVal(i, 5), "0")
            arr(j, 8) = ImpShowV(impVal(i, 6), "0")
            arr(j, 9) = ImpShowV(impVal(i, 7), "0.00")
            arr(j, 10) = ImpShowV(impVal(i, 14), "0.00")
            arr(j, 11) = ImpShowV(impVal(i, 9), "0.00")
            arr(j, 12) = ImpShowV(impVal(i, 15), "0.00")
            arr(j, 13) = ImpShowV(impVal(i, 10), "0.00")
            arr(j, 14) = ImpShowV(impVal(i, 16), "0.00")
            Select Case impSt(i)
                Case 1: s = "NOU"
                Case 2: s = "ACTUALIZARE"
                Case 3: s = "EROARE: " & impMs(i)
                Case Else: s = "SARIT: " & impMs(i)
            End Select
            If impSt(i) = 1 Or impSt(i) = 2 Then
                If impMs(i) <> "" Then s = s & " " & impMs(i)
            End If
            arr(j, 15) = s
        Next i
        lb.List = arr
    End If
    Ctl("lblImpSum").Caption = "Randuri gasite: " & CStr(impPN) & "   |   Noi: " & CStr(impNNew) & _
        "   |   De actualizat: " & CStr(impNUpd) & "   |   Sarite: " & CStr(impNSkip) & "   |   Cu erori: " & CStr(impNErr)
    s = "Se scriu doar coloanele potrivite; celulele goale din fisier nu sterg date existente. " & _
        "Primul cuvant din nume se pune la Nume, restul la Prenume (de exemplu POPESCU / ION MARIA). Sumele se citesc cu virgula sau punct zecimal."
    If lockHit Then
        s = s & " Restantele si fondurile NU se importa: deschiderea este validata, soldurile de inceput sunt blocate."
    End If
    Ctl("lblImpNote").Caption = s
    Ctl("btnImpGo").Enabled = (impNNew + impNUpd > 0)
    Ctl("fraImpA").Visible = False
    Ctl("fraImpB").Visible = True
End Sub

Public Sub Do_btnImpBack_Click()
    Ctl("fraImpB").Visible = False
    Ctl("fraImpA").Visible = True
End Sub

' ------------------------------------------------------------
'  Importul propriu-zis
' ------------------------------------------------------------

Private Sub ImpPut(ByVal ws As Worksheet, ByVal rr As Long, ByVal c As Long, ByVal v As Variant)
    If IsEmpty(v) Then Exit Sub
    ws.Cells(rr, c).Value = v
End Sub

Public Sub Do_btnImpGo_Click()
    Dim ws As Worksheet, i As Long, rr As Long, t As Long, tg As Long, k As Long, q As VbMsgBoxResult
    Dim nA As Long, nU As Long, ob As String, vv As String, cmap As Variant, sN As String, sP As String
    If impPN = 0 Then Exit Sub
    If impNNew + impNUpd = 0 Then
        ImpMsg "Nu exista randuri de importat.", False
        Exit Sub
    End If
    q = MsgRo("Se vor adauga " & CStr(impNNew) & " apartamente si se vor actualiza " & CStr(impNUpd) & _
               "." & IIf(impNErr > 0, vbCrLf & CStr(impNErr) & " randuri cu erori vor fi sarite.", "") & vbCrLf & vbCrLf & _
               "Continui?", vbYesNo + vbQuestion, "Import date")
    If q <> vbYes Then Exit Sub
    cmap = Array(0, 0, 0, 11, 25, 17, 26, 19, 20, 21, 22, 0, 0, 0, 27, 28, 29)
    Set ws = WsP()
    FastOn
    On Error GoTo eh
    For i = 1 To impPN
        If impSt(i) = 1 Or impSt(i) = 2 Then
            If impSt(i) = 1 Then
                rr = LastRow(ws) + 1
                ws.Range(ws.Cells(rr, 3), ws.Cells(rr, 5)).NumberFormat = "@"
                ws.Range(ws.Cells(rr, 8), ws.Cells(rr, 9)).NumberFormat = "@"
                ws.Cells(rr, 1).Value = impAid
                ws.Cells(rr, 2).Formula = "=IFERROR(INDEX(" & SH_A & "!$B$2:$B$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0)),"""")"
                ws.Cells(rr, 3).Value = impBl(i)
                ws.Cells(rr, 4).Value = impSc(i)
                ws.Cells(rr, 5).Value = impAp(i)
                ws.Cells(rr, 12).Formula = "=IF(K" & rr & ">0,IFERROR(K" & rr & "/INDEX(" & SH_A & "!$M$2:$M$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0))*100,0),0)"
                ws.Cells(rr, 14).Formula = "=IF(M" & rr & "<>"""",M" & rr & ",L" & rr & ")"
                ws.Cells(rr, 16).Value = "Apartament"
                ws.Cells(rr, 18).Value = "Bransat"
                nA = nA + 1
            Else
                rr = impEx(i)
                nU = nU + 1
            End If
            ImpSplitName impNm(i), sN, sP
            ws.Cells(rr, 6).Value = sN
            ws.Cells(rr, 7).Value = sP
            If impHt(i) <> "" Then ws.Cells(rr, 18).Value = impHt(i)
            For k = 3 To 16
                If CLng(cmap(k)) > 0 Then ImpPut ws, rr, CLng(cmap(k)), impVal(i, k)
            Next k
            For t = 1 To 3
                If impCu(i, t) <> "" Then
                    tg = ImpTargetCol(impCt(t))
                    Select Case tg
                        Case 15
                            ob = CStr(ws.Cells(rr, 15).Value)
                            If InStr(ob, impCu(i, t)) = 0 Then
                                If ob <> "" Then ob = ob & "; "
                                ws.Cells(rr, 15).Value = ob & impCu(i, t)
                            End If
                        Case 23
                            ws.Cells(rr, 23).Value = ToD(impCu(i, t))
                        Case Else
                            ws.Cells(rr, tg).Value = impCu(i, t)
                    End Select
                End If
            Next t
            ws.Range(ws.Cells(rr, 19), ws.Cells(rr, 23)).NumberFormat = "0.00"
            ws.Range(ws.Cells(rr, 27), ws.Cells(rr, 29)).NumberFormat = "0.00"
            ws.Cells(rr, 11).NumberFormat = "0.00"
            ws.Cells(rr, 25).NumberFormat = "0.00"
            ws.Range(ws.Cells(rr, 12), ws.Cells(rr, 14)).NumberFormat = "0.0000"
        End If
    Next i
    busy = True
    FillBlocScara
    busy = False
    ListAp
    UpdateTot
    ReloadAsList
    RebuildIfAny impAid
    FastOff
    impPN = 0
    Ctl("fraImpB").Visible = False
    Ctl("fraImpA").Visible = True
    ImpMsg "Import terminat: " & CStr(nA) & " apartamente adaugate, " & CStr(nU) & " actualizate. Datele se salveaza la inchiderea formularului.", True
    Exit Sub
eh:
    FastReset
    busy = False
    MsgRo "Eroare la import (randul " & CStr(impRw(i)) & " din fisier): " & Err.Description & vbCrLf & _
           "Apartamentele de dinaintea lui sunt deja scrise.", vbExclamation, "Import date"
End Sub
