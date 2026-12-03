Attribute VB_Name = "modImpCit"
Option Explicit
Option Private Module

' ============================================================
'  Avizier > Citire index lunar > "Importa citiri"
'  Import din fisierul firmei de citire (ex. centralizator consum), cu potrivirea coloanelor:
'   - consum apa rece / apa calda (mc): pe apartament sau pe fiecare apometru (serie, index nou)
'     -> se scrie in foaia CT_ a lunii, indexurile apometrelor se actualizeaza
'   - valori in lei (apa rece, apa calda, caldura repartitoare, serviciu citire)
'     -> intra direct in lista de plata a apartamentelor, in locul repartizarii facturii;
'        la import se compara cu facturile lunii (popup)
' ============================================================

Public Const SH_VI As String = "VALORI_IMPORT"
Private Const IC_NF As Long = 14

Private icFile As String
Private icV As Variant
Private icNR As Long
Private icNC As Long
Private icHr As Long
Private icD1 As Long
Private icCol() As Long          ' coloana din fisier pentru fiecare pozitie a listelor de alegere
Private icMap(1 To IC_NF) As Long

' rezultatul analizei (previzualizare / import)
Private icM As Long
Private icPv As Variant
Private icRws() As Long
Private icK() As Long            ' apartamentul gasit pentru randul din fisier (0 = negasit)
Private icRowN As Long
Private icRowR() As Long
Private icNote() As String
Private icMan As Collection       ' apartamentul ales de tine pe randul din fisier
Private icManSig As String
Private aCR() As Double, aCC() As Double, hCR() As Boolean, hCC() As Boolean
Private aVR() As Double, aVC() As Double, aVH() As Double, aVS() As Double
Private hVR() As Boolean, hVC() As Boolean, hVH() As Boolean, hVS() As Boolean
' apometre din fisier (un rand = un apometru)
Private mN As Long
Private mK() As Long, mHot() As Boolean, mKey() As String, mSer() As String
Private mCons() As Double, mHasC() As Boolean, mIdx() As Double, mHasI() As Boolean

Public Function IcFieldName(ByVal k As Long) As String
    Select Case k
        Case 1: IcFieldName = "Bloc"
        Case 2: IcFieldName = "Scara"
        Case 3: IcFieldName = "Apartament (numar)"
        Case 4: IcFieldName = "Nume proprietar"
        Case 5: IcFieldName = "Tip apometru (apa rece / calda)"
        Case 6: IcFieldName = "Serie apometru"
        Case 7: IcFieldName = "Index nou apometru"
        Case 8: IcFieldName = "Consum apometru (mc)"
        Case 9: IcFieldName = "Consum apa rece apartament (mc)"
        Case 10: IcFieldName = "Consum apa calda apartament (mc)"
        Case 11: IcFieldName = "Valoare apa rece (lei)"
        Case 12: IcFieldName = "Valoare apa calda (lei)"
        Case 13: IcFieldName = "Valoare caldura - repartitoare (lei)"
        Case 14: IcFieldName = "Serviciu citire apometre / repartitoare (lei)"
    End Select
End Function

Private Function IcValCat(ByVal k As Long) As String
    Select Case k
        Case 11: IcValCat = "Apa rece"
        Case 12: IcValCat = "Apa calda"
        Case 13: IcValCat = "Caldura"
        Case 14: IcValCat = "Citire apometre / repartitoare"
    End Select
End Function

Private Sub IcMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblIcMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblIcMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblIcMsg").Caption = t
End Sub

Private Function IcDate(ByRef d As Date) As Boolean
    IcDate = ParseMon(Ctl("cboCtLuna").Text, d)
End Function

' ------------------------------------------------------------
'  Citirea celulelor
' ------------------------------------------------------------

Private Function IcTxt(ByVal r As Long, ByVal c As Long) As String
    IcTxt = FiTxt(icV, icNR, icNC, r, c)
End Function

' 0 = gol, 1 = numar, 2 = nu e numar
Private Function IcNum(ByVal r As Long, ByVal c As Long, ByRef x As Double) As Long
    IcNum = FiNum(icV, icNR, icNC, r, c, x)
End Function

' titlu normalizat, cu spatii la capete: " consum apartament ar "
Private Function IcTn(ByVal s As String) As String
    IcTn = FiTn(s)
End Function

Private Function IcHasDigit(ByVal s As String) As Boolean
    Dim i As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then
            IcHasDigit = True
            Exit Function
        End If
    Next i
End Function

' celula cu un numar (sau data); "[m3]" sau "AR" sunt titluri
Private Function IcIsNumCell(ByVal s As String) As Boolean
    s = Replace(Replace(Trim$(s), " ", ""), "%", "")
    If s = "" Then Exit Function
    If IsNum(s) Then
        IcIsNumCell = True
    ElseIf s Like "##.##.####" Then
        IcIsNumCell = True
    End If
End Function

Private Function IcColL(ByVal c As Long) As String
    IcColL = FiCol(c)
End Function

' titlul coloanei: randul de titluri + randul urmator daca e tot titlu (fara cifre)
Private Function IcHead(ByVal c As Long) As String
    Dim s As String
    s = IcTxt(icHr, c)
    If icD1 = icHr + 2 Then s = Trim$(s & " " & IcTxt(icHr + 1, c))
    IcHead = s
End Function

' ------------------------------------------------------------
'  Panou
' ------------------------------------------------------------

Public Sub Do_btnIcOpen_Click()
    Dim d As Date, aid As Long, k As Long
    aid = SelAsId()
    If aid = 0 Then
        FaMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    If Not IcDate(d) Then
        FaMsg "Alege luna, apoi importa citirile.", False
        Exit Sub
    End If
    If Ctl("frCi").Visible Then CiHide
    Ctl("lblIcTit").Caption = "Import citiri si valori - " & LunaTxt(d) & " (" & CellS(WsA(), AsRowOf(aid), 2) & ")"
    If icFile = "" Then
        Ctl("lblIcFile").Caption = "(niciun fisier ales)"
        IcFillCombos
    End If
    IcMsg "Alege fisierul primit de la firma de citire. Programul potriveste singur coloanele; verifica-le, apoi apasa Previzualizeaza.", True
    PanelHideBack "frIc", 0
    Ctl("frIc").Visible = True
End Sub

Public Sub Do_btnIcClose_Click()
    PanelShowBack "frIc"
End Sub

Public Sub Do_btnIcFile_Click()
    Dim f As Variant, wb As Workbook, ws As Worksheet, best As Long, bestN As Long, n As Long
    Dim ev As Boolean, sec As Long, bad As String, old As Boolean
    f = OpenFileRo("Fisiere Excel si CSV (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", "Alege fisierul cu citirile / valorile")
    If VarType(f) = vbBoolean Then Exit Sub
    ev = Application.EnableEvents
    sec = Application.AutomationSecurity
    Application.EnableEvents = False
    Application.AutomationSecurity = 3
    Application.ScreenUpdating = False
    On Error GoTo eh
    Set wb = Workbooks.Open(CStr(f), 0, True)
    old = busy
    busy = True
    Ctl("cboIcSh").Clear
    best = 0
    bestN = -1
    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then
            Ctl("cboIcSh").AddItem ws.Name
            n = IcSheetScore(ws)
            If n > bestN Then
                bestN = n
                best = Ctl("cboIcSh").ListCount - 1
            End If
        End If
    Next ws
    busy = old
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
    If bad <> "" Then
        IcMsg "Nu am putut deschide fisierul: " & bad, False
        Exit Sub
    End If
    If Ctl("cboIcSh").ListCount = 0 Then
        IcMsg "Fisierul nu are nicio foaie vizibila.", False
        Exit Sub
    End If
    icFile = CStr(f)
    Ctl("lblIcFile").Caption = Mid$(icFile, InStrRev(icFile, "\") + 1)
    old = busy
    busy = True
    Ctl("cboIcSh").ListIndex = best
    busy = old
    SetT "txtIcHr", ""
    IcLoad False
End Sub

' foaia cu cele mai multe randuri de apartamente (titlu "ap" + valori)
Private Function IcSheetScore(ByVal ws As Worksheet) As Long
    Dim a As Variant, nr As Long, nc As Long, r As Long, c As Long, t As String, s As Long
    nr = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    nc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If nr > 60 Then nr = 60
    If nc > 60 Then nc = 60
    If nr < 2 Or nc < 2 Then Exit Function
    a = ws.Range(ws.Cells(1, 1), ws.Cells(nr, nc)).Value
    For r = 1 To nr
        For c = 1 To nc
            If Not IsError(a(r, c)) Then
                t = IcTn(CStr(a(r, c)))
                If (InStr(t, " ap ") > 0 Or InStr(t, " apartament ") > 0) And InStr(t, "consum") = 0 Then s = s + 100
                If InStr(t, " mc ") > 0 Or InStr(t, " m3 ") > 0 Or InStr(t, " lei ") > 0 Then s = s + 2
            End If
        Next c
    Next r
    IcSheetScore = s
End Function

Public Sub Do_cboIcSh_Change()
    If busy Then Exit Sub
    If icFile = "" Then Exit Sub
    SetT "txtIcHr", ""
    IcLoad False
End Sub

Public Sub Do_btnIcRd_Click()
    If icFile = "" Then
        IcMsg "Alege mai intai fisierul.", False
        Exit Sub
    End If
    IcLoad True
End Sub

Private Sub IcLoad(ByVal keepHdr As Boolean)
    Dim bad As String, shn As String, h As Long
    shn = Ctl("cboIcSh").Text
    If icFile = "" Or shn = "" Then Exit Sub
    bad = FiRead(icFile, shn, icV, icNR, icNC)
    If bad <> "" Then
        IcMsg "Nu am putut citi foaia: " & bad, False
        Exit Sub
    End If
    h = 0
    If keepHdr Then
        If IsNum(Gt("txtIcHr")) Then h = CLng(ToD(Gt("txtIcHr")))
        If h < 1 Or h >= icNR Then h = 0
    End If
    If h = 0 Then h = IcDetectHdr()
    If h < 1 Then h = 1
    icHr = h
    SetT "txtIcHr", CStr(h)
    IcSetD1
    IcFillCombos
    IcGuessAll
    Ctl("lstIcPrev").Clear
    IcMsg "Titlurile sunt pe randul " & icHr & ". Verifica potrivirea coloanelor (doar ce exista in fisier), apoi apasa Previzualizeaza.", True
End Sub

Private Function IcDetectHdr() As Long
    Dim r As Long, lim As Long, a0 As Boolean, v0 As Boolean, a1 As Boolean, v1 As Boolean, d1 As Boolean
    lim = icNR - 1
    If lim > 80 Then lim = 80
    For r = 1 To lim
        IcRowKind r, a0, v0, d1
        If a0 And v0 Then
            IcDetectHdr = r
            Exit Function
        End If
        If v0 Then
            IcRowKind r + 1, a1, v1, d1
            If a1 And Not d1 Then
                IcDetectHdr = r
                Exit Function
            End If
        End If
    Next r
End Function

' randul r: are titlu de apartament / de valori / are cifre
Private Sub IcRowKind(ByVal r As Long, ByRef hasAp As Boolean, ByRef hasV As Boolean, ByRef hasD As Boolean)
    Dim c As Long, s As String, t As String
    hasAp = False: hasV = False: hasD = False
    For c = 1 To icNC
        s = IcTxt(r, c)
        If s <> "" Then
            t = IcTn(s)
            If (IcTok(t, "ap") Or IcTok(t, "apartament")) And InStr(t, "consum") = 0 Then hasAp = True
            If IcTok(t, "nume") Or InStr(t, "consum") > 0 Or InStr(t, "index") > 0 Or IcTok(t, "total") Then hasV = True
            If IcIsNumCell(s) Then hasD = True
        End If
    Next c
End Sub

' randul de titluri poate continua pe randul urmator (ex. "Nr." / "Ap.")
Private Sub IcSetD1()
    Dim c As Long, t As String, anyT As Boolean, anyN As Boolean
    icD1 = icHr + 1
    If icHr + 1 > icNR Then Exit Sub
    For c = 1 To icNC
        t = IcTxt(icHr + 1, c)
        If t <> "" Then
            If IcIsNumCell(t) Then anyN = True Else anyT = True
        End If
    Next c
    If anyT And Not anyN Then icD1 = icHr + 2
End Sub

Private Sub IcFillCombos()
    Dim k As Long, c As Long, n As Long, h As String, old As Boolean
    old = busy
    busy = True
    ReDim icCol(0 To icNC + 1)
    For k = 1 To IC_NF
        Ctl("cboIcM" & k).Clear
        Ctl("cboIcM" & k).AddItem "(nu exista in fisier)"
    Next k
    icCol(0) = 0
    n = 0
    If icNR > 0 And icHr > 0 Then
        For c = 1 To icNC
            h = IcHead(c)
            If h <> "" Then
                n = n + 1
                icCol(n) = c
                If Len(h) > 46 Then h = Left$(h, 46) & "..."
                For k = 1 To IC_NF
                    Ctl("cboIcM" & k).AddItem IcColL(c) & ": " & h
                Next k
            End If
        Next c
    End If
    For k = 1 To IC_NF
        Ctl("cboIcM" & k).ListIndex = 0
    Next k
    busy = old
End Sub

Private Sub IcSetMap(ByVal k As Long, ByVal c As Long)
    Dim i As Long
    For i = 1 To Ctl("cboIcM" & k).ListCount - 1
        If icCol(i) = c Then
            Ctl("cboIcM" & k).ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

Private Function IcTok(ByVal t As String, ByVal w As String) As Boolean
    IcTok = (InStr(t, " " & w & " ") > 0)
End Function

Private Function IcGuess(ByVal k As Long, ByVal perMeter As Boolean) As Long
    Dim c As Long, t As String, ok As Boolean, isR As Boolean, isC As Boolean, isMc As Boolean, isLei As Boolean
    For c = 1 To icNC
        t = IcTn(IcHead(c))
        If t <> "  " Then
            isR = IcTok(t, "ar") Or InStr(t, "rece") > 0
            isC = IcTok(t, "ac") Or InStr(t, "calda") > 0
            isMc = IcTok(t, "mc") Or IcTok(t, "m3")
            isLei = IcTok(t, "lei") Or InStr(t, "valoare") > 0 Or InStr(t, "contravaloare") > 0
            ok = False
            Select Case k
                Case 1
                    ok = (Trim$(t) = "bloc" Or Trim$(t) = "bl" Or Trim$(t) = "nr bloc")
                Case 2
                    ok = (Trim$(t) = "scara" Or Trim$(t) = "sc" Or Trim$(t) = "nr scara")
                Case 3
                    ok = (IcTok(t, "ap") Or InStr(t, "apartament") > 0) And InStr(t, "consum") = 0 And InStr(t, "nume") = 0 _
                         And Not isLei And Not isMc
                Case 4
                    ok = (InStr(t, "nume") > 0 Or Trim$(t) = "proprietar")
                Case 5
                    ok = (Left$(Trim$(t), 3) = "tip" And InStr(t, "incalzire") = 0)
                Case 6
                    ok = (InStr(t, "serie") > 0 And InStr(t, "modul") = 0)
                Case 7
                    ok = (InStr(t, "index nou") > 0)
                Case 8
                    ok = (Left$(Trim$(t), 6) = "consum" And isMc And InStr(t, "apartament") = 0 And Not isR And Not isC)
                Case 9
                    ok = Not perMeter And isR And (isMc Or InStr(t, "consum") > 0) And Not isLei
                Case 10
                    ok = Not perMeter And isC And (isMc Or InStr(t, "consum") > 0) And Not isLei
                Case 11
                    ok = isR And isLei And Not isMc
                Case 12
                    ok = isC And isLei And Not isMc
                Case 13
                    ok = (InStr(t, "caldura") > 0 Or InStr(t, "incalzire") > 0 Or InStr(t, "repartitoare") > 0) And isLei
                Case 14
                    ok = (InStr(t, "serviciu") > 0 Or InStr(t, "servicii") > 0 Or (InStr(t, "citire") > 0 And InStr(t, "cost") > 0)) _
                         And InStr(t, "data") = 0 And InStr(t, "total ") <> 2
            End Select
            If ok Then
                IcGuess = c
                Exit Function
            End If
        End If
    Next c
End Function

Private Sub IcGuessAll()
    Dim k As Long, c As Long, pm As Boolean
    pm = (IcGuess(5, False) > 0) Or (IcGuess(6, False) > 0 And IcGuess(8, False) > 0)
    For k = 1 To IC_NF
        c = IcGuess(k, pm)
        If c > 0 Then IcSetMap k, c
    Next k
End Sub

Private Sub IcReadMap()
    Dim k As Long, i As Long
    For k = 1 To IC_NF
        i = Ctl("cboIcM" & k).ListIndex
        If i > 0 And i <= UBound(icCol) Then icMap(k) = icCol(i) Else icMap(k) = 0
    Next k
End Sub

' ------------------------------------------------------------
'  Potrivirea apartamentelor
' ------------------------------------------------------------

Private Function IcApN(ByVal s As String) As String
    Dim t As String, p As Long, i As Long, ch As String, u As String
    s = Norm(Trim$(s))
    ' text lung (ex. "[Scara 7B A] Ap. 13 Aldea M."): numarul de dupa "ap."
    If Len(s) > 8 Then
        t = " " & Replace(Replace(Replace(Replace(s, "[", " "), "]", " "), "apartamentul", "ap."), "apartament", "ap.") & " "
        p = InStr(t, " ap.")
        If p = 0 Then p = InStr(t, " ap ")
        If p > 0 Then
            t = Trim$(Mid$(t, p + 4))
            For i = 1 To Len(t)
                ch = Mid$(t, i, 1)
                If ch Like "[a-z0-9]" Then u = u & ch Else Exit For
            Next i
            If u <> "" Then s = u
        End If
    End If
    s = Replace(s, "apartament", "")
    s = Replace(s, "ap.", "")
    s = Replace(s, " ", "")
    If Left$(s, 2) = "ap" Then s = Mid$(s, 3)
    Do While Len(s) > 1 And Left$(s, 1) = "0"
        s = Mid$(s, 2)
    Loop
    IcApN = s
End Function

Private Function IcFirstWord(ByVal s As String) As String
    Dim p As Long, q As Long
    s = Norm(Trim$(s))
    ' fara prefixe intre paranteze drepte (ex. "[Propr] Aldea M.")
    Do While Left$(s, 1) = "["
        q = InStr(s, "]")
        If q = 0 Then Exit Do
        s = Trim$(Mid$(s, q + 1))
    Loop
    p = InStr(s, " ")
    If p > 0 Then s = Left$(s, p - 1)
    IcFirstWord = s
End Function

Private Function IcFindApt(ByVal r As Long, ByRef note As String) As Long
    Dim bl As String, sc As String, nm As String
    If icMap(1) > 0 Then bl = IcTxt(r, icMap(1)) Else bl = Gt("txtIcBl")
    If icMap(2) > 0 Then sc = IcTxt(r, icMap(2)) Else sc = Gt("txtIcSc")
    If icMap(4) > 0 Then nm = IcTxt(r, icMap(4))
    IcFindApt = AptMatch(icPv, icRws, icM, IcTxt(r, icMap(3)), bl, sc, nm, note)
End Function

' apartamentul (1..m in ordinea rws) dupa numar, bloc, scara si numele proprietarului; 0 = negasit (note = motivul)
' folosit de importul de citiri si de importul de chitante
Public Function AptMatch(ByRef pv As Variant, ByRef rws() As Long, ByVal m As Long, ByVal apT As String, ByVal blT As String, _
                         ByVal scT As String, ByVal nmT As String, ByRef note As String) As Long
    Dim ap As String, bl As String, sc As String, nm As String, i As Long, n As Long, last As Long, nN As Long, lastN As Long
    ap = IcApN(apT)
    bl = Norm(Trim$(blT))
    sc = Norm(Trim$(scT))
    If Trim$(nmT) <> "" Then nm = IcFirstWord(nmT)
    note = ""
    If ap <> "" Then
        For i = 1 To m
            If IcApN(VS(pv, rws(i - 1), 5)) = ap Then
                If (bl = "" Or Norm(VS(pv, rws(i - 1), 3)) = bl) And (sc = "" Or Norm(VS(pv, rws(i - 1), 4)) = sc) Then
                    n = n + 1
                    last = i
                    If nm <> "" Then
                        If Norm(VS(pv, rws(i - 1), 6)) = nm Then
                            nN = nN + 1
                            lastN = i
                        End If
                    End If
                End If
            End If
        Next i
        If n = 1 Then
            AptMatch = last
            Exit Function
        End If
        If n > 1 And nN = 1 Then
            AptMatch = lastN
            Exit Function
        End If
        If n > 1 Then
            note = "mai multe apartamente cu numarul " & ap & " - alege coloana Bloc / Scara sau scrie-le"
            Exit Function
        End If
    End If
    ' dupa numele proprietarului
    If nm <> "" Then
        nN = 0
        For i = 1 To m
            If Norm(VS(pv, rws(i - 1), 6)) = nm Then
                nN = nN + 1
                lastN = i
            End If
        Next i
        If nN = 1 Then
            AptMatch = lastN
            note = "gasit dupa nume"
            Exit Function
        End If
    End If
    note = "apartament negasit"
End Function

Private Function IcAptTxt(ByVal k As Long) As String
    IcAptTxt = AptLbl(icPv, icRws(k - 1))
End Function

' apometrul din program dupa serie (in apartamentul k); "" daca nu se gaseste
Private Function IcMeterBySerie(ByVal aid As Long, ByVal k As Long, ByVal ser As String, ByRef isHot As Boolean, ByRef found As Boolean) As String
    Dim wo As Worksheet, ov As Variant, no As Long, r As Long, s As String
    found = False
    If ser = "" Then Exit Function
    Set wo = DbWb.Worksheets(SH_O)
    no = LastRow(wo)
    If no < 2 Then Exit Function
    ov = wo.Range(wo.Cells(1, 1), wo.Cells(no, 10)).Value
    ser = IcApN(ser)
    For r = 2 To no
        If CStr(ov(r, 1)) = CStr(aid) Then
            s = IcApN(CStr(ov(r, 7)))
            If s <> "" And s = ser Then
                found = True
                isHot = (Norm(CStr(ov(r, 6))) = "apa calda")
                IcMeterBySerie = "M" & CStr(ov(r, 10))
                Exit Function
            End If
        End If
    Next r
End Function

Private Function IcIsHot(ByVal t As String, ByRef known As Boolean) As Boolean
    Dim n As String
    n = IcTn(t)
    known = True
    If IcTok(n, "ac") Or InStr(n, "calda") > 0 Then
        IcIsHot = True
    ElseIf IcTok(n, "ar") Or InStr(n, "rece") > 0 Then
        IcIsHot = False
    Else
        known = False
    End If
End Function

' ------------------------------------------------------------
'  Analiza fisierului (comuna pentru previzualizare si import)
' ------------------------------------------------------------

Private Function IcAnalyze(ByVal aid As Long) As Boolean
    Dim r As Long, k As Long, note As String, x As Double, st As Long, nmT As String, perM As Boolean
    Dim isHot As Boolean, known As Boolean, found As Boolean, mIdS As String, apT As String, mSel As Long
    IcReadMap
    If icMap(3) = 0 And icMap(4) = 0 Then
        IcMsg "Alege coloana cu numarul apartamentului (sau cel putin numele proprietarului).", False
        Exit Function
    End If
    perM = (icMap(5) > 0 Or icMap(6) > 0 Or icMap(7) > 0 Or icMap(8) > 0)
    If Not perM And icMap(9) = 0 And icMap(10) = 0 And icMap(11) = 0 And icMap(12) = 0 And icMap(13) = 0 And icMap(14) = 0 Then
        IcMsg "Alege cel putin o coloana de importat (consum in mc sau valoare in lei).", False
        Exit Function
    End If
    icM = SortedApts(aid, icPv, icRws)
    If icM = 0 Then
        IcMsg "Asociatia nu are apartamente.", False
        Exit Function
    End If
    ManCheck icMan, icManSig, CStr(aid) & "|" & icFile & "|" & Ctl("cboIcSh").Text & "|" & CStr(icM)
    ReDim aCR(1 To icM): ReDim aCC(1 To icM): ReDim hCR(1 To icM): ReDim hCC(1 To icM)
    ReDim aVR(1 To icM): ReDim aVC(1 To icM): ReDim aVH(1 To icM): ReDim aVS(1 To icM)
    ReDim hVR(1 To icM): ReDim hVC(1 To icM): ReDim hVH(1 To icM): ReDim hVS(1 To icM)
    ReDim icK(1 To icNR + 1)
    ReDim icRowR(1 To icNR + 1)
    ReDim icNote(1 To icNR + 1)
    ReDim mK(1 To icNR + 1): ReDim mHot(1 To icNR + 1): ReDim mKey(1 To icNR + 1): ReDim mSer(1 To icNR + 1)
    ReDim mCons(1 To icNR + 1): ReDim mHasC(1 To icNR + 1): ReDim mIdx(1 To icNR + 1): ReDim mHasI(1 To icNR + 1)
    icRowN = 0
    mN = 0
    For r = icD1 To icNR
        apT = IcTxt(r, icMap(3))
        nmT = ""
        If icMap(4) > 0 Then nmT = IcTxt(r, icMap(4))
        If Left$(Norm(nmT), 5) = "total" Or Left$(Norm(apT), 5) = "total" Then GoTo nxt
        If icMap(3) > 0 Then
            If apT = "" Or Not IcHasDigit(apT) Then GoTo nxt
        Else
            If nmT = "" Then GoTo nxt
        End If
        icRowN = icRowN + 1
        icRowR(icRowN) = r
        note = ""
        k = IcFindApt(r, note)
        mSel = ManGet(icMan, r)
        If mSel > 0 And mSel <= icM Then
            k = mSel
            note = "apartament ales de tine"
        ElseIf mSel = -1 Then
            k = 0
            note = "nu se importa (ales de tine)"
        End If
        icK(icRowN) = k
        icNote(icRowN) = note
        If k = 0 Then GoTo nxt
        If perM Then
            mN = mN + 1
            mK(mN) = k
            mSer(mN) = ""
            If icMap(6) > 0 Then mSer(mN) = IcTxt(r, icMap(6))
            known = False
            If icMap(5) > 0 Then isHot = IcIsHot(IcTxt(r, icMap(5)), known)
            mIdS = IcMeterBySerie(aid, k, mSer(mN), isHot, found)
            If Not known And Not found Then isHot = False
            mHot(mN) = isHot
            mKey(mN) = mIdS
            st = IcNum(r, icMap(8), x)
            mHasC(mN) = (st = 1)
            mCons(mN) = x
            st = IcNum(r, icMap(7), x)
            mHasI(mN) = (st = 1)
            mIdx(mN) = x
            If mHasC(mN) Then
                If isHot Then
                    aCC(k) = aCC(k) + mCons(mN): hCC(k) = True
                Else
                    aCR(k) = aCR(k) + mCons(mN): hCR(k) = True
                End If
            End If
            If mSer(mN) <> "" And Not found Then icNote(icRowN) = Trim$(icNote(icRowN) & " apometrul " & mSer(mN) & " nu e in Proprietari > Apometre")
        Else
            If IcNum(r, icMap(9), x) = 1 Then aCR(k) = aCR(k) + x: hCR(k) = True
            If IcNum(r, icMap(10), x) = 1 Then aCC(k) = aCC(k) + x: hCC(k) = True
        End If
        If IcNum(r, icMap(11), x) = 1 Then aVR(k) = aVR(k) + x: hVR(k) = True
        If IcNum(r, icMap(12), x) = 1 Then aVC(k) = aVC(k) + x: hVC(k) = True
        If IcNum(r, icMap(13), x) = 1 Then aVH(k) = aVH(k) + x: hVH(k) = True
        If IcNum(r, icMap(14), x) = 1 Then aVS(k) = aVS(k) + x: hVS(k) = True
nxt:
    Next r
    If icRowN = 0 Then
        IcMsg "Nu am gasit randuri cu apartamente sub titluri. Verifica randul cu titluri si coloana Apartament.", False
        Exit Function
    End If
    IcAnalyze = True
End Function

Private Function IcF(ByVal b As Boolean, ByVal x As Double, ByVal fmt As String) As String
    If b Then IcF = NumTxt(x, fmt)
End Function

Public Sub Do_btnIcPrev_Click()
    Dim aid As Long, i As Long, k As Long, a() As Variant, nOk As Long, nBad As Long, r As Long, s As String, j As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If icNR = 0 Then
        IcMsg "Alege mai intai fisierul.", False
        Exit Sub
    End If
    If Not IcAnalyze(aid) Then Exit Sub
    ReDim a(0 To icRowN - 1, 0 To 9)
    For i = 1 To icRowN
        r = icRowR(i)
        k = icK(i)
        a(i - 1, 0) = r
        s = IcTxt(r, icMap(3))
        If icMap(4) > 0 Then s = s & " " & IcTxt(r, icMap(4))
        a(i - 1, 1) = s
        If k > 0 Then
            nOk = nOk + 1
            a(i - 1, 2) = IcAptTxt(k)
        Else
            nBad = nBad + 1
            a(i - 1, 2) = IIf(ManGet(icMan, r) = -1, "nu se importa", "NEGASIT")
        End If
        For j = 3 To 8
            a(i - 1, j) = ""
        Next j
        ' valorile pe randul din fisier (apometrele: consumul randului)
        a(i - 1, 3) = IcCell(r, IIf(icMap(5) + icMap(6) + icMap(8) > 0, 0, 9))
        a(i - 1, 4) = IcCell(r, IIf(icMap(5) + icMap(6) + icMap(8) > 0, 0, 10))
        If icMap(5) + icMap(6) + icMap(8) + icMap(7) > 0 Then
            s = ""
            If icMap(5) > 0 Then s = IcTxt(r, icMap(5)) & " "
            If icMap(6) > 0 Then s = s & IcTxt(r, icMap(6)) & " "
            If icMap(8) > 0 Then s = s & IcTxt(r, icMap(8)) & " mc "
            If icMap(7) > 0 Then s = s & "index " & IcTxt(r, icMap(7))
            a(i - 1, 3) = Trim$(s)
        End If
        a(i - 1, 5) = IcCell(r, 11)
        a(i - 1, 6) = IcCell(r, 12)
        a(i - 1, 7) = IcCell(r, 13) & IIf(icMap(13) > 0 And icMap(14) > 0, " / ", "") & IcCell(r, 14)
        a(i - 1, 8) = ""
        a(i - 1, 9) = icNote(i)
    Next i
    Ctl("lstIcPrev").Clear
    Ctl("lstIcPrev").List = a
    IcMsg icRowN & " randuri: " & nOk & " cu apartament" & IIf(nBad > 0, ", " & nBad & " fara apartament (nu se importa; selecteaza randul si alege apartamentul dedesubt)", "") & _
          ". Daca e corect, apasa Importa.", (nBad = 0)
End Sub

' randul selectat in previzualizare: lista apartamentelor pentru atribuire
Public Sub Do_lstIcPrev_Click()
    Dim i As Long
    i = Ctl("lstIcPrev").ListIndex + 1
    If i < 1 Or i > icRowN Then Exit Sub
    AptCboFill Ctl("cboIcAs"), icPv, icRws, icM, icK(i)
End Sub

Public Sub Do_btnIcAs_Click()
    Dim i As Long, k As Long, r As Long
    i = Ctl("lstIcPrev").ListIndex + 1
    If i < 1 Or i > icRowN Then
        IcMsg "Selecteaza mai intai un rand din previzualizare.", False
        Exit Sub
    End If
    r = icRowR(i)
    k = Ctl("cboIcAs").ListIndex
    ManSet icMan, r, IIf(k <= 0, -1, k)
    Do_btnIcPrev_Click
    If i <= icRowN Then
        Ctl("lstIcPrev").ListIndex = i - 1
        Ctl("lstIcPrev").TopIndex = IIf(i > 3, i - 3, 0)
    End If
    If k > 0 Then
        IcMsg "Randul " & r & " din fisier: se importa la " & IcAptTxt(k) & ".", True
    Else
        IcMsg "Randul " & r & " din fisier: nu se importa.", True
    End If
End Sub

Private Function IcCell(ByVal r As Long, ByVal k As Long) As String
    Dim x As Double
    If k = 0 Then Exit Function
    If icMap(k) = 0 Then Exit Function
    If IcNum(r, icMap(k), x) = 1 Then IcCell = NumTxt(x, IIf(k >= 11, "0.00", "0.000"))
End Function

' ------------------------------------------------------------
'  Import
' ------------------------------------------------------------

Public Sub Do_btnIcGo_Click()
    Dim aid As Long, d As Date, i As Long, nBad As Long, hasCons As Boolean, hasVal As Boolean, k As Long
    Dim msgV As String, msgC As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not IcDate(d) Then
        IcMsg "Alege luna.", False
        Exit Sub
    End If
    If icNR = 0 Then
        IcMsg "Alege mai intai fisierul.", False
        Exit Sub
    End If
    If Not IcAnalyze(aid) Then Exit Sub
    For i = 1 To icRowN
        If icK(i) = 0 Then nBad = nBad + 1
    Next i
    For k = 1 To icM
        If hCR(k) Or hCC(k) Then hasCons = True
        If hVR(k) Or hVC(k) Or hVH(k) Or hVS(k) Then hasVal = True
    Next k
    If mN > 0 Then hasCons = True
    If Not hasCons And Not hasVal Then
        IcMsg "Nu am gasit valori de importat pentru apartamentele gasite.", False
        Exit Sub
    End If
    If nBad > 0 Then
        If MsgRo(nBad & " randuri din fisier nu au apartament (negasite sau lasate deoparte de tine) si nu se importa (vezi Previzualizeaza)." & vbCrLf & vbCrLf & _
                  "Continui importul pentru celelalte?", vbExclamation + vbYesNo, "Apartamente negasite") <> vbYes Then Exit Sub
    End If
    If hasVal Then
        If Not IcSaveValues(aid, d, msgV) Then
            IcMsg "Importul a fost anulat.", False
            Exit Sub
        End If
    End If
    If hasCons Then
        If Not IcSaveCons(aid, d, msgC) Then Exit Sub
    End If
    IcMsg Trim$(msgC & " " & msgV), True
    FaMsg "Import " & LunaTxt(d) & ": " & Trim$(msgC & " " & msgV), True
End Sub

' facturile lunii pe categorie (suma si furnizorii)
Private Function IcInvoice(ByVal aid As Long, ByVal d As Date, ByVal cat As String, ByRef fz As String, ByRef n As Long) As Double
    Dim fv As Variant, nf As Long, r As Long, dd As Date, fn As Collection, nm As String
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 13)
    Set fn = FzNames()
    fz = ""
    n = 0
    For r = 2 To nf
        If VS(fv, r, 2) = CStr(aid) And Norm(VS(fv, r, 8)) = Norm(cat) Then
            If VDt(fv, r, 3, dd) Then
                If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                    IcInvoice = IcInvoice + VD(fv, r, 9)
                    n = n + 1
                    nm = FzNm(fn, VS(fv, r, 4))
                    If nm <> "" And InStr(fz, nm) = 0 Then fz = fz & IIf(fz = "", "", ", ") & nm
                End If
            End If
        End If
    Next r
End Function

Private Function IcSaveValues(ByVal aid As Long, ByVal d As Date, ByRef msg As String) As Boolean
    Dim f As Long, k As Long, tot(11 To 14) As Double, has(11 To 14) As Boolean, inv As Double, fz As String, n As Long
    Dim t As String, allEq As Boolean, ans As Long, totI As Double, totF As Double, wsV As Worksheet, cv As Variant, nc As Long
    Dim r As Long, out() As Variant, no As Long, dd As Date, c As Long, x As Double, cats As String
    For k = 1 To icM
        If hVR(k) Then tot(11) = tot(11) + aVR(k): has(11) = True
        If hVC(k) Then tot(12) = tot(12) + aVC(k): has(12) = True
        If hVH(k) Then tot(13) = tot(13) + aVH(k): has(13) = True
        If hVS(k) Then tot(14) = tot(14) + aVS(k): has(14) = True
    Next k
    allEq = True
    t = "Comparatie cu facturile furnizorilor pe " & LunaTxt(d) & ":" & vbCrLf & vbCrLf
    For f = 11 To 14
        If has(f) Then
            inv = IcInvoice(aid, d, IcValCat(f), fz, n)
            totI = totI + Round(tot(f), 2)
            totF = totF + inv
            t = t & UCase$(IcValCat(f)) & ":  importat " & NumTxt(tot(f), "0.00") & " lei"
            If n = 0 Then
                t = t & "  |  NU EXISTA factura cu categoria """ & IcValCat(f) & """ in aceasta luna" & vbCrLf
                allEq = False
            ElseIf Abs(Round(tot(f), 2) - Round(inv, 2)) < 0.005 Then
                t = t & "  |  factura " & NumTxt(inv, "0.00") & " lei (" & fz & ")  ->  EGALE" & vbCrLf
            Else
                t = t & "  |  factura " & NumTxt(inv, "0.00") & " lei (" & fz & ")  ->  DIFERITE, diferenta " & _
                    NumTxt(Round(tot(f), 2) - Round(inv, 2), "0.00") & " lei" & vbCrLf
                allEq = False
            End If
        End If
    Next f
    If has(11) And has(12) Then
        t = t & vbCrLf & "Total apa (rece + calda): importat " & NumTxt(tot(11) + tot(12), "0.00") & " lei, facturi " & _
            NumTxt(IcInvoice(aid, d, "Apa rece", fz, n) + IcInvoice(aid, d, "Apa calda", fz, n), "0.00") & " lei." & vbCrLf
    End If
    t = t & vbCrLf & "Valorile importate intra direct in lista de plata a fiecarui apartament (in locul repartizarii facturii)."
    If allEq Then
        ans = MsgRo(t & vbCrLf & vbCrLf & "Toate valorile sunt EGALE cu facturile. Import valorile?", vbInformation + vbOKCancel, "Valori importate - EGALE")
        If ans <> vbOK Then Exit Function
    Else
        ans = MsgRo(t & vbCrLf & vbCrLf & "Valorile NU sunt egale cu facturile." & vbCrLf & _
                     "Da = folosesti valorile importate   |   Nu = anulezi importul", vbExclamation + vbYesNo, "Valori importate - DIFERITE")
        If ans <> vbYes Then Exit Function
    End If
    ' scriere in VALORI_IMPORT (inlocuieste importul anterior al acelorasi categorii in luna)
    EnsureSheet SH_VI, Array("Id asoc.", "Luna", "Categorie", "Apartament (bloc|scara|ap)", "Valoare (lei)", "Importat la", "Fisier"), Array(9, 14, 30, 24, 14, 18, 40)
    Set wsV = DbWb.Worksheets(SH_VI)
    nc = LoadBlk(wsV, cv, 7)
    cats = "|"
    For f = 11 To 14
        If has(f) Then cats = cats & Norm(IcValCat(f)) & "|"
    Next f
    ReDim out(1 To nc + 4 * icM + 1, 1 To 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VDt(cv, r, 2, dd) Then
            If Year(dd) = Year(d) And Month(dd) = Month(d) And InStr(cats, "|" & Norm(VS(cv, r, 3)) & "|") > 0 Then GoTo nx
        End If
        no = no + 1
        For c = 1 To 7
            out(no, c) = cv(r, c)
        Next c
nx:
    Next r
    For f = 11 To 14
        If has(f) Then
            For k = 1 To icM
                x = 0
                Select Case f
                    Case 11: If hVR(k) Then x = aVR(k) Else GoTo nk
                    Case 12: If hVC(k) Then x = aVC(k) Else GoTo nk
                    Case 13: If hVH(k) Then x = aVH(k) Else GoTo nk
                    Case 14: If hVS(k) Then x = aVS(k) Else GoTo nk
                End Select
                no = no + 1
                out(no, 1) = aid
                out(no, 2) = DateSerial(Year(d), Month(d), 1)
                out(no, 3) = IcValCat(f)
                out(no, 4) = AptKey(icPv, icRws(k - 1))
                out(no, 5) = Round(x, 2)
                out(no, 6) = Format$(Now, "dd.mm.yyyy hh:nn")
                out(no, 7) = Mid$(icFile, InStrRev(icFile, "\") + 1)
nk:
            Next k
        End If
    Next f
    If nc >= 2 Then wsV.Range(wsV.Cells(2, 1), wsV.Cells(nc, 7)).ClearContents
    If no > 0 Then
        wsV.Range("A2").Resize(no, 7).Value = out
        wsV.Range(wsV.Cells(2, 2), wsV.Cells(no + 1, 2)).NumberFormat = "[$-418]mmmm yyyy"
        wsV.Range(wsV.Cells(2, 4), wsV.Cells(no + 1, 4)).NumberFormat = "@"
    End If
    msg = "Valori in lei importate (" & Mid$(Replace(cats, "|", ", "), 3, Len(cats) - 4) & "): intra in lista de plata la Intocmeste Lista de Plata."
    IcSaveValues = True
End Function

' consumul: in foaia CT_ a lunii; indexurile apometrelor se actualizeaza, apoi se salveaza in CITIRI
Private Function IcSaveCons(ByVal aid As Long, ByVal d As Date, ByRef msg As String) As Boolean
    Dim ws As Worksheet, mg As Date, n As Long, r As Long, hr As Long, a1 As Long, a2 As Long, k As Long, i As Long
    Dim aptRow As Collection, mRow As Collection, rr As Long, cnt As Long, tp As String, col As Long, x As Double
    Dim nIdx As Long, nDir As Long, nMulti As Long, lstMulti As String, nNoIdx As Long, useDir() As Boolean, dirV() As Double
    Dim hot As Boolean, cnt1 As Long, row1 As Long, vOld As Variant, wrote() As Boolean
    ' foaia de citire a lunii alese
    If SheetExists("CT_" & aid) Then
        Set ws = DbWb.Worksheets("CT_" & aid)
        If Not ParseMon(CStr(ws.Cells(2, 2).Value), mg) Then mg = 0
    End If
    If ws Is Nothing Or Year(mg) <> Year(d) Or Month(mg) <> Month(d) Then
        CtLunaSync
        ciNoOpen = True
        Do_btnFaCt_Click
        ciNoOpen = False
        If Not SheetExists("CT_" & aid) Then
            IcMsg "Nu am putut pregati foaia de citire a lunii.", False
            Exit Function
        End If
        Set ws = DbWb.Worksheets("CT_" & aid)
    End If
    n = ws.Cells(ws.Rows.Count, 10).End(-4162).Row
    For r = 6 To n
        If CStr(ws.Cells(r, 1).Value) = "Nr." Then
            hr = r
            Exit For
        End If
    Next r
    If hr = 0 Then
        IcMsg "Foaia de citire nu are tabelul apartamentelor.", False
        Exit Function
    End If
    Set aptRow = New Collection
    Set mRow = New Collection
    On Error Resume Next
    For r = hr + 1 To n
        If CStr(ws.Cells(r, 10).Value) = "A" Then
            If a1 = 0 Then a1 = r
            a2 = r
            mRow.Add r, "m" & CStr(ws.Cells(r, 11).Value)
        ElseIf CStr(ws.Cells(r, 10).Value) <> "" And a1 = 0 Then
            aptRow.Add r, "k" & Norm(CStr(ws.Cells(r, 10).Value))
        End If
    Next r
    On Error GoTo 0
    ReDim useDir(1 To icM, 8 To 9)
    ReDim dirV(1 To icM, 8 To 9)
    ReDim wrote(1 To icM, 8 To 9)
    ' 1) un rand pe apometru
    For i = 1 To mN
        k = mK(i)
        col = IIf(mHot(i), 9, 8)
        rr = 0
        If mKey(i) <> "" Then rr = IcColGet(mRow, "m" & mKey(i))
        If rr = 0 Then rr = IcSingleMeter(ws, a1, a2, AptKey(icPv, icRws(k - 1)), IIf(mHot(i), "Apa calda", "Apa rece"), cnt1)
        If rr > 0 Then
            vOld = ws.Cells(rr, 8).Value
            If mHasI(i) Then
                ws.Cells(rr, 9).Value = mIdx(i)
                If (IsEmpty(vOld) Or Not IsNumeric(vOld)) And mHasC(i) Then ws.Cells(rr, 8).Value = mIdx(i) - mCons(i)
                wrote(k, col) = True
                nIdx = nIdx + 1
            ElseIf mHasC(i) Then
                If Not IsEmpty(vOld) And IsNumeric(vOld) Then
                    ws.Cells(rr, 9).Value = CDbl(vOld) + mCons(i)
                    wrote(k, col) = True
                    nIdx = nIdx + 1
                Else
                    useDir(k, col) = True
                    nNoIdx = nNoIdx + 1
                End If
            End If
        Else
            useDir(k, col) = True
            If cnt1 > 1 Then
                nMulti = nMulti + 1
                If Len(lstMulti) < 80 Then lstMulti = lstMulti & IIf(lstMulti = "", "", ", ") & IcAptTxt(k)
            End If
        End If
    Next i
    ' 2) consum pe apartament (coloanele de consum ale apartamentului sau apometre fara potrivire)
    For k = 1 To icM
        For col = 8 To 9
            If col = 8 Then
                If Not hCR(k) And Not wrote(k, 8) Then GoTo nc2
                x = aCR(k)
                tp = "Apa rece"
            Else
                If Not hCC(k) And Not wrote(k, 9) Then GoTo nc2
                x = aCC(k)
                tp = "Apa calda"
            End If
            rr = IcColGet(aptRow, "k" & Norm(AptKey(icPv, icRws(k - 1))))
            If rr = 0 Then GoTo nc2
            If mN > 0 And Not useDir(k, col) Then
                ' consumul vine din indexurile scrise mai sus
                If wrote(k, col) And a1 > 0 Then
                    ws.Cells(rr, col).Formula = CtSumF(tp, rr, a1, a2)
                    ws.Cells(rr, col).Interior.Color = RGB(226, 239, 218)
                End If
                GoTo nc2
            End If
            If (col = 8 And Not hCR(k)) Or (col = 9 And Not hCC(k)) Then GoTo nc2
            ' un singur apometru de acest tip: indexul nou = vechi + consum
            row1 = IcSingleMeter(ws, a1, a2, AptKey(icPv, icRws(k - 1)), tp, cnt1)
            If row1 > 0 And mN = 0 Then
                vOld = ws.Cells(row1, 8).Value
                If Not IsEmpty(vOld) And IsNumeric(vOld) Then
                    ws.Cells(row1, 9).Value = CDbl(vOld) + x
                    ws.Cells(rr, col).Formula = CtSumF(tp, rr, a1, a2)
                    ws.Cells(rr, col).Interior.Color = RGB(226, 239, 218)
                    nIdx = nIdx + 1
                    GoTo nc2
                End If
            End If
            ' consum direct pe apartament
            ws.Cells(rr, col).Value = Round(x, 3)
            ws.Cells(rr, col).Interior.Color = RGB(255, 242, 204)
            nDir = nDir + 1
            If cnt1 > 1 Then
                nMulti = nMulti + 1
                If Len(lstMulti) < 80 Then lstMulti = lstMulti & IIf(lstMulti = "", "", ", ") & IcAptTxt(k)
            End If
nc2:
        Next col
    Next k
    ws.Calculate
    CtImport aid, d
    CtgShow
    msg = "Consum importat: " & nIdx & " indexuri de apometre actualizate" & IIf(nDir > 0, ", " & nDir & " consumuri scrise direct pe apartament", "") & "."
    If nMulti > 0 Or nNoIdx > 0 Then
        MsgRo "Consumul a fost importat." & vbCrLf & vbCrLf & _
               IIf(nMulti > 0, nMulti & " apartamente au mai multe apometre de acelasi tip si fisierul nu spune la care apometru e consumul " & _
               "(de exemplu " & lstMulti & "): consumul s-a pus pe apartament, iar indexurile acestor apometre raman de completat " & _
               "(Citire index apartamente)." & vbCrLf, "") & _
               IIf(nNoIdx > 0, nNoIdx & " apometre nu au index vechi in program: consumul s-a pus pe apartament." & vbCrLf, ""), _
               vbExclamation, "Indexuri de completat"
    End If
    IcSaveCons = True
End Function

Private Function IcColGet(ByVal c As Collection, ByVal key As String) As Long
    On Error Resume Next
    IcColGet = c(key)
End Function

' randul apometrului daca apartamentul are exact un apometru de tipul dat in foaia CT_ (cnt = cate are)
Private Function IcSingleMeter(ByVal ws As Worksheet, ByVal a1 As Long, ByVal a2 As Long, ByVal key As String, ByVal tp As String, ByRef cnt As Long) As Long
    Dim r As Long, last As Long
    cnt = 0
    If a1 = 0 Then Exit Function
    For r = a1 To a2
        If CStr(ws.Cells(r, 13).Value) = key And Norm(CStr(ws.Cells(r, 7).Value)) = Norm(tp) Then
            cnt = cnt + 1
            last = r
        End If
    Next r
    If cnt = 1 Then IcSingleMeter = last
End Function

' ------------------------------------------------------------
'  Valori importate folosite la repartizare (lista de plata, explicatii, centralizator)
' ------------------------------------------------------------

' categoriile cu valori importate in luna d: nume (0..n-1) si valori pe apartament (1..m, 0..n-1)
Public Function IvLoad(ByVal aid As Long, ByVal d As Date, ByVal m As Long, ByRef pv As Variant, ByRef rws() As Long, _
                       ByRef cn() As String, ByRef cvv() As Double, ByRef csum() As Double) As Long
    Dim ws As Worksheet, v As Variant, nv As Long, r As Long, dd As Date, q As Long, n As Long, i As Long, idx As Collection, k As Long
    ReDim cn(0 To 10)
    ReDim csum(0 To 10)
    ReDim cvv(1 To IIf(m > 0, m, 1), 0 To 10)
    If Not SheetExists(SH_VI) Then Exit Function
    Set ws = DbWb.Worksheets(SH_VI)
    nv = LoadBlk(ws, v, 5)
    If nv < 2 Then Exit Function
    Set idx = New Collection
    On Error Resume Next
    For i = 1 To m
        idx.Add i, "k" & Norm(AptKey(pv, rws(i - 1)))
    Next i
    On Error GoTo 0
    For r = 2 To nv
        If VS(v, r, 1) = CStr(aid) And VDt(v, r, 2, dd) Then
            If Year(dd) = Year(d) And Month(dd) = Month(d) Then
                q = -1
                For i = 0 To n - 1
                    If Norm(cn(i)) = Norm(VS(v, r, 3)) Then q = i: Exit For
                Next i
                If q < 0 And n <= 10 Then
                    q = n
                    cn(q) = VS(v, r, 3)
                    n = n + 1
                End If
                If q >= 0 Then
                    k = 0
                    On Error Resume Next
                    k = idx("k" & Norm(VS(v, r, 4)))
                    On Error GoTo 0
                    If k > 0 Then
                        cvv(k, q) = cvv(k, q) + VD(v, r, 5)
                        csum(q) = csum(q) + VD(v, r, 5)
                    End If
                End If
            End If
        End If
    Next r
    IvLoad = n
End Function

Public Function IvFind(ByVal cat As String, ByVal n As Long, ByRef cn() As String) As Long
    Dim i As Long
    IvFind = -1
    For i = 0 To n - 1
        If Norm(cn(i)) = Norm(cat) Then
            IvFind = i
            Exit Function
        End If
    Next i
End Function
