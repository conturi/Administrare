Attribute VB_Name = "modImpGen"
Option Explicit
Option Private Module

' ============================================================
'  Motor comun pentru importurile din Excel / CSV cu potrivirea coloanelor:
'  chitante ("Ih"), facturi furnizori ("Fx"), extras bancar ("Bk").
'  Controalele fiecarui panou au numele cu prefixul importului:
'  lbl<p>File, cbo<p>Sh, txt<p>Hr, cbo<p>M<k>, lbl<p>Msg.
'  Un singur import este activ odata (fisierul se alege din nou daca treci la alt import).
' ============================================================

Private gP As String
Private gAid As Long
Private gNF As Long
Private gFile As String
Private gV As Variant
Private gNR As Long
Private gNC As Long
Private gHr As Long
Private gCol() As Long
Private gMap(1 To 20) As Long

' activeaza importul p (nf campuri) pentru asociatia aid; la schimbare, panoul porneste gol
Public Sub GiUse(ByVal p As String, ByVal nf As Long, ByVal aid As Long)
    Dim old As Boolean
    If gP = p And gAid = aid Then Exit Sub
    gP = p
    gAid = aid
    gNF = nf
    gFile = ""
    gNR = 0
    gNC = 0
    gHr = 0
    old = busy
    busy = True
    Ctl("lbl" & p & "File").Caption = "(niciun fisier ales)"
    Ctl("cbo" & p & "Sh").Clear
    SetT "txt" & p & "Hr", ""
    GiFillCombos
    busy = old
End Sub

' mesajul paginii 8. Importuri
Public Sub IpMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblIpMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblIpMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblIpMsg").Caption = t
End Sub

' redeseneaza formularul dupa ascunderea unui panou (altfel ramane imaginea veche pana la urmatorul click)
Public Sub GiRepaint()
    On Error Resume Next
    frmProprietari.Repaint
End Sub

Public Function GiHas() As Boolean
    GiHas = (gNR > 0)
End Function

Public Function GiNR() As Long
    GiNR = gNR
End Function

Public Function GiHr() As Long
    GiHr = gHr
End Function

Public Function GiMapC(ByVal k As Long) As Long
    GiMapC = gMap(k)
End Function

Public Function GiTxt(ByVal r As Long, ByVal c As Long) As String
    GiTxt = FiTxt(gV, gNR, gNC, r, c)
End Function

Public Function GiNum(ByVal r As Long, ByVal c As Long, ByRef x As Double) As Long
    GiNum = FiNum(gV, gNR, gNC, r, c, x)
End Function

' valoarea campului k pe randul r ("" daca nu are coloana)
Public Function GiF(ByVal r As Long, ByVal k As Long) As String
    GiF = FiTxt(gV, gNR, gNC, r, gMap(k))
End Function

Public Sub GiMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lbl" & gP & "Msg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lbl" & gP & "Msg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lbl" & gP & "Msg").Caption = t
End Sub

Public Function GiTok(ByVal t As String, ByVal w As String) As Boolean
    GiTok = (InStr(t, " " & w & " ") > 0)
End Function

' data din fisier: zz.ll.aaaa (sau cu / -), aaaa-ll-zz; ora de dupa spatiu se ignora
Public Function GiParseDt(ByVal s As String, ByRef d As Date) As Boolean
    s = Trim$(s)
    If s = "" Then Exit Function
    If GiParseDtW(s, d) Then
        GiParseDt = True
        Exit Function
    End If
    If InStr(s, " ") > 0 Then s = Left$(s, InStr(s, " ") - 1)
    If InStr(s, "T") = 11 Then s = Left$(s, 10)
    If s Like "####-##-##" Then
        GiParseDt = ParseDt(Mid$(s, 9, 2) & "." & Mid$(s, 6, 2) & "." & Left$(s, 4), d)
    Else
        GiParseDt = ParseDt(s, d)
    End If
End Function

' ------------------------------------------------------------
'  Fisierul, foaia, randul cu titluri
' ------------------------------------------------------------

' fereastra de alegere a fisierului Excel / CSV si citirea lui
Public Sub GiFileDialog(ByVal titlu As String)
    Dim f As Variant
    f = OpenFileRo("Fisiere Excel si CSV (*.xlsx;*.xlsm;*.xls;*.csv),*.xlsx;*.xlsm;*.xls;*.csv", titlu)
    If VarType(f) = vbBoolean Then Exit Sub
    GiOpenFile CStr(f)
End Sub

' deschide fisierul (doar citire), alege foaia cu cele mai multe titluri potrivite si citeste-o
Public Sub GiOpenFile(ByVal f As String)
    Dim wb As Workbook, ws As Worksheet, best As Long, bestN As Long, n As Long
    Dim ev As Boolean, sec As Long, bad As String, old As Boolean
    ev = Application.EnableEvents
    sec = Application.AutomationSecurity
    Application.EnableEvents = False
    Application.AutomationSecurity = 3
    Application.ScreenUpdating = False
    old = busy
    busy = True
    On Error GoTo eh
    Set wb = Workbooks.Open(f, 0, True)
    Ctl("cbo" & gP & "Sh").Clear
    bestN = -1
    For Each ws In wb.Worksheets
        If ws.Visible = -1 Then
            Ctl("cbo" & gP & "Sh").AddItem ws.Name
            n = GiSheetScore(ws)
            If n > bestN Then
                bestN = n
                best = Ctl("cbo" & gP & "Sh").ListCount - 1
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
fin:
    On Error Resume Next
    Application.EnableEvents = ev
    Application.AutomationSecurity = sec
    Application.ScreenUpdating = True
    DbWb.Activate
    On Error GoTo 0
    busy = old
    If bad <> "" Then
        GiMsg "Nu am putut deschide fisierul: " & bad, False
        Exit Sub
    End If
    If Ctl("cbo" & gP & "Sh").ListCount = 0 Then
        GiMsg "Fisierul nu are nicio foaie vizibila.", False
        Exit Sub
    End If
    gFile = f
    Ctl("lbl" & gP & "File").Caption = f
    old = busy
    busy = True
    Ctl("cbo" & gP & "Sh").ListIndex = best
    busy = old
    SetT "txt" & gP & "Hr", ""
    GiLoad False
End Sub

' tabel construit in program (ex. din facturi XML): randul 1 = titluri; campul k = coloana k
Public Sub GiSetTable(ByRef v As Variant, ByVal nr As Long, ByVal nc As Long, ByVal lbl As String)
    Dim k As Long, old As Boolean
    gV = v
    gNR = nr
    gNC = nc
    gHr = 1
    gFile = ""
    old = busy
    busy = True
    Ctl("lbl" & gP & "File").Caption = lbl
    Ctl("cbo" & gP & "Sh").Clear
    SetT "txt" & gP & "Hr", "1"
    GiFillCombos
    For k = 1 To gNF
        If k <= nc Then GiSetMap k, k
    Next k
    busy = old
End Sub

Private Function GiSheetScore(ByVal ws As Worksheet) As Long
    Dim a As Variant, nr As Long, nc As Long, r As Long, c As Long, t As String, s As Long, k As Long
    nr = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    nc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If nr > 30 Then nr = 30
    If nc > 40 Then nc = 40
    If nr < 2 Or nc < 2 Then Exit Function
    a = ws.Range(ws.Cells(1, 1), ws.Cells(nr, nc)).Value
    For r = 1 To nr
        For c = 1 To nc
            If Not IsError(a(r, c)) Then
                t = FiTn(CStr(a(r, c)))
                If Trim$(t) <> "" Then
                    For k = 1 To gNF
                        If GiIsField(k, t) Then
                            s = s + 10
                            Exit For
                        End If
                    Next k
                End If
            End If
        Next c
    Next r
    GiSheetScore = s + nr
End Function

Public Sub GiShChange()
    If busy Then Exit Sub
    If gFile = "" Then Exit Sub
    SetT "txt" & gP & "Hr", ""
    GiLoad False
End Sub

Public Sub GiReread()
    If gFile = "" Then
        GiMsg "Alege mai intai fisierul.", False
        Exit Sub
    End If
    GiLoad True
End Sub

Private Sub GiLoad(ByVal keepHdr As Boolean)
    Dim bad As String, shn As String, h As Long
    shn = Ctl("cbo" & gP & "Sh").Text
    If gFile = "" Or shn = "" Then Exit Sub
    bad = FiRead(gFile, shn, gV, gNR, gNC)
    If bad <> "" Then
        GiMsg "Nu am putut citi foaia: " & bad, False
        Exit Sub
    End If
    If keepHdr Then
        If IsNum(Gt("txt" & gP & "Hr")) Then h = CLng(ToD(Gt("txt" & gP & "Hr")))
        If h < 1 Or h >= gNR Then h = 0
    End If
    If h = 0 Then h = GiDetectHdr()
    If h < 1 Then h = 1
    gHr = h
    SetT "txt" & gP & "Hr", CStr(h)
    GiFillCombos
    GiGuessAll
    GiMsg "Titlurile sunt pe randul " & gHr & " (" & CStr(gNR - gHr) & " randuri sub ele). Verifica potrivirea coloanelor, apoi apasa Previzualizeaza.", True
End Sub

' primul rand cu cel putin doua titluri recunoscute; altfel primul rand cu cel putin 3 texte
Private Function GiDetectHdr() As Long
    Dim r As Long, c As Long, lim As Long, n As Long, hit As Long, s As String, t As String, k As Long, best As Long
    lim = gNR - 1
    If lim > 30 Then lim = 30
    For r = 1 To lim
        n = 0
        hit = 0
        For c = 1 To gNC
            s = GiTxt(r, c)
            If s <> "" Then
                If Not IsNum(Replace(s, " ", "")) Then n = n + 1
                t = FiTn(s)
                For k = 1 To gNF
                    If GiIsField(k, t) Then
                        hit = hit + 1
                        Exit For
                    End If
                Next k
            End If
        Next c
        If hit >= 2 Then
            GiDetectHdr = r
            Exit Function
        End If
        If best = 0 And n >= 3 Then best = r
    Next r
    GiDetectHdr = best
End Function

Private Sub GiFillCombos()
    Dim k As Long, c As Long, n As Long, h As String, old As Boolean
    old = busy
    busy = True
    ReDim gCol(0 To gNC + 1)
    For k = 1 To gNF
        Ctl("cbo" & gP & "M" & k).Clear
        Ctl("cbo" & gP & "M" & k).AddItem "(nu exista in fisier)"
    Next k
    If gNR > 0 And gHr > 0 Then
        For c = 1 To gNC
            h = GiTxt(gHr, c)
            If h <> "" Then
                n = n + 1
                gCol(n) = c
                If Len(h) > 40 Then h = Left$(h, 40) & "..."
                For k = 1 To gNF
                    Ctl("cbo" & gP & "M" & k).AddItem FiCol(c) & ": " & h
                Next k
            End If
        Next c
    End If
    For k = 1 To gNF
        Ctl("cbo" & gP & "M" & k).ListIndex = 0
    Next k
    busy = old
End Sub

Private Sub GiSetMap(ByVal k As Long, ByVal c As Long)
    Dim i As Long
    For i = 1 To Ctl("cbo" & gP & "M" & k).ListCount - 1
        If gCol(i) = c Then
            Ctl("cbo" & gP & "M" & k).ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

' intai titlul tinut minte de la importul anterior, apoi dupa cuvinte; o coloana o singura data
Private Sub GiGuessAll()
    Dim k As Long, c As Long, used As String, sv As String, cs As Collection
    Set cs = SetAll(0)
    used = ","
    For k = 1 To gNF
        sv = SetFrom(cs, LCase$(gP) & "_map" & k, "")
        If sv <> "" Then
            For c = 1 To gNC
                If FiTn(GiTxt(gHr, c)) = sv And InStr(used, "," & c & ",") = 0 Then
                    GiSetMap k, c
                    used = used & c & ","
                    Exit For
                End If
            Next c
        End If
    Next k
    For k = 1 To gNF
        If Ctl("cbo" & gP & "M" & k).ListIndex <= 0 Then
            For c = 1 To gNC
                If InStr(used, "," & c & ",") = 0 Then
                    If GiIsField(k, FiTn(GiTxt(gHr, c))) Then
                        GiSetMap k, c
                        used = used & c & ","
                        Exit For
                    End If
                End If
            Next c
        End If
    Next k
End Sub

Private Function GiIsField(ByVal k As Long, ByVal t As String) As Boolean
    If Trim$(t) = "" Then Exit Function
    Select Case gP
        Case "Ih": GiIsField = IhIsField(k, t)
        Case "Fx": GiIsField = FxIsField(k, t)
        Case "Bk": GiIsField = BkIsField(k, t)
    End Select
End Function

Public Sub GiReadMap()
    Dim k As Long, i As Long
    For k = 1 To gNF
        i = Ctl("cbo" & gP & "M" & k).ListIndex
        If i > 0 And i <= UBound(gCol) Then gMap(k) = gCol(i) Else gMap(k) = 0
    Next k
End Sub

' tine minte potrivirea (titlul coloanei) pentru importul urmator; nu si la tabelele din XML
Public Sub GiSaveMap()
    Dim k As Long
    If gFile = "" Then Exit Sub
    For k = 1 To gNF
        If gMap(k) > 0 Then
            SetPut 0, LCase$(gP) & "_map" & k, FiTn(GiTxt(gHr, gMap(k)))
        Else
            SetPut 0, LCase$(gP) & "_map" & k, ""
        End If
    Next k
End Sub

' panoul: pasul 1 (potrivire) sau pasul 2 (previzualizare)
Public Sub GiStep(ByVal two As Boolean)
    Ctl("fra" & gP & "A").Visible = Not two
    Ctl("fra" & gP & "B").Visible = two
End Sub

' data cu luna in litere: "24 Nov 26", "24 noiembrie 2026", "24-nov-2026"
Private Function GiParseDtW(ByVal s As String, ByRef d As Date) As Boolean
    Dim w() As String, mo As Long, y As Long, z As Long
    s = Norm(s)
    s = Replace(Replace(Replace(s, "-", " "), ".", " "), "/", " ")
    s = Application.WorksheetFunction.Trim(s)
    w = Split(s, " ")
    If UBound(w) < 2 Then Exit Function
    If Not (w(1) Like "[a-z][a-z][a-z]*") Then Exit Function
    If Not (w(0) Like "#" Or w(0) Like "##") Then Exit Function
    If Not (w(2) Like "##" Or w(2) Like "####") Then Exit Function
    mo = InStr("ianfebmaraprmaiiuniulaugsepoctnoidec", Left$(w(1), 3))
    If mo = 0 Then mo = InStr("janfebmaraprmayjunjulaugsepoctnovdec", Left$(w(1), 3))
    If mo = 0 Or (mo - 1) Mod 3 <> 0 Then Exit Function
    mo = (mo - 1) \ 3 + 1
    y = CLng(w(2))
    If y < 100 Then y = y + 2000
    z = CLng(w(0))
    If z < 1 Or z > 31 Then Exit Function
    d = DateSerial(y, mo, z)
    If Day(d) <> z Then Exit Function
    GiParseDtW = True
End Function

' ------------------------------------------------------------
'  Apartamentul ales de tine in previzualizare (importul de chitante, de citiri si extrasul bancar)
' ------------------------------------------------------------

' textul apartamentului: bloc/scara/numar nume
Public Function AptLbl(ByRef pv As Variant, ByVal r As Long) As String
    AptLbl = VS(pv, r, 3) & "/" & VS(pv, r, 4) & "/" & VS(pv, r, 5) & " " & Trim$(VS(pv, r, 6) & " " & VS(pv, r, 7))
End Function

' lista de alegere: "(nu se importa)", apoi apartamentele; sel = apartamentul de acum (0 = niciunul)
Public Sub AptCboFill(ByVal c As Object, ByRef pv As Variant, ByRef rws() As Long, ByVal m As Long, ByVal sel As Long)
    Dim j As Long
    c.Clear
    c.AddItem "(nu se importa)"
    For j = 1 To m
        c.AddItem AptLbl(pv, rws(j - 1))
    Next j
    If sel > 0 And sel <= m Then c.ListIndex = sel Else c.ListIndex = 0
End Sub

' alegerea pentru randul r din fisier: -1 = nu se importa, 0 = nicio alegere, k = apartamentul
Public Function ManGet(ByVal c As Collection, ByVal r As Long) As Long
    If c Is Nothing Then Exit Function
    On Error Resume Next
    ManGet = c("r" & CStr(r))
    On Error GoTo 0
End Function

Public Sub ManSet(ByRef c As Collection, ByVal r As Long, ByVal k As Long)
    If c Is Nothing Then Set c = New Collection
    On Error Resume Next
    c.Remove "r" & CStr(r)
    On Error GoTo 0
    c.Add k, "r" & CStr(r)
End Sub

' alegerile se sterg cand se schimba asociatia, fisierul sau foaia
Public Sub ManCheck(ByRef c As Collection, ByRef sig As String, ByVal newSig As String)
    If sig <> newSig Then
        Set c = Nothing
        sig = newSig
    End If
End Sub
