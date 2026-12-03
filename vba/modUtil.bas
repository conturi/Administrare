Attribute VB_Name = "modUtil"
Option Explicit
Option Private Module

' ============================================================
'  Functii ajutatoare, validari, creare controale
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

Public Sub SaveData()
    On Error Resume Next
    If Not DbWb Is Nothing Then
        If Not DbWb.ReadOnly Then DbWb.Save
    End If
End Sub

Public Sub QuitExcel()
    On Error Resume Next
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!InchideRegistrul"
End Sub

' la Inchide: salveaza si inchide fisierul asociatiei si Registrul central; celelalte fisiere deschise raman.
' Excel se inchide doar daca nu mai ramane niciun alt fisier deschis.
Public Sub InchideRegistrul()
    Dim wb As Workbook, n As Long, nm As String
    On Error Resume Next
    nm = ""
    If Not DbWb Is Nothing Then
        nm = DbWb.Name
        DbWb.Save
    End If
    For Each wb In Application.Workbooks
        If Not wb.IsAddin And wb.Name <> nm And wb.Name <> ThisWorkbook.Name And UCase$(Left$(wb.Name, 8)) <> "PERSONAL" Then n = n + 1
    Next wb
    Application.DisplayAlerts = False
    If n = 0 Then
        Application.Quit
        Exit Sub
    End If
    If nm <> "" Then Workbooks(nm).Close False
    Set DbWb = Nothing
    Application.DisplayAlerts = True
    ThisWorkbook.Close False
End Sub

' ------------------------------------------------------------
'  Functii ajutatoare
' ------------------------------------------------------------

Public Function Ctl(ByVal nm As String) As Object
    Set Ctl = reg(nm)
End Function

Public Function Gt(ByVal nm As String) As String
    Gt = Trim$(CStr(Ctl(nm).Text))
End Function

Public Sub SetT(ByVal nm As String, ByVal v As String)
    Ctl(nm).Text = v
End Sub

Public Function WsA() As Worksheet
    Set WsA = DbWb.Worksheets(SH_A)
End Function

Public Function WsP() As Worksheet
    Set WsP = DbWb.Worksheets(SH_P)
End Function

Public Function LastRow(ByVal ws As Worksheet) As Long
    Dim r As Long
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If r < 1 Then r = 1
    LastRow = r
End Function

Public Function Norm(ByVal s As String) As String
    Dim f As Variant, t As Variant, i As Long
    f = Array(259, 226, 238, 537, 539, 351, 355, 258, 194, 206, 536, 538, 350, 354)
    t = Array("a", "a", "i", "s", "t", "s", "t", "a", "a", "i", "s", "t", "s", "t")
    s = LCase$(s)
    For i = 0 To UBound(f)
        s = Replace(s, ChrW(f(i)), t(i))
    Next i
    Norm = s
End Function

Public Function CellS(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim v As Variant
    v = ws.Cells(r, c).Value
    If IsError(v) Then
        CellS = ""
    ElseIf IsEmpty(v) Then
        CellS = ""
    Else
        CellS = Trim$(CStr(v))
    End If
End Function

Public Function CellD(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Double
    Dim v As Variant
    v = ws.Cells(r, c).Value
    CellD = 0
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    CellD = NumV(v)
End Function

' Valoare numerica dintr-o celula sau dintr-un text: textul "12,5" sau "12.5" inseamna 12.5
' (virgula si punctul sunt zecimale, oricare ar fi setarile Windows)
Public Function NumV(ByVal v As Variant) As Double
    Dim x As Double
    If NumOf(v, x) Then NumV = x
End Function

Public Function NumOf(ByVal v As Variant, ByRef x As Double) As Boolean
    Dim s As String, neg As Boolean
    x = 0
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        s = NumNorm(CStr(v))
        If s = "" Then Exit Function
        If Left$(s, 1) = "-" Then
            neg = True
            s = Mid$(s, 2)
        End If
        If IsNum(s) Then
            x = Val(s)
            If neg Then x = -x
            NumOf = True
        End If
    ElseIf VarType(v) = vbBoolean Then
        Exit Function
    ElseIf IsNumeric(v) Then
        x = CDbl(v)
        NumOf = True
    End If
End Function

Public Function IsNum(ByVal s As String) As Boolean
    Dim i As Long, ch As String, dots As Long, digs As Long
    s = NumNorm(s)
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "." Then
            dots = dots + 1
        ElseIf ch >= "0" And ch <= "9" Then
            digs = digs + 1
        Else
            Exit Function
        End If
    Next i
    IsNum = (dots <= 1 And digs > 0)
End Function

' Suma scrisa de utilizator -> text cu punct zecimal.
' Virgula si punctul inseamna ambele zecimale; daca apar amandoua (ex. 1.234,56 sau 1,234.56),
' ultimul semn este cel zecimal, celelalte sunt separatori de mii si se elimina.
Public Function NumNorm(ByVal s As String) As String
    Dim pc As Long, pd As Long, p As Long
    s = Replace(Replace(Trim$(s), Chr$(160), ""), " ", "")
    s = Replace(LCase$(s), "lei", "")
    pc = InStrRev(s, ",")
    pd = InStrRev(s, ".")
    If pc > 0 And pd > 0 Then
        If pc > pd Then p = pc Else p = pd
        s = Replace(Replace(Left$(s, p - 1), ",", ""), ".", "") & "." & Mid$(s, p + 1)
    Else
        s = Replace(s, ",", ".")
    End If
    NumNorm = s
End Function

' Luna afisata in litere: "Decembrie 2026" (niciodata 12.2026)
Public Function LunaTxt(ByVal d As Date) As String
    LunaTxt = MonRo(Month(d)) & " " & CStr(Year(d))
End Function

Public Function ToD(ByVal s As String) As Double
    ToD = Val(NumNorm(s))
End Function

'  Suma afisata intr-o casuta: mereu cu punct zecimal, indiferent de setarile Windows
Public Function NumTxt(ByVal x As Double, Optional ByVal fmt As String = "0.00") As String
    NumTxt = Replace(Format$(x, fmt), ",", ".")
End Function

Public Function PadNum(ByVal s As String) As String
    Dim i As Long, d As String, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            d = d & ch
        Else
            Exit For
        End If
    Next i
    PadNum = Right$("000000" & d, 6) & Mid$(s, Len(d) + 1)
End Function

Public Function Blk(ByVal ws As Worksheet, ByVal n As Long) As Variant
    Blk = ws.Range(ws.Cells(1, 1), ws.Cells(n, 30)).Value
End Function

Public Function VS(ByRef v As Variant, ByVal r As Long, ByVal c As Long) As String
    Dim x As Variant
    x = v(r, c)
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    VS = Trim$(CStr(x))
End Function

Public Function VD(ByRef v As Variant, ByVal r As Long, ByVal c As Long) As Double
    Dim x As Variant
    x = v(r, c)
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    VD = NumV(x)
End Function

Public Function SortKeyV(ByRef v As Variant, ByVal r As Long) As String
    SortKeyV = Norm(PadNum(VS(v, r, 3))) & "|" & Norm(PadNum(VS(v, r, 4))) & "|" & Norm(PadNum(VS(v, r, 5)))
End Function

Public Sub FastOn()
    If fastDepth = 0 Then
        calcPrev = Application.Calculation
        Application.ScreenUpdating = False
        Application.Calculation = xlCalculationManual
    End If
    fastDepth = fastDepth + 1
End Sub

Public Sub FastOff()
    If fastDepth > 0 Then fastDepth = fastDepth - 1
    If fastDepth = 0 Then FastReset
End Sub

Public Sub FastReset()
    fastDepth = 0
    If calcPrev <> 0 Then
        Application.Calculation = calcPrev
    Else
        Application.Calculation = xlCalculationAutomatic
    End If
    Application.ScreenUpdating = True
End Sub

Public Function SortKey(ByVal r As Long) As String
    Dim ws As Worksheet
    Set ws = WsP()
    SortKey = Norm(PadNum(CellS(ws, r, 3))) & "|" & Norm(PadNum(CellS(ws, r, 4))) & "|" & _
              Norm(PadNum(CellS(ws, r, 5)))
End Function

Public Sub Msg(ByVal s As String)
    Ctl("lblMsg").ForeColor = RGB(160, 0, 0)
    Ctl("lblMsg").Caption = s
End Sub

' ------------------------------------------------------------
'  Validari
' ------------------------------------------------------------

Public Function CnpOk(ByVal s As String) As Boolean
    Dim w As String, i As Long, tot As Long, ctrl As Long, mm As Long
    If Len(s) <> 13 Then Exit Function
    For i = 1 To 13
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    If Left$(s, 1) = "0" Then Exit Function
    mm = CLng(Mid$(s, 4, 2))
    If mm < 1 Or mm > 12 Then Exit Function
    w = "279146358279"
    For i = 1 To 12
        tot = tot + CLng(Mid$(s, i, 1)) * CLng(Mid$(w, i, 1))
    Next i
    ctrl = tot Mod 11
    If ctrl = 10 Then ctrl = 1
    CnpOk = (ctrl = CLng(Mid$(s, 13, 1)))
End Function

Public Function MailOk(ByVal s As String) As Boolean
    Dim p As Long
    If InStr(s, " ") > 0 Then Exit Function
    p = InStr(s, "@")
    If p < 2 Then Exit Function
    If InStr(p + 1, s, "@") > 0 Then Exit Function
    If InStr(p + 2, s, ".") = 0 Then Exit Function
    If Right$(s, 1) = "." Then Exit Function
    MailOk = True
End Function

Public Function CuiClean(ByVal s As String) As String
    Dim i As Long, ch As String, o As String
    s = UCase$(Trim$(s))
    If Left$(s, 2) = "RO" Then s = Mid$(s, 3)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then o = o & ch
    Next i
    CuiClean = o
End Function

' ------------------------------------------------------------
'  Interfata
' ------------------------------------------------------------

Public Function MkLbl(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.Label.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    reg.Add c, nm
    Set MkLbl = c
End Function

Public Function MkTxt(ByVal host As Object, ByVal nm As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.TextBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    reg.Add c, nm
    Set MkTxt = c
End Function

Public Function MkCbo(ByVal host As Object, ByVal nm As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                       ByVal editable As Boolean) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.ComboBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    If editable Then
        c.Style = 0
    Else
        c.Style = 2
    End If
    reg.Add c, nm
    Set MkCbo = c
End Function

Public Function MkChk(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.CheckBox.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    reg.Add c, nm
    Set MkChk = c
End Function

Public Function MkBtn(ByVal host As Object, ByVal nm As String, ByVal cap As String, _
                       ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = host.Controls.Add("Forms.CommandButton.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    reg.Add c, nm
    Set MkBtn = c
End Function

' ------------------------------------------------------------
'  Asociatii: lista, combo, cautare
' ------------------------------------------------------------

Public Sub ReloadAsCombo(ByVal filt As String, ByVal keepId As Long)
    Dim ws As Worksheet, r As Long, n As Long, hay As String, f As String, sel As Long
    Set ws = WsA()
    f = Norm(filt)
    n = LastRow(ws)
    ReDim asId(0 To 0)
    asN = 0
    sel = -1
    Ctl("cboAs").Clear
    For r = 2 To n
        If CellS(ws, r, 1) <> "" Then
            hay = Norm(CellS(ws, r, 2) & " " & CellS(ws, r, 3) & " " & CellS(ws, r, 5))
            If f = "" Or InStr(hay, f) > 0 Then
                ReDim Preserve asId(0 To asN)
                asId(asN) = CLng(ws.Cells(r, 1).Value)
                Ctl("cboAs").AddItem CellS(ws, r, 2) & "  (CUI " & CellS(ws, r, 3) & ")"
                If asId(asN) = keepId Then sel = asN
                asN = asN + 1
            End If
        End If
    Next r
    If sel >= 0 Then
        Ctl("cboAs").ListIndex = sel
    ElseIf asN = 1 Then
        Ctl("cboAs").ListIndex = 0
    End If
    AsInfoRefresh
End Sub

' numele asociatiei in lucru, afisat jos in mijloc (doar informare)
Public Sub AsInfoRefresh()
    Dim s As String
    On Error Resume Next
    s = Trim$(CStr(Ctl("cboAs").Text))
    If s = "" Then s = "nicio asociatie aleasa"
    Ctl("lblAsLucru").Caption = "Asociatia in lucru: " & s
    On Error GoTo 0
End Sub

' ============================================================
'  Citirea fisierelor externe (Excel / CSV) - comuna pentru importuri
' ============================================================

' text curat dintr-o celula citita (numerele intregi fara zecimale, spatii multiple reduse)
Public Function FiTxt(ByRef v As Variant, ByVal nr As Long, ByVal nc As Long, ByVal r As Long, ByVal c As Long) As String
    Dim x As Variant, s As String
    If c <= 0 Or c > nc Or r <= 0 Or r > nr Then Exit Function
    x = v(r, c)
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then Exit Function
    Select Case VarType(x)
        Case vbDouble, vbInteger, vbLong, vbSingle, vbCurrency, vbDecimal
            If Abs(CDbl(x) - Int(CDbl(x))) < 0.0000001 Then
                s = Format$(CDbl(x), "0")
            Else
                s = Replace(CStr(x), ",", ".")
            End If
        Case vbDate
            s = Format$(x, "dd.mm.yyyy")
        Case Else
            s = CStr(x)
    End Select
    s = Replace(s, Chr$(160), " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbTab, " ")
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    FiTxt = s
End Function

' 0 = gol, 1 = numar, 2 = nu e numar ("lei" si "mc" se ignora)
Public Function FiNum(ByRef v As Variant, ByVal nr As Long, ByVal nc As Long, ByVal r As Long, ByVal c As Long, ByRef x As Double) As Long
    Dim y As Variant, s As String, neg As Boolean
    x = 0
    If c <= 0 Or c > nc Or r <= 0 Or r > nr Then Exit Function
    y = v(r, c)
    If IsError(y) Then
        FiNum = 2
        Exit Function
    End If
    If IsEmpty(y) Then Exit Function
    Select Case VarType(y)
        Case vbDouble, vbInteger, vbLong, vbSingle, vbCurrency, vbDecimal
            x = CDbl(y)
            FiNum = 1
            Exit Function
    End Select
    s = FiTxt(v, nr, nc, r, c)
    If s = "" Then Exit Function
    neg = (Left$(s, 1) = "-")
    If neg Then s = Mid$(s, 2)
    s = Replace(LCase$(s), "lei", "")
    s = Replace(s, "mc", "")
    s = Replace(s, " ", "")
    If IsNum(s) Then
        x = ToD(s)
        If neg Then x = -x
        FiNum = 1
    Else
        FiNum = 2
    End If
End Function

' litera coloanei (1 = A, 27 = AA)
Public Function FiCol(ByVal c As Long) As String
    Dim s As String, n As Long
    n = c
    Do While n > 0
        s = Chr$(65 + (n - 1) Mod 26) & s
        n = (n - 1) \ 26
    Loop
    FiCol = s
End Function

' titlu normalizat, cu spatii la capete: " suma incasata lei "
Public Function FiTn(ByVal s As String) As String
    Dim ch As Variant
    s = Norm(s)
    For Each ch In Array(".", ",", "[", "]", "(", ")", "/", ":", "_", "-")
        s = Replace(s, CStr(ch), " ")
    Next ch
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    FiTn = " " & Trim$(s) & " "
End Function

' citeste o foaie dintr-un fisier extern (doar citire, fara macrocomenzi); intoarce "" sau eroarea
Public Function FiRead(ByVal fl As String, ByVal shn As String, ByRef v As Variant, ByRef nr As Long, ByRef nc As Long) As String
    Dim wb As Workbook, ws As Worksheet, ev As Boolean, sec As Long
    ev = Application.EnableEvents
    sec = Application.AutomationSecurity
    Application.EnableEvents = False
    Application.AutomationSecurity = 3
    Application.ScreenUpdating = False
    On Error GoTo eh
    Set wb = Workbooks.Open(fl, 0, True)
    Set ws = wb.Worksheets(shn)
    nr = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    nc = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If nr > 3000 Then nr = 3000
    If nc > 80 Then nc = 80
    If nr < 2 Then nr = 2
    If nc < 2 Then nc = 2
    v = ws.Range(ws.Cells(1, 1), ws.Cells(nr, nc)).Value
    wb.Close False
    Set wb = Nothing
    GoTo fin
eh:
    FiRead = Err.Description
    If FiRead = "" Then FiRead = "eroare necunoscuta"
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
fin:
    On Error Resume Next
    Application.EnableEvents = ev
    Application.AutomationSecurity = sec
    Application.ScreenUpdating = True
    DbWb.Activate
    On Error GoTo 0
    If FiRead <> "" Then nr = 0
End Function
