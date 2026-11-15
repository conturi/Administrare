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
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!QuitNow"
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
    If IsNumeric(v) Then CellD = CDbl(v)
End Function

Public Function IsNum(ByVal s As String) As Boolean
    Dim i As Long, ch As String, dots As Long, digs As Long
    s = Replace(Trim$(s), ",", ".")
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

Public Function ToD(ByVal s As String) As Double
    ToD = Val(Replace(Trim$(s), ",", "."))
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
    Blk = ws.Range(ws.Cells(1, 1), ws.Cells(n, 26)).Value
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
    If IsNumeric(x) Then VD = CDbl(x)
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
End Sub
