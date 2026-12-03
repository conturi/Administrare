Attribute VB_Name = "modCalendar"
Option Explicit
' ============================================================
'  Calendar pentru casutele de data: dublu click (sau F4) pe o casuta de data deschide fereastra Calendar;
'  click pe o zi scrie data in casuta, in formatul zz.ll.aaaa.
'  Datele se pot scrie si de mana: zz.ll.aaaa, zz/ll/aaaa, zz,ll,aaaa sau zz-ll-aaaa (ParseDt).
' ============================================================

Private calEv As Collection
Private calTarget As String
Private calMonth As Date
Private Const CAL_W As Single = 44     ' latimea unei zile
Private Const CAL_H As Single = 18     ' inaltimea unui rand

' casutele care primesc o data
Public Function CalDateBoxes() As Variant
    CalDateBoxes = Array("txtAoData", "txtCoData", "txtCoDr", "txtDbtD", "txtDcSitD", "txtDpData", "txtFaAfis", "txtFaData", _
        "txtFaScad", "txtFpData", "txtFzD1", "txtFzD2", "txtIhData", "txtInData", "txtMdAt", "txtMdCaz", "txtMdIn", "txtMdSf", _
        "txtPaData", "txtPcAgDt", "txtPcData", "txtPcIni", "txtPcReges", "txtPcSf", "txtPeDa", "txtPeDi", "txtPlData", _
        "txtPvConv", "txtPvData", "txtPvHot", "txtRrD1", "txtRrD2", "txtVzData")
End Function

Private Function HasCtl(ByVal nm As String) As Boolean
    Dim o As Object
    On Error Resume Next
    Set o = Ctl(nm)
    HasCtl = Not (o Is Nothing)
    On Error GoTo 0
End Function

Private Sub EvAdd(ByVal o As Object, ByVal kind As String)
    Dim e As clsDataEv
    Set e = New clsDataEv
    Select Case kind
        Case "tb": Set e.tb = o
        Case "lb": Set e.lb = o
        Case "bt": Set e.bt = o
    End Select
    calEv.Add e
End Sub

' construieste fereastra Calendar (o data, la deschiderea formularului) si leaga casutele de data
Public Sub CalBuild(ByVal host As Object)
    Dim f As Object, c As Object, i As Long, j As Long, nm As Variant, zile As Variant, w As Single
    Set calEv = New Collection
    w = CAL_W * 7 + 8
    Set f = host.Controls.Add("Forms.Frame.1", "frCal", True)
    f.Caption = ""
    f.Width = w + 4
    f.Height = 26 + 16 + CAL_H * 6 + 34
    f.BackColor = RGB(255, 255, 255)
    f.BorderStyle = 1
    f.SpecialEffect = 0
    reg.Add f, "frCal"
    Set c = MkBtn(f, "btnCalPrev", "<", 4, 3, 26, 20)
    c.Tag = "-1"
    EvAdd c, "bt"
    Set c = MkLbl(f, "lblCalLuna", "", 34, 6, w - 68, 14)
    c.Font.Bold = True
    c.TextAlign = 2
    Set c = MkBtn(f, "btnCalNext", ">", w - 30, 3, 26, 20)
    c.Tag = "+1"
    EvAdd c, "bt"
    zile = Array("Luni", "Marti", "Miercuri", "Joi", "Vineri", "Sambata", "Duminica")
    For j = 0 To 6
        Set c = MkLbl(f, "lbCalZ" & j, CStr(zile(j)), 4 + j * CAL_W, 27, CAL_W, 12)
        c.TextAlign = 2
        c.ForeColor = RGB(80, 80, 80)
    Next j
    For i = 0 To 5
        For j = 0 To 6
            Set c = MkLbl(f, "lbCalD" & (i * 7 + j), "", 4 + j * CAL_W, 41 + i * CAL_H, CAL_W - 2, CAL_H - 2)
            c.TextAlign = 2
            c.Font.Size = 9
            c.BorderStyle = 0
            EvAdd c, "lb"
        Next j
    Next i
    Set c = MkBtn(f, "btnCalAzi", "Azi", 4, 45 + CAL_H * 6, 80, 22)
    c.Tag = "azi"
    EvAdd c, "bt"
    Set c = MkBtn(f, "btnCalX", "Inchide", w - 84, 45 + CAL_H * 6, 80, 22)
    c.Tag = "x"
    EvAdd c, "bt"
    f.Visible = False
    For Each nm In CalDateBoxes()
        If HasCtl(CStr(nm)) Then
            EvAdd Ctl(CStr(nm)), "tb"
            If Ctl(CStr(nm)).ControlTipText = "" Then Ctl(CStr(nm)).ControlTipText = "Dublu clic (sau F4) pentru calendar"
        End If
    Next nm
End Sub

' pozitia casutei fata de formular (suma pozitiilor ramelor care o contin)
Private Sub AbsPos(ByVal o As Object, ByRef x As Single, ByRef y As Single)
    Dim p As Object
    x = o.Left
    y = o.Top
    On Error GoTo gata
    Set p = o.Parent
    Do While Not p Is Nothing
        If TypeName(p) = "Frame" Or TypeName(p) = "Page" Or TypeName(p) = "MultiPage" Then
            If TypeName(p) <> "Page" Then
                x = x + p.Left
                y = y + p.Top
            End If
            If TypeName(p) = "Frame" Then
                x = x - p.ScrollLeft
                y = y - p.ScrollTop
            ElseIf TypeName(p) = "MultiPage" Then
                y = y + 18
            End If
            Set p = p.Parent
        Else
            Exit Do
        End If
    Loop
gata:
End Sub

Public Sub CalOpen(ByVal nm As String)
    Dim d As Date, f As Object, tb As Object, x As Single, y As Single, host As Object
    Set tb = Ctl(nm)
    If Not tb.Enabled Or tb.Locked Then Exit Sub
    calTarget = nm
    If ParseDt(tb.Text, d) Then
        calMonth = DateSerial(Year(d), Month(d), 1)
    Else
        calMonth = DateSerial(Year(Date), Month(Date), 1)
    End If
    Set f = Ctl("frCal")
    Set host = f.Parent
    AbsPos tb, x, y
    y = y + tb.Height + 2
    If y + f.Height > host.InsideHeight - 4 Then y = y - tb.Height - f.Height - 4
    If y < 2 Then y = 2
    If x + f.Width > host.InsideWidth - 4 Then x = host.InsideWidth - f.Width - 4
    If x < 2 Then x = 2
    f.Left = x
    f.Top = y
    CalRender
    f.Visible = True
    f.ZOrder 0
End Sub

Private Sub CalRender()
    Dim d0 As Date, d As Date, i As Long, c As Object, sel As Date, hasSel As Boolean
    hasSel = ParseDt(Ctl(calTarget).Text, sel)
    Ctl("lblCalLuna").Caption = LunaTxt(calMonth)
    d0 = calMonth - (Weekday(calMonth, vbMonday) - 1)
    For i = 0 To 41
        d = d0 + i
        Set c = Ctl("lbCalD" & i)
        c.Caption = CStr(Day(d))
        c.Tag = Format$(d, "dd.mm.yyyy")
        c.ForeColor = IIf(Month(d) = Month(calMonth), RGB(0, 0, 0), RGB(170, 170, 170))
        c.Font.Bold = (d = Date)
        If hasSel And d = sel Then
            c.BackColor = RGB(255, 230, 150)
            c.BackStyle = 1
        Else
            c.BackStyle = 0
        End If
    Next i
End Sub

Public Sub CalNav(ByVal t As String)
    Select Case t
        Case "-1": calMonth = DateSerial(Year(calMonth), Month(calMonth) - 1, 1)
        Case "+1": calMonth = DateSerial(Year(calMonth), Month(calMonth) + 1, 1)
        Case "azi"
            CalPick Format$(Date, "dd.mm.yyyy")
            Exit Sub
        Case "x"
            Ctl("frCal").Visible = False
            Exit Sub
    End Select
    CalRender
End Sub

Public Sub CalPick(ByVal t As String)
    Dim tb As Object
    If calTarget = "" Or t = "" Then Exit Sub
    Ctl("frCal").Visible = False
    Set tb = Ctl(calTarget)
    tb.Text = t
    On Error Resume Next
    tb.SetFocus
    On Error GoTo 0
End Sub

Public Sub CalHide()
    On Error Resume Next
    Ctl("frCal").Visible = False
End Sub
