Attribute VB_Name = "Module1"
Option Explicit

Public DbWb As Workbook
Public DelPath As String

Public Function CentralDir() As String
    CentralDir = ThisWorkbook.Path & "\"
End Function

Public Sub ShowForm(ByVal wb As Workbook)
    Dim f As Object
    For Each f In VBA.UserForms
        If f.Name = "frmProprietari" Then Unload f
    Next f
    Set DbWb = wb
    frmProprietari.Show vbModeless
End Sub

Public Sub SwitchTo(ByVal wb As Workbook)
    Set DbWb = wb
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!ReShow"
End Sub

Public Sub ReShow()
    ShowForm DbWb
End Sub

Public Sub DoDeleteDb()
    Dim wb As Workbook, sh As Object, lk As Object, dsk As String, f As String, lst As String, v As Variant, k As Long, n As Long
    On Error Resume Next
    Application.DisplayAlerts = False
    For Each wb In Application.Workbooks
        If LCase$(wb.FullName) = LCase$(DelPath) Then wb.Close False
    Next wb
    Kill DelPath
    Set sh = CreateObject("WScript.Shell")
    dsk = sh.SpecialFolders("Desktop")
    f = Dir(dsk & "\*.lnk")
    Do While f <> ""
        lst = lst & f & "|"
        f = Dir()
    Loop
    v = Split(lst, "|")
    For k = 0 To UBound(v)
        If v(k) <> "" Then
            Set lk = sh.CreateShortcut(dsk & "\" & v(k))
            If LCase$(lk.TargetPath) = LCase$(DelPath) Then Kill dsk & "\" & v(k)
        End If
    Next k
    n = 0
    For Each wb In Application.Workbooks
        If Not wb.IsAddin Then n = n + 1
    Next wb
    If n = 0 Then Application.Quit
End Sub

Public Sub QuitNow()
    Dim wb As Workbook, ok As Boolean
    On Error Resume Next
    If Not DbWb Is Nothing Then DbWb.Save
    ok = True
    For Each wb In Application.Workbooks
        If Not wb.Saved And Not wb.IsAddin And wb.Path <> "" Then
            If wb.Name <> DbWb.Name And UCase$(Left$(wb.Name, 8)) <> "PERSONAL" Then ok = False
        End If
    Next wb
    If ok Then
        Application.DisplayAlerts = False
        Application.Quit
    End If
End Sub
