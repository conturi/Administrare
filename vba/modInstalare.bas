Attribute VB_Name = "modInstalare"
Option Explicit

' ============================================================
'  Instalare refactorizare Registru_Central.xlam
'  Se importa intr-un registru GOL (nu in add-in) si se ruleaza
'  InstaleazaRefactorizarea. Cerinte:
'   - Registru_Central.xlam deschis/incarcat, formularul inchis
'   - File > Options > Trust Center > Trust Center Settings >
'     Macro Settings > bifat "Trust access to the VBA project object model"
' ============================================================

Private Const ADDIN As String = "Registru_Central.xlam"
Private Const FORM As String = "frmProprietari"

Public Sub InstaleazaRefactorizarea()
    Dim wb As Workbook, vbp As Object, fd As FileDialog, dirp As String, f As String
    Dim bak As String, n As Long, cm As Object, comp As Object, nm As String

    On Error Resume Next
    Set wb = Workbooks(ADDIN)
    On Error GoTo 0
    If wb Is Nothing Then
        MsgBox "Deschide mai intai " & ADDIN & " (sau incarca add-in-ul).", vbExclamation
        Exit Sub
    End If
    On Error Resume Next
    Set vbp = wb.VBProject
    n = vbp.VBComponents.Count
    If Err.Number <> 0 Then
        On Error GoTo 0
        MsgBox "Nu am acces la proiectul VBA." & vbCrLf & _
               "Bifeaza: Trust Center > Macro Settings > Trust access to the VBA project object model.", vbExclamation
        Exit Sub
    End If
    On Error GoTo 0
    ' deschis doar in citire (de exemplu inca folosit de o asociatie): il facem modificabil, altfel salvarea nu merge
    If wb.ReadOnly Then
        On Error Resume Next
        wb.ChangeFileAccess xlReadWrite
        On Error GoTo 0
    End If
    If vbp.Protection <> 0 Then
        MsgBox "Proiectul VBA este protejat cu parola. Deblocheaza-l in VBE si reincearca.", vbExclamation
        Exit Sub
    End If

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "Alege folderul cu fisierele mod*.bas si frmProprietari_cod.txt"
    fd.ButtonName = "Alege folderul"
    If fd.Show <> -1 Then Exit Sub
    dirp = fd.SelectedItems(1)
    If Right$(dirp, 1) <> "\" Then dirp = dirp & "\"
    ' add-in-ul deschis trebuie sa fie cel din folderul ales (altfel instalarea ar merge in alt fisier)
    If LCase$(wb.Path & "\") <> LCase$(dirp) Then
        MsgBox "Add-in-ul deschis acum este din alt folder:" & vbCrLf & wb.FullName & vbCrLf & vbCrLf & _
               "Inchide-l (Workbooks(""" & ADDIN & """).Close False), deschide " & dirp & ADDIN & " si reia instalarea.", vbExclamation
        Exit Sub
    End If
    If Dir(dirp & "frmProprietari_cod.txt") = "" Or Dir(dirp & "modStare.bas") = "" Then
        MsgBox "In folder lipsesc frmProprietari_cod.txt / modStare.bas.", vbExclamation
        Exit Sub
    End If

    ' 1) copie de siguranta langa add-in
    bak = wb.Path & "\Registru_Central_backup_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlam"
    wb.SaveCopyAs bak

    ' 2) inchide formularul daca e deschis
    Dim uf As Object
    For Each uf In VBA.UserForms
        If uf.Name = FORM Then Unload uf
    Next uf

    ' 3) importa modulele (inlocuieste versiunile vechi cu acelasi nume)
    f = Dir(dirp & "mod*.bas")
    Do While f <> ""
        nm = Left$(f, Len(f) - 4)
        If LCase$(nm) <> "modinstalare" Then
            Set comp = Nothing
            On Error Resume Next
            Set comp = vbp.VBComponents(nm)
            On Error GoTo 0
            If Not comp Is Nothing Then vbp.VBComponents.Remove comp
            vbp.VBComponents.Import dirp & f
            n = n + 1
        End If
        f = Dir()
    Loop
    ' 3b) importa clasele (cls*.cls)
    f = Dir(dirp & "cls*.cls")
    Do While f <> ""
        nm = Left$(f, Len(f) - 4)
        Set comp = Nothing
        On Error Resume Next
        Set comp = vbp.VBComponents(nm)
        On Error GoTo 0
        If Not comp Is Nothing Then vbp.VBComponents.Remove comp
        vbp.VBComponents.Import dirp & f
        n = n + 1
        f = Dir()
    Loop

    ' 4) inlocuieste codul formularului (controalele/designerul raman neatinse)
    Set cm = vbp.VBComponents(FORM).CodeModule
    cm.DeleteLines 1, cm.CountOfLines
    cm.AddFromFile dirp & "frmProprietari_cod.txt"
    ' AddFromFile poate lasa doua "Option Explicit" daca VBE adauga automat unul
    Dim i As Long, seen As Boolean
    For i = cm.CountOfDeclarationLines To 1 Step -1
        If Trim$(cm.Lines(i, 1)) = "Option Explicit" Then
            If seen Then cm.DeleteLines i, 1 Else seen = True
        End If
    Next i

    ' 5) foaia ascunsa TEXTE cu textele comune
    If Dir(dirp & "texte.txt") <> "" Then
        n = IncarcaTexte(wb, dirp & "texte.txt")
    Else
        n = 0
        MsgBox "Lipseste texte.txt din folder - foaia TEXTE nu a fost creata.", vbExclamation
    End If

    wb.Save
    MsgBox "Gata. Texte comune incarcate: " & n & vbCrLf & _
           "Copie de siguranta: " & bak & vbCrLf & vbCrLf & _
           "Acum: Alt+F11 > selecteaza proiectul add-in-ului > Debug > Compile VBAProject." & vbCrLf & _
           "Daca apare o eroare, noteaza modulul si linia si trimite-mi-le.", vbInformation
End Sub

' Citeste texte.txt (CHEIE<TAB>PROCEDURA<TAB>TEXT cu \n \r \t \\) in foaia TEXTE a add-in-ului.
' Randurile noi se scriu ca Alt+Enter (vbLf); TextC le transforma inapoi in vbCrLf.
Private Function IncarcaTexte(ByVal wb As Workbook, ByVal fp As String) As Long
    Dim ws As Worksheet, fnum As Integer, ln As String, p As Variant, r As Long, wasAddin As Boolean
    wasAddin = wb.IsAddin
    wb.IsAddin = False
    On Error Resume Next
    Set ws = wb.Worksheets("TEXTE")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "TEXTE"
    End If
    ws.Visible = xlSheetVisible
    ws.Cells.Clear
    ws.Range("A1:C1").Value = Array("Cheie (nu o modifica)", "Folosit in procedura", "Text comun (Alt+Enter = rand nou)")
    ws.Range("A1:C1").Font.Bold = True
    r = 1
    fnum = FreeFile
    Open fp For Input As #fnum
    Do While Not EOF(fnum)
        Line Input #fnum, ln
        If Len(ln) > 0 Then
            p = Split(ln, vbTab, 3)
            If UBound(p) = 2 Then
                r = r + 1
                ws.Cells(r, 1).Value = "'" & p(0)
                ws.Cells(r, 2).Value = "'" & p(1)
                ws.Cells(r, 3).Value = "'" & Replace(Unesc(CStr(p(2))), vbCrLf, vbLf)
            End If
        End If
    Loop
    Close #fnum
    ws.Columns(1).ColumnWidth = 26
    ws.Columns(2).ColumnWidth = 24
    ws.Columns(3).ColumnWidth = 120
    ws.Columns(3).WrapText = True
    ws.Rows.AutoFit
    ws.Visible = xlSheetVeryHidden
    wb.IsAddin = wasAddin Or LCase$(Right$(wb.Name, 5)) = ".xlam"
    IncarcaTexte = r - 1
End Function

Private Function Unesc(ByVal s As String) As String
    Dim i As Long, ch As String, o As String
    i = 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = "\" And i < Len(s) Then
            Select Case Mid$(s, i + 1, 1)
                Case "n": o = o & vbLf
                Case "r": o = o & vbCr
                Case "t": o = o & vbTab
                Case Else: o = o & Mid$(s, i + 1, 1)
            End Select
            i = i + 2
        Else
            o = o & ch
            i = i + 1
        End If
    Loop
    Unesc = o
End Function
