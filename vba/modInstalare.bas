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
    If vbp.Protection <> 0 Then
        MsgBox "Proiectul VBA este protejat cu parola. Deblocheaza-l in VBE si reincearca.", vbExclamation
        Exit Sub
    End If

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.Title = "Alege folderul cu fisierele mod*.bas si frmProprietari_cod.txt"
    If fd.Show <> -1 Then Exit Sub
    dirp = fd.SelectedItems(1)
    If Right$(dirp, 1) <> "\" Then dirp = dirp & "\"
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

    wb.Save
    MsgBox "Gata. Copie de siguranta: " & bak & vbCrLf & vbCrLf & _
           "Acum: Alt+F11 > selecteaza proiectul add-in-ului > Debug > Compile VBAProject." & vbCrLf & _
           "Daca apare o eroare, noteaza modulul si linia si trimite-mi-le.", vbInformation
End Sub
