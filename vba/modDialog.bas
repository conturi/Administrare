Attribute VB_Name = "modDialog"
Option Explicit
Option Private Module
' ============================================================
'  Ferestrele de mesaj, de intrebare si de alegere a fisierului, cu butoanele in romana.
'  MsgBox, InputBox si GetOpenFilename au butoanele in limba Windows (de exemplu Yes / No / Cancel / Open).
'  Un hook WH_CBT prinde fereastra cand se activeaza si rescrie textele butoanelor:
'  OK, Anuleaza, Da, Nu, Abandoneaza, Reincearca, Ignora, Ajutor, Deschide.
'  In cod se folosesc MsgRo / InputRo / OpenFileRo in loc de MsgBox / InputBox / GetOpenFilename.
' ============================================================

#If VBA7 Then
Private Declare PtrSafe Function SetWindowsHookExA Lib "user32" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As LongPtr) As Long
Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hHook As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare PtrSafe Function SetDlgItemTextW Lib "user32" (ByVal hDlg As LongPtr, ByVal nIDDlgItem As Long, ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Function GetDlgItem Lib "user32" (ByVal hDlg As LongPtr, ByVal nIDDlgItem As Long) As LongPtr
Private Declare PtrSafe Function GetClassNameA Lib "user32" (ByVal hWnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function EnumChildWindows Lib "user32" (ByVal hWndParent As LongPtr, ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal cch As Long) As Long
Private Declare PtrSafe Function SetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private dlgHook As LongPtr
Private dlgWnd As LongPtr
Private dlgTimer As LongPtr
#Else
Private Declare Function SetWindowsHookExA Lib "user32" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long
Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
Private Declare Function SetDlgItemTextW Lib "user32" (ByVal hDlg As Long, ByVal nIDDlgItem As Long, ByVal lpString As Long) As Long
Private Declare Function GetDlgItem Lib "user32" (ByVal hDlg As Long, ByVal nIDDlgItem As Long) As Long
Private Declare Function GetClassNameA Lib "user32" (ByVal hWnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Private Declare Function EnumChildWindows Lib "user32" (ByVal hWndParent As Long, ByVal lpEnumFunc As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowTextW Lib "user32" (ByVal hWnd As Long, ByVal lpString As Long, ByVal cch As Long) As Long
Private Declare Function SetWindowTextW Lib "user32" (ByVal hWnd As Long, ByVal lpString As Long) As Long
Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
Private dlgHook As Long
Private dlgWnd As Long
Private dlgTimer As Long
#End If

Private Const WH_CBT As Long = 5
Private Const HCBT_ACTIVATE As Long = 5
Private Const DLG_TITLU As String = "Registru proprietari"
Private dlgOkTxt As String       ' textul butonului OK (Deschide la alegerea fisierului)

' ---- hook ----
#If VBA7 Then
Private Function DlgCbt(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
#Else
Private Function DlgCbt(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
#End If
    Dim cls As String, n As Long
    If nCode = HCBT_ACTIVATE Then
        cls = String$(64, vbNullChar)
        n = GetClassNameA(wParam, cls, 64)
        cls = Left$(cls, n)
        If cls = "#32770" Then
            DlgTxt wParam, 1, dlgOkTxt
            DlgTxt wParam, 2, "Anuleaza"
            DlgTxt wParam, 3, "Abandoneaza"
            DlgTxt wParam, 4, "Reincearca"
            DlgTxt wParam, 5, "Ignora"
            DlgTxt wParam, 6, "Da"
            DlgTxt wParam, 7, "Nu"
            DlgTxt wParam, 9, "Ajutor"
            ' etichetele ferestrei de alegere a fisierului (Nume fisier, Instrumente, Deschide) apar dupa
            ' activare, iar butonul Deschide isi reface textul: le traduce un temporizator cat timp e deschisa
            EnumChildWindows wParam, AddressOf DlgChild, 0
            If dlgOkTxt = "Deschide" Then
                dlgWnd = wParam
                If dlgTimer = 0 Then dlgTimer = SetTimer(0, 0, 150, AddressOf DlgTick)
            End If
            DlgOff
        End If
    End If
    DlgCbt = CallNextHookEx(dlgHook, nCode, wParam, lParam)
End Function

#If VBA7 Then
Private Sub DlgTick(ByVal h As LongPtr, ByVal m As Long, ByVal id As LongPtr, ByVal t As Long)
#Else
Private Sub DlgTick(ByVal h As Long, ByVal m As Long, ByVal id As Long, ByVal t As Long)
#End If
    On Error Resume Next
    If dlgWnd = 0 Then
        DlgTickOff
    ElseIf IsWindow(dlgWnd) = 0 Then
        DlgTickOff
    Else
        EnumChildWindows dlgWnd, AddressOf DlgChild, 0
    End If
End Sub

Private Sub DlgTickOff()
    If dlgTimer <> 0 Then
        KillTimer 0, dlgTimer
        dlgTimer = 0
    End If
    dlgWnd = 0
End Sub

' traduce textele in engleza ale controalelor din fereastra
#If VBA7 Then
Private Function DlgChild(ByVal h As LongPtr, ByVal lp As LongPtr) As Long
#Else
Private Function DlgChild(ByVal h As Long, ByVal lp As Long) As Long
#End If
    Dim s As String, n As Long, r As String
    s = String$(128, vbNullChar)
    n = GetWindowTextW(h, StrPtr(s), 128)
    s = Left$(s, n)
    Select Case LCase$(Replace(s, "&", ""))
        Case "file name:": r = "&Fisier:"
        Case "folder:": r = "&Folder:"
        Case "folder name:": r = "&Folder:"
        Case "tools": r = "Ins&trumente"
        Case "open": r = "&Deschide"
        Case "cancel": r = "Anuleaza"
        Case "save": r = "&Salveaza"
        Case "select folder": r = "&Alege folderul"
        Case Else: r = ""
    End Select
    If r <> "" And r <> s Then SetWindowTextW h, StrPtr(r)
    DlgChild = 1
End Function

#If VBA7 Then
Private Sub DlgTxt(ByVal h As LongPtr, ByVal id As Long, ByVal s As String)
#Else
Private Sub DlgTxt(ByVal h As Long, ByVal id As Long, ByVal s As String)
#End If
    If GetDlgItem(h, id) <> 0 Then SetDlgItemTextW h, id, StrPtr(s)
End Sub

Private Sub DlgOn(ByVal okTxt As String)
    DlgOff
    dlgOkTxt = okTxt
    dlgHook = SetWindowsHookExA(WH_CBT, AddressOf DlgCbt, 0, GetCurrentThreadId())
End Sub

Private Sub DlgOff()
    If dlgHook <> 0 Then
        UnhookWindowsHookEx dlgHook
        dlgHook = 0
    End If
End Sub

' ---- inlocuitori ----
Public Function MsgRo(ByVal Prompt As String, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, Optional ByVal Title As String = "") As VbMsgBoxResult
    If Title = "" Then Title = DLG_TITLU
    DlgOn "OK"
    On Error GoTo Gata
    MsgRo = MsgBox(Prompt, Buttons, Title)
Gata:
    DlgOff
End Function

Public Function InputRo(ByVal Prompt As String, Optional ByVal Title As String = "", Optional ByVal Default As String = "") As String
    If Title = "" Then Title = DLG_TITLU
    DlgOn "OK"
    On Error GoTo Gata
    InputRo = InputBox(Prompt, Title, Default)
Gata:
    DlgOff
End Function

' alegerea unui fisier; intoarce False daca nu s-a ales nimic, altfel calea
' (sau, cu multe = True, un tablou 1..n de cai), ca GetOpenFilename.
' filtru: "Descriere (*.a;*.b),*.a;*.b" (perechi descriere, tipuri despartite prin virgula)
Public Function OpenFileRo(ByVal filtru As String, ByVal titlu As String, Optional ByVal multe As Boolean = False) As Variant
    Dim fd As Object, p() As String, i As Long, a() As String
    OpenFileRo = False
    On Error GoTo Gata
    Set fd = Application.FileDialog(3)          ' msoFileDialogFilePicker
    fd.Title = titlu
    fd.ButtonName = "Deschide"
    fd.AllowMultiSelect = multe
    fd.Filters.Clear
    p = Split(filtru, ",")
    For i = 0 To UBound(p) - 1 Step 2
        fd.Filters.Add p(i), p(i + 1)
    Next i
    DlgOn "Deschide"
    If fd.Show = -1 Then
        If multe Then
            ReDim a(1 To fd.SelectedItems.Count)
            For i = 1 To fd.SelectedItems.Count
                a(i) = fd.SelectedItems(i)
            Next i
            OpenFileRo = a
        ElseIf fd.SelectedItems.Count > 0 Then
            OpenFileRo = fd.SelectedItems(1)
        End If
    End If
Gata:
    DlgTickOff
    DlgOff
End Function
