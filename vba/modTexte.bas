Attribute VB_Name = "modTexte"
Option Explicit
Option Private Module

' ============================================================
'  Textele lungi comune (documente, mesaje, explicatii) stau in foaia
'  TEXTE a add-in-ului (foaie ascunsa, aceeasi pentru toate asociatiile).
'  Coloane: A = cheie, B = procedura care o foloseste, C = text.
'  In cod: TextC("CHEIE"). Randurile noi din celula (Alt+Enter) devin vbCrLf.
'
'  Ca sa editezi textele: in VBE pune cursorul in TexteArata si apasa F5,
'  modifica foaia TEXTE, apoi ruleaza la fel TexteAscunde (salveaza add-in-ul).
' ============================================================

Public Const SH_TX As String = "TEXTE"
Private txC As Collection
Private txWarn As Boolean

Public Function TextC(ByVal k As String) As String
    Dim s As String
    If txC Is Nothing Then TextLoad
    On Error Resume Next
    s = txC(k)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        If Not txWarn Then
            txWarn = True
            MsgBox "Lipseste textul '" & k & "' din foaia " & SH_TX & " a add-in-ului." & vbCrLf & _
                   "Reinstaleaza textele (InstaleazaRefactorizarea) sau adauga cheia in foaie.", vbExclamation
        End If
        TextC = "[text lipsa: " & k & "]"
        Exit Function
    End If
    On Error GoTo 0
    s = Replace(s, vbCrLf, vbLf)
    TextC = Replace(s, vbLf, vbCrLf)
End Function

Public Sub TextLoad()
    Dim ws As Worksheet, v As Variant, n As Long, r As Long
    Set txC = New Collection
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH_TX)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    n = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If n < 2 Then Exit Sub
    v = ws.Range("A1:C" & n).Value
    On Error Resume Next
    For r = 2 To n
        If Not IsError(v(r, 1)) And Not IsError(v(r, 3)) Then
            If Len(Trim$(CStr(v(r, 1)))) > 0 Then txC.Add CStr(v(r, 3)), Trim$(CStr(v(r, 1)))
        End If
    Next r
    On Error GoTo 0
End Sub

Public Sub TextReset()
    Set txC = Nothing
    txWarn = False
End Sub

Public Sub TexteArata()
    ThisWorkbook.IsAddin = False
    ThisWorkbook.Worksheets(SH_TX).Visible = xlSheetVisible
    ThisWorkbook.Activate
    ThisWorkbook.Worksheets(SH_TX).Activate
End Sub

Public Sub TexteAscunde()
    ThisWorkbook.Worksheets(SH_TX).Visible = xlSheetVeryHidden
    ThisWorkbook.IsAddin = True
    ThisWorkbook.Save
    TextReset
End Sub
