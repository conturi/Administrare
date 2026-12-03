Attribute VB_Name = "modCitire"
Option Explicit
Option Private Module

' ============================================================
'  Avizier > Citire index lunar > Citire index apartamente
'  Formular de introducere a citirilor, apartament cu apartament.
'  Datele se scriu direct in foaia CT_<asociatie> (care ramane in spate).
' ============================================================

Private Const CI_MAXM As Long = 6

Private ciAid As Long
Private ciD As Date
Private ciWs As Worksheet
Private ciN As Long
Private ciR() As Long          ' randul apartamentului k in foaia CT_
Private ciM() As String        ' randurile apometrelor apartamentului k ("12;15")
Private ciCur As Long
Private ciA1 As Long, ciA2 As Long
Private ciHot As Boolean       ' asociatia are apa calda (apometre sau contor general)
Private ciShowR() As Long      ' randurile apometrelor afisate acum
Private ciHid As String        ' controalele contoarelor generale ascunse cat timp un panou e deschis
Public ciNoOpen As Boolean     ' foaia CT_ se pregateste fara sa se deschida formularul de citire (la import)

' ---------- incarcare ----------

Private Function CiLoad() As Boolean
    Dim nm As String, n As Long, r As Long, hr As Long, k As Long, key As String, i As Long
    ciAid = SelAsId()
    If ciAid = 0 Then Exit Function
    nm = "CT_" & ciAid
    If Not SheetExists(nm) Then Exit Function
    Set ciWs = DbWb.Worksheets(nm)
    If Not ParseMon(CStr(ciWs.Cells(2, 2).Value), ciD) Then Exit Function
    n = ciWs.Cells(ciWs.Rows.Count, 10).End(-4162).Row
    For r = 6 To n
        If CStr(ciWs.Cells(r, 1).Value) = "Nr." Then
            hr = r
            Exit For
        End If
    Next r
    If hr = 0 Then Exit Function
    ciN = 0
    ReDim ciR(1 To n)
    ReDim ciM(1 To n)
    r = hr + 1
    Do While r <= n
        If CStr(ciWs.Cells(r, 10).Value) = "" Then Exit Do
        ciN = ciN + 1
        ciR(ciN) = r
        r = r + 1
    Loop
    ciHot = False
    ciA1 = 0: ciA2 = 0
    For r = 12 To hr - 1
        If CStr(ciWs.Cells(r, 10).Value) = "G" And Norm(Left$(CStr(ciWs.Cells(r, 1).Value), 9)) = "apa calda" Then ciHot = True
    Next r
    For r = hr + 1 To n
        If CStr(ciWs.Cells(r, 10).Value) = "A" Then
            If ciA1 = 0 Then ciA1 = r
            ciA2 = r
            If Norm(CStr(ciWs.Cells(r, 7).Value)) = "apa calda" Then ciHot = True
            key = CStr(ciWs.Cells(r, 13).Value)
            For k = 1 To ciN
                If CStr(ciWs.Cells(ciR(k), 10).Value) = key Then
                    ciM(k) = ciM(k) & IIf(ciM(k) = "", "", ";") & r
                    Exit For
                End If
            Next k
        End If
    Next r
    For k = 1 To ciN
        If Not ciHot Then
            If Not CiBlank(ciWs.Cells(ciR(k), 9).Value) Then ciHot = True
        End If
    Next k
    CiLoad = (ciN > 0)
End Function

Private Function CiBlank(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then
        CiBlank = True
    ElseIf IsError(v) Then
        CiBlank = True
    Else
        CiBlank = (Trim$(CStr(v)) = "")
    End If
End Function

Private Function CiAptName(ByVal k As Long) As String
    Dim r As Long
    r = ciR(k)
    CiAptName = "Bloc " & CStr(ciWs.Cells(r, 2).Value) & ", Scara " & CStr(ciWs.Cells(r, 3).Value) & _
                ", Apartament " & CStr(ciWs.Cells(r, 4).Value) & " - " & CStr(ciWs.Cells(r, 5).Value)
End Function

Private Function CiShort(ByVal k As Long) As String
    CiShort = CStr(ciWs.Cells(ciR(k), 4).Value)
    If CStr(ciWs.Cells(ciR(k), 2).Value) <> "" Then CiShort = CStr(ciWs.Cells(ciR(k), 2).Value) & "/" & CStr(ciWs.Cells(ciR(k), 3).Value) & "/" & CiShort
End Function

' apometrele apartamentului k de tipul tp ("apa rece"/"apa calda"): numar si cate au index nou
Private Sub CiMeterCount(ByVal k As Long, ByVal tp As String, ByRef cnt As Long, ByRef done As Long)
    Dim p() As String, i As Long, r As Long
    cnt = 0: done = 0
    If ciM(k) = "" Then Exit Sub
    p = Split(ciM(k), ";")
    For i = 0 To UBound(p)
        r = CLng(p(i))
        If Norm(CStr(ciWs.Cells(r, 7).Value)) = tp Then
            cnt = cnt + 1
            If Not CiBlank(ciWs.Cells(r, 9).Value) Then done = done + 1
        End If
    Next i
End Sub

' completarea unui tip de apa pentru apartamentul k
Private Function CiTypeOk(ByVal k As Long, ByVal tp As String, ByVal col As Long) As Boolean
    Dim cnt As Long, done As Long, c As Range
    CiMeterCount k, tp, cnt, done
    Set c = ciWs.Cells(ciR(k), col)
    If cnt > 0 Then
        If done = cnt Then
            CiTypeOk = True
        ElseIf Not c.HasFormula And Not CiBlank(c.Value) Then
            CiTypeOk = True           ' consum introdus direct / pausal
        End If
    Else
        CiTypeOk = Not CiBlank(c.Value)
    End If
End Function

Private Function CiNel(ByVal k As Long) As Boolean
    CiNel = (Norm(CStr(ciWs.Cells(ciR(k), 12).Value)) = "da")
End Function

' apartamentul are citirile complete? (cele nelocuite nu se cer)
Private Function CiDone(ByVal k As Long) As Boolean
    If CiNel(k) Then
        CiDone = True
        Exit Function
    End If
    CiDone = CiTypeOk(k, "apa rece", 8)
    If CiDone And ciHot Then CiDone = CiTypeOk(k, "apa calda", 9)
End Function

' ---------- deschidere / afisare ----------

Public Sub CiOpen()
    Dim k As Long, old As Boolean
    If Not CiLoad() Then Exit Sub
    old = busy
    busy = True
    Ctl("cboCiAp").Clear
    For k = 1 To ciN
        Ctl("cboCiAp").AddItem CiAptName(k)
    Next k
    busy = old
    Ctl("lblCiTit").Caption = "Citire index apartamente - " & LunaTxt(ciD) & "   (datele se scriu in foaia " & ciWs.Name & ")"
    If Gt("txtCiPR") = "" Then SetT "txtCiPR", "5.1"
    If Gt("txtCiPC") = "" Then SetT "txtCiPC", "6.3"
    Ctl("txtCiPC").Enabled = ciHot
    Ctl("lblCiMsg").Caption = ""
    If Ctl("frIc").Visible Then PanelShowBack "frIc"
    PanelHideBack "frCi"
    Ctl("frCi").Visible = True
    Ctl("btnCiSave").Default = True
    ciCur = 0
    For k = 1 To ciN
        If Not CiDone(k) Then
            ciCur = k
            Exit For
        End If
    Next k
    If ciCur = 0 Then ciCur = 1
    CiShow ciCur
    CiSummary
End Sub

Public Sub CiHide()
    On Error Resume Next
    Ctl("btnCiSave").Default = False
    PanelShowBack "frCi"
    PanelShowBack "frIc"
End Sub

' ascunde zona contoarelor generale (lista e deasupra oricarui cadru) si arata panoul
Public Sub PanelHideBack(ByVal fnm As String, Optional ByVal minTop As Single = 118)
    Dim c As Object, host As Object
    Set host = Ctl(fnm).Parent
    If ciHid <> "" Then Exit Sub
    For Each c In host.Controls
        If c.Parent Is host And c.Name <> "frCi" And c.Name <> "frIc" Then
            If c.Top >= minTop And c.Visible Then
                c.Visible = False
                ciHid = ciHid & IIf(ciHid = "", "", ";") & c.Name
            End If
        End If
    Next c
End Sub

' inchide panoul si readuce zona contoarelor generale
Public Sub PanelShowBack(ByVal fnm As String)
    Dim p() As String, i As Long
    On Error Resume Next
    Ctl(fnm).Visible = False
    If Ctl("frCi").Visible Or Ctl("frIc").Visible Then Exit Sub
    If ciHid <> "" Then
        p = Split(ciHid, ";")
        For i = 0 To UBound(p)
            Ctl(p(i)).Visible = True
        Next i
        ciHid = ""
    End If
End Sub

Private Sub CiShow(ByVal k As Long)
    Dim old As Boolean, p() As String, i As Long, r As Long, n As Long, cR As Long, cC As Long, dn As Long
    If k < 1 Or k > ciN Then Exit Sub
    ciCur = k
    old = busy
    busy = True
    Ctl("cboCiAp").ListIndex = k - 1
    busy = old
    r = ciR(k)
    Ctl("lblCiPoz").Caption = "Apartamentul " & k & " din " & ciN
    Ctl("lblCiInfo").Caption = "Proprietar: " & CStr(ciWs.Cells(r, 5).Value) & "   |   Persoane: " & CStr(ciWs.Cells(r, 6).Value) & _
                               "   |   Tip incalzire: " & CStr(ciWs.Cells(r, 7).Value)
    Ctl("chkCiNel").Value = CiNel(k)
    ReDim ciShowR(1 To CI_MAXM)
    If ciM(k) <> "" Then
        p = Split(ciM(k), ";")
        n = UBound(p) + 1
    End If
    If n > CI_MAXM Then n = CI_MAXM
    For i = 1 To CI_MAXM
        If i <= n Then
            ciShowR(i) = CLng(p(i - 1))
            Ctl("lblCiM" & i).Caption = CStr(ciWs.Cells(ciShowR(i), 6).Value)
            Ctl("lblCiT" & i).Caption = CStr(ciWs.Cells(ciShowR(i), 7).Value)
            SetT "txtCiV" & i, CiNum(ciWs.Cells(ciShowR(i), 8).Value)
            SetT "txtCiN" & i, CiNum(ciWs.Cells(ciShowR(i), 9).Value)
            Ctl("lblCiC" & i).Caption = CiNum(ciWs.Cells(ciShowR(i), 12).Value)
        End If
        Ctl("lblCiM" & i).Visible = (i <= n)
        Ctl("lblCiT" & i).Visible = (i <= n)
        Ctl("txtCiV" & i).Visible = (i <= n)
        Ctl("txtCiN" & i).Visible = (i <= n)
        Ctl("lblCiC" & i).Visible = (i <= n)
    Next i
    Ctl("lbCiNoM").Visible = (n = 0)
    For i = 1 To 5
        Ctl("hCi" & i).Visible = (n > 0)
    Next i
    CiMeterCount k, "apa rece", cR, dn
    CiMeterCount k, "apa calda", cC, dn
    ' consum direct (mc): pentru tipurile fara apometru, sau pausal deja scris peste apometre
    SetT "txtCiR", CiDirect(r, 8)
    SetT "txtCiC", CiDirect(r, 9)
    Ctl("txtCiC").Enabled = ciHot
    If cR > 0 Then
        Ctl("lbCiR").Caption = "Apa rece (mc) - doar daca nu ai indexurile apometrelor"
    Else
        Ctl("lbCiR").Caption = "Apa rece (mc)"
    End If
    If cC > 0 Then
        Ctl("lbCiC").Caption = "Apa calda (mc) - doar daca nu ai indexurile apometrelor"
    Else
        Ctl("lbCiC").Caption = "Apa calda (mc)"
    End If
    On Error Resume Next
    If n > 0 Then
        Ctl("txtCiN1").SetFocus
    Else
        Ctl("txtCiR").SetFocus
    End If
End Sub

Private Function CiDirect(ByVal r As Long, ByVal col As Long) As String
    Dim c As Range
    Set c = ciWs.Cells(r, col)
    If c.HasFormula Then Exit Function
    CiDirect = CiNum(c.Value)
End Function

Private Function CiNum(ByVal v As Variant) As String
    If CiBlank(v) Then Exit Function
    If IsNumeric(v) Then
        CiNum = NumTxt(CDbl(v), "0.000")
    Else
        CiNum = CStr(v)
    End If
End Function

Private Sub CiSummary()
    Dim k As Long, nd As Long, nn As Long, s As String, lst As String, c As Long
    For k = 1 To ciN
        If CiNel(k) Then nn = nn + 1
        If Not CiDone(k) Then
            nd = nd + 1
            c = c + 1
            If c <= 25 Then lst = lst & IIf(lst = "", "", ", ") & CiShort(k)
        End If
    Next k
    If nd = 0 Then
        s = "Toate cele " & ciN & " apartamente au citirile completate"
        If nn > 0 Then s = s & " (" & nn & " nelocuite)"
        Ctl("lblCiSum").ForeColor = RGB(0, 120, 0)
        Ctl("lblCiSum").Caption = s & "."
    Else
        s = "Completate: " & (ciN - nd) & " din " & ciN & ".  NECOMPLETATE: " & nd & " (apartamente: " & lst
        If nd > 25 Then s = s & " ..."
        Ctl("lblCiSum").ForeColor = RGB(160, 0, 0)
        Ctl("lblCiSum").Caption = s & ")."
    End If
End Sub

Private Function CiMissCount() As Long
    Dim k As Long
    For k = 1 To ciN
        If Not CiDone(k) Then CiMissCount = CiMissCount + 1
    Next k
End Function

Private Sub CiMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblCiMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblCiMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblCiMsg").Caption = t
End Sub

' ---------- salvare ----------

' formula consumului din apometre pentru coloana col a apartamentului k
Private Sub CiRestoreF(ByVal k As Long, ByVal col As Long)
    Dim tp As String, cnt As Long, dn As Long, rr As Long
    If ciA1 = 0 Then Exit Sub
    If col = 8 Then tp = "Apa rece" Else tp = "Apa calda"
    CiMeterCount k, Norm(tp), cnt, dn
    If cnt = 0 Then Exit Sub
    rr = ciR(k)
    ciWs.Cells(rr, col).Formula = CtSumF(tp, rr, ciA1, ciA2)
    ciWs.Cells(rr, col).Interior.Color = RGB(226, 239, 218)
End Sub

Private Function CiSaveCur() As Boolean
    Dim k As Long, i As Long, r As Long, vV As Double, vN As Double, s As String, t As String
    Dim hasIdx(8 To 9) As Boolean, col As Long
    k = ciCur
    If k < 1 Or k > ciN Then Exit Function
    ' validari
    For i = 1 To CI_MAXM
        If Ctl("txtCiN" & i).Visible Then
            If Gt("txtCiV" & i) <> "" And Not IsNum(Gt("txtCiV" & i)) Then
                CiMsg "Indexul vechi al apometrului " & Ctl("lblCiM" & i).Caption & " nu este un numar.", False
                FocusC "txtCiV" & i
                Exit Function
            End If
            If Gt("txtCiN" & i) <> "" Then
                If Not IsNum(Gt("txtCiN" & i)) Then
                    CiMsg "Indexul nou al apometrului " & Ctl("lblCiM" & i).Caption & " nu este un numar.", False
                    FocusC "txtCiN" & i
                    Exit Function
                End If
                If Gt("txtCiV" & i) <> "" Then
                    If ToD(Gt("txtCiN" & i)) < ToD(Gt("txtCiV" & i)) Then
                        CiMsg "Apometrul " & Ctl("lblCiM" & i).Caption & ": indexul nou (" & NumTxt(ToD(Gt("txtCiN" & i)), "0.000") & _
                              ") este mai mic decat indexul vechi (" & NumTxt(ToD(Gt("txtCiV" & i)), "0.000") & "). Verifica citirea.", False
                        FocusC "txtCiN" & i
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
    If Gt("txtCiR") <> "" And Not IsNum(Gt("txtCiR")) Then
        CiMsg "Consumul de apa rece nu este un numar.", False
        FocusC "txtCiR"
        Exit Function
    End If
    If Gt("txtCiC") <> "" And Not IsNum(Gt("txtCiC")) Then
        CiMsg "Consumul de apa calda nu este un numar.", False
        FocusC "txtCiC"
        Exit Function
    End If
    ' scriere in foaie
    For i = 1 To CI_MAXM
        If Ctl("txtCiN" & i).Visible Then
            r = ciShowR(i)
            If Gt("txtCiV" & i) = "" Then ciWs.Cells(r, 8).ClearContents Else ciWs.Cells(r, 8).Value = ToD(Gt("txtCiV" & i))
            If Gt("txtCiN" & i) = "" Then
                ciWs.Cells(r, 9).ClearContents
            Else
                ciWs.Cells(r, 9).Value = ToD(Gt("txtCiN" & i))
                If Norm(CStr(ciWs.Cells(r, 7).Value)) = "apa calda" Then hasIdx(9) = True Else hasIdx(8) = True
            End If
        End If
    Next i
    r = ciR(k)
    For col = 8 To 9
        If col = 8 Then t = Gt("txtCiR") Else t = Gt("txtCiC")
        If t <> "" Then
            ciWs.Cells(r, col).Value = ToD(t)
            ciWs.Cells(r, col).Interior.Color = RGB(255, 242, 204)
        Else
            ciWs.Cells(r, col).ClearContents
            CiRestoreF k, col
        End If
    Next col
    ' daca s-au scris indexurile pe apometre, consumul vine din apometre (nu din valoarea directa)
    For col = 8 To 9
        If hasIdx(col) And Not ciWs.Cells(r, col).HasFormula Then
            If (col = 8 And Gt("txtCiR") = "") Or (col = 9 And Gt("txtCiC") = "") Then CiRestoreF k, col
        End If
    Next col
    ciWs.Cells(r, 12).Value = IIf(Ctl("chkCiNel").Value, "Da", "Nu")
    ciWs.Calculate
    s = "Salvat " & CiShort(k) & ": apa rece " & CiNum(ciWs.Cells(r, 8).Value)
    If CiBlank(ciWs.Cells(r, 8).Value) Then s = s & "-"
    s = s & " mc"
    If ciHot Then
        s = s & ", apa calda " & CiNum(ciWs.Cells(r, 9).Value)
        If CiBlank(ciWs.Cells(r, 9).Value) Then s = s & "-"
        s = s & " mc"
    End If
    If Not CiDone(k) Then s = s & "  (incomplet)"
    CiMsg s & ".", CiDone(k)
    CiSummary
    CiSaveCur = True
End Function

' ---------- evenimente ----------

Public Sub Do_cboCiAp_Change()
    If busy Then Exit Sub
    If Ctl("cboCiAp").ListIndex < 0 Then Exit Sub
    CiShow Ctl("cboCiAp").ListIndex + 1
End Sub

Public Sub Do_btnCiPrev_Click()
    If ciCur > 1 Then CiShow ciCur - 1
End Sub

Public Sub Do_btnCiNext_Click()
    If ciCur < ciN Then CiShow ciCur + 1
End Sub

Public Sub Do_btnCiNextE_Click()
    Dim i As Long, k As Long
    For i = 1 To ciN
        k = ((ciCur - 1 + i) Mod ciN) + 1
        If Not CiDone(k) Then
            CiShow k
            Exit Sub
        End If
    Next i
    CiMsg "Nu mai sunt apartamente necompletate.", True
End Sub

Public Sub Do_btnCiSave_Click()
    If Not CiSaveCur() Then Exit Sub
    If ciCur < ciN Then
        CiShow ciCur + 1
    Else
        CiShow ciCur
        If CiMissCount() > 0 Then
            MsgRo "Ai ajuns la ultimul apartament." & vbCrLf & vbCrLf & Ctl("lblCiSum").Caption & vbCrLf & vbCrLf & _
                   "Poti completa indexurile (butonul 'Urmatorul necompletat') sau poti aplica pausalul la toate necompletatele.", vbExclamation, "Citiri necompletate"
        Else
            MsgRo "Ai ajuns la ultimul apartament. Toate citirile sunt completate." & vbCrLf & _
                   "Apasa 'Inchide citirea' ca sa le salvezi in program.", vbInformation, "Citiri completate"
        End If
    End If
End Sub

Public Sub Do_btnCiPaus_Click()
    Dim pr As Double, pc As Double, k As Long, r As Long, pers As Double, n As Long, lst As String
    If Not IsNum(Gt("txtCiPR")) Then
        CiMsg "Scrie pausalul de apa rece pe persoana (de exemplu 5.1).", False
        FocusC "txtCiPR"
        Exit Sub
    End If
    pr = ToD(Gt("txtCiPR"))
    If ciHot Then
        If Not IsNum(Gt("txtCiPC")) Then
            CiMsg "Scrie pausalul de apa calda pe persoana (de exemplu 6.3).", False
            FocusC "txtCiPC"
            Exit Sub
        End If
        pc = ToD(Gt("txtCiPC"))
    End If
    For k = 1 To ciN
        If Not CiDone(k) Then
            n = n + 1
            If n <= 25 Then lst = lst & IIf(lst = "", "", ", ") & CiShort(k)
        End If
    Next k
    If n = 0 Then
        CiMsg "Nu sunt apartamente necompletate.", True
        Exit Sub
    End If
    If MsgRo("Se aplica pausalul la " & n & " apartamente necompletate (" & lst & IIf(n > 25, " ...", "") & "):" & vbCrLf & _
              "  apa rece " & NumTxt(pr, "0.000") & " mc / persoana" & IIf(ciHot, vbCrLf & "  apa calda " & NumTxt(pc, "0.000") & " mc / persoana", "") & vbCrLf & vbCrLf & _
              "Consumul = numarul de persoane x pausal. Continui?", vbQuestion + vbYesNo, "Pausal") <> vbYes Then Exit Sub
    For k = 1 To ciN
        If Not CiDone(k) Then
            r = ciR(k)
            pers = 0
            If IsNumeric(ciWs.Cells(r, 6).Value) Then pers = CDbl(ciWs.Cells(r, 6).Value)
            If Not CiTypeOk(k, "apa rece", 8) Then
                ciWs.Cells(r, 8).Value = Round(pers * pr, 3)
                ciWs.Cells(r, 8).Interior.Color = RGB(252, 228, 214)
            End If
            If ciHot Then
                If Not CiTypeOk(k, "apa calda", 9) Then
                    ciWs.Cells(r, 9).Value = Round(pers * pc, 3)
                    ciWs.Cells(r, 9).Interior.Color = RGB(252, 228, 214)
                End If
            End If
        End If
    Next k
    ciWs.Calculate
    CiShow ciCur
    CiSummary
    CiMsg "Pausalul a fost aplicat la " & n & " apartamente (celulele portocalii din foaia " & ciWs.Name & ").", True
End Sub

Public Sub Do_btnCiClose_Click()
    Dim n As Long
    n = CiMissCount()
    If n > 0 Then
        If MsgRo("ATENTIE: " & Ctl("lblCiSum").Caption & vbCrLf & vbCrLf & _
                  "Apartamentele necompletate nu primesc consum. Inchizi oricum citirea?" & vbCrLf & _
                  "(Nu = te intorci in formular; poti aplica pausalul sau completa indexurile.)", _
                  vbExclamation + vbYesNo, "Citiri necompletate") <> vbYes Then
            Do_btnCiNextE_Click
            Exit Sub
        End If
    End If
    CtImport ciAid, ciD
    CiHide
    CtgShow
    If n > 0 Then
        FaMsg "Citirile pe " & LunaTxt(ciD) & " au fost salvate, dar " & n & " apartamente sunt necompletate. Le poti completa din nou cu 'Citire index apartamente'.", False
    Else
        FaMsg "Citirile pe " & LunaTxt(ciD) & " au fost salvate (toate apartamentele completate). Urmeaza Facturi in curs de distribuire > Intocmeste Lista de Plata.", True
    End If
End Sub

' ============================================================
'  Avizier > Citire index lunar > Setari lista de plata
'  (impartirea diferentei de apa si procentele de incalzire, pe luna; se preiau in lunile urmatoare)
' ============================================================

Private Function SlDate(ByRef d As Date) As Boolean
    SlDate = ParseMon(Ctl("cboSlLuna").Text, d)
End Function

' sub-tabul Avizier > Setari lista de plata: lunile ca la Citire index lunar, apoi setarile lunii alese
Public Sub SlInit()
    Dim old As Boolean, aid As Long
    aid = SelAsId()
    old = busy
    busy = True
    PFillLuni "cboSlLuna"
    If Trim$(Ctl("cboFaLuna").Text) <> "" Then SelCombo "cboSlLuna", Ctl("cboFaLuna").Text, True
    busy = old
    If aid = 0 Then
        Ctl("lblSlAs").Caption = "Selecteaza mai intai o asociatie (alege asociatia in tabul 1. Asociatie)."
        Ctl("frSl").Visible = False
        Exit Sub
    End If
    Ctl("lblSlAs").Caption = "Setari lista de plata - " & CellS(WsA(), AsRowOf(aid), 2)
    Ctl("frSl").Visible = True
    SlLoad
End Sub

Public Sub Do_cboSlLuna_Change()
    If busy Then Exit Sub
    SlLoad
End Sub

' setarile valabile in luna d (cea mai recenta luna <= d); implicit: pe persoana, 0 / 1 / 1, 0 %
Public Sub SlRead(ByVal aid As Long, ByVal d As Date, ByRef mdR As String, ByRef mdC As String, _
                  ByRef fZ As Boolean, ByRef fP As Boolean, ByRef fN As Boolean, ByRef pD As Double, ByRef pC As Double, _
                  ByRef pP As Double)
    Dim cv As Variant, nc As Long, r As Long, dd As Date, bP As Date, bS As Date, hP As Boolean, hS As Boolean, id As Long
    mdR = "Pe persoana": mdC = "Pe persoana"
    fZ = False: fP = True: fN = True
    pD = 0: pC = 0: pP = 0
    nc = LoadBlk(DbWb.Worksheets(SH_CT), cv, 7)
    For r = 2 To nc
        If VS(cv, r, 1) = CStr(aid) And VDt(cv, r, 2, dd) Then
            If dd <= d Then
                id = CLng(VD(cv, r, 3))
                If id = -1 Then
                    If Not hP Or dd >= bP Then
                        bP = dd: hP = True
                        pD = VD(cv, r, 4)
                        pC = VD(cv, r, 5)
                        pP = VD(cv, r, 6)
                    End If
                ElseIf id = -3 Then
                    If Not hS Or dd >= bS Then
                        bS = dd: hS = True
                        If VS(cv, r, 4) <> "" Then mdR = VS(cv, r, 4)
                        If VS(cv, r, 5) <> "" Then mdC = VS(cv, r, 5)
                        ParseFlags VS(cv, r, 6), fZ, fP, fN
                    End If
                End If
            End If
        End If
    Next r
    If Norm(mdR) = "nr. camere" Then mdR = "Numar de camere"
    If Norm(mdC) = "nr. camere" Then mdC = "Numar de camere"
End Sub

Private Sub SlSel(ByVal nm As String, ByVal v As String)
    Dim i As Long
    Ctl(nm).ListIndex = 0
    For i = 0 To Ctl(nm).ListCount - 1
        If Norm(Ctl(nm).List(i)) = Norm(v) Then Ctl(nm).ListIndex = i
    Next i
End Sub

Private Sub SlMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblSlMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblSlMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblSlMsg").Caption = t
End Sub

Public Sub SlLoad()
    Dim aid As Long, d As Date, mdR As String, mdC As String, fZ As Boolean, fP As Boolean, fN As Boolean
    Dim pD As Double, pC As Double, pP As Double, p() As String, i As Long, c As Variant
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not SlDate(d) Then
        SlMsg "Alege luna (de exemplu Noiembrie 2026).", False
        Exit Sub
    End If
    p = Split(TextC("Do_btnFaCt_Click_001"), ",")
    For Each c In Array("cboSlMdR", "cboSlMdC")
        Ctl(CStr(c)).Clear
        For i = 0 To UBound(p)
            Ctl(CStr(c)).AddItem Trim$(p(i))
        Next i
    Next c
    SlRead aid, d, mdR, mdC, fZ, fP, fN, pD, pC, pP
    SlSel "cboSlMdR", mdR
    SlSel "cboSlMdC", mdC
    Ctl("chkSlZ").Value = fZ
    Ctl("chkSlP").Value = fP
    Ctl("chkSlN").Value = fN
    SetT "txtSlPD", NumTxt(pD, "0.##")
    SetT "txtSlPC", NumTxt(pC, "0.##")
    SetT "txtSlPP", NumTxt(pP, "0.##")
    If Right$(Gt("txtSlPD"), 1) = "." Then SetT "txtSlPD", Left$(Gt("txtSlPD"), Len(Gt("txtSlPD")) - 1)
    If Right$(Gt("txtSlPC"), 1) = "." Then SetT "txtSlPC", Left$(Gt("txtSlPC"), Len(Gt("txtSlPC")) - 1)
    If Right$(Gt("txtSlPP"), 1) = "." Then SetT "txtSlPP", Left$(Gt("txtSlPP"), Len(Gt("txtSlPP")) - 1)
    Ctl("lblSlTit").Caption = "Setari lista de plata - " & LunaTxt(d) & " (" & CellS(WsA(), AsRowOf(aid), 2) & ")"
    ' setarile pentru toate lunile
    SetT "txtStZile", IIf(CellS(WsA(), AsRowOf(aid), 15) <> "", CellS(WsA(), AsRowOf(aid), 15), "15")
    SetT "txtStAf", SetFrom(SetAll(aid), "term_afis", "5")
    SetT "txtStCo", SetFrom(SetAll(aid), "term_contest", "10")
    SetT "txtRpOrar", SetFrom(SetAll(aid), "orar_inc", "")
    GarSlLoad aid
    SlMsg "", True
End Sub

Public Sub Do_btnSlSave_Click()
    Dim aid As Long, d As Date, wc As Worksheet, cv As Variant, nc As Long, r As Long, dd As Date, c As Long
    Dim out() As Variant, no As Long, pD As Double, pC As Double, pP As Double, fl As String, ws As Worksheet, mg As Date, id As String
    Dim z As Long, zOld As String
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not SlDate(d) Then
        SlMsg "Alege luna.", False
        Exit Sub
    End If
    If Gt("txtSlPD") <> "" And Not IsNum(Gt("txtSlPD")) Then
        SlMsg "Procentul platit de debransati nu este un numar.", False
        FocusC "txtSlPD"
        Exit Sub
    End If
    If Gt("txtSlPC") <> "" And Not IsNum(Gt("txtSlPC")) Then
        SlMsg "Procentul pentru debransati si coloane nu este un numar.", False
        FocusC "txtSlPC"
        Exit Sub
    End If
    If Gt("txtSlPP") <> "" And Not IsNum(Gt("txtSlPP")) Then
        SlMsg "Procentul platit de cei cu centrala proprie nu este un numar.", False
        FocusC "txtSlPP"
        Exit Sub
    End If
    pD = ToD(Gt("txtSlPD"))
    pC = ToD(Gt("txtSlPC"))
    pP = ToD(Gt("txtSlPP"))
    If pD < 0 Or pD > 100 Or pC < 0 Or pC > 100 Or pP < 0 Or pP > 100 Then
        SlMsg "Procentele trebuie sa fie intre 0 si 100.", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStZile")) Then
        SlMsg "Zilele pana la scadenta: introdu un numar intreg (de exemplu 15).", False
        FocusC "txtStZile"
        Exit Sub
    End If
    z = CLng(Gt("txtStZile"))
    If z < 1 Or z > 120 Then
        SlMsg "Zilele pana la scadenta trebuie sa fie intre 1 si 120.", False
        Exit Sub
    End If
    If Not IsInt(Gt("txtStAf")) Or Not IsInt(Gt("txtStCo")) Then
        SlMsg TextC("Do_btnSet_Click_003"), False
        Exit Sub
    End If
    If CLng(Gt("txtStAf")) < 1 Or CLng(Gt("txtStAf")) > 60 Or CLng(Gt("txtStCo")) < 1 Or CLng(Gt("txtStCo")) > 60 Then
        SlMsg "Termenele legale trebuie sa fie intre 1 si 60 de zile.", False
        Exit Sub
    End If
    If GarSlCheck() <> "" Then
        SlMsg GarSlCheck(), False
        Exit Sub
    End If
    fl = IIf(Ctl("chkSlZ").Value, "1", "0") & "|" & IIf(Ctl("chkSlP").Value, "1", "0") & "|" & IIf(Ctl("chkSlN").Value, "1", "0")
    Set wc = DbWb.Worksheets(SH_CT)
    nc = LoadBlk(wc, cv, 7)
    ReDim out(1 To nc + 2, 1 To 7)
    For r = 2 To nc
        id = VS(cv, r, 3)
        ' setarile lunii alese si ale lunilor urmatoare se inlocuiesc (lunile urmatoare le preiau)
        If VS(cv, r, 1) = CStr(aid) And (id = "-1" Or id = "-3") And VDt(cv, r, 2, dd) Then
            If dd >= DateSerial(Year(d), Month(d), 1) Then GoTo nxt
        End If
        no = no + 1
        For c = 1 To 7
            out(no, c) = cv(r, c)
        Next c
nxt:
    Next r
    no = no + 1
    out(no, 1) = aid: out(no, 2) = DateSerial(Year(d), Month(d), 1): out(no, 3) = -1
    out(no, 4) = pD: out(no, 5) = pC: out(no, 6) = pP
    no = no + 1
    out(no, 1) = aid: out(no, 2) = DateSerial(Year(d), Month(d), 1): out(no, 3) = -3
    out(no, 4) = Ctl("cboSlMdR").Text: out(no, 5) = Ctl("cboSlMdC").Text: out(no, 6) = fl
    If nc >= 2 Then wc.Range(wc.Cells(2, 1), wc.Cells(nc, 7)).ClearContents
    wc.Range("A2").Resize(no, 7).Value = out
    wc.Range(wc.Cells(2, 2), wc.Cells(no + 1, 2)).NumberFormat = "[$-418]mmmm yyyy"
    ' foaia de citire CT_ din aceeasi luna primeste aceleasi setari (altfel la import le-ar suprascrie)
    If SheetExists("CT_" & aid) Then
        Set ws = DbWb.Worksheets("CT_" & aid)
        If ParseMon(CStr(ws.Cells(2, 2).Value), mg) Then
            If mg >= DateSerial(Year(d), Month(d), 1) Then
                ws.Cells(3, 5).Value = pD
                ws.Cells(4, 5).Value = pC
                ws.Cells(10, 1).Value = "% din costul /mp al celor bransati platit de cei cu centrala proprie"
                ws.Cells(10, 5).Value = pP
                ws.Cells(5, 5).Value = Ctl("cboSlMdR").Text
                ws.Cells(6, 5).Value = Ctl("cboSlMdC").Text
                ws.Cells(7, 5).Value = IIf(Ctl("chkSlZ").Value, "Da", "Nu")
                ws.Cells(8, 5).Value = IIf(Ctl("chkSlP").Value, "Da", "Nu")
                ws.Cells(9, 5).Value = IIf(Ctl("chkSlN").Value, "Da", "Nu")
            End If
        End If
    End If
    ' setarile pentru toate lunile
    zOld = CellS(WsA(), AsRowOf(aid), 15)
    WsA().Cells(AsRowOf(aid), 15).Value = z
    SetPut aid, "term_afis", CStr(CLng(Gt("txtStAf")))
    SetPut aid, "term_contest", CStr(CLng(Gt("txtStCo")))
    SetPut aid, "orar_inc", Trim$(Gt("txtRpOrar"))
    GarSlSave aid
    If zOld <> CStr(z) Then RebuildIfAny aid
    SlMsg "Setarile au fost salvate din " & LunaTxt(d) & " (se folosesc si in lunile urmatoare, pana le schimbi); scadenta " & z & " zile, termenele, programul de incasare si Cheltuieli Garaj / Boxa se aplica tuturor lunilor.", True
End Sub
