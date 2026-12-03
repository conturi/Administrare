Attribute VB_Name = "modAsociatie"
Option Explicit
Option Private Module

' ============================================================
'  Asociatii, apartamente, CNP/CUI, ANAF
'  (mutat automat din frmProprietari - nu redenumi procedurile)
' ============================================================

Public Function SelAsId() As Long
    SelAsId = 0
    If Ctl("cboAs").ListIndex >= 0 And Ctl("cboAs").ListIndex < asN Then SelAsId = asId(Ctl("cboAs").ListIndex)
End Function

Public Function AsRowOf(ByVal id As Long) As Long
    ' citeste coloana A o singura data (un apel Excel in loc de unul pe rand)
    Dim ws As Worksheet, r As Long, n As Long, v As Variant, k As String
    AsRowOf = 0
    Set ws = WsA()
    n = LastRow(ws)
    If n < 2 Then Exit Function
    v = ws.Range(ws.Cells(1, 1), ws.Cells(n, 1)).Value
    k = CStr(id)
    For r = 2 To n
        If Not IsError(v(r, 1)) Then
            If Trim$(CStr(v(r, 1))) = k Then
                AsRowOf = r
                Exit Function
            End If
        End If
    Next r
End Function

Public Sub FillBlocScara()
    Dim ws As Worksheet, r As Long, n As Long, aid As Long, k As Long, dup As Boolean
    Dim v As String
    Ctl("cboBloc").Clear
    Ctl("cboScara").Clear
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then
            v = CellS(ws, r, 3)
            If v <> "" Then
                dup = False
                For k = 0 To Ctl("cboBloc").ListCount - 1
                    If Ctl("cboBloc").List(k) = v Then dup = True
                Next k
                If Not dup Then Ctl("cboBloc").AddItem v
            End If
            v = CellS(ws, r, 4)
            If v <> "" Then
                dup = False
                For k = 0 To Ctl("cboScara").ListCount - 1
                    If Ctl("cboScara").List(k) = v Then dup = True
                Next k
                If Not dup Then Ctl("cboScara").AddItem v
            End If
        End If
    Next r
End Sub

Public Sub UpdateTot()
    Dim ws As Worksheet, r As Long, n As Long, aid As Long, cnt As Long, v As Variant, sid As String
    Dim s As Double, q As Double, inc As Long, st As Double
    Dim nA As Long, nE As Long, nW As Long, nD As Long, t As String
    Dim hB As Long, hD As Long, hP As Long, hC As Long, hK As Long, hN As Long, hX As Long, hG As Long
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblTot").Caption = "Selecteaza sau adauga o asociatie."
        Exit Sub
    End If
    Set ws = WsP()
    n = LastRow(ws)
    sid = CStr(aid)
    If n >= 2 Then
        v = Blk(ws, n)
        For r = 2 To n
            If VS(v, r, 1) = sid Then
                cnt = cnt + 1
                If ApMissingV(v, r) <> "" Then inc = inc + 1
                s = s + VD(v, r, 11)
                st = st + VD(v, r, 25)
                q = q + VD(v, r, 14)
                ' tipul de incalzire (coloana 18); garajele / boxele nu au incalzire
                If Norm(VS(v, r, 16)) = "garaj / boxa" Then
                    hG = hG + 1
                Else
                    Select Case Norm(VS(v, r, 18))
                        Case "bransat": hB = hB + 1
                        Case "debransat": hD = hD + 1
                        Case "partial debransat": hP = hP + 1
                        Case "centrala proprie": hC = hC + 1
                        Case "contract furnizor": hK = hK + 1
                        Case "": hN = hN + 1
                        Case Else: hX = hX + 1
                    End Select
                End If
            End If
        Next r
    End If
    AoStats aid, False, "", "", "", nA, nE, nW, nD
    t = "Apartamente: " & cnt & "  |  Suprafata utila: " & Format$(s, "0.00") & " mp  |  Suprafata termica: " & Format$(st, "0.00") & _
        " mp  |  Cote-parti: " & Format$(q, "0.0000") & " %  |  Necompletate: " & inc
    t = t & vbCr & "Apometre: " & nA
    If nE > 0 Then t = t & "  |  verificare EXPIRATA: " & nE
    If nW > 0 Then t = t & "  |  scadente in " & AoAv(aid) & " zile: " & nW
    If nD > 0 Then t = t & "  |  fara data verificare: " & nD
    t = t & vbCr & "Incalzire:  Bransat: " & hB & "  |  Debransat: " & hD & "  |  Partial debransat: " & hP & _
        "  |  Centrala proprie: " & hC & "  |  Contract furnizor: " & hK
    If hN > 0 Then t = t & "  |  Necompletat: " & hN
    If hX > 0 Then t = t & "  |  Alt tip: " & hX
    If hG > 0 Then t = t & "  |  Garaje / boxe (fara incalzire): " & hG
    Ctl("lblTot").Caption = t
    If nE > 0 Then
        Ctl("lblTot").ForeColor = RGB(190, 0, 0)
    ElseIf nW > 0 Then
        Ctl("lblTot").ForeColor = RGB(200, 110, 0)
    Else
        Ctl("lblTot").ForeColor = RGB(0, 0, 0)
    End If
End Sub

' ------------------------------------------------------------
'  Apartamente: lista si cautare
' ------------------------------------------------------------

Public Sub ListAp()
    Dim ws As Worksheet, r As Long, n As Long, aid As Long, f As String, hay As String, ok As Boolean
    Dim i As Long, j As Long, tk As String, tr As Long, keys() As String, rws() As Long, m As Long
    Dim v As Variant, arr() As String, sid As String, totS As Double, q As Double
    Set ws = WsP()
    aid = SelAsId()
    Ctl("lstAp").Clear
    apN = 0
    ReDim apRow(0 To 0)
    If aid = 0 Then Exit Sub
    f = Norm(Ctl("txtCauta").Text)
    n = LastRow(ws)
    If n < 2 Then Exit Sub
    v = Blk(ws, n)
    sid = CStr(aid)
    ReDim keys(0 To n)
    ReDim rws(0 To n)
    For r = 2 To n
        If VS(v, r, 1) = sid Then totS = totS + VD(v, r, 11)
    Next r
    For r = 2 To n
        If VS(v, r, 1) = sid Then
            ok = True
            If f <> "" Then
                hay = Norm(VS(v, r, 3) & " " & VS(v, r, 4) & " " & VS(v, r, 5) & " " & VS(v, r, 6) & " " & _
                      VS(v, r, 7) & " " & VS(v, r, 8) & " " & VS(v, r, 9) & " " & VS(v, r, 10))
                ok = (InStr(hay, f) > 0)
            End If
            If ok Then
                keys(m) = SortKeyV(v, r)
                rws(m) = r
                m = m + 1
            End If
        End If
    Next r
    For i = 1 To m - 1
        tk = keys(i)
        tr = rws(i)
        j = i - 1
        Do While j >= 0
            If keys(j) <= tk Then Exit Do
            keys(j + 1) = keys(j)
            rws(j + 1) = rws(j)
            j = j - 1
        Loop
        keys(j + 1) = tk
        rws(j + 1) = tr
    Next i
    ReDim apRow(0 To IIf(m > 0, m - 1, 0))
    If m > 0 Then
        ReDim arr(0 To m - 1, 0 To 5)
        For i = 0 To m - 1
            apRow(i) = rws(i)
            arr(i, 0) = VS(v, rws(i), 3)
            arr(i, 1) = VS(v, rws(i), 4)
            arr(i, 2) = VS(v, rws(i), 5)
            arr(i, 3) = Trim$(VS(v, rws(i), 6) & " " & VS(v, rws(i), 7))
            arr(i, 4) = Format$(VD(v, rws(i), 11), "0.00")
            ' cota se calculeaza aici (formula din foaie poate fi inca necalculata dupa import)
            If VS(v, rws(i), 13) <> "" Then
                q = VD(v, rws(i), 13)
            ElseIf totS > 0 Then
                q = VD(v, rws(i), 11) / totS * 100
            Else
                q = 0
            End If
            arr(i, 5) = Format$(q, "0.0000")
        Next i
        Ctl("lstAp").List = arr
    End If
    apN = m
    PrSelRefresh
    PrCopyFill
End Sub

Public Sub Do_txtCauta_Change()
    If busy Then Exit Sub
    ListAp
End Sub

Public Sub Do_lstAp_Click()
    Dim i As Long
    If busy Then Exit Sub
    i = Ctl("lstAp").ListIndex
    If i < 0 Or i >= apN Then Exit Sub
    ShowAp apRow(i)
End Sub

Public Sub ShowAp(ByVal r As Long)
    Dim ws As Worksheet, man As String
    Set ws = WsP()
    busy = True
    curAp = r
    Ctl("cboBloc").Text = CellS(ws, r, 3)
    Ctl("cboScara").Text = CellS(ws, r, 4)
    SetT "txtAp", CellS(ws, r, 5)
    SetT "txtNume", CellS(ws, r, 6)
    SetT "txtPren", CellS(ws, r, 7)
    SetT "txtCnp", CellS(ws, r, 8)
    SetT "txtTel", CellS(ws, r, 9)
    SetT "txtMail", CellS(ws, r, 10)
    SetT "txtSup", NumTxt(CellD(ws, r, 11))
    SetT "txtObs", CellS(ws, r, 15)
    SetTip CellS(ws, r, 16)
    SetT "txtCam", CellS(ws, r, 17)
    SetT "txtPers", CellS(ws, r, 26)
    SetInc CellS(ws, r, 18)
    SetN "txtRest", ws, r, 19
    SetN "txtPenR", ws, r, 20
    SetN "txtFr", ws, r, 21
    SetN "txtFrep", ws, r, 22
    SetN "txtLunaC", ws, r, 27
    SetN "txtFrR", ws, r, 28
    SetN "txtFrepR", ws, r, 29
    SetN "txtAlt", ws, r, 23
    SetT "txtAltD", CellS(ws, r, 24)
    SetN "txtSet", ws, r, 25
    man = CellS(ws, r, 13)
    If man <> "" Then
        Ctl("chkMan").Value = True
        Ctl("txtCotaM").Enabled = True
        SetT "txtCotaM", NumTxt(CellD(ws, r, 13), "0.0000")
    Else
        Ctl("chkMan").Value = False
        Ctl("txtCotaM").Enabled = False
        SetT "txtCotaM", ""
    End If
    busy = False
    ShowCnp
    ShowCota
    Msg ""
    PrApShow r
    ShowApInfo
    SoldVis
    SoInfo
    SoShowSel
End Sub

Public Sub NewAp()
    Dim old As Boolean
    old = busy
    busy = True
    curAp = 0
    Ctl("cboBloc").Text = ""
    Ctl("cboScara").Text = ""
    SetT "txtAp", ""
    SetT "txtNume", ""
    SetT "txtPren", ""
    SetT "txtCnp", ""
    SetT "txtTel", ""
    SetT "txtMail", ""
    SetT "txtSup", ""
    SetT "txtObs", ""
    SetTip "Apartament"
    SetT "txtCam", ""
    SetT "txtPers", ""
    SetInc "Bransat"
    SetT "txtRest", ""
    SetT "txtPenR", ""
    SetT "txtFr", ""
    SetT "txtFrep", ""
    SetT "txtLunaC", ""
    SetT "txtFrR", ""
    SetT "txtFrepR", ""
    SetT "txtAlt", ""
    SetT "txtAltD", ""
    SetT "txtSet", ""
    SetT "txtCotaM", ""
    Ctl("chkMan").Value = False
    Ctl("txtCotaM").Enabled = False
    busy = old
    PrApSet ""
    PrApVis
    ShowCnp
    ShowCota
    Msg ""
    ShowApInfo
    SoldVis
    SoInfo
    SoShowSel
End Sub

' ------------------------------------------------------------
'  Cota parte si CNP in timp real
' ------------------------------------------------------------

Public Sub ShowCota()
    Dim aid As Long, ws As Worksheet, r As Long, n As Long, tot As Double, ar As Double
    Dim oldA As Double, newA As Double, q As Double
    aid = SelAsId()
    If aid = 0 Then
        Ctl("lblCotaC").Caption = "-"
        Exit Sub
    End If
    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If CellS(ws, r, 1) = CStr(aid) Then tot = tot + CellD(ws, r, 11)
    Next r
    If curAp > 0 Then oldA = CellD(ws, curAp, 11)
    If IsNum(Gt("txtSup")) Then newA = ToD(Gt("txtSup"))
    tot = tot - oldA + newA
    If tot > 0 And newA > 0 Then
        q = newA / tot * 100
        Ctl("lblCotaC").Caption = Format$(q, "0.0000") & " %   (" & Format$(newA, "0.00") & " / " & _
            Format$(tot, "0.00") & " mp)"
    Else
        Ctl("lblCotaC").Caption = "-"
    End If
End Sub

Public Sub Do_txtSup_Change()
    If busy Then Exit Sub
    ShowCota
End Sub

Public Sub ShowCnp()
    Dim s As String
    s = Gt("txtCnp")
    If s = "" Then
        Ctl("lblCnp").Caption = ""
    ElseIf CnpOk(s) Then
        Ctl("lblCnp").Caption = "CNP valid"
        Ctl("lblCnp").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblCnp").Caption = "CNP invalid (" & Len(s) & "/13)"
        Ctl("lblCnp").ForeColor = RGB(160, 0, 0)
    End If
End Sub

Public Sub Do_txtCnp_Change()
    If busy Then Exit Sub
    ShowCnp
End Sub

Public Sub Do_chkMan_Click()
    If busy Then Exit Sub
    Ctl("txtCotaM").Enabled = Ctl("chkMan").Value
    If Ctl("chkMan").Value Then
        If Gt("txtCotaM") = "" Then
            Dim s As String
            s = Ctl("lblCotaC").Caption
            If InStr(s, "%") > 0 Then SetT "txtCotaM", Trim$(Left$(s, InStr(s, "%") - 1))
        End If
    Else
        SetT "txtCotaM", ""
    End If
End Sub

' ------------------------------------------------------------
'  Salvare / stergere apartament
' ------------------------------------------------------------

Public Sub Do_btnSalv_Click()
    Dim ws As Worksheet, aid As Long, r As Long, n As Long, bl As String, sc As String, ap As String
    Dim nm As String, cnp As String, mail As String, sup As Double, rr As Long, isNew As Boolean, lockOp As Boolean
    Dim man As Double, oB As String, oS As String, oA As String

    aid = SelAsId()
    If aid = 0 Then
        Msg "Selecteaza mai intai o asociatie."
        Exit Sub
    End If
    bl = Trim$(Ctl("cboBloc").Text)
    sc = Trim$(Ctl("cboScara").Text)
    ap = Gt("txtAp")
    nm = Gt("txtNume")
    cnp = Gt("txtCnp")
    mail = Gt("txtMail")
    If ap = "" Then
        Msg "Completeaza numarul apartamentului."
        Exit Sub
    End If
    If nm = "" Then
        Msg "Completeaza numele proprietarului."
        Exit Sub
    End If
    ' la garaj / boxa suprafata utila e optionala (fara ea garajul nu participa la cheltuielile pe cota parte)
    If Norm(Ctl("cboTip").Text) = Norm("Garaj / boxa") And Gt("txtSup") = "" Then
        sup = 0
    Else
        If Not IsNum(Gt("txtSup")) Then
            Msg "Suprafata utila trebuie sa fie un numar (de exemplu 52.40)."
            Exit Sub
        End If
        sup = ToD(Gt("txtSup"))
        If sup < 0 Or (sup = 0 And Norm(Ctl("cboTip").Text) <> Norm("Garaj / boxa")) Then
            Msg "Suprafata utila trebuie sa fie mai mare ca zero."
            Exit Sub
        End If
    End If
    If cnp <> "" Then
        If Not CnpOk(cnp) Then
            If MsgRo("CNP-ul pare invalid. Salvezi oricum?", vbYesNo + vbQuestion, "CNP") = vbNo Then Exit Sub
        End If
    End If
    If mail <> "" Then
        If Not MailOk(mail) Then
            Msg "Adresa de email nu este valida."
            Exit Sub
        End If
    End If
    If Ctl("chkMan").Value Then
        If Not IsNum(Gt("txtCotaM")) Then
            Msg "Cota manuala trebuie sa fie un numar."
            Exit Sub
        End If
        man = ToD(Gt("txtCotaM"))
        If man <= 0 Or man > 100 Then
            Msg "Cota manuala trebuie sa fie intre 0 si 100 (%)."
            Exit Sub
        End If
    End If

    If Gt("txtCam") <> "" Then
        If Not IsInt(Gt("txtCam")) Then
            Msg "Numarul de camere trebuie sa fie un numar intreg."
            Exit Sub
        End If
    End If
    If Gt("txtPers") <> "" Then
        If Not IsInt(Gt("txtPers")) Then
            Msg "Numarul de persoane trebuie sa fie un numar intreg."
            Exit Sub
        End If
    End If
    If Not FinOk("txtRest", "Restanta - datorie") Then Exit Sub
    If Not FinOk("txtPenR", "Restanta - penalitati") Then Exit Sub
    If Not FinOk("txtFr", "Fond rulment achitat") Then Exit Sub
    If Not FinOk("txtFrep", "Fond reparatii achitat") Then Exit Sub
    If Not FinOk("txtLunaC", "Datorie luna curenta") Then Exit Sub
    If Not FinOk("txtFrR", "Fond rulment restant") Then Exit Sub
    If Not FinOk("txtFrepR", "Fond reparatii restant") Then Exit Sub
    If Not FinOk("txtAlt", "Alte fonduri achitate") Then Exit Sub
    If Not FinOk("txtSet", "SET (suprafata energo-termica)") Then Exit Sub

    Set ws = WsP()
    n = LastRow(ws)
    For r = 2 To n
        If r <> curAp Then
            If CellS(ws, r, 1) = CStr(aid) Then
                If Norm(CellS(ws, r, 3)) = Norm(bl) And Norm(CellS(ws, r, 4)) = Norm(sc) And _
                   Norm(CellS(ws, r, 5)) = Norm(ap) Then
                    Msg "Exista deja acest apartament (bloc/scara/ap) in aceasta asociatie."
                    Exit Sub
                End If
            End If
        End If
    Next r

    isNew = (curAp = 0)
    lockOp = OpLocked(aid)
    If lockOp Then
        If isNew Then
            If ToD(Gt("txtRest")) <> 0 Or ToD(Gt("txtPenR")) <> 0 Or ToD(Gt("txtFr")) <> 0 Or ToD(Gt("txtFrep")) <> 0 Or ToD(Gt("txtAlt")) <> 0 Or _
               ToD(Gt("txtLunaC")) <> 0 Or ToD(Gt("txtFrR")) <> 0 Or ToD(Gt("txtFrepR")) <> 0 Then
                Msg TextC("Do_btnSalv_Click_001")
                Exit Sub
            End If
        Else
            If Abs(ToD(Gt("txtRest")) - CellD(ws, curAp, 19)) > 0.005 Or Abs(ToD(Gt("txtPenR")) - CellD(ws, curAp, 20)) > 0.005 Or _
               Abs(ToD(Gt("txtFr")) - CellD(ws, curAp, 21)) > 0.005 Or Abs(ToD(Gt("txtFrep")) - CellD(ws, curAp, 22)) > 0.005 Or _
               Abs(ToD(Gt("txtAlt")) - CellD(ws, curAp, 23)) > 0.005 Or Abs(ToD(Gt("txtLunaC")) - CellD(ws, curAp, 27)) > 0.005 Or _
               Abs(ToD(Gt("txtFrR")) - CellD(ws, curAp, 28)) > 0.005 Or Abs(ToD(Gt("txtFrepR")) - CellD(ws, curAp, 29)) > 0.005 Then
                Msg TextC("Do_btnSalv_Click_002")
                Exit Sub
            End If
        End If
    End If
    oB = ""
    oS = ""
    oA = ""
    If Not isNew Then
        oB = CellS(ws, curAp, 3)
        oS = CellS(ws, curAp, 4)
        oA = CellS(ws, curAp, 5)
    End If
    If isNew Then
        rr = n + 1
    Else
        rr = curAp
    End If
    ws.Range(ws.Cells(rr, 3), ws.Cells(rr, 5)).NumberFormat = "@"
    ws.Range(ws.Cells(rr, 8), ws.Cells(rr, 9)).NumberFormat = "@"
    ws.Cells(rr, 1).Value = aid
    ws.Cells(rr, 2).Formula = "=IFERROR(INDEX(" & SH_A & "!$B$2:$B$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0)),"""")"
    ws.Cells(rr, 3).Value = bl
    ws.Cells(rr, 4).Value = sc
    ws.Cells(rr, 5).Value = ap
    ws.Cells(rr, 6).Value = nm
    ws.Cells(rr, 7).Value = Gt("txtPren")
    ws.Cells(rr, 8).Value = cnp
    ws.Cells(rr, 9).Value = Gt("txtTel")
    ws.Cells(rr, 10).Value = mail
    ws.Cells(rr, 11).Value = sup
    ws.Cells(rr, 12).Formula = "=IF(K" & rr & ">0,IFERROR(K" & rr & "/INDEX(" & SH_A & "!$M$2:$M$1000,MATCH(A" & rr & "," & SH_A & "!$A$2:$A$1000,0))*100,0),0)"
    If Ctl("chkMan").Value Then
        ws.Cells(rr, 13).Value = man
    Else
        ws.Cells(rr, 13).ClearContents
    End If
    ws.Cells(rr, 14).Formula = "=IF(M" & rr & "<>"""",M" & rr & ",L" & rr & ")"
    ws.Cells(rr, 15).Value = Gt("txtObs")
    ws.Cells(rr, 16).Value = Ctl("cboTip").Text
    ws.Cells(rr, COL_GL).NumberFormat = "@"
    If Norm(Ctl("cboTip").Text) = Norm("Garaj / boxa") Then
        If Norm(PrApKey()) = Norm(bl & "|" & sc & "|" & ap) Then ws.Cells(rr, COL_GL).Value = "" Else ws.Cells(rr, COL_GL).Value = PrApKey()
    Else
        ws.Cells(rr, COL_GL).Value = ""
    End If
    PutNum ws, rr, 17, "txtCam"
    PutNum ws, rr, 26, "txtPers"
    ws.Cells(rr, 18).Value = Ctl("cboInc").Text
    If Not lockOp Then
        PutNum ws, rr, 19, "txtRest"
        PutNum ws, rr, 20, "txtPenR"
        PutNum ws, rr, 21, "txtFr"
        PutNum ws, rr, 22, "txtFrep"
        PutNum ws, rr, 23, "txtAlt"
        PutNum ws, rr, 27, "txtLunaC"
        PutNum ws, rr, 28, "txtFrR"
        PutNum ws, rr, 29, "txtFrepR"
    End If
    ws.Cells(rr, 24).Value = Gt("txtAltD")
    PutNum ws, rr, 25, "txtSet"
    ws.Cells(rr, 25).NumberFormat = "0.00"
    If Not isNew Then
        If Norm(oB) <> Norm(bl) Or Norm(oS) <> Norm(sc) Or Norm(oA) <> Norm(ap) Then
            RenameApo aid, oB, oS, oA, bl, sc, ap
            PrGarRelink aid, oB & "|" & oS & "|" & oA, bl & "|" & sc & "|" & ap
        End If
    End If
    ws.Range(ws.Cells(rr, 19), ws.Cells(rr, 23)).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 27), ws.Cells(rr, 29)).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 11), ws.Cells(rr, 11)).NumberFormat = "0.00"
    ws.Range(ws.Cells(rr, 12), ws.Cells(rr, 14)).NumberFormat = "0.0000"

    busy = True
    FillBlocScara
    busy = False
    ListAp
    UpdateTot
    ReloadAsList
    RebuildIfAny aid
    If Norm(Ctl("cboTip").Text) = Norm("Garaj / boxa") Then PrStGarSync aid, bl, sc
    If isNew Then
        NewAp
        Msg "Proprietate adaugata."
    Else
        curAp = rr
        ShowCota
        Msg "Modificari salvate."
    End If
    Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
    If Not isNew Then GoNext rr
End Sub

Public Sub Do_btnSterge_Click()
    Dim dB As String, dS As String, dG As Boolean
    If curAp = 0 Then
        Msg "Selecteaza o proprietate din lista."
        Exit Sub
    End If
    If MsgRo("Stergi proprietatea " & Gt("txtAp") & " (" & Gt("txtNume") & ")?", _
              vbYesNo + vbExclamation, "Stergere") = vbNo Then Exit Sub
    dB = CellS(WsP(), curAp, 3)
    dS = CellS(WsP(), curAp, 4)
    dG = (Norm(CellS(WsP(), curAp, 16)) = Norm("Garaj / boxa"))
    DelApoOf SelAsId(), CellS(WsP(), curAp, 3), CellS(WsP(), curAp, 4), CellS(WsP(), curAp, 5)
    PrGarRelink SelAsId(), CellS(WsP(), curAp, 3) & "|" & CellS(WsP(), curAp, 4) & "|" & CellS(WsP(), curAp, 5), ""
    WsP().Rows(curAp).Delete
    If dG Then PrStGarSync SelAsId(), dB, dS
    RebuildIfAny SelAsId()
    busy = True
    FillBlocScara
    busy = False
    NewAp
    ListAp
    UpdateTot
    ReloadAsList
    Msg "Proprietate stearsa."
    Ctl("lblMsg").ForeColor = RGB(0, 120, 0)
End Sub

' ------------------------------------------------------------
'  Asociatii: lista, salvare, stergere
' ------------------------------------------------------------

Public Sub ReloadAsList()
    Dim ws As Worksheet, wp As Worksheet, r As Long, n As Long, i As Long, f As String, hay As String
    Dim cnt As Long, rp As Long, np As Long
    Set ws = WsA()
    Set wp = WsP()
    f = Norm(Ctl("txtAsCauta").Text)
    n = LastRow(ws)
    np = LastRow(wp)
    Ctl("lstAsoc").Clear
    ReDim lstAsRow(0 To 0)
    i = 0
    For r = 2 To n
        If CellS(ws, r, 1) <> "" Then
            hay = Norm(CellS(ws, r, 2) & " " & CellS(ws, r, 3) & " " & CellS(ws, r, 5) & " " & CellS(ws, r, 4))
            If f = "" Or InStr(hay, f) > 0 Then
                cnt = 0
                For rp = 2 To np
                    If CellS(wp, rp, 1) = CellS(ws, r, 1) Then cnt = cnt + 1
                Next rp
                ReDim Preserve lstAsRow(0 To i)
                lstAsRow(i) = r
                Ctl("lstAsoc").AddItem CellS(ws, r, 1)
                Ctl("lstAsoc").List(i, 1) = CellS(ws, r, 2)
                Ctl("lstAsoc").List(i, 2) = CellS(ws, r, 3)
                Ctl("lstAsoc").List(i, 3) = CellS(ws, r, 5)
                Ctl("lstAsoc").List(i, 4) = CStr(cnt)
                i = i + 1
            End If
        End If
    Next r
End Sub

Public Sub Do_txtAsCauta_Change()
    If busy Then Exit Sub
    ReloadAsList
End Sub

Public Sub NewAsocFile()
    Dim tpl As String, nm As String, fp As String, nwb As Workbook
    tpl = CentralDir() & "Sablon_Asociatie.xlsm"
    If Dir(tpl) = "" Then
        MsgRo "Nu gasesc sablonul: " & tpl, vbExclamation
        Exit Sub
    End If
    nm = "Asociatie_noua_" & Format$(Now, "yyyymmdd_hhnnss")
    fp = DbWb.Path & "\" & nm & ".xlsm"
    If Dir(fp) <> "" Then
        MsgRo "Exista deja fisierul " & fp, vbExclamation
        Exit Sub
    End If
    FileCopy tpl, fp
    Application.EnableEvents = False
    Set nwb = Workbooks.Open(fp)
    Application.EnableEvents = True
    EmptyAsocWb nwb
    nwb.Save
    nwb.Close False
    Set nwb = Workbooks.Open(fp)
    Unload frmProprietari
End Sub

' fisierul nou porneste gol chiar daca sablonul a fost folosit: raman doar capetele de tabel,
' foile generate pentru asociatii (LP_1, CASA_1, ...) se sterg; listele comune (functii, sarbatori, texte) raman
Public Sub EmptyAsocWb(ByVal wb As Workbook)
    Dim i As Long, ws As Worksheet, nm As String, n As Long
    Application.DisplayAlerts = False
    For i = wb.Worksheets.Count To 1 Step -1
        Set ws = wb.Worksheets(i)
        nm = ws.Name
        If nm = "START" Or nm = "FUNCTII" Or nm = "SARBATORI" Or nm = "TEXTE" Then
        ElseIf nm Like "*_#*" Or nm = "RAPORT_APOMETRE" Then
            ws.Delete
        Else
            n = ws.UsedRange.Row + ws.UsedRange.Rows.Count
            If n > 2 Then ws.Range(ws.Rows(2), ws.Rows(n)).Delete
        End If
    Next i
    Application.DisplayAlerts = True
End Sub

Public Sub RenameDbFile(ByVal den As String)
    Dim nm As String, i As Long, ch As String, op As String, np As String, k As Long
    If Left$(DbWb.Name, 14) <> "Asociatie_noua" Then Exit Sub
    ' ghilimelele din denumire (ASOCIATIA DE PROPRIETARI "7 AB") se scot, nu devin "_"
    nm = Trim$(Replace(Replace(Replace(den, """", ""), ChrW(8222), ""), ChrW(8221), ""))
    Do While InStr(nm, "  ") > 0
        nm = Replace(nm, "  ", " ")
    Loop
    For i = 1 To Len("\/:*?""<>|")
        ch = Mid$("\/:*?""<>|", i, 1)
        nm = Replace(nm, ch, "_")
    Next i
    If nm = "" Then Exit Sub
    op = DbWb.FullName
    np = DbWb.Path & "\" & nm & ".xlsm"
    k = 1
    Do While Dir(np) <> ""
        k = k + 1
        np = DbWb.Path & "\" & nm & " (" & CStr(k) & ").xlsm"
    Loop
    On Error GoTo er
    Application.DisplayAlerts = False
    DbWb.SaveAs np, 52
    Application.DisplayAlerts = True
    Kill op
    MkDesktopLink np, nm
    Exit Sub
er:
    Application.DisplayAlerts = True
End Sub

Public Sub MkDesktopLink(ByVal target As String, ByVal nm As String)
    Dim sh As Object, lk As Object
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    Set lk = sh.CreateShortcut(sh.SpecialFolders("Desktop") & "\" & nm & ".lnk")
    lk.TargetPath = target
    lk.WorkingDirectory = Left$(target, InStrRev(target, "\") - 1)
    lk.Description = "Registru proprietari - " & nm
    lk.Save
End Sub

' ------------------------------------------------------------
'  Completare date dupa CUI (serviciul public ANAF)
' ------------------------------------------------------------

Public Function JsonStr(ByVal t As String, ByVal key As String, ByVal fromPos As Long) As String
    Dim p As Long, q As Long, ch As String, o As String, e As String
    p = InStr(fromPos, t, """" & key & """:""")
    If p = 0 Then Exit Function
    p = p + Len(key) + 4
    q = p
    Do While q <= Len(t)
        ch = Mid$(t, q, 1)
        If ch = "\" Then
            e = Mid$(t, q + 1, 1)
            If e = "u" Then
                o = o & ChrW(CLng("&H" & Mid$(t, q + 2, 4)))
                q = q + 6
            ElseIf e = "n" Then
                o = o & " "
                q = q + 2
            Else
                o = o & e
                q = q + 2
            End If
        ElseIf ch = """" Then
            Exit Do
        Else
            o = o & ch
            q = q + 1
        End If
    Loop
    JsonStr = Trim$(o)
End Function

Public Function AnafGet(ByVal cui As String, ByRef resp As String) As Boolean
    Dim http As Object, st As Object, urls As Variant, i As Long, body As String
    On Error GoTo fail
    urls = Array("https://webservicesp.anaf.ro/api/PlatitorTvaRest/v9/tva", _
                 "https://webservicesp.anaf.ro/PlatitorTvaRest/api/v8/ws/tva")
    body = "[{""cui"":" & cui & ",""data"":""" & Format$(Date, "yyyy-mm-dd") & """}]"
    For i = 0 To UBound(urls)
        Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        http.setTimeouts 5000, 5000, 15000, 20000
        http.Open "POST", urls(i), False
        http.setRequestHeader "Content-Type", "application/json"
        http.setRequestHeader "Accept", "application/json"
        http.send body
        If http.Status = 200 Then
            Set st = CreateObject("ADODB.Stream")
            st.Type = 1
            st.Open
            st.Write http.responseBody
            st.Position = 0
            st.Type = 2
            st.Charset = "utf-8"
            resp = st.ReadText
            st.Close
            AnafGet = True
            Exit Function
        End If
    Next i
    resp = ""
    Exit Function
fail:
    resp = ""
    AnafGet = False
End Function

Public Sub Do_btnAsCui_Click()
    Dim cui As String, resp As String, p As Long, den As String, adr As String, loc As String
    Dim jud As String, tel As String, p2 As Long, ws As Worksheet, r As Long, n As Long
    Dim stz As String, cls As String, det As String, pin As Long, nz As String
    Dim dIna As String, dRea As String, dRad As String, dPub As String, inactiv As Boolean
    cui = CuiClean(Gt("txtAsCui"))
    If cui = "" Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "Introdu mai intai codul unic de inregistrare."
        Exit Sub
    End If
    If Not CuiOk(cui) Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = TextC("Do_btnAsCui_Click_001")
        Exit Sub
    End If
    Set ws = WsA()
    n = LastRow(ws)
    For r = 2 To n
        If CuiClean(CellS(ws, r, 3)) = cui And curAs = 0 Then
            Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
            Ctl("lblAsMsg").Caption = "Codul unic de inregistrare exista deja in registru: " & CellS(ws, r, 2) & "."
            Exit Sub
        End If
    Next r
    Ctl("lblAsMsg").ForeColor = RGB(0, 0, 160)
    Ctl("lblAsMsg").Caption = "Se interogheaza Agentia Nationala de Administrare Fiscala..."
    DoEvents
    If Not AnafGet(cui, resp) Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = TextC("Do_btnAsCui_Click_002")
        Exit Sub
    End If
    p = InStr(resp, """date_generale""")
    If p = 0 Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = TextC("Do_btnAsCui_Click_003")
        Exit Sub
    End If
    den = JsonStr(resp, "denumire", p)
    adr = JsonStr(resp, "adresa", p)
    tel = JsonStr(resp, "telefon", p)
    stz = JsonStr(resp, "stare_inregistrare", p)
    p2 = InStr(resp, """adresa_sediu_social""")
    If p2 > 0 Then
        loc = JsonStr(resp, "sdenumire_Localitate", p2)
        jud = JsonStr(resp, "sdenumire_Judet", p2)
    End If
    pin = InStr(resp, """stare_inactiv""")
    If pin > 0 Then
        dIna = JsonStr(resp, "dataInactivare", pin)
        dRea = JsonStr(resp, "dataReactivare", pin)
        dPub = JsonStr(resp, "dataPublicare", pin)
        dRad = JsonStr(resp, "dataRadiere", pin)
        inactiv = (InStr(pin, resp, """statusInactivi"":true") > 0)
    End If
    If den = "" Then
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = TextC("Do_btnAsCui_Click_004")
        Exit Sub
    End If
    nz = Norm(stz)
    det = stz
    If dRad <> "" Then
        cls = "RADIATA"
        det = "Radiata din " & dRad
        If stz <> "" Then det = det & " - " & stz
    ElseIf InStr(nz, "radiat") > 0 Then
        cls = "RADIATA"
    ElseIf InStr(nz, "suspend") > 0 Then
        cls = "SUSPENDATA"
    ElseIf inactiv Then
        cls = "INACTIVA"
        det = "Inactiv fiscal"
        If dIna <> "" Then det = det & " din " & dIna
        If dPub <> "" Then det = det & " (publicat " & dPub & ")"
        If stz <> "" Then det = det & " - " & stz
    ElseIf InStr(nz, "inregistrat") > 0 Then
        cls = "ACTIVA"
        If dRea <> "" Then det = det & " (reactivat " & dRea & ")"
    Else
        cls = "DE VERIFICAT"
        If det = "" Then det = "starea nu a fost precizata de Agentia Nationala de Administrare Fiscala"
    End If
    busy = True
    SetT "txtAsDen", den
    If adr <> "" Then SetT "txtAsAdr", adr
    If loc <> "" Then SetT "txtAsLoc", loc
    If jud <> "" Then SetT "txtAsJud", jud
    If tel <> "" And Gt("txtAsTel") = "" Then SetT "txtAsTel", tel
    SetT "txtAsStare", cls
    SetT "txtAsStareD", det
    busy = False
    anafDate = Date
    If cls = "ACTIVA" Then
        Ctl("lblAsMsg").ForeColor = RGB(0, 120, 0)
        Ctl("lblAsMsg").Caption = TextC("Do_btnAsCui_Click_005")
    Else
        Ctl("lblAsMsg").ForeColor = RGB(160, 0, 0)
        Ctl("lblAsMsg").Caption = "ATENTIE - starea la Agentia Nationala de Administrare Fiscala: " & cls & ". " & det
    End If
End Sub


' ============================================================
'  Subtaburile din 3. Proprietari: Date proprietari / Preluare solduri / Apometre / Import date
' ============================================================

Public Sub PrPaint()
    Dim i As Long, c As Object, vis As Boolean
    On Error Resume Next
    vis = (Ctl("mpMain").Value = 2)
    If prSub < 1 Or prSub > 4 Then prSub = 1
    For i = 1 To 4
        Set c = Ctl("btnPr" & CStr(i))
        c.Visible = vis
        If i = prSub Then
            c.BackColor = RGB(31, 78, 121)
            c.ForeColor = RGB(255, 255, 255)
        Else
            c.BackColor = RGB(221, 235, 247)
            c.ForeColor = RGB(0, 0, 0)
        End If
    Next i
End Sub

Public Sub PrNav(ByVal k As Long)
    CalHide
    If k > 1 And SelAsId() = 0 Then
        Msg "Selecteaza mai intai o asociatie."
        Exit Sub
    End If
    Ctl("frAo").Visible = False
    Ctl("frImp").Visible = False
    Ctl("frSo").Visible = False
    Select Case k
        Case 2
            PageVis ncPr, False
            SoLunaFill
            SoFill
            SoldVis
            SoShowSel
            Ctl("lblSoMsg").Caption = ""
            Ctl("frSo").Visible = True
            Ctl("frSo").ZOrder 0
        Case 3
            If curAp = 0 And apN > 0 Then ShowIdx 0
            If curAp = 0 Then
                Msg "Nu exista apartamente in lista. Adauga-le mai intai."
                k = 1
                PageVis ncPr, True
            Else
                AoSelFill
                Do_btnApo_Click
            End If
        Case 4
            Do_btnImp_Click
        Case Else
            k = 1
            PageVis ncPr, True
            Ctl("txtAsF").Visible = False
            SoldVis
            ShowApInfo
            UpdateTot
    End Select
    prSub = k
    PrPaint
    GiRepaint
End Sub

' dupa reincarcarea listei de apartamente, reimprospateaza si selectoarele din subtaburi
Public Sub PrSelRefresh()
    On Error Resume Next
    If Ctl("frSo").Visible Then SoFill
    If Ctl("frAo").Visible Then AoSelFill
End Sub

' ---------------- Preluare solduri ----------------

Private Function SoN(ByVal x As Double) As String
    If Abs(x) < 0.005 Then SoN = "" Else SoN = NumTxt(x)
End Function

Public Sub SoFill()
    Dim ws As Worksheet, n As Long, v As Variant, i As Long, r As Long, arr() As String, old As Boolean
    Dim tR As Double, tL As Double, tP As Double, tF As Double, tFR As Double, tE As Double, tER As Double, tA As Double
    old = busy
    busy = True
    Ctl("lstSo").Clear
    Set ws = WsP()
    n = LastRow(ws)
    If apN > 0 And n >= 2 Then
        v = Blk(ws, n)
        ReDim arr(0 To apN - 1, 0 To 10)
        For i = 0 To apN - 1
            r = apRow(i)
            arr(i, 0) = VS(v, r, 3)
            arr(i, 1) = VS(v, r, 4)
            arr(i, 2) = VS(v, r, 5)
            arr(i, 3) = Trim$(VS(v, r, 6) & " " & VS(v, r, 7))
            arr(i, 4) = SoN(VD(v, r, 27))
            arr(i, 5) = SoN(VD(v, r, 19))
            arr(i, 6) = SoN(VD(v, r, 20))
            arr(i, 7) = SoN(VD(v, r, 21))
            arr(i, 8) = SoN(VD(v, r, 28))
            arr(i, 9) = SoN(VD(v, r, 22))
            arr(i, 10) = SoN(VD(v, r, 29))
            tR = tR + VD(v, r, 19): tL = tL + VD(v, r, 27): tP = tP + VD(v, r, 20)
            tF = tF + VD(v, r, 21): tFR = tFR + VD(v, r, 28)
            tE = tE + VD(v, r, 22): tER = tER + VD(v, r, 29): tA = tA + VD(v, r, 23)
        Next i
        Ctl("lstSo").List = arr
        For i = 0 To apN - 1
            If apRow(i) = curAp Then Ctl("lstSo").ListIndex = i
        Next i
    End If
    Ctl("lblSoTot").Caption = "TOTAL: luna curenta " & NumTxt(tL) & "  |  restante " & NumTxt(tR) & "  |  penalitati " & NumTxt(tP) & vbLf & _
        "Fond rulment: achitat " & NumTxt(tF) & ", restant " & NumTxt(tFR) & "  |  Fond reparatii: achitat " & NumTxt(tE) & ", restant " & NumTxt(tER) & "  |  Alte fonduri " & NumTxt(tA)
    busy = old
End Sub

Public Sub SoShowSel()
    Dim ws As Worksheet
    On Error Resume Next
    If curAp = 0 Then
        Ctl("lblSoAp").Caption = "Alege apartamentul din lista din stanga."
        Exit Sub
    End If
    Set ws = WsP()
    Ctl("lblSoAp").Caption = "Bloc " & CellS(ws, curAp, 3) & ", Scara " & CellS(ws, curAp, 4) & ", Apartament " & CellS(ws, curAp, 5) & _
        vbLf & Trim$(CellS(ws, curAp, 6) & " " & CellS(ws, curAp, 7))
End Sub

'  rezumatul soldurilor apartamentului, in coloana din dreapta a subtabului Date proprietari
Public Sub SoInfo()
    Dim ws As Worksheet, s As String
    On Error Resume Next
    If curAp = 0 Then
        Ctl("lblSoSum").Caption = ""
        Exit Sub
    End If
    Set ws = WsP()
    s = "Luna curenta " & NumTxt(CellD(ws, curAp, 27)) & "  |  restanta " & NumTxt(CellD(ws, curAp, 19)) & vbLf & _
        "Penalitati " & NumTxt(CellD(ws, curAp, 20)) & vbLf & _
        "Fond rulment: achitat " & NumTxt(CellD(ws, curAp, 21)) & ", restant " & NumTxt(CellD(ws, curAp, 28)) & vbLf & _
        "Fond reparatii: achitat " & NumTxt(CellD(ws, curAp, 22)) & ", restant " & NumTxt(CellD(ws, curAp, 29)) & vbLf & _
        "(se modifica in subtabul Preluare solduri)"
    Ctl("lblSoSum").Caption = s
End Sub

Public Sub Do_lstSo_Click()
    Dim i As Long
    If busy Then Exit Sub
    i = Ctl("lstSo").ListIndex
    If i < 0 Or i >= apN Then Exit Sub
    busy = True
    Ctl("lstAp").ListIndex = i
    busy = False
    ShowAp apRow(i)
    Ctl("lblSoMsg").Caption = ""
End Sub

Private Sub SoMsg(ByVal t As String, ByVal ok As Boolean)
    If ok Then
        Ctl("lblSoMsg").ForeColor = RGB(0, 120, 0)
    Else
        Ctl("lblSoMsg").ForeColor = RGB(160, 0, 0)
    End If
    Ctl("lblSoMsg").Caption = t
End Sub

Public Sub Do_btnSoSalv_Click()
    Dim aid As Long, ws As Worksheet, k As Variant, lb As Variant, i As Long, nm As String, keep As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If curAp = 0 Then
        SoMsg "Alege mai intai apartamentul din lista.", False
        Exit Sub
    End If
    If HasLedger(aid) Then
        SoMsg "Soldurile de inceput nu se mai pot modifica: prima luna a fost generata.", False
        Exit Sub
    End If
    If OpLocked(aid) Then
        SoMsg TextC("Do_btnSalv_Click_002"), False
        Exit Sub
    End If
    k = Array("txtLunaC", "txtRest", "txtPenR", "txtFr", "txtFrR", "txtFrep", "txtFrepR", "txtAlt")
    lb = Array("Datorie luna curenta", "Restanta - datorie", "Restanta - penalitati", "Fond rulment achitat", "Fond rulment restant", _
               "Fond reparatii achitat", "Fond reparatii restant", "Alte fonduri achitate")
    For i = 0 To UBound(k)
        nm = CStr(k(i))
        If Gt(nm) <> "" And Not IsNum(Gt(nm)) Then
            SoMsg CStr(lb(i)) & ": scrie o suma pozitiva (de exemplu 125.50 sau 125,50).", False
            FocusC nm
            Exit Sub
        End If
    Next i
    Set ws = WsP()
    PutNum ws, curAp, 19, "txtRest"
    PutNum ws, curAp, 20, "txtPenR"
    PutNum ws, curAp, 21, "txtFr"
    PutNum ws, curAp, 22, "txtFrep"
    PutNum ws, curAp, 23, "txtAlt"
    ws.Cells(curAp, 24).Value = Gt("txtAltD")
    PutNum ws, curAp, 27, "txtLunaC"
    PutNum ws, curAp, 28, "txtFrR"
    PutNum ws, curAp, 29, "txtFrepR"
    ws.Range(ws.Cells(curAp, 19), ws.Cells(curAp, 23)).NumberFormat = "0.00"
    ws.Range(ws.Cells(curAp, 27), ws.Cells(curAp, 29)).NumberFormat = "0.00"
    keep = curAp
    SoFill
    ShowAp keep
    RebuildIfAny aid
    SoMsg "Soldurile au fost salvate pentru " & Replace(Ctl("lblSoAp").Caption, vbLf, " - ") & ".", True
End Sub

' ---------------- Apometre: alegerea apartamentului / proprietarului ----------------

Public Sub AoSelFill()
    Dim ws As Worksheet, v As Variant, n As Long, i As Long, j As Long, r As Long, old As Boolean
    Dim nm() As String, ord() As Long, t As Long
    old = busy
    busy = True
    Ctl("cboAoAp").Clear
    Ctl("cboAoPr").Clear
    Set ws = WsP()
    n = LastRow(ws)
    If apN = 0 Or n < 2 Then
        busy = old
        Exit Sub
    End If
    v = Blk(ws, n)
    ReDim nm(0 To apN - 1)
    ReDim ord(0 To apN - 1)
    ReDim aoPrIx(0 To apN - 1)
    For i = 0 To apN - 1
        r = apRow(i)
        Ctl("cboAoAp").AddItem "Bloc " & VS(v, r, 3) & ", Scara " & VS(v, r, 4) & ", Apartament " & VS(v, r, 5)
        nm(i) = Trim$(VS(v, r, 6) & " " & VS(v, r, 7))
        If nm(i) = "" Then nm(i) = "(fara nume)"
        nm(i) = nm(i) & "  -  apartament " & VS(v, r, 5)
        ord(i) = i
    Next i
    For i = 1 To apN - 1
        t = ord(i)
        j = i - 1
        Do While j >= 0
            If Norm(nm(ord(j))) <= Norm(nm(t)) Then Exit Do
            ord(j + 1) = ord(j)
            j = j - 1
        Loop
        ord(j + 1) = t
    Next i
    For i = 0 To apN - 1
        Ctl("cboAoPr").AddItem nm(ord(i))
        aoPrIx(i) = ord(i)
    Next i
    busy = old
    AoSelSync
End Sub

Public Sub AoSelSync()
    Dim i As Long, old As Boolean
    old = busy
    busy = True
    On Error Resume Next
    For i = 0 To apN - 1
        If apRow(i) = curAp Then Ctl("cboAoAp").ListIndex = i
        If apRow(aoPrIx(i)) = curAp Then Ctl("cboAoPr").ListIndex = i
    Next i
    busy = old
End Sub

Private Sub AoGo(ByVal i As Long)
    If i < 0 Or i >= apN Then Exit Sub
    busy = True
    Ctl("lstAp").ListIndex = i
    busy = False
    ShowAp apRow(i)
    RefreshAo
    AoSelSync
End Sub

Public Sub Do_cboAoAp_Change()
    If busy Then Exit Sub
    AoGo Ctl("cboAoAp").ListIndex
End Sub

Public Sub Do_cboAoPr_Change()
    Dim k As Long
    If busy Then Exit Sub
    k = Ctl("cboAoPr").ListIndex
    If k < 0 Then Exit Sub
    AoGo aoPrIx(k)
End Sub

' ---------------- Luna soldurilor (luna de la care se foloseste programul) ----------------
'  Se alege luna ULTIMEI liste de dinainte de program (cea din care s-a introdus datoria lunii curente).
'  In ASOCIATII col. 14 se pastreaza luna de inceput a programului = luna aleasa + 1.

Public Sub SoLunaFill()
    Dim aid As Long, ds As Date, b As Date, i As Long, old As Boolean
    old = busy
    busy = True
    aid = SelAsId()
    Ctl("cboSoLuna").Clear
    b = DateSerial(Year(Date), Month(Date), 1)
    For i = -36 To 3
        Ctl("cboSoLuna").AddItem LunaTxt(DateAdd("m", i, b))
    Next i
    If aid > 0 Then
        If LunaOf(aid, ds) Then SelCombo "cboSoLuna", LunaTxt(DateSerial(Year(ds), Month(ds) - 1, 1)), True
    End If
    busy = old
    SoLunaInfo
End Sub

Public Sub SoLunaInfo()
    Dim aid As Long, ds As Date
    aid = SelAsId()
    If aid > 0 Then
        If LunaOf(aid, ds) Then
            Ctl("lblSoLunaInfo").Caption = "Prima lista din program: " & LunaTxt(ds)
            Ctl("lbLc").Caption = "Datorie " & LunaTxt(DateSerial(Year(ds), Month(ds) - 1, 1)) & " (lei)"
            Exit Sub
        End If
    End If
    Ctl("lblSoLunaInfo").Caption = "Alege luna soldurilor."
    Ctl("lbLc").Caption = "Datorie luna curenta (lei)"
End Sub

Public Sub Do_cboSoLuna_Change()
    Dim aid As Long, d As Date, ds As Date, ar As Long
    If busy Then Exit Sub
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    If Not ParseMon(Ctl("cboSoLuna").Text, d) Then Exit Sub
    If HasLedger(aid) Then
        SoMsg "Luna soldurilor nu se mai poate schimba: prima luna a fost generata.", False
        SoLunaFill
        Exit Sub
    End If
    ds = DateSerial(Year(d), Month(d) + 1, 1)
    ar = AsRowOf(aid)
    WsA().Cells(ar, 14).Value = ds
    WsA().Cells(ar, 14).NumberFormat = "[$-418]mmmm yyyy"
    RebuildIfAny aid
    SoLunaInfo
    SoMsg "Luna soldurilor: " & LunaTxt(d) & ". Programul face prima lista de plata pentru " & LunaTxt(ds) & ".", True
End Sub
