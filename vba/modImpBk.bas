Attribute VB_Name = "modImpBk"
Option Explicit
Option Private Module

' ============================================================
'  8. Importuri > "Extras bancar" (Excel / CSV exportat din banca)
'  Intrarile devin incasari prin banca pe apartamente (gasite dupa numarul apartamentului si numele
'  platitorului din detalii); iesirile devin plati pe facturile neachitate ale furnizorului
'  (gasit dupa CUI sau denumire; factura dupa numar sau suma). Ce nu se potriveste singur se
'  atribuie in previzualizare (sau ramane neimportat).
' ============================================================

Private Const BK_NF As Long = 8

Private bkN As Long
Private bkRow() As Long, bkDt() As Date, bkAmt() As Double, bkIn() As Boolean, bkDet() As String, bkPay() As String
Private bkRef() As String, bkK() As Long, bkInv() As String, bkSkip() As Boolean, bkNote() As String, bkSt() As String, bkOk() As Boolean
Private bkPv As Variant, bkRws() As Long, bkM As Long, bkAid As Long, bkCont As String
' facturile neachitate (sold la inceputul importului)
Private ivN As Long
Private ivId() As Long, ivFid() As Long, ivFz() As String, ivNr() As String, ivDt() As Date, ivSold() As Double
' alegerile din lista de atribuire (pozitia -> apartament / factura)
Private bkCbIdx() As Long

Public Function BkFieldName(ByVal k As Long) As String
    Select Case k
        Case 1: BkFieldName = "Data tranzactiei"
        Case 2: BkFieldName = "Suma cu semn (+ intrare, - iesire)"
        Case 3: BkFieldName = "Suma intrata (credit)"
        Case 4: BkFieldName = "Suma iesita (debit)"
        Case 5: BkFieldName = "Detalii / explicatie"
        Case 6: BkFieldName = "Platitor / beneficiar"
        Case 7: BkFieldName = "CUI sau cont partener"
        Case 8: BkFieldName = "Referinta / numar document"
    End Select
End Function

Public Function BkIsField(ByVal k As Long, ByVal t As String) As Boolean
    Dim io As Boolean
    io = (InStr(t, "credit") > 0 Or InStr(t, "debit") > 0 Or InStr(t, "intrar") > 0 Or InStr(t, "iesir") > 0 Or InStr(t, "incasar") > 0 Or GiTok(t, "plati"))
    Select Case k
        Case 1
            BkIsField = GiTok(t, "data") And InStr(t, "valut") = 0
        Case 2
            BkIsField = (InStr(t, "suma") > 0 Or InStr(t, "valoare") > 0 Or InStr(t, "amount") > 0) And Not io And InStr(t, "sold") = 0
        Case 3
            BkIsField = (InStr(t, "credit") > 0 Or InStr(t, "intrar") > 0 Or InStr(t, "incasar") > 0) And InStr(t, "sold") = 0
        Case 4
            BkIsField = (InStr(t, "debit") > 0 Or InStr(t, "iesir") > 0 Or GiTok(t, "plati")) And InStr(t, "sold") = 0
        Case 5
            BkIsField = InStr(t, "detalii") > 0 Or InStr(t, "descriere") > 0 Or InStr(t, "explicat") > 0 Or InStr(t, "mentiuni") > 0 _
                        Or InStr(t, "observ") > 0 Or InStr(t, "informatii") > 0
        Case 6
            BkIsField = (InStr(t, "platitor") > 0 Or InStr(t, "beneficiar") > 0 Or InStr(t, "ordonator") > 0 Or InStr(t, "partener") > 0 _
                        Or InStr(t, "nume") > 0 Or InStr(t, "contrapartida") > 0) And InStr(t, "iban") = 0 And InStr(t, "cont") = 0 And InStr(t, "cui") = 0
        Case 7
            BkIsField = GiTok(t, "cui") Or GiTok(t, "cif") Or InStr(t, "cod fiscal") > 0 Or InStr(t, "iban") > 0 Or GiTok(t, "cont")
        Case 8
            BkIsField = (InStr(t, "referinta") > 0 Or GiTok(t, "ref") Or InStr(t, "document") > 0 Or InStr(t, "numar") > 0 Or GiTok(t, "nr")) _
                        And InStr(t, "data") = 0 And InStr(t, "suma") = 0 And InStr(t, "cont") = 0
    End Select
End Function

' ------------------------------------------------------------
'  Panou
' ------------------------------------------------------------

Public Sub BkOpen()
    Dim aid As Long, old As Boolean
    aid = SelAsId()
    If aid = 0 Then
        IpMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    GiUse "Bk", BK_NF, aid
    old = busy
    busy = True
    AcctFill "cboBkCont", aid, ""
    busy = old
    Ctl("lblBkTitle").Caption = "Import extras bancar - " & CellS(WsA(), AsRowOf(aid), 2)
    If Not GiHas() Then GiMsg "Alege contul bancar, apoi fisierul extrasului (Excel / CSV exportat din banca).", True
    GiStep False
    PageVis ncIp, False
    Ctl("frBk").Visible = True
    Ctl("frBk").ZOrder 0
End Sub

Public Sub Do_btnBkClose_Click()
    Ctl("frBk").Visible = False
    PageVis ncIp, True
    GiRepaint
End Sub

Public Sub Do_btnBkBack_Click()
    GiUse "Bk", BK_NF, SelAsId()
    GiStep False
End Sub

Public Sub Do_btnBkFile_Click()
    GiUse "Bk", BK_NF, SelAsId()
    GiFileDialog "Alege extrasul bancar"
End Sub

Public Sub Do_cboBkSh_Change()
    If busy Then Exit Sub
    GiUse "Bk", BK_NF, SelAsId()
    GiShChange
End Sub

Public Sub Do_btnBkRd_Click()
    GiUse "Bk", BK_NF, SelAsId()
    GiReread
End Sub

' ------------------------------------------------------------
'  Potrivirea automata
' ------------------------------------------------------------

' cuvintele textului, normalizate, cu spatii la capete: " plata intretinere ap 12 popescu "
Private Function BkWords(ByVal s As String) As String
    Dim ch As Variant
    s = Norm(s)
    For Each ch In Array(".", ",", ";", ":", "/", "\", "-", "_", "(", ")", "[", "]", "#", "'", """", "+")
        s = Replace(s, CStr(ch), " ")
    Next ch
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    BkWords = " " & Trim$(s) & " "
End Function

' valoarea de dupa unul din cuvintele cheie (ex. "ap 12", "ap12", "bl 7a")
Private Function BkAfter(ByVal w As String, ByVal keys As Variant) As String
    Dim t() As String, i As Long, k As Variant, x As String
    t = Split(Trim$(w), " ")
    For i = 0 To UBound(t)
        For Each k In keys
            If t(i) = CStr(k) And i < UBound(t) Then
                x = t(i + 1)
                If x = "nr" And i + 1 < UBound(t) Then x = t(i + 2)
                If x Like "#*" Or Len(x) <= 2 Then
                    BkAfter = x
                    Exit Function
                End If
            ElseIf Len(t(i)) > Len(CStr(k)) And Left$(t(i), Len(CStr(k))) = CStr(k) And Mid$(t(i), Len(CStr(k)) + 1, 1) Like "#" Then
                BkAfter = Mid$(t(i), Len(CStr(k)) + 1)
                Exit Function
            End If
        Next k
    Next i
End Function

' apartamentul platitorului (0 = nu se stie sigur)
Private Function BkAutoIn(ByVal i As Long, ByRef note As String) As Long
    Dim w As String, ap As String, bl As String, sc As String, k As Long, nh As Long, lastH As Long, nm As String, j As Long, nh2 As Long, last2 As Long
    w = BkWords(bkPay(i) & " " & bkDet(i))
    ap = BkAfter(w, Array("apartamentul", "apartament", "apart", "apt", "ap"))
    bl = BkAfter(w, Array("bloc", "bl"))
    sc = BkAfter(w, Array("scara", "sc"))
    If ap <> "" Then
        k = AptMatch(bkPv, bkRws, bkM, ap, bl, sc, bkPay(i), note)
        If k > 0 Then
            BkAutoIn = k
            note = "dupa apartament" & IIf(note <> "", " si nume", "")
            Exit Function
        End If
    End If
    For j = 1 To bkM
        nm = Norm(Trim$(VS(bkPv, bkRws(j - 1), 6)))
        If InStr(nm, " ") > 0 Then nm = Left$(nm, InStr(nm, " ") - 1)
        If Len(nm) >= 3 Then
            If InStr(w, " " & nm & " ") > 0 Then
                nh = nh + 1
                lastH = j
                If ap <> "" Then
                    If Norm(VS(bkPv, bkRws(j - 1), 5)) = Norm(ap) Then
                        nh2 = nh2 + 1
                        last2 = j
                    End If
                End If
            End If
        End If
    Next j
    If nh = 1 Then
        BkAutoIn = lastH
        note = "dupa nume"
    ElseIf nh2 = 1 Then
        BkAutoIn = last2
        note = "dupa nume si apartament"
    Else
        note = IIf(nh > 1, "mai multi proprietari posibili", "")
    End If
End Function

Private Function BkSig(ByVal t As String) As Boolean
    Select Case t
        Case "sc", "sa", "srl", "s", "r", "l", "si", "de", "pentru", "romania", "company", "com", "co", "grup", "group", "sucursala", "the"
        Case Else: BkSig = (Len(t) >= 4)
    End Select
End Function

' furnizorul din text (CUI sau primul cuvant semnificativ din denumire, si fara puncte: R.A.J.A. = raja); 0 = negasit
Private Function BkFz(ByVal raw As String, ByRef zv As Variant, ByVal nz As Long) As Long
    Dim r As Long, c As String, t() As String, i As Long, n As Long, lastF As Long, w As String
    w = BkWords(raw) & BkWords(Replace(raw, ".", ""))
    For r = 2 To nz
        c = CuiClean(VS(zv, r, 3))
        If Len(c) >= 6 Then
            If InStr(w, " " & c & " ") > 0 Or InStr(w, " ro" & c & " ") > 0 Then
                BkFz = CLng(VD(zv, r, 1))
                Exit Function
            End If
        End If
    Next r
    For r = 2 To nz
        t = Split(Trim$(BkWords(Replace(VS(zv, r, 2), ".", ""))), " ")
        For i = 0 To UBound(t)
            If BkSig(t(i)) Then
                If InStr(w, " " & t(i) & " ") > 0 Then
                    n = n + 1
                    lastF = CLng(VD(zv, r, 1))
                End If
                Exit For
            End If
        Next i
    Next r
    If n = 1 Then BkFz = lastF
End Function

' cat mai este de platit pe factura iv, fara alocarile altor randuri (exceptRow)
Private Function BkSoldLeft(ByVal iv As Long, ByVal exceptRow As Long) As Double
    Dim i As Long, p() As String, q As Long, a() As String, s As Double
    s = ivSold(iv)
    For i = 1 To bkN
        If i <> exceptRow And Not bkIn(i) And bkInv(i) <> "" And Not bkSkip(i) Then
            p = Split(bkInv(i), ";")
            For q = 0 To UBound(p)
                If p(q) <> "" Then
                    a = Split(p(q), ":")
                    If CLng(a(0)) = iv Then s = s - Val(a(1))
                End If
            Next q
        End If
    Next i
    BkSoldLeft = Round(s, 2)
End Function

' facturile de platit pentru iesirea i: dupa numarul facturii din text, dupa suma unei facturi sau suma tuturor
Private Function BkAutoOut(ByVal i As Long, ByVal fid As Long, ByRef note As String) As String
    Dim w As String, j As Long, n As Long, lastJ As Long, tot As Double, s As String, x As Double
    w = BkWords(bkDet(i) & " " & bkPay(i) & " " & bkRef(i))
    For j = 1 To ivN
        If ivFid(j) = fid And Len(Norm(ivNr(j))) >= 3 Then
            If InStr(w, " " & Trim$(BkWords(ivNr(j))) & " ") > 0 Then
                x = BkSoldLeft(j, i)
                If x > 0.005 And bkAmt(i) <= x + 0.005 Then
                    BkAutoOut = CStr(j) & ":" & Str$(bkAmt(i)) & ";"
                    note = "factura " & ivNr(j) & " din detalii"
                    Exit Function
                End If
            End If
        End If
    Next j
    For j = 1 To ivN
        If ivFid(j) = fid Then
            x = BkSoldLeft(j, i)
            If x > 0.005 Then
                tot = tot + x
                s = s & CStr(j) & ":" & Str$(x) & ";"
                If Abs(x - bkAmt(i)) < 0.005 Then
                    n = n + 1
                    lastJ = j
                End If
            End If
        End If
    Next j
    If n = 1 Then
        BkAutoOut = CStr(lastJ) & ":" & Str$(bkAmt(i)) & ";"
        note = "factura " & ivNr(lastJ) & " (aceeasi suma)"
    ElseIf Abs(tot - bkAmt(i)) < 0.005 And s <> "" Then
        BkAutoOut = s
        note = "toate facturile neachitate ale furnizorului"
    End If
End Function

' ------------------------------------------------------------
'  Analiza
' ------------------------------------------------------------

Private Function BkAnalyze(ByVal aid As Long) As Boolean
    Dim r As Long, n As Long, x As Double, y As Double, st As Long, s As String, e As String
    Dim zv As Variant, nz As Long, fv As Variant, nf As Long, pv As Variant, np As Long, paid() As Double, fid As Long, note As String
    GiReadMap
    If GiMapC(1) = 0 Then
        GiMsg "Alege coloana cu data tranzactiei.", False
        Exit Function
    End If
    If GiMapC(2) = 0 And GiMapC(3) = 0 And GiMapC(4) = 0 Then
        GiMsg "Alege coloana cu suma (cu semn) sau coloanele cu suma intrata / iesita.", False
        Exit Function
    End If
    bkCont = Trim$(Ctl("cboBkCont").Text)
    If bkCont = "" Then
        GiMsg "Alege contul bancar al extrasului.", False
        Exit Function
    End If
    bkAid = aid
    bkM = SortedApts(aid, bkPv, bkRws)
    ' facturile neachitate
    nz = LoadBlk(DbWb.Worksheets(SH_FZ), zv, 9)
    nf = LoadBlk(DbWb.Worksheets(SH_FA), fv, 11)
    np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
    ivN = 0
    ReDim ivId(1 To nf + 1): ReDim ivFid(1 To nf + 1): ReDim ivFz(1 To nf + 1): ReDim ivNr(1 To nf + 1): ReDim ivDt(1 To nf + 1): ReDim ivSold(1 To nf + 1)
    If nf >= 2 Then
        paid = PaidArr(fv, nf, pv, np)
        For r = 2 To nf
            If VS(fv, r, 2) = CStr(aid) Then
                x = Round(VD(fv, r, 9) - paid(r), 2)
                If x > 0.005 Then
                    ivN = ivN + 1
                    ivId(ivN) = CLng(VD(fv, r, 1))
                    ivFid(ivN) = CLng(VD(fv, r, 4))
                    ivFz(ivN) = BkFzName(zv, nz, ivFid(ivN))
                    ivNr(ivN) = VS(fv, r, 5)
                    If IsDate(fv(r, 6)) Then ivDt(ivN) = CDate(fv(r, 6))
                    ivSold(ivN) = x
                End If
            End If
        Next r
    End If
    ReDim bkRow(1 To GiNR()): ReDim bkDt(1 To GiNR()): ReDim bkAmt(1 To GiNR()): ReDim bkIn(1 To GiNR()): ReDim bkDet(1 To GiNR())
    ReDim bkPay(1 To GiNR()): ReDim bkRef(1 To GiNR()): ReDim bkK(1 To GiNR()): ReDim bkInv(1 To GiNR()): ReDim bkSkip(1 To GiNR())
    ReDim bkNote(1 To GiNR()): ReDim bkSt(1 To GiNR()): ReDim bkOk(1 To GiNR())
    For r = GiHr() + 1 To GiNR()
        s = Norm(GiF(r, 5) & " " & GiF(r, 6))
        If InStr(s, "sold initial") > 0 Or InStr(s, "sold final") > 0 Or Left$(s, 5) = "total" Or Left$(Norm(GiF(r, 1)), 4) = "sold" Then GoTo nxt
        ' suma si sensul
        x = 0: y = 0
        If GiMapC(3) > 0 Or GiMapC(4) > 0 Then
            If GiNum(r, GiMapC(3), x) <> 1 Then x = 0
            If GiNum(r, GiMapC(4), y) <> 1 Then y = 0
            x = Abs(x) - Abs(y)
        End If
        If Abs(x) < 0.005 And GiMapC(2) > 0 Then
            If GiNum(r, GiMapC(2), y) = 1 Then x = y
        End If
        If Abs(x) < 0.005 Then GoTo nxt
        n = n + 1
        bkN = n
        bkRow(n) = r
        bkIn(n) = (x > 0)
        bkAmt(n) = Round(Abs(x), 2)
        bkDet(n) = GiF(r, 5)
        bkPay(n) = GiF(r, 6)
        bkRef(n) = GiF(r, 8)
        bkNote(n) = ""
        e = ""
        s = GiF(r, 1)
        If Not GiParseDt(s, bkDt(n)) Then bkDt(n) = 0
        If bkDt(n) > 0 Then
            If bkIn(n) Then
                bkK(n) = BkAutoIn(n, note)
                bkNote(n) = note
            Else
                fid = BkFz(bkDet(n) & " " & bkPay(n) & " " & GiF(r, 7), zv, nz)
                If fid > 0 Then
                    bkInv(n) = BkAutoOut(n, fid, note)
                    bkNote(n) = IIf(bkInv(n) = "", "furnizor " & BkFzName(zv, nz, fid) & ": nicio factura potrivita", note)
                ElseIf InStr(BkWords(bkDet(n)), " comision") > 0 Or InStr(BkWords(bkDet(n)), " taxa ") > 0 Then
                    bkNote(n) = "comision bancar: inregistreaza-l ca bon fiscal / factura"
                End If
            End If
        End If
nxt:
    Next r
    bkN = n
    If n = 0 Then
        GiMsg "Nu am gasit tranzactii sub titluri. Verifica randul cu titluri si coloanele cu data si suma.", False
        Exit Function
    End If
    For r = 1 To bkN
        BkEval r
    Next r
    BkAnalyze = True
End Function

Private Function BkFzName(ByRef zv As Variant, ByVal nz As Long, ByVal fid As Long) As String
    Dim r As Long
    For r = 2 To nz
        If CLng(VD(zv, r, 1)) = fid Then
            BkFzName = VS(zv, r, 2)
            Exit Function
        End If
    Next r
End Function

' starea randului i dupa atribuirea curenta
Private Sub BkEval(ByVal i As Long)
    Dim e As String, cv As Variant, nc As Long, q As Long, key As String, p() As String, a() As String, j As Long, pv As Variant, np As Long
    If bkDt(i) = 0 Then
        e = "data neinteleasa: " & GiF(bkRow(i), 1)
    ElseIf bkDt(i) > Date Then
        e = "data in viitor"
    ElseIf PerLockMsg(bkAid, bkDt(i)) <> "" Then
        e = "perioada blocata"
    ElseIf bkSkip(i) Then
        e = "nu se importa (ales de tine)"
    ElseIf bkIn(i) Then
        If bkK(i) = 0 Then
            e = "alege apartamentul" & IIf(bkNote(i) <> "", " (" & bkNote(i) & ")", "")
        Else
            key = AptKey(bkPv, bkRws(bkK(i) - 1))
            nc = LoadBlk(DbWb.Worksheets(SH_CH), cv, 18)
            For q = 2 To nc
                If VS(cv, q, 2) = CStr(bkAid) And VS(cv, q, 3) = "BANCA" And VS(cv, q, 7) = key And VS(cv, q, 18) = BkDoc(i) Then
                    If Abs(VD(cv, q, 9) - bkAmt(i)) < 0.005 Then e = "incasarea exista deja"
                End If
            Next q
        End If
    Else
        If bkInv(i) = "" Then
            e = IIf(bkNote(i) <> "", bkNote(i) & "; ", "") & "alege factura"
        Else
            np = LoadBlk(DbWb.Worksheets(SH_PL), pv, 7)
            p = Split(bkInv(i), ";")
            For j = 0 To UBound(p)
                If p(j) <> "" Then
                    a = Split(p(j), ":")
                    For q = 2 To np
                        If CLng(VD(pv, q, 2)) = ivId(CLng(a(0))) And Abs(VD(pv, q, 4) - Val(a(1))) < 0.005 And VS(pv, q, 6) = BkDoc(i) Then
                            If IsDate(pv(q, 3)) Then
                                If CDate(pv(q, 3)) = bkDt(i) Then e = "plata exista deja"
                            End If
                        End If
                    Next q
                End If
            Next j
        End If
    End If
    bkSt(i) = e
    bkOk(i) = (e = "")
End Sub

Private Function BkDoc(ByVal i As Long) As String
    If bkRef(i) <> "" Then BkDoc = bkRef(i) Else BkDoc = "Extras " & Format$(bkDt(i), "dd.mm.yyyy")
End Function

Private Function BkAsTxt(ByVal i As Long) As String
    Dim p() As String, a() As String, j As Long, s As String, r As Long
    If bkIn(i) Then
        If bkK(i) > 0 Then
            r = bkRws(bkK(i) - 1)
            BkAsTxt = AptLbl(bkPv, r)
        End If
    ElseIf bkInv(i) <> "" Then
        p = Split(bkInv(i), ";")
        For j = 0 To UBound(p)
            If p(j) <> "" Then
                a = Split(p(j), ":")
                s = s & IIf(s = "", ivFz(CLng(a(0))) & " ", ", ") & ivNr(CLng(a(0)))
            End If
        Next j
        BkAsTxt = s
    End If
End Function

Private Sub BkShowList()
    Dim i As Long, a() As Variant, nOk As Long, nBad As Long, sIn As Double, sOut As Double, li As Long
    li = Ctl("lstBk").ListIndex
    ReDim a(0 To bkN - 1, 0 To 6)
    For i = 1 To bkN
        a(i - 1, 0) = bkRow(i)
        a(i - 1, 1) = IIf(bkDt(i) > 0, Format$(bkDt(i), "dd.mm.yyyy"), "")
        a(i - 1, 2) = IIf(bkIn(i), "intrare", "iesire")
        a(i - 1, 3) = Format$(bkAmt(i), "0.00")
        a(i - 1, 4) = Trim$(bkPay(i) & " " & bkDet(i))
        a(i - 1, 5) = BkAsTxt(i)
        If bkOk(i) Then
            a(i - 1, 6) = "se importa" & IIf(bkNote(i) <> "", " (" & bkNote(i) & ")", "")
            nOk = nOk + 1
            If bkIn(i) Then sIn = sIn + bkAmt(i) Else sOut = sOut + bkAmt(i)
        Else
            a(i - 1, 6) = bkSt(i)
            nBad = nBad + 1
        End If
    Next i
    Ctl("lstBk").Clear
    Ctl("lstBk").List = a
    If li >= 0 And li < bkN Then Ctl("lstBk").ListIndex = li
    Ctl("lblBkSum").Caption = CStr(bkN) & " tranzactii: " & CStr(nOk) & " de importat (incasari " & Format$(sIn, "#,##0.00") & " lei, plati " & _
        Format$(sOut, "#,##0.00") & " lei)" & IIf(nBad > 0, ", " & CStr(nBad) & " neatribuite sau cu probleme (nu se importa)", "") & "."
    Ctl("lblBkSum").ForeColor = IIf(nBad > 0, RGB(160, 0, 0), RGB(0, 120, 0))
    Ctl("btnBkGo").Enabled = (nOk > 0)
End Sub

Public Sub Do_btnBkPrev_Click()
    Dim aid As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    GiUse "Bk", BK_NF, aid
    If Not GiHas() Then
        GiMsg "Alege mai intai fisierul.", False
        Exit Sub
    End If
    If Not BkAnalyze(aid) Then Exit Sub
    GiSaveMap
    Ctl("cboBkAs").Clear
    Ctl("lstBk").ListIndex = -1
    BkShowList
    Ctl("lblBkNote").Caption = "Selecteaza o tranzactie din lista, alege dedesubt apartamentul (la intrari) sau factura (la iesiri) si apasa Atribuie. " & _
        "Intrarile acopera intai cea mai veche luna datorata; ce ramane devine avans. Contul: " & bkCont & "."
    GiStep True
End Sub

' lista de atribuire pentru tranzactia selectata
Public Sub Do_lstBk_Click()
    Dim i As Long, j As Long, c As Object, r As Long, x As Double, n As Long
    i = Ctl("lstBk").ListIndex + 1
    If i < 1 Or i > bkN Then Exit Sub
    Set c = Ctl("cboBkAs")
    ReDim bkCbIdx(0 To IIf(bkIn(i), bkM, ivN) + 1)
    If bkIn(i) Then
        AptCboFill c, bkPv, bkRws, bkM, bkK(i)
        For j = 1 To bkM
            bkCbIdx(j) = j
        Next j
    Else
        c.Clear
        c.AddItem "(nu se importa)"
        For j = 1 To ivN
            x = BkSoldLeft(j, i)
            If x > 0.005 Then
                n = n + 1
                c.AddItem ivFz(j) & " - factura " & ivNr(j) & IIf(ivDt(j) > 0, " din " & Format$(ivDt(j), "dd.mm.yyyy"), "") & " - de plata " & Format$(x, "0.00") & " lei"
                bkCbIdx(n) = j
            End If
        Next j
    End If
    If c.ListIndex < 0 Then c.ListIndex = 0
    Ctl("lblBkNote").Caption = IIf(bkIn(i), "Intrare de " & Format$(bkAmt(i), "0.00") & " lei: alege apartamentul platitorului.", _
        "Iesire de " & Format$(bkAmt(i), "0.00") & " lei: alege factura platita (suma nu poate depasi ce mai este de plata pe ea).") & " Apoi apasa Atribuie."
End Sub

Public Sub Do_btnBkAs_Click()
    Dim i As Long, k As Long, iv As Long, x As Double
    i = Ctl("lstBk").ListIndex + 1
    If i < 1 Or i > bkN Then
        Ctl("lblBkNote").Caption = "Selecteaza mai intai o tranzactie din lista."
        Exit Sub
    End If
    k = Ctl("cboBkAs").ListIndex
    If k <= 0 Then
        bkSkip(i) = True
    Else
        bkSkip(i) = False
        If bkIn(i) Then
            bkK(i) = bkCbIdx(k)
            bkNote(i) = "atribuit de tine"
        Else
            iv = bkCbIdx(k)
            x = BkSoldLeft(iv, i)
            If bkAmt(i) > x + 0.005 Then
                Ctl("lblBkNote").Caption = "Suma tranzactiei (" & Format$(bkAmt(i), "0.00") & " lei) depaseste ce mai este de plata pe factura (" & Format$(x, "0.00") & " lei)."
                Exit Sub
            End If
            bkInv(i) = CStr(iv) & ":" & Str$(bkAmt(i)) & ";"
            bkNote(i) = "atribuit de tine"
        End If
    End If
    BkEval i
    BkShowList
    Ctl("lblBkNote").Caption = "Randul " & CStr(bkRow(i)) & ": " & IIf(bkOk(i), "se importa.", bkSt(i))
End Sub

' ------------------------------------------------------------
'  Import (din previzualizare: atribuirile facute raman)
' ------------------------------------------------------------

Public Sub Do_btnBkGo_Click()
    Dim aid As Long, i As Long, j As Long, t As Long, ord() As Long, n As Long, key As String, det As String, av As Double
    Dim p() As String, a() As String, q As Long, pay As Double, nIn As Long, nOut As Long, sIn As Double, sOut As Double, nNo As Long, bad As String, pl As String
    aid = SelAsId()
    If aid = 0 Or aid <> bkAid Or bkN = 0 Then Exit Sub
    ReDim ord(1 To bkN)
    For i = 1 To bkN
        If bkOk(i) Then
            n = n + 1
            ord(n) = i
        End If
    Next i
    If n = 0 Then Exit Sub
    If MsgRo("Import " & CStr(n) & " tranzactii din extras in contul " & bkCont & "?", vbQuestion + vbYesNo, "Import extras bancar") <> vbYes Then Exit Sub
    ' in ordinea datei: incasarile din aceeasi zi inaintea platilor
    For i = 2 To n
        t = ord(i)
        j = i - 1
        Do While j >= 1
            If bkDt(ord(j)) < bkDt(t) Or (bkDt(ord(j)) = bkDt(t) And (bkIn(ord(j)) Or Not bkIn(t))) Then Exit Do
            ord(j + 1) = ord(j)
            j = j - 1
        Loop
        ord(j + 1) = t
    Next i
    FastOn
    On Error GoTo eh
    For j = 1 To n
        i = ord(j)
        If bkIn(i) Then
            key = AptKey(bkPv, bkRws(bkK(i) - 1))
            det = ChDetailFor(aid, key, bkAmt(i), 0, 0, 0, av)
            pl = bkPay(i)
            If pl = "" Then pl = Trim$(VS(bkPv, bkRws(bkK(i) - 1), 6) & " " & VS(bkPv, bkRws(bkK(i) - 1), 7))
            ChSave aid, key, pl, bkDt(i), bkCont, 0, BkDoc(i), "", 0, bkAmt(i), 0, 0, 0, det, Left$("Extras bancar: " & bkDet(i), 250)
            nIn = nIn + 1
            sIn = sIn + bkAmt(i)
        Else
            If SrcAvail(aid, bkDt(i), bkCont) < bkAmt(i) - 0.005 Then
                nNo = nNo + 1
            Else
                p = Split(bkInv(i), ";")
                For q = 0 To UBound(p)
                    If p(q) <> "" Then
                        a = Split(p(q), ":")
                        pay = Round(Val(a(1)), 2)
                        If pay > 0.004 Then PlSave ivId(CLng(a(0))), bkDt(i), pay, bkCont, BkDoc(i), Left$("Extras bancar: " & bkDet(i), 250)
                    End If
                Next q
                nOut = nOut + 1
                sOut = sOut + bkAmt(i)
            End If
        End If
    Next j
    FastOff
    GoTo fin
eh:
    bad = Err.Description
    FastReset
fin:
    AutoReg
    Ctl("frBk").Visible = False
    PageVis ncIp, True
    GiRepaint
    bkN = 0
    If bad <> "" Then
        IpMsg "Importul extrasului s-a oprit (eroare: " & bad & ") dupa " & CStr(nIn + nOut) & " tranzactii; cele importate sunt in registre.", False
    Else
        IpMsg "Extras importat: " & CStr(nIn) & " incasari (" & Format$(sIn, "#,##0.00") & " lei) si " & CStr(nOut) & " plati de facturi (" & Format$(sOut, "#,##0.00") & " lei)" & _
              IIf(nNo > 0, "; " & CStr(nNo) & " plati sarite: sold insuficient in cont la data lor", "") & ".", (nNo = 0)
    End If
End Sub
