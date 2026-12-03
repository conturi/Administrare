Attribute VB_Name = "modAnaf"
Option Explicit
Option Private Module

' ============================================================
'  8. Importuri > "Facturi direct din SPV (ANAF e-Factura)"
'  Autorizare OAuth ANAF (o data, cu certificatul calificat): adresa de autentificare se deschide in
'  browser, codul din bara de adrese se lipeste in program si se schimba pe tokenuri (in cel mult 60 s).
'  Accesul (90 de zile) se reinnoieste singur cu tokenul de reinnoire (365 de zile; ANAF il schimba la
'  fiecare reinnoire). Datele de acces stau doar pe acest calculator, in %APPDATA%\RegistruCentral,
'  nu in fisierele asociatiilor. Facturile primite se descarca (ZIP cu XML + semnatura) si intra in
'  importul de facturi XML (modImpFx).
' ============================================================

Private Const AN_AUTH As String = "https://logincert.anaf.ro/anaf-oauth2/v1/authorize"
Private Const AN_TOKEN As String = "https://logincert.anaf.ro/anaf-oauth2/v1/token"
Private Const AN_API As String = "https://api.anaf.ro/prod/FCTEL/rest/"

Private anKeys As Collection

' ------------------------------------------------------------
'  Datele de acces (fisier local)
' ------------------------------------------------------------

Private Function AnDir() As String
    AnDir = Environ$("APPDATA") & "\RegistruCentral"
    If Dir(AnDir, vbDirectory) = "" Then MkDir AnDir
End Function

Private Function AnFile() As String
    AnFile = AnDir() & "\anaf_efactura.txt"
End Function

Private Sub AnLoad()
    Dim f As Integer, ln As String, p As Long
    Set anKeys = New Collection
    If Dir(AnFile()) = "" Then Exit Sub
    f = FreeFile
    Open AnFile() For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        p = InStr(ln, "=")
        If p > 1 Then
            On Error Resume Next
            anKeys.Add Mid$(ln, p + 1), Left$(ln, p - 1)
            On Error GoTo 0
        End If
    Loop
    Close #f
End Sub

Private Function AnGet(ByVal k As String) As String
    If anKeys Is Nothing Then AnLoad
    On Error Resume Next
    AnGet = anKeys(k)
End Function

Private Sub AnPut(ByVal k As String, ByVal v As String)
    If anKeys Is Nothing Then AnLoad
    On Error Resume Next
    anKeys.Remove k
    On Error GoTo 0
    anKeys.Add v, k
End Sub

Private Sub AnSave()
    Dim f As Integer, k As Variant
    f = FreeFile
    Open AnFile() For Output As #f
    For Each k In Array("cid", "sec", "red", "at", "rt", "exp", "rexp")
        Print #f, CStr(k) & "=" & AnGet(CStr(k))
    Next k
    Close #f
End Sub

' ------------------------------------------------------------
'  Utilitare: codare, JSON, HTTP
' ------------------------------------------------------------

Private Function AnUrlEnc(ByVal s As String) As String
    Dim i As Long, c As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c Like "[A-Za-z0-9]" Or c = "-" Or c = "_" Or c = "." Or c = "~" Then
            AnUrlEnc = AnUrlEnc & c
        Else
            AnUrlEnc = AnUrlEnc & "%" & Right$("0" & Hex$(Asc(c)), 2)
        End If
    Next i
End Function

Private Function AnB64(ByVal s As String) As String
    Dim st As Object, b As Variant, x As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText s
    st.Position = 0
    st.Type = 1
    st.Position = 3
    b = st.Read
    st.Close
    Set x = CreateObject("MSXML2.DOMDocument.6.0").createElement("b")
    x.DataType = "bin.base64"
    x.nodeTypedValue = b
    AnB64 = Replace(Replace(x.Text, vbLf, ""), vbCr, "")
End Function

' valoarea cheii dintr-un text JSON (sir sau numar), de la pozitia pos; pos avanseaza dupa valoare
Private Function AnJ(ByVal t As String, ByVal key As String, ByRef pos As Long) As String
    Dim p As Long, q As Long, ch As String, o As String
    If pos < 1 Then pos = 1
    p = InStr(pos, t, """" & key & """")
    If p = 0 Then
        pos = 0
        Exit Function
    End If
    p = p + Len(key) + 2
    Do While p <= Len(t)
        ch = Mid$(t, p, 1)
        If ch <> " " And ch <> ":" And ch <> vbTab And ch <> vbCr And ch <> vbLf Then Exit Do
        p = p + 1
    Loop
    If Mid$(t, p, 1) = """" Then
        q = p + 1
        Do While q <= Len(t)
            ch = Mid$(t, q, 1)
            If ch = "\" Then
                o = o & Mid$(t, q + 1, 1)
                q = q + 2
            ElseIf ch = """" Then
                Exit Do
            Else
                o = o & ch
                q = q + 1
            End If
        Loop
    Else
        q = p
        Do While q <= Len(t)
            ch = Mid$(t, q, 1)
            If ch = "," Or ch = "}" Or ch = "]" Or ch = " " Or ch = vbCr Or ch = vbLf Then Exit Do
            o = o & ch
            q = q + 1
        Loop
    End If
    pos = q + 1
    AnJ = o
End Function

' cerere HTTP; intoarce codul de stare (0 = fara retea); txt = raspunsul ca text, bytes = raspunsul brut
Private Function AnHttp(ByVal method As String, ByVal url As String, ByVal body As String, ByVal auth As String, _
                        ByVal ctype As String, ByRef txt As String, ByRef bytes As Variant) As Long
    Dim h As Object, st As Object
    On Error GoTo fail
    Set h = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    h.setTimeouts 10000, 10000, 30000, 60000
    h.Open method, url, False
    If auth <> "" Then h.setRequestHeader "Authorization", auth
    If ctype <> "" Then h.setRequestHeader "Content-Type", ctype
    If body <> "" Then h.send body Else h.send
    AnHttp = h.Status
    bytes = h.responseBody
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write bytes
    st.Position = 0
    st.Type = 2
    st.Charset = "utf-8"
    txt = st.ReadText
    st.Close
    Exit Function
fail:
    txt = Err.Description
    AnHttp = 0
End Function

' data de expirare din tokenul JWT (campul exp, secunde de la 1970); 0 = necunoscuta
Private Function AnJwtExp(ByVal tok As String) As Date
    Dim p() As String, s As String, x As Object, b() As Byte, js As String, e As String, pos As Long
    On Error GoTo fail
    p = Split(tok, ".")
    If UBound(p) < 1 Then Exit Function
    s = Replace(Replace(p(1), "-", "+"), "_", "/")
    Do While Len(s) Mod 4 <> 0
        s = s & "="
    Loop
    Set x = CreateObject("MSXML2.DOMDocument.6.0").createElement("b")
    x.DataType = "bin.base64"
    x.Text = s
    b = x.nodeTypedValue
    js = StrConv(b, vbUnicode)
    pos = 1
    e = AnJ(js, "exp", pos)
    If IsNumeric(e) Then AnJwtExp = DateSerial(1970, 1, 1) + CDbl(e) / 86400#
    Exit Function
fail:
    AnJwtExp = 0
End Function

' ------------------------------------------------------------
'  Panou
' ------------------------------------------------------------

Private Sub AnMsg(ByVal t As String, ByVal ok As Boolean)
    Ctl("lblAnMsg").ForeColor = IIf(ok, RGB(0, 120, 0), RGB(160, 0, 0))
    Ctl("lblAnMsg").Caption = t
    DoEvents
End Sub

Private Function AnCif(ByVal aid As Long) As String
    AnCif = CuiClean(CellS(WsA(), AsRowOf(aid), 3))
End Function

Public Sub AnOpen()
    Dim aid As Long
    aid = SelAsId()
    If aid = 0 Then
        IpMsg "Selecteaza mai intai asociatia (alege asociatia in tabul 1. Asociatie).", False
        Exit Sub
    End If
    Set anKeys = Nothing
    SetT "txtAnCid", AnGet("cid")
    SetT "txtAnSec", AnGet("sec")
    SetT "txtAnRed", IIf(AnGet("red") = "", "https://localhost/anaf", AnGet("red"))
    SetT "txtAnCode", ""
    If Gt("txtAnZile") = "" Then SetT "txtAnZile", "60"
    Ctl("lblAnTitle").Caption = "Facturi direct din SPV (ANAF e-Factura) - " & CellS(WsA(), AsRowOf(aid), 2)
    Ctl("lbAnCif").Caption = IIf(AnCif(aid) = "", "Asociatia nu are CUI completat (1. Asociatie).", "CUI-ul asociatiei: " & AnCif(aid))
    AnStatus
    AnMsg "", True
    PageVis ncIp, False
    Ctl("frAn").Visible = True
    Ctl("frAn").ZOrder 0
End Sub

Public Sub Do_btnAnClose_Click()
    Ctl("frAn").Visible = False
    PageVis ncIp, True
    GiRepaint
End Sub

Private Sub AnStatus()
    Dim e As String, r As String
    e = AnGet("exp")
    r = AnGet("rexp")
    If AnGet("rt") = "" Then
        Ctl("lblAnSt").ForeColor = RGB(160, 0, 0)
        Ctl("lblAnSt").Caption = "Neautorizat: fa pasul 2 (o singura data, cu tokenul)."
    Else
        Ctl("lblAnSt").ForeColor = RGB(0, 120, 0)
        Ctl("lblAnSt").Caption = "Autorizat. Accesul curent este valabil pana la " & e & "; se reinnoieste singur pana la " & r & _
            " (dupa aceea refaci pasul 2)."
    End If
End Sub

Public Sub Do_btnAnSave_Click()
    Dim red As String
    red = Trim$(Gt("txtAnRed"))
    If Trim$(Gt("txtAnCid")) = "" Or Trim$(Gt("txtAnSec")) = "" Then
        AnMsg "Completeaza Client ID si Client Secret, primite la inregistrarea aplicatiei pe anaf.ro.", False
        Exit Sub
    End If
    If LCase$(Left$(red, 8)) <> "https://" Then
        AnMsg "Adresa de intoarcere trebuie sa inceapa cu https:// si sa fie exact cea inregistrata la ANAF (de exemplu https://localhost/anaf).", False
        Exit Sub
    End If
    If Trim$(Gt("txtAnCid")) <> AnGet("cid") Then
        ' alta aplicatie: autorizarea veche nu mai e valabila
        AnPut "at", ""
        AnPut "rt", ""
        AnPut "exp", ""
        AnPut "rexp", ""
    End If
    AnPut "cid", Trim$(Gt("txtAnCid"))
    AnPut "sec", Trim$(Gt("txtAnSec"))
    AnPut "red", red
    AnSave
    AnStatus
    AnMsg "Datele aplicatiei au fost salvate pe acest calculator. Urmeaza pasul 2.", True
End Sub

Public Sub Do_btnAnAuth_Click()
    Dim url As String
    If AnGet("cid") = "" Or AnGet("red") = "" Then
        AnMsg "Salveaza mai intai datele aplicatiei (pasul 1).", False
        Exit Sub
    End If
    url = AN_AUTH & "?response_type=code&client_id=" & AnUrlEnc(AnGet("cid")) & "&redirect_uri=" & AnUrlEnc(AnGet("red")) & "&token_content_type=jwt"
    On Error GoTo fail
    CreateObject("Shell.Application").ShellExecute url
    AnMsg "S-a deschis pagina ANAF in browser. Alege certificatul, apoi copiaza adresa din bara de adrese (contine code=...), lipeste-o mai sus si apasa Obtine accesul in cel mult 60 de secunde.", True
    Exit Sub
fail:
    AnMsg "Nu am putut deschide browserul: " & Err.Description, False
End Sub

' schimba codul (lipit din bara de adrese) pe tokenuri
Public Sub Do_btnAnTok_Click()
    Dim s As String, code As String, p As Long, q As Long, txt As String, b As Variant, st As Long, pos As Long, at As String, rt As String
    s = Trim$(Gt("txtAnCode"))
    p = InStr(s, "code=")
    If p > 0 Then
        code = Mid$(s, p + 5)
        q = InStr(code, "&")
        If q > 0 Then code = Left$(code, q - 1)
    Else
        code = s
    End If
    If code = "" Then
        AnMsg "Lipeste adresa din bara de adrese a browserului (cea cu code=...).", False
        Exit Sub
    End If
    AnMsg "Se obtine accesul de la ANAF...", True
    st = AnHttp("POST", AN_TOKEN, "grant_type=authorization_code&code=" & AnUrlEnc(code) & "&redirect_uri=" & AnUrlEnc(AnGet("red")) & _
                "&token_content_type=jwt", "Basic " & AnB64(AnGet("cid") & ":" & AnGet("sec")), "application/x-www-form-urlencoded", txt, b)
    pos = 1: at = AnJ(txt, "access_token", pos)
    pos = 1: rt = AnJ(txt, "refresh_token", pos)
    If st <> 200 Or at = "" Then
        AnMsg "ANAF a refuzat codul (" & AnErr(st, txt) & "). Codul e valabil doar 60 de secunde si o singura data: refa pasul 2.", False
        Exit Sub
    End If
    AnStore at, rt
    SetT "txtAnCode", ""
    AnStatus
    AnMsg "Acces obtinut. Poti descarca facturile (pasul 3).", True
End Sub

Private Function AnErr(ByVal st As Long, ByVal txt As String) As String
    Dim pos As Long, e As String
    pos = 1: e = AnJ(txt, "error_description", pos)
    If e = "" Then pos = 1: e = AnJ(txt, "error", pos)
    If e = "" Then pos = 1: e = AnJ(txt, "eroare", pos)
    If e = "" Then e = Left$(Trim$(txt), 120)
    AnErr = IIf(st = 0, "fara legatura la internet: ", "cod " & st & ": ") & e
End Function

Private Sub AnStore(ByVal at As String, ByVal rt As String)
    Dim e As Date
    AnPut "at", at
    If rt <> "" Then AnPut "rt", rt
    e = AnJwtExp(at)
    If e = 0 Then e = Now + 89
    AnPut "exp", Format$(e, "dd.mm.yyyy hh:nn")
    If rt <> "" Then
        e = AnJwtExp(rt)
        If e = 0 Then e = Now + 364
        AnPut "rexp", Format$(e, "dd.mm.yyyy hh:nn")
    End If
    AnSave
End Sub

' tokenul de acces valabil (reinnoit cu 7 zile inainte de expirare); "" = trebuie refacut pasul 2
Private Function AnAccess(ByRef why As String) As String
    Dim e As Date, txt As String, b As Variant, st As Long, pos As Long, at As String, rt As String
    If AnGet("rt") = "" Then
        why = "Programul nu este autorizat: fa pasul 2."
        Exit Function
    End If
    If Not ParseDt(Left$(AnGet("exp"), 10), e) Then e = 0
    If AnGet("at") <> "" And e > Date + 7 Then
        AnAccess = AnGet("at")
        Exit Function
    End If
    st = AnHttp("POST", AN_TOKEN, "grant_type=refresh_token&refresh_token=" & AnUrlEnc(AnGet("rt")) & "&token_content_type=jwt", _
                "Basic " & AnB64(AnGet("cid") & ":" & AnGet("sec")), "application/x-www-form-urlencoded", txt, b)
    pos = 1: at = AnJ(txt, "access_token", pos)
    pos = 1: rt = AnJ(txt, "refresh_token", pos)
    If st <> 200 Or at = "" Then
        why = "Reinnoirea accesului a esuat (" & AnErr(st, txt) & "). Refa pasul 2 cu tokenul."
        Exit Function
    End If
    AnStore at, rt
    AnAccess = at
End Function

' ------------------------------------------------------------
'  Descarcare facturi primite
' ------------------------------------------------------------

Public Sub Do_btnAnGet_Click()
    Dim aid As Long, cif As String, zile As Long, tok As String, why As String, st As Long, txt As String, b As Variant
    Dim pos As Long, id As String, n As Long, nNew As Long, fold As String, zp As String, xs() As String, nx As Long, e As String, i As Long
    aid = SelAsId()
    If aid = 0 Then Exit Sub
    cif = AnCif(aid)
    If cif = "" Then
        AnMsg "Completeaza CUI-ul asociatiei in 1. Asociatie.", False
        Exit Sub
    End If
    zile = 60
    If IsInt(Gt("txtAnZile")) Then zile = CLng(Gt("txtAnZile"))
    If zile < 1 Or zile > 60 Then
        AnMsg "Numarul de zile trebuie sa fie intre 1 si 60 (ANAF pastreaza mesajele 60 de zile).", False
        Exit Sub
    End If
    AnMsg "Se verifica accesul...", True
    tok = AnAccess(why)
    AnStatus
    If tok = "" Then
        AnMsg why, False
        Exit Sub
    End If
    AnMsg "Se cere lista facturilor primite in ultimele " & zile & " zile pentru CUI " & cif & "...", True
    st = AnHttp("GET", AN_API & "listaMesajeFactura?zile=" & zile & "&cif=" & cif & "&filtru=P", "", "Bearer " & tok, "", txt, b)
    If st <> 200 Then
        AnMsg "ANAF nu a raspuns la lista (" & AnErr(st, txt) & ")." & IIf(st = 403, " Certificatul tau trebuie sa aiba drept in SPV pentru CUI " & cif & ".", ""), False
        Exit Sub
    End If
    pos = 1
    e = AnJ(txt, "eroare", pos)
    If e <> "" Then
        If InStr(LCase$(e), "nu exista mesaje") > 0 Then
            AnMsg "Nu exista facturi primite in SPV in ultimele " & zile & " zile pentru CUI " & cif & ".", True
        Else
            AnMsg "ANAF: " & e, False
        End If
        Exit Sub
    End If
    fold = AnDir() & "\spv"
    If Dir(fold, vbDirectory) = "" Then MkDir fold
    fold = fold & "\" & cif
    If Dir(fold, vbDirectory) = "" Then MkDir fold
    ReDim xs(0 To 0)
    pos = 1
    Do
        id = AnJ(txt, "id", pos)
        If pos = 0 Then Exit Do
        If id <> "" Then
            n = n + 1
            AnMsg "Factura " & n & ": se descarca mesajul " & id & "...", True
            zp = fold & "\" & id
            If AnXmlIn(zp) = "" Then
                If Not AnDown(id, tok, zp, e) Then
                    AnMsg "Descarcarea mesajului " & id & " a esuat: " & e, False
                    Exit Sub
                End If
                nNew = nNew + 1
            End If
            If AnXmlIn(zp) <> "" Then
                ReDim Preserve xs(0 To nx)
                xs(nx) = zp & "\" & AnXmlIn(zp)
                nx = nx + 1
            End If
        End If
    Loop
    If nx = 0 Then
        AnMsg "Lista nu contine facturi de descarcat.", True
        Exit Sub
    End If
    ' deschide importul de facturi XML cu fisierele descarcate si previzualizarea
    Ctl("frAn").Visible = False
    FxOpen
    FxLoadXmlFiles xs, CStr(nx) & " facturi din SPV (" & CStr(nNew) & " descarcate acum, " & CStr(nx - nNew) & " deja pe calculator)"
    Do_btnFxPrev_Click
    GiRepaint
End Sub

' primul fisier XML de factura din folder (fara fisierul de semnatura); "" = niciunul
Private Function AnXmlIn(ByVal fold As String) As String
    Dim f As String
    If Dir(fold, vbDirectory) = "" Then Exit Function
    f = Dir(fold & "\*.xml")
    Do While f <> ""
        If LCase$(Left$(f, 9)) <> "semnatura" Then
            AnXmlIn = f
            Exit Function
        End If
        f = Dir()
    Loop
End Function

' descarca arhiva mesajului si o dezarhiveaza in folderul fold
Private Function AnDown(ByVal id As String, ByVal tok As String, ByVal fold As String, ByRef e As String) As Boolean
    Dim st As Long, txt As String, b As Variant, s As Object, zf As String, sh As Object, src As Object, t As Single, pos As Long
    st = AnHttp("GET", AN_API & "descarcare?id=" & id, "", "Bearer " & tok, "", txt, b)
    If st <> 200 Then
        e = AnErr(st, txt)
        Exit Function
    End If
    If Left$(txt, 2) <> "PK" Then
        pos = 1
        e = AnJ(txt, "eroare", pos)
        If e = "" Then e = Left$(txt, 120)
        Exit Function
    End If
    On Error GoTo fail
    If Dir(fold, vbDirectory) = "" Then MkDir fold
    zf = fold & ".zip"
    Set s = CreateObject("ADODB.Stream")
    s.Type = 1
    s.Open
    s.Write b
    s.SaveToFile zf, 2
    s.Close
    Set sh = CreateObject("Shell.Application")
    Set src = sh.Namespace(CVar(zf))
    sh.Namespace(CVar(fold)).CopyHere src.Items, 4 + 16 + 1024
    t = Timer
    Do While AnXmlIn(fold) = "" And Timer - t < 15
        DoEvents
    Loop
    Kill zf
    If AnXmlIn(fold) = "" Then
        e = "arhiva nu contine factura XML"
        Exit Function
    End If
    AnDown = True
    Exit Function
fail:
    e = Err.Description
End Function
