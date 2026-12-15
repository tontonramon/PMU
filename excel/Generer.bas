Attribute VB_Name = "Generer"
Option Explicit
' Module GENERER - charge les courses du jour depuis l'API PMU (turfinfo)
' et remet a zero les onglets Donnees et Pronostics.
' Utilisation : executer CreerBouton une fois, puis cliquer sur le bouton chaque jour.

Private Const BASE As String = "https://offline.turfinfo.api.pmu.fr/rest/client/7/programme/"

Private Function HttpGet(ByVal url As String) As String
    Dim h As Object, st As Object
    On Error GoTo fin
    Set h = CreateObject("MSXML2.XMLHTTP.6.0")
    h.Open "GET", url, False
    h.setRequestHeader "User-Agent", "Mozilla/5.0"
    h.setRequestHeader "Accept", "application/json"
    h.send
    If h.Status <> 200 Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.Write h.responseBody
    st.Position = 0: st.Type = 2: st.Charset = "utf-8"
    HttpGet = st.ReadText
    st.Close
fin:
End Function

Private Function JStr(ByVal blk As String, ByVal key As String, Optional ByVal startAt As Long = 1) As String
    Dim p As Long, q As Long, c As String
    p = InStr(startAt, blk, """" & key & """:")
    If p = 0 Then Exit Function
    p = p + Len(key) + 3
    c = Mid$(blk, p, 1)
    If c = """" Then
        q = InStr(p + 1, blk, """")
        If q = 0 Then Exit Function
        JStr = Mid$(blk, p + 1, q - p - 1)
    Else
        q = p
        Do While q <= Len(blk)
            c = Mid$(blk, q, 1)
            If c = "," Or c = "}" Or c = "]" Then Exit Do
            q = q + 1
        Loop
        JStr = Mid$(blk, p, q - p)
    End If
End Function

Private Function Num(ByVal s As String) As Double
    s = Replace(s, ".", Application.International(xlDecimalSeparator))
    If IsNumeric(s) Then Num = CDbl(s)
End Function

' Forme : moyenne des 5 dernieres places (1er=10, 2e=8, 3e=6, 4e=4, 5e=2, autre=0)
Private Function Forme(ByVal mus As String) As Double
    Dim re As Object, m As Object, i As Long, tot As Double, k As Long, v As String
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "\([^)]*\)"
    mus = re.Replace(mus, "")
    re.Pattern = "([0-9]+|[A-Za-z])([a-z])"
    Set m = re.Execute(mus)
    For i = 0 To m.Count - 1
        If k >= 5 Then Exit For
        v = m(i).SubMatches(0)
        If IsNumeric(v) Then
            Select Case CLng(v)
                Case 1: tot = tot + 10
                Case 2: tot = tot + 8
                Case 3: tot = tot + 6
                Case 4: tot = tot + 4
                Case 5: tot = tot + 2
            End Select
        End If
        k = k + 1
    Next i
    If k > 0 Then Forme = Round(tot / k, 2)
End Function

Private Function HeureParis(ByVal ms As String) As String
    Dim d As Date, mo As Long
    If Not IsNumeric(ms) Or ms = "" Then Exit Function
    d = DateSerial(1970, 1, 1) + CDbl(ms) / 86400000#
    mo = Month(d)
    If mo >= 4 And mo <= 10 Then d = d + 2 / 24 Else d = d + 1 / 24
    HeureParis = Format(d, "hh:nn")
End Function

Public Sub Generer()
    Dim wsD As Worksheet, wsP As Worksheet, wsQ As Worksheet
    Dim js As String, segs() As String, blks() As String, pb() As String
    Dim k As Long, i As Long, j As Long, r As Long, nR As Long
    Dim hippo As String, tail As String, p As Long
    Dim numR As String, numC As String, lib As String, hr As String, disc As String, cle As String
    Dim pj As String, ok As Long, nSkip As Long, nCourses As Long
    Dim nm As String, dr As String, mus As String, gains As Double, cote As Double, st As String, q As Long
    Dim L As Long, PL As Long, dt As String

    Set wsD = Sheets("Donnees"): Set wsP = Sheets("Pronostics"): Set wsQ = Sheets("Parametres")
    dt = Format(Date, "ddmmyyyy")
    Application.ScreenUpdating = False
    Application.StatusBar = "Chargement du programme PMU..."

    js = HttpGet(BASE & dt & "?specialisation=INTERNET")
    If Len(js) = 0 Then
        Application.StatusBar = False: Application.ScreenUpdating = True
        MsgBox "Impossible de joindre l'API PMU (reseau ou pare-feu). Rien n'a ete modifie.", vbExclamation
        Exit Sub
    End If

    ' remise a zero
    wsD.Range("A2:L2000").ClearContents
    wsD.Range("M2:R2000").ClearContents
    wsP.Range("A6:H2000").ClearContents
    r = 2

    segs = Split(js, """courses"":[")
    For k = 1 To UBound(segs)
        tail = segs(k - 1)
        p = InStrRev(tail, """hippodrome""")
        hippo = ""
        If p > 0 Then hippo = JStr(tail, "libelleCourt", p)
        blks = Split(segs(k), """numReunion"":")
        For i = 1 To UBound(blks)
            If InStr(blks(i), """numOrdre""") > 0 Then
                numR = CStr(CLng(Val(blks(i))))
                numC = JStr(blks(i), "numOrdre")
                lib = JStr(blks(i), "libelle")
                disc = JStr(blks(i), "discipline")
                hr = HeureParis(JStr(blks(i), "heureDepart"))
                If hippo = "" Then hippo = "Reunion " & numR
                cle = "R" & numR & "C" & numC
                Application.StatusBar = "Chargement " & cle & " " & hippo & "..."
                pj = HttpGet(BASE & dt & "/R" & numR & "/C" & numC & "/participants?specialisation=INTERNET")
                ok = 0
                If Len(pj) > 0 Then
                    pb = Split(pj, """numPmu"":")
                    Dim startRow As Long: startRow = r
                    For j = 1 To UBound(pb)
                        st = JStr(pb(j), "statut")
                        If st <> "NON_PARTANT" Then
                            q = InStr(pb(j), """dernierRapportDirect""")
                            cote = 0
                            If q > 0 Then cote = Num(JStr(pb(j), "rapport", q))
                            If cote <= 0 Then
                                q = InStr(pb(j), """dernierRapportReference""")
                                If q > 0 Then cote = Num(JStr(pb(j), "rapport", q))
                            End If
                            If cote > 0 Then
                                nm = JStr(pb(j), "nom")
                                dr = JStr(pb(j), "driver")
                                If dr = "" Then dr = JStr(pb(j), "jockey")
                                mus = JStr(pb(j), "musique")
                                gains = Num(JStr(pb(j), "gainsCarriere")) / 100
                                wsD.Cells(r, 1).Value = cle
                                wsD.Cells(r, 2).Value = hippo
                                wsD.Cells(r, 3).Value = lib
                                wsD.Cells(r, 4).Value = "'" & hr
                                wsD.Cells(r, 5).Value = disc
                                wsD.Cells(r, 6).Value = CLng(Val(pb(j)))
                                wsD.Cells(r, 7).Value = nm
                                wsD.Cells(r, 8).Value = dr
                                wsD.Cells(r, 9).Value = cote
                                wsD.Cells(r, 10).Value = gains
                                wsD.Cells(r, 11).Value = mus
                                wsD.Cells(r, 12).Value = Forme(mus)
                                r = r + 1: ok = ok + 1
                            End If
                        End If
                    Next j
                    If ok < 3 Then
                        wsD.Range("A" & startRow & ":L" & (r - 1)).ClearContents
                        r = startRow: ok = 0
                    End If
                End If
                If ok = 0 Then nSkip = nSkip + 1 Else nCourses = nCourses + 1
            End If
        Next i
    Next k

    L = r - 1
    If L < 2 Then
        Application.StatusBar = False: Application.ScreenUpdating = True
        MsgBox "Aucune course avec cotes n'a ete trouvee pour aujourd'hui.", vbInformation
        Exit Sub
    End If
    PL = L + 4

    With wsD
        .Range("M2:M" & L).Formula = "=IF(I2>0,1/I2,0)"
        .Range("N2:N" & L).Formula = "=IF(SUMIF($A$2:$A$" & L & ",A2,$M$2:$M$" & L & ")=0,0,M2/SUMIF($A$2:$A$" & L & ",A2,$M$2:$M$" & L & "))"
        .Range("O2:O" & L).Formula = "=IF(SUMPRODUCT(MAX(($A$2:$A$" & L & "=A2)*$N$2:$N$" & L & "))=0,0,N2/SUMPRODUCT(MAX(($A$2:$A$" & L & "=A2)*$N$2:$N$" & L & "))*10)"
        .Range("P2:P" & L).Formula = "=IF(SUMPRODUCT(MAX(($A$2:$A$" & L & "=A2)*$J$2:$J$" & L & "))=0,0,J2/SUMPRODUCT(MAX(($A$2:$A$" & L & "=A2)*$J$2:$J$" & L & "))*10)"
        .Range("Q2:Q" & L).Formula = "=Parametres!$B$4*O2+Parametres!$B$5*L2+Parametres!$B$6*P2"
        .Range("R2:R" & L).Formula = "=COUNTIFS($A$2:$A$" & L & ",A2,$Q$2:$Q$" & L & ","">""&Q2)+COUNTIFS($A$2:A2,A2,$Q$2:Q2,Q2)"
    End With
    With wsP
        .Range("A6:A" & PL).Formula = "=Donnees!A2&"" - ""&Donnees!B2&"" - ""&Donnees!D2"
        .Range("B6:B" & PL).Formula = "=Donnees!F2"
        .Range("C6:C" & PL).Formula = "=Donnees!G2"
        .Range("D6:D" & PL).Formula = "=Donnees!I2"
        .Range("E6:E" & PL).Formula = "=Donnees!R2"
        .Range("F6:F" & PL).Formula = "=IF(E6<=Parametres!$B$2,""GAGNANT PRONOSTIQU" & ChrW(201) & ""","""")"
        .Range("G6:G" & PL).Formula = "=IF(F6="""",0,Parametres!$B$3*D6)"
        .Range("H6:H" & PL).Formula = "=SUMPRODUCT(MAX((Donnees!$A$2:$A$" & L & "=Donnees!A2)*$G$6:$G$" & PL & "))"
        .Range("G3").Formula = "=MAX(G6:G" & PL & ")"
        .Range("G4").Formula = "=COUNTIF(F6:F" & PL & ",""GAGNANT*"")*Parametres!B3"
    End With
    wsQ.Range("B8").Value = Format(Date, "dddd d mmmm yyyy") & " - " & nCourses & " courses chargees"
    Application.StatusBar = False
    Application.ScreenUpdating = True
    wsP.Activate: wsP.Range("A6").Select
    MsgBox nCourses & " courses chargees (" & (L - 1) & " partants)." & IIf(nSkip > 0, vbCrLf & nSkip & " course(s) ignoree(s) faute de cotes.", ""), vbInformation
End Sub

Public Sub CreerBouton()
    Dim ws As Worksheet, b As Object
    Set ws = Sheets("Pronostics")
    For Each b In ws.Buttons
        If b.Name = "BtnGenerer" Then b.Delete
    Next b
    Set b = ws.Buttons.Add(ws.Range("C1").Left, ws.Range("C1").Top + 2, 130, 32)
    b.Name = "BtnGenerer"
    b.Caption = "GENERER"
    b.OnAction = "Generer"
    b.Font.Bold = True
End Sub
