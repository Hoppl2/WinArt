Attribute VB_Name = "modPreisKalkA2"
Option Explicit

Dim pkerr%
Dim pkerrtxt$

Dim PkAep#
Dim PkKp#
Dim PkAvp#
Dim PkMw!
Dim PkWg$
Dim PkLc$
Dim PkKas$
Dim PkKasz$
Dim PkRez$
Dim PkAg$
Dim PkAvpMin#
Dim PkAvpMax#

Private Const DefErrModul = "PreisKalkA2.bas"


Sub HoleIniPkWerte(PkNr%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniPkWerte")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, fPk%, t%, z%
Dim h$, h2$, zStr$

For i% = 0 To MAX_PK_WERTE
    PkBedingungen$(i%) = ""
    PkFormeln$(i%) = ""
Next i%

PK_DATEI = CurDir + "\PKSCHEMA.TXT"
AnzPk% = 0

If (Dir(PK_DATEI) = "") Then
    Call DefErrPop: Exit Sub
End If

fPk% = FreeFile
'On Error Resume Next
Open PK_DATEI For Input As #fPk%
If Err = 0 Then
    While Not EOF(fPk%)
        Line Input #fPk%, zStr$
        Call OemToChar(zStr$, zStr$)
        Call SeparateKomma(zStr$)
        If (PkNr% = Val(argv$(1))) Then
            z% = Val(argv$(2))
            If (z% >= 1) And (z% <= MAX_PK_WERTE) Then
                t% = Val(argv$(3))
                argv$(4) = Mid$(argv$(4), 2, Len(argv$(4)) - 2)
                If (t% = 1) Then
                    PkBedingungen$(z% - 1) = argv$(4)
                Else
                    PkFormeln$(z% - 1) = argv$(4)
                End If
            End If
        End If
    Wend
    Close #fPk%
End If

Call DefErrPop
End Sub

Sub SpeicherIniPkWerte(PkNr%, PkName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherIniPkWerte")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, fPk%, fPk2%, t%, z%
Dim h$, h2$, zStr$

PK_DATEI = CurDir + "\PKSCHEMA.TXT"
AnzPk% = 0

If (Dir(PK_DATEI) = "") Then
    Call DefErrPop: Exit Sub
End If

fPk2% = FreeFile
Open "pkschema.$$$" For Output As #fPk2%
fPk% = FreeFile
Open PK_DATEI For Input As #fPk%
If Err = 0 Then
    While Not EOF(fPk%)
        Line Input #fPk%, zStr$
'        Call OemToChar(zStr$, zStr$)
        Call SeparateKomma(zStr$)
        If (PkNr% <> Val(argv$(1))) Then
            Print #fPk2%, zStr$
        End If
    Wend
    Close #fPk%
End If

h2$ = PkName$
Call CharToOem(h2$, h2$)
If (Right$(h2$, 1) = "*") Then
    h2$ = "*" + Left$(h2$, Len(h2$) - 1)
End If

h$ = Format(PkNr%, "#0") + ",  0, 0, " + Chr$(34) + h2$ + Chr$(34)
Print #fPk2%, h$
For i% = 0 To MAX_PK_WERTE
    h2$ = Trim(PkFormeln$(i%))
    If (h2$ <> "") Then
        h$ = Format(PkNr%, "#0") + ", " + Format(i% + 1, "#0") + ", 1, "
        h$ = h$ + Chr$(34) + Trim(PkBedingungen$(i%)) + Chr$(34)
        Print #fPk2%, h$
        
        h$ = Format(PkNr%, "#0") + ", " + Format(i% + 1, "#0") + ", 2, "
        h$ = h$ + Chr$(34) + h2$ + Chr$(34)
        Print #fPk2%, h$
    End If
Next i%
Close #fPk2%

On Error Resume Next
Kill "PKSCHEMA.TXT"
Name "PKSCHEMA.$$$" As "PKSCHEMA.TXT"
On Error GoTo DefErr

Call DefErrPop
End Sub


Sub PkKalkTabelle(PkText$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PKkalk%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim ind%, pkInd%
Dim wert#
Dim h$, ErrTxt$

ind% = InStr(PkText$, "(")
If (ind% > 0) Then
    h$ = Mid$(PkText$, ind% + 1)
    h$ = Left$(h$, Len(h$) - 1)
    pkInd% = Val(h$)
End If
If (pkInd% > 0) Then
    Call PkBelegen
    If (PKkalk%(pkInd%, ErrTxt$, wert#) = 0) Then
        frmArtStamm.txtStammdaten2(4).text = Format(wert#, "0.00")
    End If
End If

Call DefErrPop
End Sub

Function PKkalk%(pkInd%, ErrTxt$, wert#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PKkalk%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim fPk%, z%, t%
Dim zeile$(20), zStr$, h$
Dim RechenZeile%

PKkalk% = True 'Fehler!

h$ = "PKSCHEMA.TXT"
If (Dir(h$) = "") Then
    Call DefErrPop: Exit Function
End If


fPk% = FreeFile
'On Error Resume Next
Open "PKSCHEMA.TXT" For Input As #fPk%
If Err = 0 Then
    RechenZeile% = 1
    While Not EOF(fPk%)
        Line Input #fPk%, zStr$
        Call SeparateKomma(zStr$)
        If (pkInd% = Val(argv$(1))) Then
            z% = Val(argv$(2))
            If (z% >= 1) And (z% <= 20) Then
                t% = Val(argv$(3))
                argv$(4) = Mid$(argv$(4), 2, Len(argv$(4)) - 2)
                If (t% = 1) Then
                    RechenZeile% = 0
                    zeile$(z% * 2 - 1) = argv$(4)
                    If PKwert%(argv$(4), ErrTxt$, wert#) Then
                        ErrTxt$ = "Fehler in Bedingung!"
                        PKkalk% = True
                        Close #fPk%
                        Call DefErrPop: Exit Function
                    ElseIf (wert# <> 0#) Then
                        RechenZeile% = z%
                    End If
                Else
                    If (RechenZeile% = z%) Then
                        If PKwert%(argv$(4), ErrTxt$, wert#) Then
                            ErrTxt$ = "Fehler in Bedingung!"
                            PKkalk% = True
                            Close #fPk%
                            Call DefErrPop: Exit Function
                        Else
                            PKkalk% = 0
                            Close #fPk%
                            Call DefErrPop: Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Wend
    Close #fPk%
End If

ErrTxt$ = "Kalkulationsschema nicht gefunden!"
'On Error GoTo 0

Call DefErrPop
End Function

Function PKwert%(EingabeZeile$, ErrTxt$, wert#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PKwert%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim b$

pkerr% = 0
wert# = 0#
b$ = UCase$(RTrim$(EingabeZeile$))
If (Len(b$) > 0) Then
    Call PKkonvert(b$)
    wert# = Val(PKparse$(b$))
Else
    wert# = -1
End If
PKwert% = pkerr%
ErrTxt$ = pkerrtxt$

Call DefErrPop
End Function

Sub PKkonvert(b$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PKkonvert")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim x%, p1%, p2%, break%
Dim c$, x2$

Do
    x% = InStr(b$, " UND ")
    If (x% > 0) Then
        b$ = Left$(b$, x% - 1) + " & " + Mid$(b$, x% + 5)
    End If
Loop While (x% > 0)

Do
    x% = InStr(b$, " ODER ")
    If (x% > 0) Then
        b$ = Left$(b$, x% - 1) + " | " + Mid$(b$, x% + 6)
    End If
Loop While (x% > 0)

Do
    x% = InStr(b$, " IN ")
    If (x% > 0) Then
        b$ = Left$(b$, x% - 1) + " ~ " + Mid$(b$, x% + 3)
    End If
Loop While (x% > 0)

'alle +x% oder -x% durch *(1+x/100) oder *(1-x/100) ersetzen
p1% = 1
While (p1% > 0)
    p1% = InStr(b$, "%")
    If (p1% > 0) Then
        break% = 0
        p2% = p1%
        While (p1% > 1) And Not break%
            p1% = p1% - 1
            c$ = Mid$(b$, p1%, 1)
            If (c$ = "+") Or (c$ = "-") Then
                break% = True
            End If
        Wend
        If (p1% > 1) Then
            x2$ = Mid$(b$, p1% + 1, p2% - p1% - 1)
            b$ = Left$(b$, p1% - 1) + "*" + "(1" + c$ + x2$ + "/100)" + Mid$(b$, p2% + 1)
        End If
    End If
Wend

Call DefErrPop
End Sub

Function PKparse$(zeile$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PKparse$")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, p%, klammer%, KlammerPaar%, minop%, op%, op2%, opPos%, opLen%, numerisch%
Dim w#
Dim erg$, b$, c$, fuName$, wert1$, wert2$

erg$ = ""
PKparse$ = erg$

b$ = LTrim$(RTrim$(zeile$))

If (b$ = "") Then
    Call DefErrPop: Exit Function
End If

'Klammern entfernen
If (Left$(b$, 1) = "(") And (Right$(b$, 1) = ")") Then
    p% = 1: klammer% = 0
    Do
        c$ = Mid$(b$, p%, 1)
        If (c$ = "(") Then
            klammer% = klammer% + 1
        ElseIf (c$ = ")") Then
            klammer% = klammer% - 1
            If (klammer% = 0) Then
                If (p% = Len(b$)) Then b$ = Mid$(b$, 2, Len(b$) - 2)
                Exit Do
            End If
        End If
        p% = p% + 1
    Loop While (p% <= Len(b$))
End If

'niederwertigsten Operator suchen
p% = 1
klammer% = 0
minop% = 99
Do
    c$ = Mid$(b$, p%, 1)
    If (c$ = "(") Then
        klammer% = klammer% + 1
    ElseIf (c$ = ")") Then
        klammer% = klammer% - 1
        KlammerPaar% = KlammerPaar% + 1
    Else
        op% = InStr("|&-+/*~", c$)
        If (klammer% = 0) Then
            If (op% > 0) Then
                If (op% < minop%) Or (minop% > 9) Then
                    minop% = op%: opPos% = p%: opLen% = 1
                End If
            Else
                op% = InStr("<=>", c$)
                If (op% > 0) And (minop% = 99) Then
                    opPos% = p%: opLen% = 1: op% = op% * 10
                    op2% = InStr("<=>", Mid$(b$, p% + 1, 1))
                    If (op2% > 0) Then
                        op% = op% + op2%: opLen% = 2: p% = p% + 1
                    End If
                    minop% = op%
                End If
            End If
        End If
    End If
    p% = p% + 1
Loop While (p% <= Len(b$))

If (minop% < 99) Then
    wert1$ = PKparse$(Left$(b$, opPos% - 1))
    If pkerr% Then
        Call DefErrPop: Exit Function
    End If
    wert2$ = PKparse$(Mid$(b$, opPos% + opLen%))
    If pkerr% Then
        Call DefErrPop: Exit Function
    End If
Else
'Funktion?
    If (KlammerPaar% > 0) Then
        p% = InStr(b$, "(")
        If (p% = 0) Then
            pkerrtxt$ = b$ + Chr$(0) + " -> Syntaxfehler!"
            pkerr% = True
        End If
        fuName$ = Left$(b$, p% - 1)
        b$ = Mid$(b$, p%)
        Select Case fuName$
            Case "RUND"
                wert1$ = PKfuparam$(b$, 1)
                If pkerr% Then
                    Call DefErrPop: Exit Function
                End If
                wert2$ = PKfuparam$(b$, 2)
                If pkerr% Then
                    Call DefErrPop: Exit Function
                End If
                w# = Val(wert2$)
                If (w# > 0#) Then
                    w# = 1 / w#
                    PKparse$ = Str$(Int(Val(wert1$) * w# + 0.5) / w#)
                    Call DefErrPop: Exit Function
                End If
                pkerrtxt$ = fuName$ + ":" + b$ + Chr$(0) + " -> Parameter 2 ist 0!"
            Case Else
                pkerrtxt$ = fuName$ + Chr$(0) + " -> Funktion unbekannt!"
                pkerr% = True
                Call DefErrPop: Exit Function
        End Select
    End If
End If


Select Case minop%
    Case 1
        erg$ = Str$(Val(wert1$) Or Val(wert2$))
    Case 2
        erg$ = Str$(Val(wert1$) And Val(wert2$))
    Case 3
        erg$ = Str$(Val(wert1$) - Val(wert2$))
    Case 4
        erg$ = Str$(Val(wert1$) + Val(wert2$))
    Case 5
        If Val(wert2$) = 0 Then
            pkerrtxt$ = b$ + Chr$(0) + " -> Dividend Null!"
            pkerr% = True
            Call DefErrPop: Exit Function
        End If
        If Val(wert1$) = 0 Then
            erg$ = "0"
        Else
            erg$ = Str$(Val(wert1$) / Val(wert2$))
        End If
    Case 6
        erg$ = Str$(Val(wert1$) * Val(wert2$))
    Case 7
        erg$ = Str$((InStr(wert2$, wert1$) > 0))
    Case 10
        erg$ = Str$(Val(wert1$) < Val(wert2$))
    Case 20
        erg$ = Str$(Val(wert1$) = Val(wert2$))
    Case 30
        erg$ = Str$(Val(wert1$) > Val(wert2$))
    Case 12, 21
        erg$ = Str$(Val(wert1$) <= Val(wert2$))
    Case 13, 31
        erg$ = Str$(Val(wert1$) <> Val(wert2$))
    Case 23, 32
        erg$ = Str$(Val(wert1$) >= Val(wert2$))
    Case Else
    If minop% <> 99 Then Stop
    
    'Variable oder Konstante
    Select Case b$
        Case "WG"
            erg$ = PkWg$
        Case "AEP"
            erg$ = Str$(PkAep#)
        Case "KP"
            erg$ = Str$(PkKp#)
        Case "AVP"
            erg$ = Str$(PkAvp#)
        Case "MW"
            erg$ = Str$(PkMw!)
        Case "LC"
            erg$ = PkLc$
        Case "KAS"
            erg$ = PkKas$
        Case "KASZ"
            erg$ = PkKasz$
        Case "REZ"
            erg$ = PkRez$
        Case "AG"
            erg$ = Str$(PkAg)
        Case "AVPMIN"
            erg$ = Str$(PkAvpMin#)
        Case "AVPMAX"
            erg$ = Str$(PkAvpMax#)
        Case Else
            numerisch% = True
            For i% = 1 To Len(b$)
                If InStr("1234567890,.", Mid$(b$, i%, 1)) = 0 Then numerisch% = 0
            Next i%
            If (numerisch% = 0) Then
                If Left$(b$, 1) = Chr$(34) And Right$(b$, 1) = Chr$(34) Then
                    'StringKonstante
                    erg$ = Mid$(b$, 2, Len(b$) - 2)
                Else
                    pkerrtxt$ = b$ + Chr$(0) + " -> Variable nicht bekannt!"
                    pkerr% = True
                    Call DefErrPop: Exit Function
                End If
            Else
                'Komma auf Punkt tauschen
                Do
                  i% = InStr(b$, ","): If i% > 0 Then Mid$(b$, i%, 1) = "."
                Loop While (i% > 0)
                erg$ = b$
            End If
    End Select
End Select

If (erg$ = "True") Then
    erg$ = "1"
ElseIf (erg$ = "False") Then
    erg$ = "0"
End If

PKparse$ = erg$

Call DefErrPop
End Function

Function PKfuparam$(kette$, ParamNr%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PKfuparam$")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim p%, klammer%, ParStart%, AktPar%
Dim b$, b1$, c$

PKfuparam$ = ""

b$ = LTrim$(kette$)
b1$ = ""
'Klammern entfernen
If (Left$(b$, 1) = "(") And (Right$(b$, 1) = ")") Then
    p% = 1: klammer% = 0
    Do
        c$ = Mid$(b$, p%, 1)
        If (c$ = "(") Then
            klammer% = klammer% + 1
        ElseIf (c$ = ")") Then
            klammer% = klammer% - 1
            If (klammer% = 0) Then
                If (p% = Len(b$)) Then b$ = Mid$(b$, 2, Len(b$) - 2)
                Exit Do
            End If
        End If
        p% = p% + 1
    Loop While (p% <= Len(b$))
End If

'Parameter suchen
ParStart% = 1
AktPar% = 0
p% = 1: klammer% = 0
Do
    c$ = Mid$(b$, p%, 1)
    If (c$ = "(") Then
        klammer% = klammer% + 1
    ElseIf (c$ = ")") Then
        klammer% = klammer% - 1
    ElseIf (c$ = ",") Then
        If (klammer% = 0) Then
            AktPar% = AktPar% + 1
            If (AktPar% = ParamNr%) Then
                b1$ = Mid$(b$, ParStart%, p% - ParStart%)
                PKfuparam$ = PKparse$(b1$)
            Else
                ParStart% = p% + 1
            End If
        End If
    End If
    p% = p% + 1
Loop While (p% <= Len(b$))

If (b1$ = "") And (pkerr% = 0) Then
    If (ParamNr% = AktPar% + 1) Then
        b1$ = Mid$(b$, ParStart%, p% - ParStart%)
        PKfuparam$ = PKparse$(b1$)
    Else
        pkerr% = True
        pkerrtxt$ = b$ + Chr$(0) + "Parameter" + Str$(ParamNr%) + " nicht vorhanden!"
    End If
End If

Call DefErrPop
End Function

Sub PkBelegen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PkBelegen")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

'FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
'If (FabsErrf% = 0) Then
'    ast.GetRecord (FabsRecno& + 1)
'End If

PkAep# = xVal(frmArtStamm.txtStammdaten2(3).text)
PkAvp# = xVal(frmArtStamm.txtStammdaten2(4).text)
PkKp# = xVal(frmArtStamm.txtStammdaten2(5).text)
PkMw! = xVal(frmArtStamm.cboStammdaten2(0).text)
PkWg$ = frmArtStamm.txtStammdaten(10).text
PkLc$ = frmArtStamm.txtStammdaten(9).text
PkKas$ = frmArtStamm.txtStammdaten(5).text
PkKasz$ = frmArtStamm.txtStammdaten(6).text
PkRez$ = frmArtStamm.txtStammdaten(4).text
PkAg$ = xVal(frmArtStamm.txtStammdaten(11).text)

PkAvpMin# = xVal(frmArtStamm.txtStammdaten2(7).text)
PkAvpMax# = xVal(frmArtStamm.txtStammdaten2(8).text)

'PkAvpMin# = 0
'PkAvpMax# = 0
'FabsErrf% = ZusWV3.IndexSearch(0, pzn$, FabsRecno&)
'If (FabsErrf% = 0) Then
'    ZusWV3.GetRecord (FabsRecno& + 1)
'    PkAvpMin# = ZusWV3.AvpMin
'    PkAvpMax# = ZusWV3.AvpMax
'End If

Call DefErrPop
End Sub
