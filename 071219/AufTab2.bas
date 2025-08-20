Attribute VB_Name = "modAufTab2"
Option Explicit

Private Const DefErrModul = "AufTab2.bas"


Sub SpeicherIniAufschlagsTabelle()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherIniAufschlagsTabelle")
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
Dim i%, j%, h$, Key$, Send$
Dim Wert%, ind%, l&, lWert&

For i% = 1 To MAX_AUFSCHLAEGE
    h$ = ""
    If (AufschlagsTabelle(i% - 1).PreisBasis > 0) Then
        h$ = Mid$(Str$(AufschlagsTabelle(i% - 1).PreisBasis), 2)
        h$ = h$ + "," + Mid$(Str$(AufschlagsTabelle(i% - 1).Aufschlag), 2)
    End If
    
    Key$ = "Aufschlag" + Format(i%, "00")
    l& = WritePrivateProfileString(AUFSCHLAGSTABELLE_SECTION$, Key$, h$, INI_DATEI)
Next i%

Call DefErrPop
End Sub

Sub SpeicherIniRundungen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherIniRundungen")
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
Dim i%, j%, h$, Key$, Send$
Dim Wert%, ind%, l&, lWert&

For i% = 1 To MAX_RUNDUNGEN
    If (i% <= AnzRundungen%) Then
        h$ = RTrim$(Rundungen(i% - 1).bedingung.wert1)
        h$ = h$ + "," + RTrim$(Rundungen(i% - 1).bedingung.op)
        h$ = h$ + "," + RTrim$(Rundungen(i% - 1).bedingung.wert2)
        h$ = h$ + "," + RTrim$(Rundungen(i% - 1).Gerundet)
    Else
        h$ = ""
    End If
    
    Key$ = "Rundung" + Format(i%, "00")
    l& = WritePrivateProfileString(RUNDUNGEN_SECTION, Key$, h$, INI_DATEI)
Next i%

Call DefErrPop
End Sub

Function ZeilenTyp%(s$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeilenTyp%")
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
Dim ret%
Dim h$

h$ = UCase(Trim(s$))

Select Case h$
    Case "1.1X"
        ret% = 0
    Case "1.XX"
        ret% = 1
    Case "ABBRUCH:TEURER(%)"
        ret% = 2
    Case "ABBRUCH:TEURER(DM)"
        ret% = 3
    Case "ABBRUCH:BILLIGER(%)"
        ret% = 4
    Case "ABBRUCH:BILLIGER(DM)"
        ret% = 5
    Case "WENN"
        ret% = 6
    Case "SONST"
        ret% = 7
End Select

ZeilenTyp% = ret%

Call DefErrPop
End Function

Sub AvpKalkTabelle(PkText$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AvpKalkTabelle")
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
Dim i%, ind%, mw%, pkInd%, iKA%
Dim PreisBasis#, KalkAvp#, OrgAvp#, RundAvp#, Aufschl#
Dim KalkMw$, h$

With frmArtStamm.txtStammdaten2(13)
    iKA% = xVal(.text)
    If (iKA% <= 0) Then
        .text = Format("1")
    End If
End With

If (para.Land = "A") Then
    Call PkKalkTabelle(PkText$)
End If

PreisBasis# = 0#
'KalkText$ = ""

ind% = InStr(PkText$, "(")
If (ind% > 0) Then
    h$ = Mid$(PkText$, ind% + 1)
    h$ = Left$(h$, Len(h$) - 1)
    pkInd% = Val(h$)

    If (pkInd% = 0) Then
        frmFreieKalk.Show 1
    Else
        KalkMw$ = frmArtStamm.txtStammdaten2(12).text
        OrgAvp# = xVal(frmArtStamm.txtStammdaten2(4).text)
        
        ind% = AufschlagsTabelle(pkInd% - 1).PreisBasis
        If (ind% > 0) Then
            If (ind% = 1) Then
    '            KalkText$ = "NN-AEP"
                For i% = 1 To 5
                    PreisBasis# = xVal(frmArtStamm.flxStammdaten2(0).TextMatrix(i%, 6))
                    If (PreisBasis# > 0) Then
                        Exit For
                    End If
                Next i%
            ElseIf (ind% = 2) Then
    '            KalkText$ = "Stamm-AEP"
                PreisBasis# = xVal(frmArtStamm.txtStammdaten2(3).text)
            Else
    '            KalkText$ = "Taxe-AEP"
                PreisBasis# = xVal(frmArtStamm.txtStammdaten2(0).text)
            End If
            
            Aufschl# = AufschlagsTabelle(pkInd% - 1).Aufschlag
            mw% = para.Mwst(Val(KalkMw$))
            
            RundAvp# = AvpKalk#(PreisBasis#, Aufschl#, mw%, OrgAvp#, KalkAvp#)
            frmArtStamm.txtStammdaten2(4).text = Format(RundAvp#, "0.00")
        End If
    End If
End If

Call DefErrPop
End Sub

Function AvpKalk#(PreisBasis#, Aufschl#, mw%, OrgAvp#, KalkAvp#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AvpKalk#")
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
Dim ret#

If (Aufschl# = 211) Then
    KalkAvp# = CalcAMPV(PreisBasis#, mw%)
Else
    KalkAvp# = PreisBasis# * (100# + Aufschl#) / 100#
    KalkAvp# = FNX(KalkAvp# * (100# + mw%) / 100#)
End If

ret# = PruefeRundung(OrgAvp#, KalkAvp#)
If (ret# = 0) Then
    ret# = OrgAvp#
End If

AvpKalk# = ret#

Call DefErrPop
End Function

Function PruefeRundung#(OrgAvp1#, KalkAvp1#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PruefeRundung#")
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
Dim i%, kGueltig%, ind%, bedTyp%, diff%, Bed1Ok%, Bed2Ok%, BereichOk%, AktiverBereich%
Dim val1%, val2%, rWert%
Dim OrgAvp&, KalkAvp&
Dim dVal2#
Dim wert1$, wert2$, op$, RundWert$, h$

OrgAvp& = CLng(OrgAvp1# * 100#)
KalkAvp& = CLng(KalkAvp1# * 100#)


Bed1Ok% = True
Bed2Ok% = True

BereichOk% = True
AktiverBereich% = False

For i% = 0 To (AnzRundungen% - 1)
    kGueltig% = False
    
    wert1$ = UCase(RTrim(Rundungen(i%).bedingung.wert1))
    op$ = UCase(RTrim(Rundungen(i%).bedingung.op))
    wert2$ = UCase(RTrim(Rundungen(i%).bedingung.wert2))
    RundWert$ = UCase(RTrim(Rundungen(i%).Gerundet))
    
    bedTyp% = ZeilenTyp%(wert1$)
    
'    If (BereichOk%) And (bedTyp% >= 6) And (i% > 0) Then
    If (BereichOk%) And (AktiverBereich%) And (bedTyp% >= 6) Then
        Exit For
    End If
    
    If (BereichOk% = 0) And (bedTyp% < 6) Then
    Else
    
        If (bedTyp% = 2) Then
            ' "ABBRUCH BEI VERTEUERUNG (%)"
            If (KalkAvp& > OrgAvp&) And (OrgAvp& > 0) Then
                kGueltig% = True
                val1% = Int(CDbl(KalkAvp&) / CDbl(OrgAvp&) * 100# - 100# + 0.501)
                val2% = Val(wert2$)
            End If
        ElseIf (bedTyp% = 3) Then
            ' "ABBRUCH BEI VERTEUERUNG (DM)"
            If (KalkAvp& > OrgAvp&) Then
                kGueltig% = True
                val1% = KalkAvp& - OrgAvp&
                val2% = Int(Val(wert2$) * 100# + 0.501) 'früher: cdbl
            End If
        ElseIf (bedTyp% = 4) Then
            ' "ABBRUCH BEI VERBILLIGUNG (%)"
            If (KalkAvp& < OrgAvp&) And (OrgAvp& > 0) Then
                kGueltig% = True
                val1% = Int(Abs(CDbl(KalkAvp&) / CDbl(OrgAvp&) * 100# - 100#) + 0.501)
                val2% = Val(wert2$)
            End If
        ElseIf (bedTyp% = 5) Then
            ' "ABBRUCH BEI VERBILLIGUNG(DM)"
            If (KalkAvp& < OrgAvp&) Then
                kGueltig% = True
                val1% = OrgAvp& - KalkAvp&
                val2% = Int(Val(wert2$) * 100# + 0.501) 'früher: cdbl
            End If
        ElseIf (bedTyp% = 6) Then
            ' "WENN"
            dVal2# = Val(wert2$)
            BereichOk% = False
            Select Case op$
                Case "<"
                    If (KalkAvp1# < dVal2#) Then BereichOk% = True
                Case "<="
                    If (KalkAvp1# <= dVal2#) Then BereichOk% = True
                Case "="
                    If (KalkAvp1# = dVal2#) Then BereichOk% = True
                Case "<>"
                    If (KalkAvp1# <> dVal2#) Then BereichOk% = True
                Case ">="
                    If (KalkAvp1# >= dVal2#) Then BereichOk% = True
                Case ">"
                    If (KalkAvp1# > dVal2#) Then BereichOk% = True
            End Select
            AktiverBereich% = BereichOk%
        ElseIf (bedTyp% = 7) Then
            ' "SONST"
            BereichOk% = True
            AktiverBereich% = True
        Else
            AktiverBereich% = True
            If ((bedTyp% = 0) And (Bed1Ok%)) Or ((bedTyp% = 1) And (Bed2Ok%)) Then
                kGueltig% = True
                val2% = Val(wert2$)
                
                If (bedTyp% = 0) Then
                    val1% = KalkAvp& Mod 10
                ElseIf (bedTyp% = 1) Then
                    val1% = KalkAvp& Mod 100
                End If
            End If
        End If
    
    End If
            
        
    If (kGueltig%) Then
        kGueltig% = False
        Select Case op$
            Case "<"
                If (val1% < val2%) Then kGueltig% = True
            Case "<="
                If (val1% <= val2%) Then kGueltig% = True
            Case "="
                If (val1% = val2%) Then kGueltig% = True
            Case "<>"
                If (val1% <> val2%) Then kGueltig% = True
            Case ">="
                If (val1% >= val2%) Then kGueltig% = True
            Case ">"
                If (val1% > val2%) Then kGueltig% = True
        End Select
    End If
        
    If (kGueltig%) Then
        rWert% = Int(Val(RundWert$) * 100# + 0.501)
        If (bedTyp% = 0) Then
            Bed1Ok% = False
            diff% = rWert% - 110
            If (diff% >= 10) Then
                KalkAvp& = KalkAvp& + 10
            ElseIf (diff% < 0) Then
                KalkAvp& = KalkAvp& - 10
            End If
            KalkAvp& = (KalkAvp& \ 10) * 10 + (rWert% Mod 10)
        ElseIf (bedTyp% = 1) Then
            Bed2Ok% = False
            diff% = rWert% - 100
            If (diff% >= 100) Then
                KalkAvp& = KalkAvp& + 100
            ElseIf (diff% < 0) Then
                KalkAvp& = KalkAvp& - 100
            End If
            KalkAvp& = (KalkAvp& \ 100) * 100 + (rWert% Mod 100)
        Else
            KalkAvp& = 0
            Exit For
        End If
    End If
    
Next i%

PruefeRundung# = KalkAvp& / 100#

Call DefErrPop
End Function



