Attribute VB_Name = "modAufTab"
Option Explicit

Public Const MAX_AUFSCHLAEGE = 20
Public Const MAX_RUNDUNGEN = 20

Public Const AUFSCHLAGSTABELLE_SECTION = "Aufschlagstabelle"
Public Const RUNDUNGEN_SECTION = "Rundungen"

'Public INI_DATEI As String

Public AufschlagsTabelle(MAX_AUFSCHLAEGE) As AufschlaegeStruct
Public Rundungen(MAX_RUNDUNGEN) As RundungenStruct

Public AnzRundungen%



Private Const DefErrModul = "AufTab.bas"


Sub HoleIniAufschlagsTabelle()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniAufschlagsTabelle")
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
Dim i%, j%, k%, ind%
Dim l&
Dim wert1$, op$, wert2$, h$, Key$, BetrLief$, Lief2$

INI_DATEI = CurDir + "\winop.ini"

For i% = 1 To MAX_AUFSCHLAEGE
    h$ = Space$(100)
    Key$ = "Aufschlag" + Format(i%, "00")
    l& = GetPrivateProfileString(AUFSCHLAGSTABELLE_SECTION$, Key$, " ", h$, 101, INI_DATEI)
    h$ = Trim$(h$)
    
    h$ = Left$(h$, Len(h$) - 1)
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        wert1$ = RTrim$(Left$(h$, ind% - 1))
        wert2$ = LTrim$(RTrim$(Mid$(h$, ind% + 1)))
        If (wert1$ <> "") Then
            AufschlagsTabelle(i% - 1).PreisBasis = Val(wert1$)
            AufschlagsTabelle(i% - 1).Aufschlag = Val(wert2$)
        End If
    Else
        AufschlagsTabelle(i% - 1).PreisBasis = 0
    End If
Next i%

Call DefErrPop
End Sub

Sub HoleIniRundungen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniRundungen")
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
Dim i%, j%, ind%
Dim l&
Dim wert1$, op$, wert2$, h$, Key$, Gerundet$

INI_DATEI = CurDir + "\winop.ini"

j% = 0
For i% = 1 To MAX_RUNDUNGEN
    h$ = Space$(100)
    Key$ = "Rundung" + Format(i%, "00")
    l& = GetPrivateProfileString(RUNDUNGEN_SECTION, Key$, " ", h$, 101, INI_DATEI)
    h$ = Trim$(h$)
    If (Len(h$) <= 1) Then Exit For
    
    h$ = Left$(h$, Len(h$) - 1)
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        wert1$ = RTrim$(Left$(h$, ind% - 1))
        h$ = Mid$(h$, ind% + 1)
    End If
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        op$ = RTrim$(Left$(h$, ind% - 1))
        h$ = Mid$(h$, ind% + 1)
    End If
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        wert2$ = RTrim$(Left$(h$, ind% - 1))
        Gerundet$ = Mid$(h$, ind% + 1)
        If (wert1$ <> "") Then
'            ind% = InStr(wert1$, "(DM)")
'            If (ind% > 0) Then
'                wert1$ = Left$(wert1$, ind% - 1) + "(EUR)" + Mid$(wert1$, ind% + 4)
'            End If
            
            Rundungen(j%).bedingung.wert1 = wert1$
            Rundungen(j%).bedingung.op = op$
            Rundungen(j%).bedingung.wert2 = wert2$
            Rundungen(j%).Gerundet = Gerundet$
            j% = j% + 1
        End If
    End If
Next i%
AnzRundungen% = j%

Call DefErrPop
End Sub

