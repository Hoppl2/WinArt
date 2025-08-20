Attribute VB_Name = "modError"
Option Explicit

Private Const DefErrModul = "ERROR.BAS"

Public DefErrFncStr(50) As String
Public DefErrModStr(50) As String
Public DefErrStk As Integer




Function DefErrAnswer(src As String, num As Long, desc As String, modul As String, Optional FehlerModus% = 0) As Integer
Dim WINERROR%, ret%
Dim i%, ind%
Dim S As String, s2$, aZeit$

'src = ProjektForm.Caption
ind% = InStr(src, "-")
If (ind% > 0) Then
    src = Left$(src, ind% - 1)
End If
aZeit$ = Format(Now, "hh:nn:ss")

S = ""
S = S + Format(Now, "dd.mm.yyyy") + "," + aZeit$
S = S + "," + CStr(num)
S = S + "," + CStr(0)
S = S + "," + App.Path + "\" + App.EXEName + ".EXE"
S = S + "," + Format(App.Major) + "." + Format(App.Minor) + "." + Format(App.Revision)
S = S + "," + user$
S = S + "," + src
S = S + "," + modul
S = S + "," + DefErrFncStr(DefErrStk)

WINERROR% = FreeFile
Open "WINERROR.TXT" For Append As #WINERROR%
For i% = 1 To DefErrStk
    Print #WINERROR%, "    " + DefErrModStr(i%) + ":  "; DefErrFncStr(i%)
Next i%
Print #WINERROR%, "    " + "Fehler " + CStr(num) + ":  "; desc
Print #WINERROR%, S
Close #WINERROR%


S = "Es ist ein Fehler aufgetreten!" + Chr(13) + Chr(10) + Chr(13) + Chr(10)
S = S + "Programm:" + Chr(9) + UCase(src) + Chr(13) + Chr(10)
S = S + "Modul:" + Chr(9) + Chr(9) + UCase(modul) + Chr(13) + Chr(10)
S = S + "Zähler:" + Chr(9) + Chr(9) + CStr(Abs(App.PrevInstance)) + Chr(13) + Chr(10)
S = S + "Funktion:" + Chr(9) + Chr(9) + DefErrFncStr(DefErrStk) + Chr(13) + Chr(10)
S = S + "Nummer:" + Chr(9) + Chr(9) + CStr(num) + Chr(13) + Chr(10)
S = S + "Text:" + Chr(9) + Chr(9) + desc + Chr(13) + Chr(10)
S = S + "Uhrzeit:" + Chr(9) + Chr(9) + CStr(Time)
'Call ProjektForm.FlexKurzInfo(0)
If (FehlerModus%) Then
    S = S + Chr(13) + Chr(10) + Chr(13) + Chr(10)
    S = S + "PROGRAMM WIRD BEENDET !"
    ret% = MsgBox(S, vbCritical Or vbOKOnly Or vbSystemModal, "Problem")
Else
    ret% = MsgBox(S, vbCritical Or vbAbortRetryIgnore Or vbDefaultButton2 Or vbSystemModal, "Problem")
End If
'Call ProjektForm.FlexKurzInfo(1)

s2$ = ""
If (ret% = vbAbort) Then
    s2$ = "B"
ElseIf (ret% = vbRetry) Then
    s2$ = "W"
ElseIf (ret% = vbIgnore) Then
    s2$ = "I"
End If

S = ""
S = S + s2$ + " " + Format(Now, "hh:nn:ss") + "," + aZeit$
S = S + "," + CStr(num)
S = S + "," + CStr(0)
S = S + "," + App.Path + "\" + App.EXEName + ".EXE"
S = S + "," + Format(App.Major) + "." + Format(App.Minor) + "." + Format(App.Revision)
S = S + "," + user$
S = S + "," + src
S = S + "," + modul
S = S + "," + DefErrFncStr(DefErrStk)

WINERROR% = FreeFile
Open "WINERROR.TXT" For Append As #WINERROR%
'For i% = 1 To DefErrStk
'    Print #WINERROR%, DefErrModStr(i%) + ":  "; DefErrFncStr(i%)
'Next i%
Print #WINERROR%, S
Close #WINERROR%

DefErrAnswer = ret%

End Function


Sub ErrorDebug(Optional OkStr$ = "  ")
Dim i%, ind%, WINERROR%
Dim S As String, src As String, aZeit$

'If (Para1.F70Debug) Then
'    src = ProjektForm.Caption
'    ind% = InStr(src, "-")
'    If (ind% > 0) Then
'        src = Left$(src, ind% - 1)
'    End If
'    aZeit$ = Format(Now, "hh:nn:ss")
'
'    s = Left$(Para1.User + Space$(2), 2) + " "
'    s = s + OkStr$ + " "
'    s = s + DefErrFncStr(DefErrStk)
'    s = s + "  (" + src + ")   "
'    s = s + Format(Now, "dd.mm.yyyy") + "," + aZeit$
'
'    WINERROR% = FreeFile
'    Open "WINERROR.TXT" For Append As #WINERROR%
'    Print #WINERROR%, "    " + "    ";
'    For i% = 1 To (DefErrStk - 1)
'        Print #WINERROR%, DefErrModStr(i%) + ":"; DefErrFncStr(i%) + "  ";
'    Next i%
'    Print #WINERROR%, " "
'    Print #WINERROR%, "   " + "    " + s
'    Close #WINERROR%
'End If

End Sub

Sub DefErrAnswer2(src As String, num As Integer, desc As String, modul As String)
Dim S As String

S = "Es ist ein Fehler aufgetreten!" + Chr(13) + Chr(10) + Chr(13) + Chr(10)
S = S + "Programm:" + Chr(9) + UCase(src) + Chr(13) + Chr(10)
S = S + "Modul:" + Chr(9) + Chr(9) + UCase(modul) + Chr(13) + Chr(10)
S = S + "Zähler:" + Chr(9) + Chr(9) + CStr(Abs(App.PrevInstance)) + Chr(13) + Chr(10)
S = S + "Funktion:" + Chr(9) + Chr(9) + DefErrFncStr(DefErrStk) + Chr(13) + Chr(10)
S = S + "Nummer:" + Chr(9) + Chr(9) + CStr(num) + Chr(13) + Chr(10)
S = S + "Text:" + Chr(9) + Chr(9) + desc + Chr(13) + Chr(10)
S = S + "Uhrzeit:" + Chr(9) + Chr(9) + CStr(Time)
Call MsgBox(S, vbCritical Or vbOKOnly, "Problem")

End Sub

Sub DefErrFnc(S As String)

Dim i As Integer

If DefErrStk < 50 Then
  DefErrStk = DefErrStk + 1
  DefErrFncStr(DefErrStk) = S
Else
  For i = 2 To 50
    DefErrFncStr(i - 1) = DefErrFncStr(i)
  Next i
  DefErrFncStr(50) = S
End If

End Sub

Sub DefErrMod(S As String)

DefErrModStr(DefErrStk) = S

End Sub

Sub DefErrPop()

If DefErrStk > 0 Then DefErrStk = DefErrStk - 1

End Sub

Sub DefErrAbort()
'End
End Sub


