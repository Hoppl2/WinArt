Attribute VB_Name = "modPreisKalkA"
Option Explicit

Public Const MAX_PK = 100
Public Const MAX_PK_WERTE = 20

Public PK_DATEI As String

Public PkNamen$(MAX_PK)

Public PkBedingungen$(MAX_PK_WERTE)
Public PkFormeln$(MAX_PK_WERTE)

Public AnzPk%

Public aargv$(4)


Private Const DefErrModul = "PreisKalkA.bas"

Sub HoleIniPkSchema()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniPkSchema")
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
Dim i%, fPk%, PkNr%
Dim h$, h2$, zStr$

For i% = 0 To MAX_PK
    PkNamen$(i%) = ""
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
        PkNr% = Val(aargv$(1))
        If (Val(aargv$(2)) = 0) And (Val(aargv$(3)) = 0) Then
            aargv$(4) = Mid$(aargv$(4), 2, Len(aargv$(4)) - 2)
            h$ = aargv$(4)
            If (Left$(h$, 1) = "*") Then
                h$ = Mid$(h$, 2)
                h$ = h$ + " * "
            End If
            PkNamen$(PkNr%) = h$
        End If
    Wend
    Close #fPk%
End If

Call DefErrPop
End Sub

Sub SpeicherIniPkSchema()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherIniPkSchema")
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
Dim i%, fPk%, fPk2%, PkNr%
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
        PkNr% = Val(aargv$(1))
        If (PkNamen$(PkNr%) <> "") Then
            Print #fPk2%, zStr$
        End If
    Wend
    Close #fPk%
End If
Close #fPk2%

On Error Resume Next
Kill "PKSCHEMA.TXT"
Name "PKSCHEMA.$$$" As "PKSCHEMA.TXT"
On Error GoTo DefErr

Call DefErrPop
End Sub

Sub SeparateKomma(z As String)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SeparateKomma")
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
Dim i As Integer
Dim argc As Integer
Dim s As String
Dim oldp%, p%, x1%, x2%

'ReDim aargv(1) As String
s = z
argc = 0

Do
    oldp% = 0
    p% = 1
    While (p% <> oldp%)
        x2% = 0
        x1% = InStr(s, Chr$(34))
        If (x1% > 0) Then
            x2% = InStr(x1% + 1, s, Chr$(34))
        End If
        i = InStr(p%, s, ",")
        oldp% = p%
        If (i > x1%) And (i < x2%) Then
            p% = x2% + 1
        End If
    Wend
    
    If (i > 0) Then
        argc = argc + 1
'        ReDim Preserve aargv(argc) As String
        aargv(argc) = LTrim$(RTrim$(Left$(s, i - 1)))
        s = Mid$(s, i + 1)
    Else
        argc = argc + 1
'        ReDim Preserve aargv(argc) As String
        aargv(argc) = LTrim$(RTrim$(s))
        s = ""
    End If
Loop While (s <> "")

Call DefErrPop
End Sub
