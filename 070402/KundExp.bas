Attribute VB_Name = "modMain"
Option Explicit

Public kund As clsKunden
Public kundBezug As clsKunBezug

Private Const DefErrModul = "KUNDEXP.BAS"

Sub Main()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Main")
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
Dim i%, ErrNumber%
Dim TaxeDbName$

If (Dir$("fistam.dat") = "") Then ChDir "\user"

user$ = Environ$("USER")
UserSection$ = "Computer" + Format(Val(user$))

Call HoleIniWerte
Call HoleFirmenStamm
'Call InitMisc
   
Call DecodPfade
    
FabsErrf% = clsfabs.Cmnd("Y\2", FabsRecno&) 'früher 3
For i% = 20 To 0 Step -1
    IndexBelegt%(i%) = False
Next i%


Set kund = New clsKunden
Set kundBezug = New clsKunBezug

kund.OpenDatei
kundBezug.OpenDatei

'TaxeOk% = False
'TaxeDbName$ = TaxeLw$ + ":\taxe\taxe.mdb"
'
'On Error Resume Next
'Set TaxeDB = OpenDatabase(TaxeDbName$, False, True)
'ErrNumber% = Err.Number
'On Error GoTo DefErr
'If ((ErrNumber% = 3024) Or (ErrNumber% = 3044)) Then
'    Call MsgBox("Die Windows-Taxe existiert auf Laufwerk " + TaxeLw$ + ": nicht !", vbCritical)
'    End
'End If
'TaxeOk% = True

INI_DATEI = CurDir + "\winop.ini"

frmAction.Show 1

Call ProgrammEnde

Call DefErrPop
End Sub

Sub ProgrammEnde()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ProgrammEnde")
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

'TaxeDB.Close

kund.CloseDatei
kundBezug.CloseDatei

Set kund = Nothing
Set kundBezug = Nothing
    
FabsErrf% = clsfabs.Cmnd("K\20", FabsRecno&)
End

Call DefErrPop
End Sub

