Attribute VB_Name = "modMain"
Option Explicit

Public TaxeDB As Database
Public TaxeRec As Recordset
Public TaxeOk%

Public MerkzettelDB As Database
Public MerkzettelRec As Recordset
Public MerkzettelParaRec As Recordset

Public ast As clsStamm
Public ass As clsStatistik

Public clsfabs As New clsFabsKlasse

Private Const DefErrModul = "ISTREICH.BAS"

Sub DecodPfade()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DecodPfade")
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
Dim PDATEI%, erg%
Dim l&
Dim s$, h$, h2$

TaxeLw$ = "Y"
CdLw$ = "Y"
LwK$ = "K"

s$ = "pdatei.dat"
'PDATEI% = FileOpen%(s$, "R")
'If (PDATEI% = False) Then
If (Dir$(s$) = "") Then
    erg% = MsgBox("Datei " + s$ + " ist nicht vorhanden !", vbCritical)
    End
End If
PDATEI% = FileOpen(s$, "R")

Seek PDATEI%, 895
Get PDATEI%, , TaxeLw$
Seek PDATEI%, 1271
Get PDATEI%, , CdLw$
Seek PDATEI%, 1273
Get PDATEI%, , LwK$
Close PDATEI%

Call DefErrPop
End Sub

Sub HoleFirmenStamm()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleFirmenStamm")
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
Dim Fistam%, s$, erg%, buf$

s$ = "fistam.dat"
If (Dir$(s$) = "") Then
    erg% = MsgBox("Datei " + s$ + " ist nicht vorhanden !", vbCritical)
    End
End If
Fistam% = FileOpen(s$, "R")

buf$ = Space$(45)
Get Fistam%, , buf$
Land$ = Mid(buf$, 18, 1)
If (Land$ = "A") Then
    Close Fistam%
    s$ = "fistamop.dat"
    If (Dir$(s$) = "") Then
        erg% = MsgBox("Datei " + s$ + " ist nicht vorhanden !", vbCritical)
        End
    End If
    Fistam% = FileOpen(s$, "R")
    Get Fistam%, , buf$
End If

Get Fistam%, , buf$
Fistam1$ = RTrim$(buf$)
Call OemToChar(Fistam1$, Fistam1$)
Get Fistam%, , buf$
Fistam2$ = RTrim$(buf$)
Call OemToChar(Fistam2$, Fistam2$)
Get Fistam%, , buf$
Benutz$ = RTrim$(buf$)
Close Fistam%

Call DefErrPop
End Sub

Sub HoleIniWerte()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniWerte")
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
Dim l&
Dim iBildFaktor!
Dim h$, h2$
    
' Verhältnis der Bildschirmauflösungen
iBildFaktor! = Screen.Width / 12000
LINKSX% = 150 * iBildFaktor!
TITELY% = 150 * iBildFaktor!
BUTTONX% = 1200 * iBildFaktor!
BUTTONY% = 390 * iBildFaktor!


h$ = Space$(20)
h2$ = Left$("Comic Sans MS" + Space$(20), 20)
l& = GetPrivateProfileString(UserSection$, "Fontname", h2$, h$, 21, WININFO_INI)
fName$ = RTrim$(h$)

h$ = "8"
l& = GetPrivateProfileString(UserSection$, "Fontsize", "8", h$, 3, WININFO_INI)
fSize% = Val(h$)

Call DefErrPop
End Sub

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


Set ast = New clsStamm
Set ass = New clsStatistik

ast.OpenDatei
ass.OpenDatei

TaxeOk% = False
TaxeDbName$ = TaxeLw$ + ":\taxe\taxe.mdb"

On Error Resume Next
Set TaxeDB = OpenDatabase(TaxeDbName$, False, True)
ErrNumber% = Err.Number
On Error GoTo DefErr
If ((ErrNumber% = 3024) Or (ErrNumber% = 3044)) Then
    Call MsgBox("Die Windows-Taxe existiert auf Laufwerk " + TaxeLw$ + ": nicht !", vbCritical)
    End
End If
TaxeOk% = True

On Error Resume Next
Err.Clear
Set MerkzettelDB = OpenDatabase(MERKZETTEL_DB, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    Call MsgBox("Merkzettel-DB nicht vorhanden !", vbCritical)
    End
End If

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

TaxeDB.Close
MerkzettelDB.Close

ast.CloseDatei
ass.CloseDatei

Set ast = Nothing
Set ass = Nothing
    
FabsErrf% = clsfabs.Cmnd("K\20", FabsRecno&)
End

Call DefErrPop
End Sub

