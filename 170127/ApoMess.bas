Attribute VB_Name = "modMain"
'1.0.5  AE  090911  Überarbeitung: Anzeige aller Anforderungen, Historie, Kontrolle Nachrichten-Handling
'1.0.4  AE  080105  'Übernehmen' eingebaut
'1.0.3  AE  071212  CheckMessage: 'Close' hat gefehlt; Protokoll eingebaut
'1.0.2  AE  070615  Beim Senden von Nachrichten auch aktuelles Eingabefeld berücksichtigen; Nachrichten immer an/von Rechts;
'                   tmrCheck nach manuellem Nachrichtensenden wieder aktivieren
'1.0.1  AE  070522  Bestätigung jetzt mittels F9 - nicht mehr Enter

Option Explicit

Type LageranfType
  pzn As String * 7
  user As Byte
  Seite As Byte
  sel As Byte
  asatz As Long
  Status As Byte
  rest As String * 17
End Type
Public anf As LageranfType

Type LageranfErstType
  max As Integer
  zaehl As Integer
  rest As String * 28
End Type

Type MessageType
  AnComputer As Byte
  VonComputer As Byte
  AnSeite As Byte
  Benutzer As Byte
  leer As Byte
  text As String * 37
  pzn As String * 7
  rest As String * 15
End Type
Public mes As MessageType

Type MessageErstType
  max As Integer
  rest As String * 62
End Type

Public clsfabs As New clsFabsKlasse

Public ast As clsStamm
Public ass As clsStatistik

Public LAGERANF_MANUELL%

Public AnfordUser%
Public ProgAktivUser$

Public SendMessage$
Public SendAnPlatz%

Public ApoMessDebugAktiv%

Private Const DefErrModul = "APOMESS.BAS"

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
'Dim TaxeDbName$

'ApoMessDebugAktiv% = True
ApoMessDebugAktiv% = False

If (Dir$("fistam.dat") = "") Then ChDir "\user"

user$ = Environ$("USER")
UserSection$ = "Computer" + Format(Val(user$))

Call HoleIniWerte
'Call HoleFirmenStamm
'Call InitMisc
   
'Call DecodPfade
    
FabsErrf% = clsfabs.Cmnd("Y\2", FabsRecno&) 'früher 3
For i% = 20 To 0 Step -1
    IndexBelegt%(i%) = False
Next i%

Set ast = New clsStamm
ast.OpenDatei

Set ass = New clsStatistik
ass.OpenDatei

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

INI_DATEI = CurDir + "\ApoMess.ini"

frmAction.Show
frmAction.Visible = False
Call ShowSysTrayIcon(frmAction, 1, frmAction.Icon, RTrim$(frmAction.Caption))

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

ast.CloseDatei
ass.CloseDatei

Set ast = Nothing
Set ass = Nothing
    
FabsErrf% = clsfabs.Cmnd("K\20", FabsRecno&)

Call frmAction.frmActionUnload
    
End

Call DefErrPop
End Sub

