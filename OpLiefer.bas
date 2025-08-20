Attribute VB_Name = "modMain"
'1.0.9 141018 AE Adaption 'USER'-Variable
'1.0.8 140814 AE FabsCls entfernt
'1.0.7 140728 AE Einbau AuftragsKennung: am Ende der csv-Zeile
'1.0.6 140722 AE Einbau AuftragsKennung
'1.0.5 130105 AE Anpassung an SQL-Taxe mit Tagesdatum
'1.0.4 121229 AE Anpassung an neue Artikel-DB; Aufruf TAG wird ignoriert; ansonsten immer aus Tabelle Lieferungen auslesen mit JOIN
'1.0.3 120411 AE Einbau Automatikmodus mit TAG,MONAT (Eintrag in opliefer.ini, opliefer.mon ...)
'1.0.2 111025 AE Einbau Ftp-Übertragung und Sicherung in archiv\OpLiefer; Automatikmodus mit Vorwoche
'1.0.1 111013 AE Einbau Felder NNAEP,Vollständigkeit; Einbau MySendKeys

Option Explicit

'Public TaxeDB As Database
'Public TaxeRec As Recordset
Public TaxeOk%

'Public MerkzettelDB As Database
'Public MerkzettelRec As Recordset
'Public MerkzettelParaRec As Recordset

Public ast As clsStamm
Public ass As clsStatistik
Public NNEK As clsNNEK

'Public clsfabs As New clsFabsKlasse
Public clsSI As New clsSendInput

Type LieferantenStruct
    na1 As String * 30
    na2 As String * 30
    na3 As String * 30
    na4 As String * 30
    kurz As String * 6
    rest As String * 125
End Type
Public lif As LieferantenStruct

Public BGANr$

Public AufrufPara$

Public ArtikelDB1 As clsArtikelDB
Public ArtikelRec As New ADODB.Recordset
Public MatchArtikelRec As New ADODB.Recordset
Public ArtikelDBok%

Public LieferantenConn As New ADODB.Connection
Public LieferantenComm As New ADODB.Command
Public LieferantenRec As New ADODB.Recordset
'Public LieferantenzusatzRec As New adodb.Recordset
'Public AusnahmenRec As New adodb.Recordset
'Public RabattTabelleRec As New adodb.Recordset
'Public BmEkTabelleRec As New adodb.Recordset
Public LieferantenDbOk%

Public TaxeConn As New ADODB.Connection
Public TaxeComm As New ADODB.Command
Public TaxeRec As New ADODB.Recordset
'Public LieferantenzusatzRec As New adodb.Recordset
'Public AusnahmenRec As New adodb.Recordset
'Public RabattTabelleRec As New adodb.Recordset
'Public BmEkTabelleRec As New adodb.Recordset
Public TaxeDbOk%

Private Const DefErrModul = "OPLIEFER.BAS"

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
Dim S$, h$, h2$

TaxeLw$ = "Y"
CdLw$ = "Y"
LwK$ = "K"

S$ = "pdatei.dat"
'PDATEI% = FileOpen%(s$, "R")
'If (PDATEI% = False) Then
If (Dir$(S$) = "") Then
    erg% = MsgBox("Datei " + S$ + " ist nicht vorhanden !", vbCritical)
    End
End If
PDATEI% = FileOpen(S$, "R")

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
Dim Fistam%, S$, erg%, buf$

S$ = "fistam.dat"
If (Dir$(S$) = "") Then
    erg% = MsgBox("Datei " + S$ + " ist nicht vorhanden !", vbCritical)
    End
End If
Fistam% = FileOpen(S$, "R")

buf$ = Space$(45)
Get Fistam%, , buf$
Land$ = Mid(buf$, 18, 1)
If (Land$ = "A") Then
    Close Fistam%
    S$ = "fistamop.dat"
    If (Dir$(S$) = "") Then
        erg% = MsgBox("Datei " + S$ + " ist nicht vorhanden !", vbCritical)
        End
    End If
    Fistam% = FileOpen(S$, "R")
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

h$ = "1234567"
l& = GetPrivateProfileString("Allgemein", "BGA", h$, h$, 8, CurDir + "\VkPara.ini")
h$ = Trim(Left$(h$, l&))
BGANr = Right$(Space$(7) + Trim(Left$(h$, Len(h))), 7)
    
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

AufrufPara = UCase(Command)
If (AufrufPara = "TAG") Then
    End
End If

If (Dir$("fistam.dat") = "") Then ChDir "\user"

'user$ = Environ$("USER")
user = EnvironUSER
'user$ = "5"
UserSection$ = "Computer" + Format(Val(user$))

If (SqlInit = 0) Then
    End
End If

Call HoleIniWerte
Call HoleFirmenStamm
'Call InitMisc
   
Call DecodPfade
    
'FabsErrf% = clsfabs.Cmnd("Y\2", FabsRecno&) 'früher 3
For i% = 20 To 0 Step -1
    IndexBelegt%(i%) = False
Next i%


Set ast = New clsStamm
Set ass = New clsStatistik
Set NNEK = New clsNNEK

'ast.OpenDatei
'ass.OpenDatei
'NNEK.OpenDatei
ArtikelDBok = 0
Set ArtikelDB1 = New clsArtikelDB
If (ArtikelDB1.DBvorhanden) Then
    ArtikelDB1.OpenDB
End If
If (ArtikelDBok = 0) Then
    End
End If
    

TaxeDbOk% = OpenTaxeDB%
If (TaxeDbOk = 0) Then
    End
End If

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
TaxeOk% = True

'On Error Resume Next
'Err.Clear
'Set MerkzettelDB = OpenDatabase(MERKZETTEL_DB, False, False)
'ErrNumber% = Err.Number
'On Error GoTo DefErr
'If (ErrNumber% > 0) Then
'    Call MsgBox("Merkzettel-DB nicht vorhanden !", vbCritical)
'    End
'End If

INI_DATEI = CurDir + "\winop.ini"

frmAction.Show '1

'Call ProgrammEnde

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
If (TaxeDbOk%) Then
    TaxeConn.Close
End If

'MerkzettelDB.Close

If (ArtikelDBok) Then
    ArtikelDB1.CloseDB
Else
'    ast.CloseDatei
'    ass.CloseDatei
'    NNEK.CloseDatei
End If

Set ast = Nothing
Set ass = Nothing
Set NNEK = Nothing
    
'FabsErrf% = clsfabs.Cmnd("K\20", FabsRecno&)
End

Call DefErrPop
End Sub

Function CheckNullStr$(S As Variant)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckNullStr$")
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
Dim ret$

If (IsNull(S)) Then
    ret$ = ""
Else
    ret$ = Trim(S)
End If

CheckNullStr$ = ret$

Call DefErrPop
End Function

Function CheckNullInt%(S As Variant)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckNullInt%")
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

If (IsNull(S)) Then
    ret% = 0
Else
    ret% = S
End If

CheckNullInt% = ret%

Call DefErrPop
End Function

Function CheckNullLong&(S As Variant)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckNullLong&")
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
Dim ret&

If (IsNull(S)) Then
    ret& = 0
Else
    ret& = S
End If

CheckNullLong& = ret&

Call DefErrPop
End Function

Function CheckNullDouble#(S As Variant)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckNullDouble#")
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

If (IsNull(S)) Then
    ret# = 0
Else
    ret# = S
End If

CheckNullDouble# = ret#

Call DefErrPop
End Function


