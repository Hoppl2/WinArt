Attribute VB_Name = "modMain"
'1.0.6  151119  AE  MAX_EASY_KALKULATIONEN auf 50 erhöht
'1.0.5  151119  AE  Anpassung an 8stellige-PZN
'1.0.4  141018  AE  Adaption 'USER'-Variable
'1.0.3  140411  AE  Neues SqlOp.ini - Handling
'1.0.2  140322  AE  NoFABS
'1.0.1  130212  AE  Einbau Daten des SQL-Servers (Taxe, neue Artikeldaten)

Option Explicit

Public Const MAX_EASY_KALKULATIONEN = 50
Public Const EASY_KALKULATIONEN_SECTION = "Kalkulationen"

Type AufschlaegeStruct
    PreisBasis As Byte
    Aufschlag As Double 'Byte
End Type
Type EasyKalkulationenStruct
    wg As Integer
    Kalkulation As AufschlaegeStruct
End Type
Public EasyKalkulationen(MAX_EASY_KALKULATIONEN) As EasyKalkulationenStruct
Public AnzEasyKalkulationen%

'Public TaxeDB As Database
'Public TaxeRec As Recordset
Public TaxeOk%

Public TaxeConn As New ADODB.Connection
Public TaxeComm As New ADODB.Command
Public TaxeRec As New ADODB.Recordset
Public TaxeDbOk%


Public ast As clsStamm
Public ass As clsStatistik
'Public NNEK As clsNNEK

'Public clsfabs As New clsFabsKlasse

Public ArtikelDB1 As clsArtikelDB
Public ArtikelRec As New ADODB.Recordset
Public LieferungenRec As New ADODB.Recordset
Public MatchArtikelRec As New ADODB.Recordset
Public ArtikelDBok%

Public LieferantenConn As New ADODB.Connection
Public LieferantenComm As New ADODB.Command
Public LieferantenRec As New ADODB.Recordset
Public LieferantenDBok%

Public clsSI As New clsSendInput


Public AufrufPara$

Public MitSpeichern%

Private Const DefErrModul = "EASYAPO.BAS"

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

If (Dir$("fistam.dat") = "") Then ChDir "\user"

'user$ = Environ$("USER")
user$ = EnvironUSER
'user$ = "5"
UserSection$ = "Computer" + Format(Val(user$))

'Call HoleIniWerte
'Call HoleFirmenStamm
Call HoleIniEasyKalkulationen
If (AnzEasyKalkulationen <= 0) Then
    Call MsgBox("Problem: Datei 'EasyApo.ini' NICHT vorhanden !", vbCritical)
    End
End If

If (MsgBox("Sollen ALLE Lagerartikel aufgrund der Einstellungen der Datei 'EasyApo.ini' NEU kalkuliert werden ?", vbYesNo Or vbDefaultButton2, "EasyApo") <> vbYes) Then
    End
End If
   
MitSpeichern = (MsgBox("Sollen die kalkulierten Preise auch tatsächlich GESPEICHERT werden ? (Kalkulationsergebnisse auf jeden Fall in EasyApo.csv)", vbYesNo Or vbDefaultButton2, "EasyApo") = vbYes)
   
Call ReadMwSt
INI_DATEI = CurDir + "\winop.ini"

'Call DecodPfade
'
'FabsErrf% = clsfabs.Cmnd("Y\2", FabsRecno&) 'früher 3
For i% = 20 To 0 Step -1
    IndexBelegt%(i%) = False
Next i%
'
'
Set ast = New clsStamm
Set ass = New clsStatistik

If (SqlInit = 0) Then
    End
End If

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
TaxeOk = True

Call Action

If (ArtikelDBok) Then
    ArtikelDB1.CloseDB
End If
If (TaxeDbOk%) Then
    TaxeConn.Close
End If

End

Call DefErrPop
End Sub

'Sub ProgrammEnde()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ProgrammEnde")
'Call DefErrMod(DefErrModul)
'On Error GoTo DefErr
'GoTo DefErrEnd
'DefErr:
'Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
'Case vbRetry
'  Resume
'Case vbIgnore
'  Resume Next
'End Select
'End
'DefErrEnd:
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'
'TaxeDB.Close
''MerkzettelDB.Close
'
'ast.CloseDatei
'ass.CloseDatei
'NNEK.CloseDatei
'
'Set ast = Nothing
'Set ass = Nothing
'Set NNEK = Nothing
'
'FabsErrf% = clsfabs.Cmnd("K\20", FabsRecno&)
'End
'
'Call DefErrPop
'End Sub

Sub HoleIniEasyKalkulationen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniEasyKalkulationen")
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
Dim wert1$, op$, wert2$, h$, key$, BetrLief$, Lief2$

j = 0
For i% = 1 To MAX_EASY_KALKULATIONEN
    h$ = Space$(100)
    key$ = "Kalkulation" + CStr(i)  'Format(i%, "00")
    l& = GetPrivateProfileString(EASY_KALKULATIONEN_SECTION, key$, " ", h$, 101, CurDir + "\EasyApo.ini")
    h$ = Trim$(h$)
    
    h$ = Left$(h$, Len(h$) - 1)
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        wert1$ = RTrim$(Left$(h$, ind% - 1))
        If (Val(wert1$) > 0) Then
            EasyKalkulationen(j).wg = Val(wert1)
            h$ = Trim$(Mid$(h$, ind% + 1))
            ind% = InStr(h$, ",")
            If (ind% > 0) Then
                wert1$ = RTrim$(Left$(h$, ind% - 1))
                wert2$ = Trim$(Mid$(h$, ind% + 1))
                EasyKalkulationen(j).Kalkulation.PreisBasis = Val(wert1$)
                EasyKalkulationen(j).Kalkulation.Aufschlag = Val(wert2$)
                j = j + 1
            End If
        End If
    End If
Next i%
AnzEasyKalkulationen = j

Call DefErrPop
End Sub

'Sub Action()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("Action")
'Call DefErrMod(DefErrModul)
'On Error GoTo DefErr
'GoTo DefErrEnd
'DefErr:
'Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
'Case vbRetry
'  Resume
'Case vbIgnore
'  Resume Next
'End Select
'End
'DefErrEnd:
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
''Dim nil As NielsStruct
'Dim i%, j%, ok%, LiefTag%, Lieferant%, rm%, nr%, menge%, gefunden%, satzart%, ErrNumber%, voll%
'Dim EASYAPO_CSV%, PkInd%
'Dim sMax&, Asatz&, Ssatz&, AnzDS&
'Dim preis#, GesPreis#, NNAEP#, xAep#, taep#, tavp#, KalkAvp#
'Dim pzn$, SQLStr$, DBname$, h$, h2$, sEan$, mw$, Kalktext$
'Dim AbDatum%, BisDatum%
'
'EASYAPO_CSV% = FileOpen("EasyApo.csv", "O")
'h = "Name;Pzn;NNEK;StammEK;TaxeEK;TaxeVK;Kalkulation;Kalk VK;"
'Print #EASYAPO_CSV, h
'
'AnzDS = 0
'
'ass.GetFirstRecord
'sMax& = ass.erstmax
'
'For Ssatz& = 1 To sMax
'    ass.GetRecord (Ssatz& + 1)
'
'    ok% = 0
'    pzn$ = ass.pzn
'
'    If (Val(pzn$) > 0) Then
'        FabsErrf% = ast.IndexSearch(0, pzn, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            ast.GetRecord (FabsRecno& + 1)
'            Asatz = FabsRecno
'            ok% = True
'        End If
'    End If
'
'    h = ""
'    If (ok%) Then
'        h$ = ast.kurz + " " + ast.meng + ast.meh + ";" + SqlPzn(pzn$, 0) + ";"
'
'        PkInd = 0
'        For j = 1 To AnzEasyKalkulationen
'            If (EasyKalkulationen(j - 1).wg = Val(ast.wg)) Then
'                PkInd = -j
'                Exit For
'            End If
'        Next j
'        ok = (PkInd < 0)
'        If Not (ok) Then
'            h = h + ";;;;keine Kalkulation für WG " + ast.wg + ";"
'        End If
'    End If
'
'    If (ok%) Then
'        xAep# = ast.aep
'
'        taep# = 0
'        tavp# = 0
'        SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn)
'        Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'        If (TaxeRec.EOF = False) Then
'            taep# = TaxeRec!EK / 100
'            tavp# = TaxeRec!vk / 100
'                mw$ = "2"
'                If (TaxeRec!MWSTKz) Then mw$ = "1"
'        End If
'
'        NNAEP# = 0
'        FabsErrf% = NNEK.IndexSearch(0, pzn, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            NNEK.GetRecord (FabsRecno& + 1)
'            For i = 0 To 4
'                If (NNEK.NNAEP(i) > 0) Then
'                    NNAEP# = NNEK.NNAEP(i)
'                    Exit For
'                End If
'            Next i
'        End If
'
'        h = h + Format(NNAEP, "0.00") + ";" + Format(xAep, "0.00") + ";" + Format(taep, "0.00") + ";" + Format(tavp, "0.00") + ";"
'
'        KalkAvp# = AvpKalkulation(PkInd%, NNAEP, xAep#, taep#, tavp#, mw$, Kalktext$)
'        h = h + Kalktext + ";" + Format(KalkAvp, "0.00") + ";"
'
'        If (KalkAvp > 0) Then
'            AnzDS = AnzDS + 1
'            If (MitSpeichern) Then
'                ast.AVP = KalkAvp#
'                ast.ka = "1"
'                ast.PutRecord (Asatz + 1)
'            End If
'        End If
'    End If
'
'    If (h <> "") Then
'        Print #EASYAPO_CSV, h
'    End If
'Next Ssatz&
'
'Close #EASYAPO_CSV
'
'Call MsgBox("Kalkulation abgeschlossen: es wurden " + CStr(AnzDS) + " Artikel neu kalkuliert !", vbInformation, "EasyApo")
'
'Call DefErrPop
'End Sub

Sub Action()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Action")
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
'Dim nil As NielsStruct
Dim i%, j%, ok%, LiefTag%, Lieferant%, rm%, nr%, menge%, gefunden%, satzart%, ErrNumber%, voll%
Dim EASYAPO_CSV%, PkInd%
Dim sMax&, Asatz&, Ssatz&, AnzDS&
Dim preis#, GesPreis#, NNAEP#, xAep#, taep#, tavp#, KalkAvp#
Dim pzn$, SQLStr$, DBname$, h$, h2$, sEan$, mw$, Kalktext$
Dim AbDatum%, BisDatum%

EASYAPO_CSV% = FileOpen("EasyApo.csv", "O")
h = "Name;Pzn;NNEK;StammEK;TaxeEK;TaxeVK;Kalkulation;Kalk VK;"
Print #EASYAPO_CSV, h

AnzDS = 0

Dim sRec As New ADODB.Recordset
sMax = 0
SQLStr = "SELECT COUNT(*) AS Anz FROM Artikel WHERE LagerKz<>0"
sRec.Open SQLStr, ArtikelDB1.ActiveConn
If (sRec.RecordCount <> 0) Then
    sMax = sRec!anz
End If
sRec.Close

'        If (sMax% <= 0) Then Call DefErrPop: Exit Sub

SQLStr$ = "SELECT * FROM Artikel WHERE LagerKz<>0"
SQLStr = SQLStr + " ORDER BY SortierName"
FabsErrf = ArtikelDB1.OpenRecordset(ArtikelRec, SQLStr, 0)

For Ssatz = 1 To sMax
    If (ArtikelRec.EOF) Then
        Exit For
    End If
    
    Call ArtikelDB1.DB2DOS(ArtikelRec)

    ok% = 0
    pzn$ = ast.pzn
    
    If (Val(pzn$) > 0) Then
        ok% = True
    End If
    
'    If (Val(pzn) = 10544066) Then
'        Beep
'    End If
        
    h = ""
    If (ok%) Then
        h$ = ast.kurz + " " + ast.meng + ast.meh + ";" + pzn$ + ";"
        
        PkInd = 0
        For j = 1 To AnzEasyKalkulationen
            If (EasyKalkulationen(j - 1).wg = Val(ast.wg)) Then
                PkInd = -j
                Exit For
            End If
        Next j
        ok = (PkInd < 0)
        If Not (ok) Then
            h = h + ";;;;keine Kalkulation für WG " + ast.wg + ";"
        End If
    End If
    
    If (ok%) Then
        xAep# = ast.aep
        
        taep# = 0
        tavp# = 0
        SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn
        TaxeRec.Open SQLStr, TaxeConn
        If Not (TaxeRec.EOF) Then
            taep# = TaxeRec!EK / 100
            tavp# = TaxeRec!vk / 100
            mw$ = "2"
            If (TaxeRec!MWSTKz) Then mw$ = "1"
        End If
        TaxeRec.Close
        
        NNAEP# = 0
        SQLStr$ = "SELECT TOP 1 * FROM LIEFERUNGEN WHERE PZN = " + pzn
        SQLStr = SQLStr + " AND NNAEP>0"
        SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
        FabsErrf = ArtikelDB1.OpenRecordset(LieferungenRec, SQLStr, 0)
        If (FabsErrf% = 0) Then
            NNAEP = LieferungenRec!NNAEP
        End If
        
        h = h + Format(NNAEP, "0.00") + ";" + Format(xAep, "0.00") + ";" + Format(taep, "0.00") + ";" + Format(tavp, "0.00") + ";"

        KalkAvp# = AvpKalkulation(PkInd%, NNAEP, xAep#, taep#, tavp#, mw$, Kalktext$)
        h = h + Kalktext + ";" + Format(KalkAvp, "0.00") + ";"
        
        If (KalkAvp > 0) Then
            AnzDS = AnzDS + 1
            If (MitSpeichern) Then
                SQLStr = "UPDATE Artikel SET"
                SQLStr = SQLStr + " VK=" + uFormat(KalkAvp, "0.00")
                SQLStr = SQLStr + ", KzAufschlag='1'"
                SQLStr = SQLStr + " WHERE Pzn=" + pzn
                Call ArtikelDB1.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
            End If
        End If
    End If
    
    If (h <> "") Then
        Print #EASYAPO_CSV, h
    End If
    
    ArtikelRec.MoveNext
Next Ssatz&

Close #EASYAPO_CSV

Call MsgBox("Kalkulation abgeschlossen: es wurden " + CStr(AnzDS) + " Artikel neu kalkuliert !", vbInformation, "EasyApo")

Call DefErrPop
End Sub

Function AvpKalkulation#(PkInd%, NnAep1#, StammAep1#, TaxeAep1#, TaxeAvp1#, Mw1$, Kalktext$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AvpKalkulation#")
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
Dim ind%, mw%, KalkAvp#
Dim aufschl#

KalkAvp# = 0#
Kalktext$ = ""

If (PkInd% < 0) Then
    ind% = EasyKalkulationen(Abs(PkInd) - 1).Kalkulation.PreisBasis
    If (ind% > 0) Then
        If (ind% = 1) Then
            Kalktext$ = "NN-AEP"
            KalkAvp# = NnAep1#
        ElseIf (ind% = 2) Then
            Kalktext$ = "Stamm-AEP"
            KalkAvp# = StammAep1#
        ElseIf (ind% = 3) Then
            Kalktext$ = "Taxe-AEP"
            KalkAvp# = TaxeAep1#
        Else
            Kalktext$ = "Taxe-AVP"
            KalkAvp# = TaxeAvp1#
        End If
        
        aufschl# = EasyKalkulationen(Abs(PkInd) - 1).Kalkulation.Aufschlag
        KalkAvp# = KalkAvp# * (100# + aufschl#) / 100#
        If (ind% <= 3) Then
            mw% = iMwst(Val(Mw1$))
            KalkAvp# = KalkAvp# * (100# + mw%) / 100#
        End If
        KalkAvp = FNX(KalkAvp)
        If (aufschl#) Then
            If (aufschl > 0.01) Then
                Kalktext$ = Kalktext$ + " +" + Str$(aufschl#) + "%  "
            ElseIf (aufschl < -0.01) Then
                Kalktext$ = Kalktext$ + " " + Str$(aufschl#) + "%  "
            End If
        End If
    End If
End If

AvpKalkulation# = KalkAvp#

Call DefErrPop
End Function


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


