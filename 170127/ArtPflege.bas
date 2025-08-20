Attribute VB_Name = "modArtPflege"
'3.0.21     170126  AE  Artikel: CheckDS: ind% auf ind& geändert wegen Überlauf
'3.0.20     161129  AE  Kunden: HausArzt wieder aktiviert (mittels HausArztKundenNr)
'3.0.19     160611  AE  neue WinPfleg.op (BesorgerVorrat)
'3.0.18     150331  AE  Überarbeitung für Bezüge: uU zuerst die Kundenprüfungen durchführen, SQL-String für Datum
'3.0.17     150221  AE  Selbstangelegte Lager: jetzt auch Summenwerte verfügbar; damit lässt sich 'Artikel ohne selbstang.Lager' realisieren
'3.0.16     150131  AE  Selbstangelegte Lager integriert
'3.0.15     150124  AE  Aufrufpara für Ausführung Listen adaptiert
'3.0.14     150114  AE  KunBezugSQL,SqlGetSuffix,Prüfung auf kunbezug.mdb adaptiert
'3.0.13     141018  AE  Druckeradaptionen
'3.0.12     140912  AE  FlxRetourenBefuellen: Einbau LieferantenRec.Close
'3.0.11     140828  AE  Einbau 'KUN.KEINBEZUG'
'3.0.10     140603  AE  Matchcode-Erfassung bei Poolartikel; F5 zum Löschen der (Listen/Ausgabe-)Definitionen; Auswertung Klammerausdrücke
'3.0.9      140405  AE  Aufruf WinStat: WarteAufTaskEnde und AppActivate unter Kommentar gesetzt
'3.0.8      140322  AE  Newline: in FeldWert auch Auswertung für Artikel,Taxe aus Modus Verkauf
'3.0.7      140216  AE  Newline: Einbau LagerKzAktiv (wenn in Listendef. 'LagerKz' drinnen ist, dann komplette Artikel-DB durchgehen; ansonsten wir bisher nur die mit LagerKz=1
'3.0.6      140216  AE  Newline: frmnlArtPflegeParaEdit: Click auf OK jetzt wie ENTER; sF6 weiterverarbeiten Kundenliste Label-Captions die Width länger gemacht (wegen abgeschnittenen Text); Aktivierung dbBoolean (zB Hilfsmittel in Bezügen)
'3.0.5      140203  AE  Newline: Parameter '<>' (MachAuswertung); Ucase bei TYP-CHAR (MachBerechnung); Prüfung KUN2 (FeldWert); 'FELDER' (FelderMenu,AktFeldName Prüfung auf =); Länge/Positionierung Auswahl-Comboboxen (RefreshBereichsControlsAdd)
'3.0.4      131121  AE  Newline: Einbau Analysengenerator
'3.0.3      130909  AE  Einbau 'Rückkauf-Anfragen'
'3.0.2      120618  AE  Wegen Win7 SP1 BUG die Ado Library 2.7 vom alten Laptop eingespielt, jetzt ADO wieder funktionstüchtig!
'3.0.1      120606  AE  Ini-Handling für DBs überarbeitet (Databases); OpenLieferantenDB in sqlop.bas ausgelagert
'3.0.0      120530  AE  Lieferanten-Daten als Datenbank (Access bzw. SQL-Server)
'2.0.11     120516  AE  Einbau neues Feld 'ArtikelgruppeWV3' für A
'2.0.10     120511  AE  Classic-Line: Abhilfe gegen Type mismatch bei Kundenlisten (durch Casting bei Aufruf CheckDS)
'2.0.9      120226  AE  AbschlussArtikelListe: Einbau 'Überleiten in die Bestellung'
'2.0.8      120223  AE  CalcKundenUmsätze: Grund für F9 gefunden: lag an Bezugsdaten in der Zukunft, jetzt verhindert (aktmon<0)
'2.0.7      120220  AE  CalcKundenUmsätze: Pflaster gegen F9 - 2.Versuch: Abfangen ast.mw
'2.0.6      120220  AE  CalcKundenUmsätze: Pflaster gegen F9 bei länger zurückliegenden Bezugsdaten
'2.0.5      120103  AE  KundenVipAction: VIpAnzahl jetzt long, gegen F6
'2.0.4      111213  AE  Matchcode neu in DLL
'2.0.3      110203  AE  Statistikzeile in Newline sichtbar gemacht
'2.0.2      101216  AE  'NGrösse' für Artikellisten eingebaut
'2.0.1      100511  AE  Erstellung von Auslagerungslisten eingebaut
'2.0.0      100414  AE  NBNEU-Win7: neue DLL, SendKeys ersetzt durch Eigenumsetzung
'1.0.16     091012  AE  DruckeArtikelListe: Anz9er jetzt um eine Stelle mehr (wegen abgeschnittener PZN...)
'1.0.15     090601  AE  Prioliste: Adaption der Kunden-Felder; Drucken komplett adatpiert inkl. Auswahl; Spaltenbreiten; LAC eingebaut
'1.0.14     090526  AE  jetzt nur noch Lieferungen der letzten 12 Monate in den Merkzettel stellen
'1.0.13     090525  AE  Anpassung an neues Fehlerhandling
'1.0.12     090426  AE  KundenNr jetzt auch LONG möglich
'1.0.11     090331  AE  Pool-Pflege: Herkunft eingebaut, Löschen, Erstellen adaptiert
'1.0.10     090327  AE  Artikel - jetzt bei Text-Feldern: auch bei 'PARA_GLEICH' nur noch Vergleich auf die eingegebene Länge
'1.0.09     090112  AE  MaxArtikelListeSize: jetzt Wert von WinArt übernehmen; wenn erreicht, dann Frage ob Liste vollständig eingelesen werden soll
'1.0.08     090104  AE  CalcKundenUmsätze: automatisches 'Ignorieren' bei F94 (unzulässige Verwendung von Null)
'1.0.07     081119  AE  Hinweis wenn Merkzettel nicht bereit, keine Neuanlage
'1.0.06     080916  AE  Artikel: tw. Summen, Farben richtiggestellt (Spalten, ..)
'1.0.05     080520  AE  Erkennung Privatrezepte bei Bezügen umgebaut: jetzt zus. Prüfung auf '!RezeptArt = REZEPT_PRIVAT (5)
'1.0.04     080411  AE  LiefNamen auf 260 erhöht (wegen den 10 häufigsten vorne; auch in op32.dll)
'1.0.03     071205  AE  VIPstatus: nur Bezüge berücksichtigen, wo AEP und AVP > 0; Zusammenfassung am Ende; Menübeschriftung für sF5
'1.0.02     071129  AE  VIPstatus: nur Bezüge berücksichtigen, wo Preis <> 0
'1.0.01     070823  AE  Umbau auf MDBs (kunden, kunbezug); sF5 für Ermitteln VIP-Status, Aufrufpara 'KV'

Option Explicit

Public Const WINWAWI_INI = "\USER\WINWAWI.INI"
Public Const WAWI_DB = "wawidat.mdb"

Public Const PARA_Und = 100
Public Const PARA_Oder = 101
Public Const PARA_UndNicht = 102

Public Const PARA_Kleiner = 110
Public Const PARA_KleinerGleich = 111
Public Const PARA_Gleich = 112
Public Const PARA_GrösserGleich = 113
Public Const PARA_Grösser = 114

Public Const PARA_PlusTage = 120
Public Const PARA_PlusMonate = 121
Public Const PARA_PlusJahre = 122
Public Const PARA_MinusTage = 123
Public Const PARA_MinusMonate = 124
Public Const PARA_MinusJahre = 125

Public Const PARA_Plus = 130
Public Const PARA_Minus = 131
Public Const PARA_Mal = 132
Public Const PARA_Dividiert = 133
                    
Public Const SONDERPR_DB = "SONDERPR.MDB"
Public Const POOL_DB = "ARTPOOL.MDB"

Public KundenDB As Database
Public KundenRec As Recordset
Public KundenRec2 As Recordset
Public KundenDbOk%

Public KundenSQL%
'Public KundenConn As New adodb.Connection
Public KundenAdoRec As New adodb.Recordset
Public KundenAdoRec2 As New adodb.Recordset

Public KunBezugDB As Database
Public KunBezugRec As Recordset
Public KunBezugDbOk%

Public KunBezugSQL%
Public KunBezugConn As New adodb.Connection
Public KunBezugAdoRec As New adodb.Recordset

Public MerkzettelDB As Database
Public MerkzettelRec As Recordset
Public MerkzettelParaRec As Recordset

Public LagerDB As Database
Public LagerRec As Recordset
Public LagerOk%

'Public WawiDB As Database
'Public WawiRec As Recordset
'Public WawiParaRec As Recordset
Public WawiDB As clsWawiDB
Public WawiRec As New adodb.Recordset
Public WawiDbOk%

Public SonderPrDB As Database
Public SonderPrRec As Recordset
Public SonderPrOk%

Public PoolDB As Database
Public PoolRec As Recordset
Public PoolOk%

Public FabsErrf%
Public FabsRecno&

Public DruckSeite%
Public UserSection$
Public ActBenutzer%

Public ast As clsStamm
Public ass As clsStatistik
Public arttext As clsArttext
Public nnek As clsNNEK
'Public taxe As clsTaxe
Public Merkzettel As clsMerkzettel
'Public lif As clsLieferanten
'Public lifzus As clsLiefZusatz
Public para As clsOpPara
Public wpara As clsWinPara
Public artstat As clsArtStatistik

Public ww As clsWawiDat
Public WawiMdb As clsWawiMdb

Public rk As clsRueckKauf

Public kund As clsKunden
Public kundzus As clsKundZusatz
Public kundText As clsKundText
Public kundBezug As clsKunBezug
Public KundenMdb As clsKundenMdb
Public KundenAdoDB As clsKundenDB

Public sqlop As clsSqlTools

Public Artikel As clsArtikelDB
'Public ArtikelConn As New ADODB.Connection
'Public ArtikelComm As New ADODB.Command
Public ArtikelAdoRec As New adodb.Recordset
Public ArtikelAdoRec2 As New adodb.Recordset
Public ArtikelInfoRec As New adodb.Recordset
Public AbgabenRec As New adodb.Recordset
Public LieferungenRec As New adodb.Recordset
Public SonderPrAdoRec As New adodb.Recordset
'Public MerkzettelRec As New adodb.Recordset
'Public LieferantenzusatzRec As New ADODB.Recordset
'Public AusnahmenRec As New ADODB.Recordset
'Public RabattTabelleRec As New ADODB.Recordset
'Public BmEkTabelleRec As New ADODB.Recordset
Public ArtikelDbOk%
    
Public lif As clsLieferanten
Public lifzus As clsLiefZusatz
'Public lieftext As clsLieftext
Public Lieferanten As clsLieferantenDB
'Public LieferantenConn As New ADODB.Connection
'Public LieferantenComm As New ADODB.Command
Public LieferantenRec As New adodb.Recordset
Public LieferantenzusatzRec As New adodb.Recordset
Public AusnahmenRec As New adodb.Recordset
Public RabattTabelleRec As New adodb.Recordset
Public BmEkTabelleRec As New adodb.Recordset
Public LieferantenDbOk%
    
Public absagenDB As clsAbsagenDB

'Public TaxeDB As Database
'Public TaxeRec As Recordset
Public taxeAdoDB As clsTaxeAdoDB
Public TaxeRec As New adodb.Recordset
Public TaxeAdoDBok%

Public HerstellerDB As clsHerstellerDB
Public HerstellerRec As New adodb.Recordset
Public HerstellerDBok%

Public VerkaufDB As Database
Public VerkaufRec As Recordset
Public VkAdoDB As clsVerkaufDB
Public VkAdoRec As New adodb.Recordset
Public VerkaufDbOk%

Public EditModus%
Public EditErg%
Public EditTxt$
Public EditAnzGefunden%
Public EditGef%(49)

Public INI_DATEI As String

Public ProgrammTyp%
    
Public AufrufsListe$

Public AufrufMitLief%

Public AnzDruckSpalten%
Public DruckSpalte() As DruckSpalteStruct
Public DruckFontSize%
Public AktDruckModus%

Public DruckTyp%

'Public AktDruckNr%

Public DruckParamName$

Public SqlStr$
Public lRecs&

Public LiefNamen$(260)
Public AnzLiefNamen%

Public BezugTitel$, BezugKopfTxt$

Public KeinRowColChange%

Public Rowa%
Public RowaLac$, RowaLacKuehl$

Public FortschrittAbbruch%
Public FortschrittModus%

Public SignaturBeiPoslag%

Public StartKarteiReiter%
Public MaxArtikelListeSize%

Public AktListenName$
Public AktListenNr%

Public SuchBegriff$
Public SuchSpalte%

Public DatenPflegeErg%
Public SysManagOk%

Public ActProgram As Object
Public PoolAktiv%
Public PoolText$

Public DruckAuswahlErg%
Public DruckAuswahlTxt$
Public SteuerDatei$
Public DruckFormat%, DruckCheckBox%
Public EXPORT_ID%
Public ExportErst%

Public frmAction As Form

Public ArtikelInMerkzettel%

Public ArtikelJoinOk%
Public AbgabenStatistikOk%

Public ParaModus%

Public WINPFLEG_OP As String
Public WINPFLEG_APO As String

Public AuswahlPara$(41)

'Public WINPFLEG_ID%

'Public OldWinProc As Long
'Private x1 As Long, x2 As Long, Y1 As Long, Y2 As Long

Private Const DefErrModul = "ArtPflege.bas"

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
Dim i%, erg%, tmp%, ind%, t%, m%, j%, c%, sMax%, stInd%
Dim h$, SqlStr$, DirRet$, FuDate$, CdInfoVer$, s$, pzn$, txt$, sErg$, Uebergabe$, sSqlDatabase$

If (App.PrevInstance) Then End

'MsgBox (Command)

'ChDrive "P"
'ChDrive "C"

AufrufsListe$ = ""

Uebergabe$ = Trim(Command$)
If (Uebergabe$ <> "") Then
    AufrufsListe$ = Uebergabe$
End If

'AufrufMitLief% = (StammdatenPzn$ <> "")

If (Dir$("fistam.dat") = "") Then ChDir "\user"
INI_DATEI = CurDir + "\WinPfleg.ini"

Set para = New clsOpPara
Set wpara = New clsWinPara
Load frmEndeDll
Call wpara.HoleWindowsParameter

'If (SqlInit = 0) Then
'    End
'End If
Set sqlop = New clsSqlTools
If (sqlop.SqlInit = 0) Then
    End
End If

Call para.HoleFirmenStamm
If (InStr(para.Benutz, "@@@@@") > 0) Then
    Err.Raise 429
    End
End If

SysManagOk% = (InStr(para.Benutz, "t") > 0)
'If (SysManagOk% = 0) Then
'    Call MessageBox("Problem: Dieses Programm hat Ihre Apotheke nicht gekauft!", vbCritical)
'    End
'End If

Call para.AuslesenPdatei
Call para.EinlesenPersonal
Call para.HoleRezGeb

ActBenutzer% = HoleActBenutzer%

Set ast = New clsStamm
Set ass = New clsStatistik
Set arttext = New clsArttext
Set nnek = New clsNNEK
Set Artikel = New clsArtikelDB
'Set taxe = New clsTaxe
Set taxeAdoDB = New clsTaxeAdoDB
Set HerstellerDB = New clsHerstellerDB
Set Merkzettel = New clsMerkzettel
Set lif = New clsLieferanten
Set lifzus = New clsLiefZusatz
Set Lieferanten = New clsLieferantenDB
'Set wpara = New clsWinPara
Set artstat = New clsArtStatistik

Set absagenDB = New clsAbsagenDB

Set ww = New clsWawiDat
Set WawiMdb = New clsWawiMdb
Set WawiDB = New clsWawiDB

Set rk = New clsRueckKauf

Set kund = New clsKunden
Set kundzus = New clsKundZusatz
Set kundText = New clsKundText
Set kundBezug = New clsKunBezug
Set KundenMdb = New clsKundenMdb
Set KundenAdoDB = New clsKundenDB

Set VkAdoDB = New clsVerkaufDB

'UserSection$ = "Computer" + Format(Val(para.user) Mod 10)
UserSection$ = "Computer" + Format(Val(para.User))

'Call wpara.HoleWindowsParameter
Call wpara.HoleGlobalIniWerte(UserSection$, INI_DATEI, "WinPfleg")

Call CheckRowa

'ast.OpenDatei
'ass.OpenDatei
'arttext.OpenDatei
'nnek.OpenDatei
'erg% = OpenCreateMerkzettelDB%
ArtikelDbOk = 0
If (Artikel.DBvorhanden) Then
    ArtikelDbOk = Artikel.OpenDB
End If
If (ArtikelDbOk% = 0) Then
    End
End If

erg% = 0
'h$ = para.TaxeLw + ":\taxe\taxe.mdb"
'Set TaxeDB = taxe.OpenDatenbank(h$, False, True)
'Set TaxeRec = TaxeDB.OpenRecordset("Taxe", dbOpenTable)

TaxeAdoDBok = 0
If (taxeAdoDB.DBvorhanden) Then
    TaxeAdoDBok = taxeAdoDB.OpenDB
End If
If (TaxeAdoDBok = 0) Then
    End
End If

HerstellerDBok% = False
If (HerstellerDB.DBvorhanden) Then
    HerstellerDBok = HerstellerDB.OpenDB
End If


'lif.OpenDatei
'lifzus.OpenDatei
'LieferantenDbOk% = OpenLieferantenDB%
'If (LieferantenDbOk% = 0) Then
'    End
'End If
LieferantenDbOk = 0
If (Lieferanten.DBvorhanden) Then
    LieferantenDbOk = Lieferanten.OpenDB
End If
If (LieferantenDbOk% = 0) Then
    End
End If

'AbsagenDBok = 0
'If (absagenDB.DBvorhanden) Then
'    absagenDB.OpenDB
'    AbsagenDBok = True
'End If

erg% = OpenCreatePoolDB%

LagerOk% = OpenLagerDB%

'If (Dir(WAWI_DB) <> "") Then
'    Set WawiDB = WawiMdb.OpenDatenbank(WAWI_DB, False, False)
'    Set WawiRec = WawiDB.OpenRecordset("WawiDat", dbOpenTable)
'Else
'    ww.OpenDatei
'End If
WawiDbOk = 0
If (WawiDB.DBvorhanden) Then
    WawiDbOk = WawiDB.OpenDB
End If
If (WawiDbOk% = 0) Then
    End
End If


KundenDbOk% = 0
If (para.Land = "D") Then
    KundenSQL = KundenAdoDB.DBvorhanden
    If (KundenSQL) Then
        KundenDbOk = KundenAdoDB.OpenDB
    End If
    
    If (KundenDbOk = 0) Then
        KundenSQL = 0

        KundenDbOk% = True
        h$ = KundenMdb.Dateiname
        Set KundenDB = KundenMdb.OpenDatenbank(h$, False, False)
        Set KundenRec = KundenDB.OpenRecordset("Kunden", dbOpenTable)
        KundenRec.index = "KundenNr"
    End If
    
    sSqlDatabase = "KunBezug" + sqlop.SqlGetSuffix
    KunBezugSQL = sqlop.SqlCheckDatabase(sSqlDatabase)
    If (KunBezugSQL) Then
        Dim ErrNumber&
        
        h = sqlop.SqlConnectionString(KunBezugSQL)
        KunBezugConn.ConnectionString = Left(h, Len(h) - 1) + sSqlDatabase + "; Data Source=" + sqlop.SqlServer(KunBezugSQL)
    
        KunBezugConn.CursorLocation = adUseClient
        KunBezugConn.CommandTimeout = 300
        On Error Resume Next
        Err.Clear
        KunBezugConn.Open
        ErrNumber = Err.Number
        On Error GoTo DefErr
        erg = (ErrNumber = 0)
        If (erg = 0) Then
        End If
    Else
        Set KunBezugDB = OpenDatabase("KunBezug.mdb", False, False)
    End If
ElseIf (FileExist("KunBezug.mdb")) Then
    KundenDbOk% = True
    h$ = KundenMdb.Dateiname
    Set KundenDB = KundenMdb.OpenDatenbank(h$, False, False)
    Set KundenRec = KundenDB.OpenRecordset("Kunden", dbOpenTable)
    KundenRec.index = "KundenNr"
    
    Set KunBezugDB = OpenDatabase("KunBezug.mdb", False, False)
Else
    kund.OpenDatei
    kundzus.OpenDatei
    kundText.OpenDatei
    kundBezug.OpenDatei
End If

VerkaufDbOk = 0
If (VkAdoDB.DBvorhanden) Then
    If (VkAdoDB.SqlServerDB) Then
        VerkaufDbOk = VkAdoDB.OpenDB
    Else
        VerkaufDbOk% = (Dir("Verkauf.mdb") <> "")
        If (VerkaufDbOk) Then
            Set VerkaufDB = OpenDatabase("Verkauf.mdb", False, True)
            Set VerkaufRec = VerkaufDB.OpenRecordset("Verkauf", dbOpenTable)
            VerkaufRec.index = "Unique"
        End If
    End If
End If
If (VerkaufDbOk% = 0) Then
    End
End If

ProgrammTyp% = 0
If (Command <> "") Then
    ProgrammTyp% = Val(Command)
End If

If (para.Newline) Then
    Call FelderMenü("Artikel")
    frmnlArtPflege.Show
Else
    frmArtPflege.Show
End If

Call EinlesenLieferanten
Call frmAction.InitForm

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
Dim erg%
Dim l&, lErg&
Dim h$

Unload frmEndeDll

wpara.ExitEndSub

'TaxeDB.Close
taxeAdoDB.CloseDB

If (HerstellerDBok%) Then
    HerstellerDB.CloseDB
End If

PoolDB.Close

If (ArtikelDbOk%) Then
    Artikel.CloseDB
Else
    ast.CloseDatei
    ass.CloseDatei
    arttext.CloseDatei
    nnek.CloseDatei

    On Error Resume Next
    MerkzettelDB.Close
    On Error GoTo DefErr
End If

If (LieferantenDbOk%) Then
'    LieferantenConn.Close
    Lieferanten.CloseDB
Else
    lif.CloseDatei
    lifzus.CloseDatei
End If

'If (AbsagenDBok) Then
'    absagenDB.CloseDB
'End If

If (LagerOk) Then
    LagerDB.Close
End If

'If (Dir(WAWI_DB) <> "") Then
'    WawiDB.Close
'Else
'    ww.CloseDatei
'End If
If (WawiDbOk%) Then
    WawiDB.CloseDB
End If

If (KundenDbOk%) Then
    If (KundenSQL) Then
        KundenAdoDB.CloseDB
    Else
        KundenDB.Close
    End If

    If (KunBezugSQL) Then
        KunBezugConn.Close
    Else
        KunBezugDB.Close
    End If
Else
    kund.CloseDatei
    kundzus.CloseDatei
    kundText.CloseDatei
    kundBezug.CloseDatei
End If

If (VerkaufDbOk) Then
    If (VkAdoDB.SqlServerDB) Then
        VkAdoDB.CloseDB
    Else
        VerkaufDB.Close
    End If
End If

ast.FreeClass
ass.FreeClass
arttext.FreeClass
nnek.FreeClass
lif.FreeClass
lifzus.FreeClass

kund.FreeClass
kundzus.FreeClass
kundText.FreeClass
kundBezug.FreeClass

Set ast = Nothing
Set ass = Nothing
Set arttext = Nothing
Set nnek = Nothing
Set Merkzettel = Nothing
'Set taxe = Nothing
Set lif = Nothing
Set lifzus = Nothing
Set para = Nothing
Set wpara = Nothing
Set artstat = Nothing

Set ww = Nothing
Set WawiMdb = Nothing

Set rk = Nothing

Set kund = Nothing
Set kundzus = Nothing
Set kundText = Nothing
Set kundBezug = Nothing
Set KundenMdb = Nothing
Set KundenAdoDB = Nothing

Call frmAction.frmActionUnload
'End

Call DefErrPop
End Sub

Sub InitDruckZeile(Optional ZentrierX% = False, Optional LinkerRand% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitDruckZeile")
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
Dim i%, j%, zentr%
Dim GesBreite&
Dim h$
        
If (DruckAuswahlErg% = 0) Then
    If (LinkerRand%) Then
        DruckSpalte(0).StartX = MachLinkenRand%(20)
    Else
        DruckSpalte(0).StartX = 0
    End If
    
    For j% = 11 To 5 Step -1
        Printer.ScaleMode = vbTwips
        Printer.Font.Name = "Arial"
        Printer.Font.Size = 18  'nötig wegen Canon-BJ; sonst ab 2.Ausdruck falsch
        Printer.Font.Size = j%
            
        For i% = 0 To (AnzDruckSpalten% - 1)
            If (i% > 0) Then
                DruckSpalte(i%).StartX = DruckSpalte(i% - 1).StartX + DruckSpalte(i% - 1).BreiteX + Printer.TextWidth("  ")
            End If
            DruckSpalte(i%).BreiteX = Printer.TextWidth(RTrim(DruckSpalte(i%).TypStr))
        Next i%
        
        GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
        If (GesBreite& < Printer.ScaleWidth) Then Exit For
    Next j%
    
    DruckFontSize% = j%

'    If (ZentrierX%) Then
'        zentr% = (Printer.ScaleWidth - GesBreite&) / 2
'        For i% = 0 To (AnzDruckSpalten% - 1)
'            DruckSpalte(i%).StartX = DruckSpalte(i%).StartX + zentr%
'        Next i%
'    End If
ElseIf (DruckAuswahlErg% = 1) Then
    For i% = 0 To (AnzDruckSpalten% - 1)
        Print #EXPORT_ID%, Trim(DruckSpalte(i%).Titel)
    Next i%
Else
    For i% = 0 To (AnzDruckSpalten% - 1)
        Print #EXPORT_ID%, CsvText$(DruckSpalte(i%).Titel);
        If (DruckAuswahlErg% = 2) Or (i% < (AnzDruckSpalten% - 1)) Then
            Print #EXPORT_ID%, ";";
        End If
    Next i%
    Print #EXPORT_ID%,
End If

Call DefErrPop
End Sub

Function CsvText$(txt$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CsvText$")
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
Dim ind%
Dim ret$

ret$ = Trim(txt$)
Do
    ind% = InStr(ret$, ";")
    If (ind% > 0) Then
        Mid$(ret$, ind%, 1) = ","
    Else
        Exit Do
    End If
Loop

CsvText$ = ret$

Call DefErrPop
End Function

Sub aInitDruckZeile(Optional ZentrierX% = False)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("aInitDruckZeile")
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
Dim i%, j%, zentr%
Dim GesBreite&
Dim h$
        
DruckSpalte(0).StartX = 0
DruckSpalte(0).StartX = MachLinkenRand%(20)

For j% = 12 To 5 Step -1
    Printer.ScaleMode = vbTwips
    Printer.Font.Name = "Arial"
    Printer.Font.Size = 18  'nötig wegen Canon-BJ; sonst ab 2.Ausdruck falsch
    Printer.Font.Size = j%
        
    For i% = 0 To (AnzDruckSpalten% - 1)
        If (i% > 0) Then
            DruckSpalte(i%).StartX = DruckSpalte(i% - 1).StartX + DruckSpalte(i% - 1).BreiteX + Printer.TextWidth("  ")
        End If
        DruckSpalte(i%).BreiteX = Printer.TextWidth(RTrim(DruckSpalte(i%).TypStr))
    Next i%
    
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    If (GesBreite& < Printer.ScaleWidth) Then Exit For
Next j%

DruckFontSize% = j%

'If (ZentrierX%) Then
'    zentr% = (Printer.ScaleWidth - GesBreite&) / 2
'    For i% = 0 To (AnzDruckSpalten% - 1)
'        DruckSpalte(i%).StartX = DruckSpalte(i%).StartX + zentr%
'    Next i%
'End If

Call DefErrPop
End Sub

Function MachLinkenRand%(SollRandInMM%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachLinkenRand%")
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
Dim LRandInPixel&, ORandInPixel&
Dim PrTwipsPerPixelX!, PrTwipsPerpixelY!, LRandInMM!, ORandInMM!

'Randbreiten in Pixel
LRandInPixel& = GetDeviceCaps(Printer.hdc, PHYSICALOFFSETX)
ORandInPixel& = GetDeviceCaps(Printer.hdc, PHYSICALOFFSETY)

'Auflösung Drucker
PrTwipsPerPixelX = Printer.TwipsPerPixelX
PrTwipsPerpixelY = Printer.TwipsPerPixelY

'Randbreiten in Millimeter
LRandInMM! = Printer.ScaleX(LRandInPixel& * PrTwipsPerPixelX!, vbTwips, vbMillimeters)
ORandInMM! = Printer.ScaleY(ORandInPixel& * PrTwipsPerpixelY!, vbTwips, vbMillimeters)

ret% = 0
If (SollRandInMM% > LRandInMM!) Then
    ret% = Printer.ScaleX(SollRandInMM% - LRandInMM!, vbMillimeters, vbTwips)
End If

MachLinkenRand% = ret%
    
Call DefErrPop
End Function

Sub DruckKopf(Optional header$ = "Infotexte")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckKopf")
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
Dim l&, he&, i%, pos%, x%, Y%, GesBreite&
Dim h$, heute$, SeitenNr$

heute$ = Format(Day(Date), "00") + "-"
heute$ = heute$ + Format(Month(Date), "00") + "-"
heute$ = heute$ + Format(Year(Date), "0000")

With Printer
    .Font.Size = 14
    l& = .TextWidth(header$)
    .CurrentX = (.ScaleWidth - l&) / 2
    .CurrentY = 60
    Printer.Print header$;
    
    .Font.Size = 12
'    .Font.Size = DruckFontSize% + 2
    
    l& = .TextWidth(heute$)
    .CurrentX = .ScaleWidth - l& - 150
    Printer.Print heute$
    
    DruckSeite% = DruckSeite% + 1
    
    Printer.Print
    Printer.Print
    .Font.Size = DruckFontSize%
    
    For i% = 0 To (AnzDruckSpalten% - 1)
        h$ = RTrim(DruckSpalte(i%).Titel)
        If (DruckSpalte(i%).Ausrichtung = "L") Then
            x% = DruckSpalte(i%).StartX
        ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
            x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
        Else
            x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
        End If
        .CurrentX = x%
        Printer.Print h$;
    Next i%
    
    Printer.Print " "
    
    Y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)

    Y% = Printer.CurrentY
    Printer.CurrentY = Y% + 60
End With


Call DefErrPop
End Sub

Sub DruckFuss(Optional NewPage% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckFuss")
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
Dim l&, h&, Y%
Dim s$

With Printer
    .Font.Bold = False
    .Font.Size = 12
    l& = .TextWidth(para.Fistam(0))
    h& = .TextHeight("A")
    
    .CurrentX = 0
    .CurrentY = .ScaleHeight - 2 * h& - 90
    Y% = .CurrentY
    
'    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
'    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)

    Printer.Line (0, Y%)-(.ScaleWidth, Y% + 15)
    
    .CurrentX = 0
    .CurrentY = .CurrentY + 45
    Printer.Print para.Fistam(0)
    .CurrentX = 0
    Printer.Print para.Fistam(1);
    
    s$ = "Seite " + Str$(DruckSeite%)
    l& = .TextWidth(s$)
    .CurrentX = .ScaleWidth - l& - 150
    Printer.Print s$;
    
    If (NewPage% = True) Then .NewPage
End With
Call DefErrPop
End Sub

Sub DruckZeile(ZeilenText$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckZeile")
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
Dim i%, ind%, x%
Dim h$, tx$

h$ = ZeilenText$

For i% = 0 To (AnzDruckSpalten% - 1)
    ind% = InStr(h$, vbTab)
    If (ind% <= 0) Then
        Exit For
    End If
    tx$ = Left$(h$, ind% - 1)
    h$ = Mid$(h$, ind% + 1)
    
    If (DruckAuswahlErg% = 0) Then
        If (tx$ = Chr$(214)) Then
            Printer.Font.Name = "Symbol"
        End If
        
        Do
            If (Printer.TextWidth(tx$) < DruckSpalte(i%).BreiteX) Then
                Exit Do
            End If
            If (tx$ = "") Then
                Exit Do
            End If
            tx$ = Left$(tx$, Len(tx$) - 1)
        Loop
    
        If (DruckSpalte(i%).Ausrichtung = "L") Then
            x% = DruckSpalte(i%).StartX
        ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
            x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)) / 2
        Else
            x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)
        End If
        Printer.CurrentX = x%
        Printer.Print tx$;
        
        If (tx$ = Chr$(214)) Then
            Printer.Font.Name = "Arial"
        End If
    ElseIf (DruckAuswahlErg% = 1) Then
        If (tx$ = Chr$(214)) Then
            tx$ = "1"
        End If
        Print #EXPORT_ID%, tx$
    Else
        If (tx$ = Chr$(214)) Then
            tx$ = "1"
        End If
        Print #EXPORT_ID%, CsvText$(tx$);
        If (DruckAuswahlErg% = 2) Or (i% < (AnzDruckSpalten% - 1)) Then
            Print #EXPORT_ID%, ";";
        End If
    End If
Next i%

If (DruckAuswahlErg% = 0) Then
    Printer.Print " "
ElseIf (DruckAuswahlErg% >= 2) Then
    Print #EXPORT_ID%,
End If
                
Call DefErrPop
End Sub

Sub aDruckZeile(ZeilenText$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("aDruckZeile")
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
Dim i%, ind%, x%
Dim h$, tx$

h$ = ZeilenText$

For i% = 0 To (AnzDruckSpalten% - 1)
    ind% = InStr(h$, vbTab)
    If (ind% <= 0) Then
        Exit For
    End If
    tx$ = Trim(Left$(h$, ind% - 1))
    h$ = Mid$(h$, ind% + 1)
    
    If (tx$ = Chr$(214)) Then
        Printer.Font.Name = "Symbol"
    End If
    
    Do
        If (Printer.TextWidth(tx$) <= DruckSpalte(i%).BreiteX) Then
            Exit Do
        End If
        If (tx$ = "") Then
            Exit Do
        End If
        tx$ = Left$(tx$, Len(tx$) - 1)
    Loop
    
    If (DruckSpalte(i%).Ausrichtung = "L") Then
        x% = DruckSpalte(i%).StartX
    ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
        x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)) / 2
    Else
        x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)
    End If
    Printer.CurrentX = x%
    Printer.Print tx$;
    
    If (tx$ = Chr$(214)) Then
        Printer.Font.Name = "Arial"
    End If
Next i%
Printer.Print " "
                
Call DefErrPop
End Sub

Sub CheckPzn(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckPzn")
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
Dim lPzn&

lPzn& = IstNummer&(pzn$)
If (lPzn& > 0) Then
    pzn$ = Right$(String(8, "0") + Format(lPzn&, "0"), 8)
    If (MakePzn(pzn$) <> pzn$) Then
        pzn$ = ""
    End If
Else
    pzn$ = ""
End If

Call DefErrPop
End Sub

Function IstNummer&(s$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IstNummer&")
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
Dim i%
Dim ret&

ret& = 0

If (s$ <> "") Then
    ret& = xVal(s$)
    For i% = 1 To Len(s$)
        If (InStr("0123456789", Mid$(s$, i%, 1)) <= 0) Then
            ret& = 0
            Exit For
        End If
    Next i%
End If

IstNummer& = ret&

Call DefErrPop
End Function

Sub StartAnimation(hForm As Object, Optional Text$ = "Aufgabe wird bearbeitet ...")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StartAnimation")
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

With hForm
    .MousePointer = vbHourglass
    .aniAnimation.Open "findfile.avi"
    .lblAnimation.Caption = Text$
    .picAnimationBack.Left = (.ScaleWidth - .picAnimationBack.Width) / 2
    .picAnimationBack.Top = (.ScaleHeight - .picAnimationBack.Height) / 2
'    .picAnimationBack.Left = .Left + (.ScaleWidth - .picAnimationBack.Width) / 2
'    .picAnimationBack.Top = .Top + (.ScaleHeight - .picAnimationBack.Height) / 2
    .picAnimationBack.Visible = True
    .aniAnimation.Play
    .Refresh
End With

Call DefErrPop
End Sub

Sub StopAnimation(hForm As Object)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StopAnimation")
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

With hForm
    .aniAnimation.Stop
    .picAnimationBack.Visible = False
    .MousePointer = vbDefault
End With

Call DefErrPop
End Sub
Function FileOpen%(fName$, fAttr$)
Dim Handle%

On Error Resume Next
FileOpen% = False
Handle% = FreeFile
If (fAttr$ = "R") Then
    Open fName$ For Binary Access Read Shared As #Handle%
    If (Err = 0) Then
        If (LOF(Handle%) = 0) Then
            Close #Handle%
            Kill (fName$)
            Err.Raise 53
        End If
    End If
ElseIf (fAttr$ = "W") Then
    Open fName$ For Binary Access Write As #Handle%
ElseIf (fAttr$ = "RW") Then
    Open fName$ For Binary Access Read Write Shared As #Handle%
ElseIf (fAttr$ = "I") Then
    Open fName$ For Input Access Read Shared As #Handle%
ElseIf (fAttr$ = "O") Then
    Open fName$ For Output Access Write Shared As #Handle%
ElseIf (fAttr$ = "A") Then
    Open fName$ For Append Access Write Shared As #Handle%
End If

If (Err = 0) Then
    FileOpen% = Handle%
Else
    Call MessageBox("Fehler" + Str$(Err) + " beim Öffnen von " + fName$ + vbCr + Err.Description, vbCritical, "FileOpen")
'    Call ProgrammEnde
End If

End Function

Function MachNormGroesse$(zuza&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachNormGroesse$")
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
Dim i%, z%, z1%, z2%, zz%
Dim zu!
Dim ret$, ch$

ret$ = ""

zu! = zuza&
If (zu! < 0) Then zu! = zu! + 65536!

'* 1 x shift right
z% = (zu! / 2)
For z1% = 1 To 5
  z2% = (z% Mod 8)
  '* 3 x shift right
  z% = z% \ 8
  ret$ = Format(z2%, "0") + ret$
Next z1%

ch$ = Left$(ret$, 1)
ret$ = ""
If (ch$ = "3") Then
    ret$ = "N1"
ElseIf (ch$ = "5") Then
    ret$ = "N2"
ElseIf (ch$ = "6") Then
    ret$ = "N3"
End If

        
MachNormGroesse$ = ret$

Call DefErrPop
End Function

Sub DruckBezugKopf(Optional MitHeader% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckBezugKopf")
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
Dim l&, he&, i%, pos%, x%, Y%, GesBreite&, ind%
Dim h$, h2$, heute$, SeitenNr$

heute$ = Format(Day(Date), "00") + "-"
heute$ = heute$ + Format(Month(Date), "00") + "-"
heute$ = heute$ + Format(Year(Date), "0000")

If (DruckAuswahlErg% = 0) Then
    With Printer
        .Font.Size = 14
        
        l& = .TextWidth(BezugTitel$)
        .CurrentX = (.ScaleWidth - l&) / 2
        .CurrentY = 60
        Printer.Print BezugTitel$;
        
        .Font.Size = DruckFontSize% + 2
        
        l& = .TextWidth(heute$)
        .CurrentX = .ScaleWidth - l& - 150
        Printer.Print heute$
        
        .CurrentY = .CurrentY + 150
        
        h$ = BezugKopfTxt$
        If (Right$(h$, 2) <> vbCrLf) Then
            h$ = h$ + vbCrLf
        End If
        Do
            ind% = InStr(h$, vbCrLf)
            If (ind% > 0) Then
                h2$ = Left$(h$, ind% - 1)
                l& = .TextWidth(h2$)
                .CurrentX = (.ScaleWidth - l&) / 2
                Printer.Print h2$
                
                h$ = Mid$(h$, ind% + 2)
            Else
                Exit Do
            End If
        Loop
        
    '    l& = .TextWidth(BezugKopfTxt$)
    '    .CurrentX = (.ScaleWidth - l&) / 2
    '    Printer.Print BezugKopfTxt
        
        .CurrentY = .CurrentY + 400
        
        DruckSeite% = DruckSeite% + 1
        
        If (MitHeader%) Then
            Printer.Print
            .Font.Size = DruckFontSize%
            Printer.Print
            Printer.Print
            
            For i% = 0 To (AnzDruckSpalten% - 1)
                h$ = RTrim(DruckSpalte(i%).Titel)
                If (DruckSpalte(i%).Ausrichtung = "L") Then
                    x% = DruckSpalte(i%).StartX
                ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
                    x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
                Else
                    x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
                End If
                .CurrentX = x%
                Printer.Print h$;
            Next i%
            
            Printer.Print " "
            
            Y% = Printer.CurrentY
            GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
            Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)
        
            Y% = Printer.CurrentY
            Printer.CurrentY = Y% + 60
        End If
        .Font.Size = DruckFontSize%
    End With
End If

Call DefErrPop
End Sub

Sub DruckeVerfallHeader(sHeader$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeVerfallHeader")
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
Dim i%, x%, Y%
Dim GesBreite&, l&
Dim h$

With Printer
    .Font.Bold = True
    .Font.Size = DruckFontSize% + 2
    Printer.Print
    Printer.Print
    
    l& = .TextWidth(sHeader$)
    .CurrentX = (.ScaleWidth - l&) / 2
    Printer.Print sHeader$
    .Font.Bold = False
    .Font.Size = DruckFontSize%
    Printer.Print
    
    For i% = 0 To (AnzDruckSpalten% - 1)
        h$ = RTrim(DruckSpalte(i%).Titel)
        If (DruckSpalte(i%).Ausrichtung = "L") Then
            x% = DruckSpalte(i%).StartX
        ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
            x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
        Else
            x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
        End If
        .CurrentX = x%
        Printer.Print h$;
    Next i%
    
    Printer.Print " "
    
    Y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)
    
    Y% = Printer.CurrentY
    Printer.CurrentY = Y% + 60
End With

Call DefErrPop
End Sub

Function PosArtikel%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PosArtikel%")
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

ret% = False
'If (InStr("AF", ass.pp) > 0) Then ret% = True
If (InStr("AFP123", ass.pp) > 0) Then ret% = True
If (InStr(para.PosAktivWG, Left$(ast.wg, 1)) > 0) Then ret% = True

PosArtikel% = ret%

Call DefErrPop
End Function

Sub ZeigeStatistik(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeStatistik")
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
Dim OrgDiagrammTyp%
Dim l&, TaskId&
Dim h$

'TaskId& = Shell("\user\dosrun.bat " + para.user + " WinStat.exe " + StammdatenPzn$, vbNormalFocus)
TaskId& = Shell("WinStat.exe " + pzn$, vbNormalFocus)
'Call WarteAufTaskEnde(TaskId&, frmAction)
'AppActivate frmAction.Caption

'frmStatBild.Show 1

Call DefErrPop
End Sub

Sub CheckRowa()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckRowa")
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
Dim l&
Dim h$

h$ = Space$(100)
l& = GetPrivateProfileString("Allgemein", "ROWA", h$, h$, 101, CurDir$ + "\dp.ini")
h$ = Trim$(Left$(h$, l&))
Rowa% = (h$ <> "")

If (Rowa%) Then
    h$ = Space$(100)
    l& = GetPrivateProfileString("Lagercodes", "LagerRowa", h$, h$, 101, CurDir$ + "\komisys.ini")
    h$ = Trim$(Left$(h$, l&))
    RowaLac$ = Left$(h$, 1)
    
    h$ = Space$(100)
    l& = GetPrivateProfileString("Lagercodes", "LagerRowaKuehl", h$, h$, 101, CurDir$ + "\komisys.ini")
    h$ = Trim$(Left$(h$, l&))
    RowaLacKuehl$ = Left$(h$, 1)
End If

Call DefErrPop
End Sub

Function HoleActBenutzer%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleActBenutzer%")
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
Dim mPos1 As clsMpos

Set mPos1 = New clsMpos
mPos1.OpenDatei
mPos1.GetRecord (Val(para.User) + 1)
HoleActBenutzer% = mPos1.pwCode
mPos1.CloseDatei

Call DefErrPop
End Function

Function MakeDateStr$(iDat%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MakeDateStr$")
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
Dim ret$, h$

h$ = sDate(iDat%)

ret$ = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "."
If (Val(Mid$(h$, 5, 2)) > 50) Then
    ret$ = ret$ + "19"
Else
    ret$ = ret$ + "20"
End If
ret$ = ret$ + Mid$(h$, 5, 2)

MakeDateStr$ = ret$

Call DefErrPop
End Function
        

Sub ExecDosJob(ProgName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ExecDosJob")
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
Dim process As New clsProcess
                
process.ProgramName = ProgName$
process.Arguments = ""
process.Exec
Do While Not process.IsTerminated
    DoEvents
Loop
Set process = Nothing

Call DefErrPop
End Sub

Function CheckNullInt%(s As Variant)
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

If (IsNull(s)) Then
    ret% = 0
Else
    ret% = s
End If

CheckNullInt% = ret%

Call DefErrPop
End Function

Public Function IsWin95%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IsWin95%")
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
Dim osinfo As OSVERSIONINFO
Dim retvalue As Integer
Dim ret%

osinfo.dwOSVersionInfoSize = 148
osinfo.szCSDVersion = Space$(128)
retvalue = GetVersionExA(osinfo)

ret% = False
If (osinfo.dwPlatformId = 1) And (osinfo.dwMinorVersion = 0) Then ret% = True
IsWin95% = ret%

Call DefErrPop
End Function
 
'Public Sub SetMinMax(ByVal f As Form, xMin As Long, ByVal yMin As Long, ByVal xMax As Long, ByVal yMax As Long)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SetMinMax")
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
'x1 = xMin / Screen.TwipsPerPixelX
'x2 = xMax / Screen.TwipsPerPixelX
'Y1 = yMin / Screen.TwipsPerPixelY
'Y2 = yMax / Screen.TwipsPerPixelY
'
'If (x1 < 640) Then
'    x1 = 640
'End If
'If (Y1 < 600) Then
'    Y1 = 600
'End If
'
'OldWinProc = GetWindowLong(f.hwnd, GWL_WNDPROC)
'SetWindowLong f.hwnd, GWL_WNDPROC, AddressOf SubWndProc
'
'Call DefErrPop
'End Sub
'
'Private Function SubWndProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SubWndProc")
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
'Dim mm As MINMAXINFO
'
'If (uMsg = WM_GETMINMAXINFO) Then
'    CopyMemory mm, ByVal lParam, LenB(mm)
'    mm.ptMaxPosition.x = -2
'    mm.ptMaxPosition.Y = -2
'    mm.ptMinTrackSize.x = x1
'    mm.ptMinTrackSize.Y = Y1
'    mm.ptMaxTrackSize.x = x2
'    mm.ptMaxTrackSize.Y = Y2
'    CopyMemory ByVal lParam, mm, LenB(mm)
'    SubWndProc = 1
'ElseIf (uMsg = WM_DESTROY) Then
'    Beep
'    SetWindowLong frmArtStamm.hwnd, GWL_WNDPROC, OldWinProc
'Else
'    SubWndProc = CallWindowProc(OldWinProc, hwnd, uMsg, wParam, lParam)
'End If
'
'Call DefErrPop
'End Function


Function HoleParaIndex%(ind%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleParaIndex%")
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

h$ = AuswahlPara$(ind%)
If (Left$(h$, 6) = "<WERT>") Then
    ret% = 0
Else
    ret% = Val(h$)
End If

HoleParaIndex% = ret%

Call DefErrPop
End Function

Function HoleParaWert$(ind%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleParaWert$")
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
Dim h$, ret$

h$ = AuswahlPara$(ind%)
If (Left$(h$, 6) = "<WERT>") Then
    ret$ = Mid$(h$, 7)
Else
    ret$ = ActProgram.DecodParaIndex(Val(h$))
End If

HoleParaWert$ = UCase(ret$)

Call DefErrPop
End Function

Function CheckListArt%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckListArt%")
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
Dim i%, j%, k%, FeldInd%, FeldTyp%, OpInd%, VglInd%, BoolInd%, ZeilenOk%, ret%, ret2%, AbInd%
Dim lWert&(2)
Dim dWert#(2)
Dim sWert$(2)
Dim DatumWert(1) As Date

If (para.Newline) Then
    ret% = 99
    
'    Call HoleAbhängigeDS
    For i = 0 To 11
        AktKey(i) = ""
        DSok(i) = 0
    Next i
    If (ProgrammTyp = 0) Then
        AktKey(IND_Art) = ast.pzn
        DSok(IND_Art) = True
    ElseIf (ProgrammTyp = 1) Then
        If (KundenSQL) Then
            AktKey(IND_Kun) = KundenAdoRec!KundenNr
        Else
            AktKey(IND_Kun) = KundenRec!KundenNr
        End If
        DSok(IND_Kun) = True
    ElseIf (ProgrammTyp = 3) Then
        AktKey(IND_Vk) = VkAdoRec!Id
        DSok(IND_Vk) = True
    End If

    
    AbInd = 0
'    For i = 0 To (AnzAnalysePara(0) - 1)
'        If (AnalyseParaId(0, i) = UND) Or (AnalyseParaId(0, i) = ODER) Then
'            ret2 = MachAuswertung(AbInd, i - 1)
'            If (AnalyseParaId(0, i) = UND) Then
'                If (ret2 = 0) Then
'                    ret = ret2
'                    Exit For
'                End If
'            Else
'                If (ret2) Then
'                    ret = ret2
'                    Exit For
'                End If
'            End If
'            AbInd = i + 1
'        End If
'    Next i
'    If (ret = 99) Then
'        ret = MachAuswertung(AbInd, AnzAnalysePara(0) - 1)
'    End If
    ret = CheckListArt2(0, (AnzAnalysePara(0) - 1), True)
    
    CheckListArt% = ret%
    Call DefErrPop: Exit Function
End If

ret% = 0

ArtikelJoinOk = 0
AbgabenStatistikOk = 0
ass.llief(4) = 0
ass.lldat(4) = 0
ass.llrm(4) = 0
ass.llnm(4) = 0
ass.vkdat(9) = 0
ass.vkmng(9) = 0

'If (Val(ass.pzn) = 804) Then
'    Beep
'End If

For i% = 0 To 6
    j% = i% * 6
    BoolInd% = HoleParaIndex%(j%)
    FeldInd% = HoleParaIndex%(j% + 1)
    VglInd% = HoleParaIndex%(j% + 2)
    If (BoolInd% > 0) And (FeldInd% > 0) And (VglInd% > 0) Then
        sWert$(0) = HoleParaWert$(j% + 1)
        FeldTyp% = ActProgram.FeldTyp(FeldInd%)

        FeldInd% = HoleParaIndex%(j% + 3)
        sWert$(1) = HoleParaWert$(j% + 3)
        If (FeldInd% = 0) Then
            If (FeldTyp% = 3) And (Len(sWert$(1)) = 6) Then 'Datum
                sWert$(1) = DecodOpDatum(sWert$(1)) ' Format(ActProgram.DatumZahl(sWert$(1)), "0")
            ElseIf (HoleParaIndex%(j% + 1) = 10) Then
                If (Val(sWert$(1)) < 10) Then
                    sWert$(1) = Format(Val(sWert$(1)) * 10, "0")
                End If
            End If
        End If

        OpInd% = HoleParaIndex%(j% + 4)
        If (OpInd% > 0) Then
            sWert$(2) = HoleParaWert$(j% + 5)
        End If
        
        ZeilenOk% = True
        
        If (FeldTyp% = 0) Then
            '0  Text
            k% = Len(sWert$(1))
'            If (VglInd% <> PARA_Gleich) Then
                sWert$(0) = Left$(sWert$(0), k%)
'            End If
            If (VglInd% = PARA_Kleiner) Then
                ZeilenOk% = (sWert$(0) < sWert$(1))
            ElseIf (VglInd% = PARA_KleinerGleich) Then
                ZeilenOk% = (sWert$(0) <= sWert$(1))
            ElseIf (VglInd% = PARA_Gleich) Then
                ZeilenOk% = (sWert$(0) = sWert$(1))
            ElseIf (VglInd% = PARA_GrösserGleich) Then
                ZeilenOk% = (sWert$(0) >= sWert$(1))
            Else                        '>
                ZeilenOk% = (sWert$(0) > sWert$(1))
            End If
        ElseIf (FeldTyp% = 3) Then
            '3  Datum
'            For k% = 0 To 2
'                lWert&(k%) = xVal(sWert$(k%))
'            Next k%
'
'            If (OpInd% > 0) Then
'                If (OpInd% = PARA_PlusTage) Then
'                    lWert&(1) = OpDateAdd%("D", lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_PlusMonate) Then
'                    lWert&(1) = OpDateAdd%("M", lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_PlusJahre) Then
'                    lWert&(1) = OpDateAdd%("Y", lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_MinusTage) Then
'                    lWert&(1) = OpDateAdd%("D", -lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_MinusMonate) Then
'                    lWert&(1) = OpDateAdd%("M", -lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_MinusJahre) Then
'                    lWert&(1) = OpDateAdd%("Y", -lWert&(2), lWert&(1))
'                End If
'            End If
'
'            If (VglInd% = PARA_Kleiner) Then
'                ZeilenOk% = (lWert&(0) < lWert&(1))
'            ElseIf (VglInd% = PARA_KleinerGleich) Then
'                ZeilenOk% = (lWert&(0) <= lWert&(1))
'            ElseIf (VglInd% = PARA_Gleich) Then
'                ZeilenOk% = (lWert&(0) = lWert&(1))
'            ElseIf (VglInd% = PARA_GrösserGleich) Then
'                ZeilenOk% = (lWert&(0) >= lWert&(1))
'            Else    'PARA_Grösser
'                ZeilenOk% = (lWert&(0) > lWert&(1))
'            End If
        
            If (sWert$(0) = "") Or (sWert$(1) = "") Then
                ZeilenOk% = 0
            Else
                For k% = 0 To 1
                    DatumWert(k%) = sWert$(k%)
                Next k%
    
                If (OpInd% > 0) Then
                    If (OpInd% = PARA_PlusTage) Then
                        DatumWert(1) = DateAdd("d", xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_PlusMonate) Then
                        DatumWert(1) = DateAdd("m", xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_PlusJahre) Then
                        DatumWert(1) = DateAdd("yyyy", xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_MinusTage) Then
                        DatumWert(1) = DateAdd("d", -xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_MinusMonate) Then
                        DatumWert(1) = DateAdd("m", -xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_MinusJahre) Then
                        DatumWert(1) = DateAdd("yyyy", -xVal(sWert$(2)), DatumWert(1))
                    End If
                End If
            
                If (VglInd% = PARA_Kleiner) Then
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) > 0)
                ElseIf (VglInd% = PARA_KleinerGleich) Then
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) >= 0)
                ElseIf (VglInd% = PARA_Gleich) Then
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) = 0)
                ElseIf (VglInd% = PARA_GrösserGleich) Then
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) <= 0)
                Else    'PARA_Grösser
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) < 0)
                End If
            End If
        Else
            '1  Preise
            '2  Zahlen
            '4  Hersteller,Lagercode
            '5  Mengen
            For k% = 0 To 2
                dWert#(k%) = xVal(sWert$(k%))
            Next k%
            
            If (OpInd% > 0) Then
                If (OpInd% = PARA_Plus) Then
                    dWert#(1) = dWert#(1) + dWert#(2)
                ElseIf (OpInd% = PARA_Minus) Then
                    dWert#(1) = dWert#(1) - dWert#(2)
                ElseIf (OpInd% = PARA_Mal) Then
                    dWert#(1) = dWert#(1) * dWert#(2)
                Else
                    dWert#(1) = dWert#(1) / dWert#(2)
                End If
            End If
        
            If (VglInd% = PARA_Kleiner) Then
                ZeilenOk% = (dWert#(0) < dWert#(1))
            ElseIf (VglInd% = PARA_KleinerGleich) Then
                ZeilenOk% = (dWert#(0) <= dWert#(1))
            ElseIf (VglInd% = PARA_Gleich) Then
                ZeilenOk% = (dWert#(0) = dWert#(1))
            ElseIf (VglInd% = PARA_GrösserGleich) Then
                ZeilenOk% = (dWert#(0) >= dWert#(1))
            Else    'PARA_Grösser                        '>
                ZeilenOk% = (dWert#(0) > dWert#(1))
            End If
        End If

        If (BoolInd% = PARA_Und) Then
            If (ret%) Then
                ret% = ZeilenOk%
            End If
        ElseIf (BoolInd% = PARA_Oder) Then
            If (ret% = 0) Then
                ret% = ZeilenOk%
            End If
        Else    'PARA_UndNicht
            If (ret%) Then
                ret% = Not (ZeilenOk%)
            End If
        End If
    End If
Next i%

CheckListArt% = ret%

Call DefErrPop
End Function

Function CheckListArt2%(iAb2%, iBis2%, Optional iErst% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckListArt2%")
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
Dim i%, j%, k%, FeldInd%, FeldTyp%, OpInd%, VglInd%, BoolInd%, ZeilenOk%, ret%, ret2%, AbInd%, iAb%, iBis%
Dim lWert&(2)
Dim dWert#(2)
Dim sWert$(2)
Dim DatumWert(1) As Date

ret% = 99

iAb = iAb2
iBis = iBis2

If (AnalyseParaId(ParaModus, iAb) = KLAMMERAUF) Then
    k = 1
    For i = (iAb + 1) To iBis
        If (AnalyseParaId(ParaModus, i) = KLAMMERAUF) Then
            k = k + 1
        ElseIf (AnalyseParaId(ParaModus, i) = KLAMMERZU) Then
            k = k - 1
            If (k = 0) Then
                If (i = iBis) Then
                    iAb = iAb + 1
                    iBis = iBis - 1
                End If
                Exit For
            End If
        End If
    Next i
End If

k = 0
'AbInd = iAb
For i = iAb To iBis
    If (AnalyseParaId(ParaModus, i) = KLAMMERAUF) Then
        k = k + 1
    ElseIf (AnalyseParaId(ParaModus, i) = KLAMMERZU) Then
        k = k - 1
    ElseIf (k = 0) And ((AnalyseParaId(0, i) = UND) Or (AnalyseParaId(0, i) = ODER)) Then
        ret = CheckListArt2(iAb, i - 1)
        ret2 = CheckListArt2(i + 1, iBis)
        If (AnalyseParaId(0, i) = UND) Then
'            If (ret2 = 0) Then
                ret = ret And ret2
                Exit For
'            End If
        Else
'            If (ret2) Then
                ret = ret Or ret2
                Exit For
'            End If
        End If
'        AbInd = i + 1
    End If
Next i
If (ret = 99) Then
    ret = MachAuswertung(iAb, iBis)
End If

CheckListArt2% = ret%

Call DefErrPop
End Function

Function OpDateAdd%(Typ$, add%, iDatum%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpDateAdd%")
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
Dim ret%, m%, Y%, xx%
Dim sDatum$

ret% = iDatum%
If (add% = 0) Or (iDatum% = 0) Then
    OpDateAdd% = ret%
    Call DefErrPop: Exit Function
End If

Select Case UCase$(Typ$)
    Case "D"
        ret% = iDatum% + add%
    
    Case "M"
        sDatum$ = sDate(iDatum%)
        m% = Val(Mid$(sDatum$, 3, 2))
        Y% = Val(Mid$(sDatum$, 5, 2))
        For xx% = Sgn(add%) To add% Step Sgn(add%)
            m% = m% + Sgn(add%)
            If (m% > 12) Then
                m% = 1
                Y% = Y% + 1
                If (Y% > 99) Then
                    Y% = Y% - 100
                End If
            ElseIf (m% < 1) Then
                m% = 12
                Y% = Y% - 1
                If (Y% < 0) Then
                    Y% = Y% + 100
                End If
            End If
        Next xx%
        sDatum$ = Left$(sDatum$, 2) + Right$(Str$(m%), 2) + Right$(Str$(Y%), 2)
        Do
            ret% = iDate(sDatum$)
            If (ret% = 0) Then
                sDatum$ = Right$(Str$(Val(Left$(sDatum$, 2)) - 1), 2) + Mid$(sDatum$, 3)
            End If
        Loop While (ret% = 0)
    
    Case "Y"
        sDatum$ = sDate(iDatum%)
        Y% = Val(Mid$(sDatum$, 5, 2))
        Y% = Y% + add%
        If (Y% > 99) Then
            Y% = Y% - 100
        End If
        If (Y% < 0) Then
            Y% = Y% + 100
        End If
        sDatum$ = Left$(sDatum$, 4) + Right$(Str$(Y%), 2)
        ret% = iDate(sDatum$)
End Select

OpDateAdd% = ret%

Call DefErrPop
End Function

Function OpenCreateMerkzettelDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenCreateMerkzettelDB%")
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
Dim ret%, ErrNumber%, OpenErg%
Dim DBname$, s$

ret% = True

DBname$ = Merkzettel.Dateiname
On Error Resume Next
Err.Clear
Set MerkzettelDB = OpenDatabase(DBname$, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    s$ = "ACHTUNG:" + vbCrLf + vbCrLf
    s$ = s$ + "MERKZETTEL-Datenbank NICHT bereit!" + vbCrLf + vbCrLf
    s$ = s$ + "Kontaktieren Sie bitte UMGEHEND die Hotline der Firma OPTIPHARM"
    Call MessageBox(s$, vbOKOnly Or vbCritical)
    OpenCreateMerkzettelDB% = False
    Call DefErrPop: Exit Function
End If
On Error GoTo DefErr

OpenErg% = Merkzettel.OpenDatenbank("", False, False, MerkzettelDB)
Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
Set MerkzettelParaRec = MerkzettelDB.OpenRecordset("Parameter", dbOpenTable)
MerkzettelParaRec.index = "Name"

OpenCreateMerkzettelDB% = ret%

Call DefErrPop
End Function

'Function OpenCreateWawiDB%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("OpenCreateWawiDB%")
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
'Dim ret%, ErrNumber%, OpenErg%
'Dim DBname$
'
'ret% = True
'
'DBname$ = "wawidat.mdb"
'On Error Resume Next
'Err.Clear
'Set WawiDB = OpenDatabase(DBname$, False, False)
'ErrNumber% = Err.Number
'On Error GoTo DefErr
'If (ErrNumber% > 0) Then
'    Call MessageBox("Problem: WAWI-DB nicht bereit!")
'    OpenCreateWawiDB% = False
'    Call DefErrPop: Exit Function
'End If
'On Error GoTo DefErr
'
''Set WawiDB = WawiMdb.OpenDatenbank(WAWI_DB, False, False)
'Set WawiRec = WawiDB.OpenRecordset("WawiDat", dbOpenTable)
'WawiRec.LockEdits = True
'Set WawiParaRec = WawiDB.OpenRecordset("Parameter", dbOpenTable)
'WawiParaRec.Index = "Name"
'
'OpenCreateWawiDB% = ret%
'
'Call DefErrPop
'End Function

Sub WawiAddNew(wRec As Recordset)
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("WawiAddNew")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:

If (Err) Then
  If LockTime = 0 Then LockTime = DateAdd("s", 20, Now)
  If LockTime > Now Then
    'Sleep (1)
    Resume
  End If
End If

Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

wRec.AddNew

Call DefErrPop
End Sub

Sub WawiEdit(wRec As Recordset)
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("WawiEdit")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:

If (Err) Then
  If LockTime = 0 Then LockTime = DateAdd("s", 20, Now)
  If LockTime > Now Then
    'Sleep (1)
    Resume
  End If
End If

Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

wRec.Edit

Call DefErrPop
End Sub

Sub WawiUpdate(wRec As Recordset)
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("WawiUpdate")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:

If (Err) Then
  If LockTime = 0 Then LockTime = DateAdd("s", 20, Now)
  If LockTime > Now Then
    'Sleep (1)
    Resume
  End If
End If

Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

wRec.Update

Call DefErrPop
End Sub

Function CalcLaufNr&(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CalcLaufNr&")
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
Static iLaufNr%

If (iLaufNr% = 0) Then
    iLaufNr% = Val(Right$(Format(Day(Date), "00"), 1) + Right$(Format(Now, "HHMMSS"), 2))
End If

iLaufNr% = iLaufNr% + 1
If (iLaufNr% > 999) Then
    iLaufNr% = 1
End If

CalcLaufNr& = Val(Format(iLaufNr%, "000") + Left$(pzn$, 6))

Call DefErrPop
End Function

Sub NeuerRückkaufDS(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NeuerRückkaufDS")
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
Dim i%, j%, km%, bkMax%, erg%, x1%, xheute%, ind%, asatz%, Ssatz%, wLief%, rkMax%
Dim lBekLaufNr&
Dim aep#, avp#
Dim txt$, xpzn$, AbCode$, wg$, x$, h$
Dim ArtName$, ArtMenge$, ArtMeh$
Dim PreisFaktor


asatz% = 0
Ssatz% = 0
If (ArtikelDbOk) Then
    SqlStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
    SqlStr = SqlStr + " AND LagerKz<>0"
    FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SqlStr)
    If (FabsErrf% = 0) Then
        asatz% = 1
        Ssatz% = 1
        
        ArtName$ = ast.KurzNeu
        ArtMenge$ = ast.MengNeu
        ArtMeh$ = ast.meh
    End If
Else
    FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        asatz% = CInt(FabsRecno&)
        ast.GetRecord (FabsRecno& + 1)
    End If
    
    FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        Ssatz% = CInt(FabsRecno&)
        ass.GetRecord (FabsRecno& + 1)
    End If
End If

txt$ = ast.kurz + ast.meng + ast.meh

wg$ = Left$(ast.wg, 1)
AbCode$ = Mid$(" AX", InStr("A ", ast.abl) + 1, 1)

aep# = ast.aep
avp# = ast.avp

If (para.Land = "A") And (wg$ = "3") Then
    Mid$(txt$, 29, 5) = ast.herst
    If (Val(ast.herst) <> 0) And (Val(ast.meng) <> 0) Then
        PreisFaktor = Val(ast.herst) / Val(ast.meng)
        aep# = aep# * PreisFaktor
        avp# = avp# * PreisFaktor
    End If
End If


x$ = txt$
x$ = LTrim$(x$)
x$ = RTrim$(x$)
If (Val(pzn$) = 9999999) Then
    For i% = 1 To Len(x$)
        Mid$(x$, i%, 1) = UCase$(Mid$(x$, i%, 1))
    Next i%
End If
txt$ = Left$(x$ + Space$(35), 35)


km = 1
If (ass.poslag > 0) Then
    km = ass.poslag
End If
rk.pzn = Mid(pzn, 2)
rk.txt = txt$
rk.Lief = 0
'If (ManuellSsatz% > 0) Then ww.lief = ass.lief

rk.bm = km
rk.asatz = asatz
rk.Ssatz = Ssatz
rk.best = " "
rk.nm = 0
rk.aep = aep#
rk.abl = AbCode$
rk.wg = wg$
rk.avp = avp#
rk.km = km%
rk.absage = 0
rk.angebot = 0
rk.auto = Chr$(0)

rk.alt = Chr$(0)
If (Ssatz > 0) Then
    x1% = ass.lld
    h$ = Format(Now, "DDMMYY")
    xheute% = iDate(h$)
    If ((x1% + para.MonNBest) < xheute%) Then rk.alt = "?"
End If


rk.nnart = 0
rk.NNAEP = 0#
rk.besorger = " "
rk.AbholNr = 0

rk.aktivlief = 0
rk.aktivind = 0

'ww.beklaufnr = Val(Format(Day(Date), "00") + Right$(Format(Now, "HHMMSS"), 4) + Right$(ManuellPzn$, 3))
rk.beklaufnr = CalcLaufNr&(rk.pzn)
'AnzeigeLaufNr& = rk.beklaufnr
    

rk.zugeordnet = Chr$(0)
rk.zukontrollieren = Chr$(0)
rk.fixiert = Chr$(0)
rk.DirektTyp = 0

For i% = 0 To 5
    rk.actkontrolle(i%) = 111
Next i%
rk.actzuordnung = 111
rk.poslag = 0

rk.herst = ast.herst

'If (ast.Rez = "SG") Then
'    ww.IstBtm = 1
'Else
'    ww.IstBtm = 0
'End If

rk.loesch = 0
rk.Status = 1
      
rk.IstAltLast = 0
rk.WuStatus = 0
rk.LmStatus = 0
rk.RmStatus = 0
rk.LmAnzGebucht = 0
rk.RmAnzGebucht = 0

rk.IstSchwellArtikel = 0
rk.OrgZeit = 0
                            
rk.WuAblDatum = Space$(6)
    
rk.GetRecord (1)
rkMax% = rk.erstmax
rkMax% = rkMax% + 1
rk.erstmax = rkMax%
rk.PutRecord (1)
rk.PutRecord (rkMax% + 1)

Call DefErrPop
End Sub

Sub NeuerRetourenDS(pzn$, ActWu$, RetourenZusatz$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NeuerRetourenDS")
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
Dim i%, j%, km%, bkMax%, erg%, x1%, xheute%, ind%, asatz%, Ssatz%, wLief%
Dim lBekLaufNr&
Dim aep#, avp#
Dim txt$, xpzn$, AbCode$, wg$, x$, h$
Dim ArtName$, ArtMenge$, ArtMeh$
Dim PreisFaktor


asatz% = 0
Ssatz% = 0
If (ArtikelDbOk) Then
    SqlStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
    SqlStr = SqlStr + " AND LagerKz<>0"
    FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SqlStr)
    If (FabsErrf% = 0) Then
        asatz% = 1
        Ssatz% = 1
        
        ArtName$ = ast.KurzNeu
        ArtMenge$ = ast.MengNeu
        ArtMeh$ = ast.meh
    End If
Else
    FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        asatz% = CInt(FabsRecno&)
        ast.GetRecord (FabsRecno& + 1)
    End If
    
    FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        Ssatz% = CInt(FabsRecno&)
        ass.GetRecord (FabsRecno& + 1)
    End If
End If

txt$ = ast.kurz + ast.meng + ast.meh

wg$ = Left$(ast.wg, 1)
AbCode$ = Mid$(" AX", InStr("A ", ast.abl) + 1, 1)

aep# = ast.aep
avp# = ast.avp

If (para.Land = "A") And (wg$ = "3") Then
    Mid$(txt$, 29, 5) = ast.herst
    If (Val(ast.herst) <> 0) And (Val(ast.meng) <> 0) Then
        PreisFaktor = Val(ast.herst) / Val(ast.meng)
        aep# = aep# * PreisFaktor
        avp# = avp# * PreisFaktor
    End If
End If

x$ = txt$
x$ = LTrim$(x$)
x$ = RTrim$(x$)
If (Val(pzn$) = 9999999) Then
    For i% = 1 To Len(x$)
        Mid$(x$, i%, 1) = UCase$(Mid$(x$, i%, 1))
    Next i%
End If
txt$ = Left$(x$ + Space$(35), 35)


km% = 0

wLief = 0
If (Ssatz% > 0) Then
    If (ass.Lief > 0) Then
        wLief = ass.Lief
    End If
End If
If (ActWu$ <> "") Then
    wLief = Asc(Left$(ActWu$, 1))
End If

SqlStr = "INSERT INTO WawiDat (pzn) VALUES (" + pzn + ")"
Call WawiDB.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)

On Error Resume Next
WawiRec.Close
Err.Clear
On Error GoTo DefErr
SqlStr = "SELECT SCOPE_IDENTITY() AS NewID"
WawiRec.Open SqlStr$, WawiDB.ActiveConn
If Not (WawiRec.EOF) Then
    lBekLaufNr& = CheckNullLong(WawiRec!NewId)
        
    SqlStr = "UPDATE WawiDat SET Pzn=" + pzn$
    'SQLStr$ = SQLStr$ + ", " + "Name='" + SqlString(ast.KurzNeu) + "'"
    'SQLStr$ = SQLStr$ + ", " + "Menge='" + SqlString(ast.MengNeu) + "'"
    'SQLStr$ = SQLStr$ + ", " + "Einheit='" + SqlString(ast.meh) + "'"
    SqlStr$ = SqlStr$ + ", " + "Txt='" + SqlString(txt$) + "'"
    SqlStr$ = SqlStr$ + ", " + "Lief=" + CStr(wLief)
    SqlStr$ = SqlStr$ + ", " + "Bm=" + "0"
    SqlStr$ = SqlStr$ + ", " + "nm=" + "0"
    SqlStr$ = SqlStr$ + ", " + "km=" + CStr(km)
    SqlStr$ = SqlStr$ + ", " + "asatz=" + CStr(asatz)
    SqlStr$ = SqlStr$ + ", " + "ssatz=" + CStr(Ssatz)
    SqlStr$ = SqlStr$ + ", " + "best='" + " " + "'"
    SqlStr$ = SqlStr$ + ", " + "aep=" + uFormat(aep#, "0.00")
    SqlStr$ = SqlStr$ + ", " + "avp=" + uFormat(avp#, "0.00")
    SqlStr$ = SqlStr$ + ", " + "abl='" + AbCode$ + "'"
    SqlStr$ = SqlStr$ + ", " + "wg='" + wg$ + "'"
    SqlStr$ = SqlStr$ + ", " + "absage=" + "0"
    SqlStr$ = SqlStr$ + ", " + "angebot=" + "0"
    SqlStr$ = SqlStr$ + ", " + "auto='" + " " + "'"
    SqlStr$ = SqlStr$ + ", " + "alt='" + " " + "'"
    SqlStr$ = SqlStr$ + ", " + "nnart=" + "0"
    SqlStr$ = SqlStr$ + ", " + "nnaep=" + "0"
    SqlStr$ = SqlStr$ + ", " + "besorger='" + " " + "'"
    SqlStr$ = SqlStr$ + ", " + "AbholNr=" + "0"
    SqlStr$ = SqlStr$ + ", " + "aktivlief=" + "0"
    SqlStr$ = SqlStr$ + ", " + "aktivind=" + "0"
    
    SqlStr$ = SqlStr$ + ", " + "zugeordnet='" + "N" + "'"
    SqlStr$ = SqlStr$ + ", " + "zukontrollieren='" + "0" + "'"
    SqlStr$ = SqlStr$ + ", " + "fixiert='" + "0" + "'"
    SqlStr$ = SqlStr$ + ", " + "direkttyp=" + "0"
    
    For j% = 0 To 5
        SqlStr$ = SqlStr$ + ", " + "ActKontrolle" + CStr(j%) + "=" + "111"
    Next j%
    
    SqlStr$ = SqlStr$ + ", " + "actzuordnung=" + "111"
    SqlStr$ = SqlStr$ + ", " + "poslag=" + "0"
    SqlStr$ = SqlStr$ + ", " + "tplatz=" + "0"
    SqlStr$ = SqlStr$ + ", " + "tlager=" + "0"
    SqlStr$ = SqlStr$ + ", " + "herst='" + ast.herst + "'"
    SqlStr$ = SqlStr$ + ", " + "loesch=" + "0"
    SqlStr$ = SqlStr$ + ", " + "status=" + CStr(2)
    'SQLStr$ = SQLStr$ + ", " + "IstAltlast=" + "0"
    SqlStr$ = SqlStr$ + ", " + "WuStatus=" + "0"
    SqlStr$ = SqlStr$ + ", " + "LmStatus=" + "0"
    SqlStr$ = SqlStr$ + ", " + "RmStatus=" + "0"
    SqlStr$ = SqlStr$ + ", " + "LmAnzGebucht=" + "0"
    SqlStr$ = SqlStr$ + ", " + "RmAnzGebucht=" + "0"
    SqlStr$ = SqlStr$ + ", " + "IstSchwellArtikel=" + "0"
    SqlStr$ = SqlStr$ + ", " + "OrgZeit=" + "0"
    SqlStr$ = SqlStr$ + ", " + "zr=" + uFormat(-123.45, "0.00")
    SqlStr$ = SqlStr$ + ", " + "ArtikelKz=" + "0"
    SqlStr$ = SqlStr$ + ", " + "ArtikelKz2=" + "0"
    
    If (ActWu$ <> "") Then
        ind% = InStr(RetourenZusatz$, "@")
        h$ = Left$(RetourenZusatz$, ind% - 1)
        RetourenZusatz$ = Mid$(RetourenZusatz$, ind% + 1)
        SqlStr$ = SqlStr$ + ", " + "WuBeleg='" + h$ + "'"
    
        ind% = InStr(RetourenZusatz$, "@")
        h$ = Left$(RetourenZusatz$, ind% - 1)
        RetourenZusatz$ = Mid$(RetourenZusatz$, ind% + 1)
        SqlStr$ = SqlStr$ + ", " + "WuBelegDatum=" + CStr(iDate(h))
    
        ind% = InStr(RetourenZusatz$, "@")
        h$ = Left$(RetourenZusatz$, ind% - 1)
        RetourenZusatz$ = Mid$(RetourenZusatz$, ind% + 1)
        SqlStr$ = SqlStr$ + ", " + "WuNeuLm=" + CStr(-Val(h))
        SqlStr$ = SqlStr$ + ", " + "WuNeuRm=" + CStr(-Val(h))
    
        SqlStr$ = SqlStr$ + ", " + "WuRm=" + CStr(Val(h))
        SqlStr$ = SqlStr$ + ", " + "WuLm=" + CStr(Val(h))
    
        ind% = InStr(RetourenZusatz$, "@")
        h$ = Left$(RetourenZusatz$, ind% - 1)
        RetourenZusatz$ = Mid$(RetourenZusatz$, ind% + 1)
        If (Trim$(h$) <> "") Then
            SqlStr$ = SqlStr$ + ", " + "WuAblDatum='" + "01" + h + "'"
        Else
            SqlStr$ = SqlStr$ + ", " + "WuAblDatum='" + Space(6) + "'"
        End If
        
        SqlStr$ = SqlStr$ + ", " + "WuAep=" + uFormat(xVal(RetourenZusatz$), "0.00")
        SqlStr$ = SqlStr$ + ", " + "WuAm=" + "10"
        SqlStr$ = SqlStr$ + ", " + "IstAltlast=" + "1"
        
        SqlStr$ = SqlStr$ + ", " + "WuBestDatum='" + Mid$(ActWu$, 2, 6) + "'"
        SqlStr$ = SqlStr$ + ", " + "WuBestZeit='" + SqlString(Mid$(ActWu$, 8, 4)) + "'"
        SqlStr$ = SqlStr$ + ", " + "WuBm=" + "0"
        SqlStr$ = SqlStr$ + ", " + "WuNm=" + "0"
    
        SqlStr$ = SqlStr$ + ", " + "WuStat='" + "J" + "'"
    
'        SQLStr$ = SQLStr$ + ", " + "WuAm=" + "0"
        SqlStr$ = SqlStr$ + ", " + "WuLa=" + "0"
        SqlStr$ = SqlStr$ + ", " + "WuAvp=" + uFormat(avp#, "0.00")
        SqlStr$ = SqlStr$ + ", " + "WuRetMenge=" + "0"
        SqlStr$ = SqlStr$ + ", " + "WuNNaepOk=" + "0"
        SqlStr$ = SqlStr$ + ", " + "WuNNart=" + "0"
        SqlStr$ = SqlStr$ + ", " + "WuNNAep=" + "0"
        SqlStr$ = SqlStr$ + ", " + "WuText='" + Space$(30) + "'"
        SqlStr$ = SqlStr$ + ", " + "WuNeuZiel=" + "0"
    End If
        
    SqlStr = SqlStr + ", Name='" + ArtName + "'"
    SqlStr = SqlStr + ", Menge='" + ArtMenge + "'"
    SqlStr = SqlStr + ", Einheit='" + ArtMeh + "'"

    SqlStr = SqlStr + " WHERE BekLaufNr=" + CStr(lBekLaufNr)
    Call WawiDB.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
End If

Call DefErrPop
End Sub

Sub EinlesenLieferanten()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EinlesenLieferanten")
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
Dim i%, j%, h$

With frmAction.lstSortierung
    .Clear
    j% = 0
    If (LieferantenDbOk) Then
        SqlStr = "SELECT * FROM Lieferanten"
        LieferantenRec.Open SqlStr, Lieferanten.ActiveConn
        Do
            If (LieferantenRec.EOF) Then
                Exit Do
            End If
            
            h$ = CheckNullStr(LieferantenRec!kurz)
            h$ = Trim$(h$)
            If (h$ <> "") Then
                If (Asc(Left$(h$, 1)) >= 32) Then
                    i = LieferantenRec!LiefNr
                    h$ = h$ + " (" + Mid$(Str$(i%), 2) + ")"
                    .AddItem h$
                    If (i% <= 10) Then
                        LiefNamen$(j%) = h$
                        j% = j% + 1
                    End If
                End If
            End If
            
            LieferantenRec.MoveNext
        Loop
        LieferantenRec.Close
    Else
        For i% = 1 To lif.AnzRec
            Call lif.GetRecord(i% + 1)
            h$ = lif.kurz
            h$ = Trim$(h$)
            If (h$ <> "") Then
                If (Asc(Left$(h$, 1)) >= 32) Then
                    h$ = h$ + " (" + Mid$(Str$(i%), 2) + ")"
                    .AddItem h$
                    If (i% <= 10) Then
                        LiefNamen$(j%) = h$
                        j% = j% + 1
                    End If
                End If
            End If
        Next i%
    End If
    
    LiefNamen$(j%) = String$(50, "-")
    j% = j% + 1
    For i% = 0 To (.ListCount - 1)
        .ListIndex = i%
        LiefNamen$(j%) = RTrim$(.Text)
        j% = j% + 1
    Next i%
    AnzLiefNamen = j%
End With

Call DefErrPop
End Sub

Function DecodOpDatum$(sDatum$, Optional AuchZukunft% = False)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DecodOpDatum$")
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
Dim i%, x%, dd%, mm%, yy%, ok%
Dim ret$, xDatum$

ret$ = ""

xDatum$ = sDatum$

ok% = 0
If (Len(xDatum$) = 6) Then
    If (Trim(xDatum$) <> "") Then
        Do
            x% = InStr(xDatum$, " ")
            If (x% > 0) Then
                Mid$(xDatum$, x%, 1) = "0"
            Else
                Exit Do
            End If
        Loop
        
        ok% = True
        For i% = 1 To 6
            If (InStr("0123456789", Mid$(xDatum$, i%, 1)) = 0) Then
                ok% = 0
                Exit For
            End If
        Next i%
        
        If (ok%) Then
            dd% = Val(Mid$(xDatum$, 1, 2))
            mm% = Val(Mid$(xDatum$, 3, 2))
            yy% = 2000 + Val(Mid$(xDatum$, 5, 2))
            If (AuchZukunft% = 0) And (yy% > Year(Now)) Then
                yy% = yy% - 100
            End If
            xDatum$ = Format(dd%, "00") + "." + Format(mm%, "00") + "." + Format(yy%, "0000")
            
            If (IsDate(xDatum$)) Then
                ret$ = xDatum$
            End If
        End If
    End If
End If

DecodOpDatum$ = ret$

Call DefErrPop
End Function

Function MyRecordCount&(sDB As Database, sTabelle$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MyRecordCount&")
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
Dim SQLStr2$
Dim sRec As Recordset
Dim sAdoRec As New adodb.Recordset

ret& = 0
SQLStr2 = "SELECT COUNT(*) AS Anz FROM " + sTabelle$
If (KundenSQL) Then
    sAdoRec.Open SQLStr2, KundenAdoDB.ActiveConn
    If (sAdoRec.EOF = False) Then
        ret& = CheckNullLong(sAdoRec!anz)
    End If
    sAdoRec.Close
Else
    Set sRec = sDB.OpenRecordset(SQLStr2)
    If (sRec.RecordCount > 0) Then
        ret& = sRec!anz
    End If
End If

MyRecordCount& = ret&

Call DefErrPop
End Function

Function FileExist%(sDatei$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FileExist%")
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
Dim SearchHandle&
Dim FindDataRec As WIN32_FIND_DATA

SearchHandle& = FindFirstFile(sDatei$, FindDataRec)
FileExist% = (SearchHandle& <> INVALID_HANDLE_VALUE)

Call DefErrPop
End Function

Function CheckSonderPreis#(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckSonderPreis#")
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
Dim ret#, ok%

ret# = 0

If (ArtikelDbOk) Then
    SqlStr$ = "SELECT * FROM SonderPreise WHERE PZN = " + SqlPzn(pzn$)
    FabsErrf = Artikel.OpenRecordset(SonderPrAdoRec, SqlStr, 0)
    If (SonderPrAdoRec.EOF = False) Then
        ok% = Not (SonderPrAdoRec!LöschKz) And (SonderPrAdoRec!Sonderpreis > 0#)
        If (ok%) Then
            ok% = (DateValue(SonderPrAdoRec!GültigAb) <= DateValue(Now)) Or (DateValue(SonderPrAdoRec!GültigAb) = DateValue("1.1.1900"))
        End If
        If (ok%) Then
            ok% = (DateValue(SonderPrAdoRec!GültigBis) >= DateValue(Now) Or DateValue(SonderPrAdoRec!GültigBis) = DateValue("1.1.1900"))
        End If
        If (ok%) Then
            ret# = SonderPrAdoRec!Sonderpreis
        End If
    End If
Else
    If (SonderPrOk) Then
        SqlStr$ = "SELECT * FROM SonderPreise WHERE PZN = '" + SqlPzn(pzn$, 0) + "'"
        Set SonderPrRec = SonderPrDB.OpenRecordset(SqlStr$)
        If (SonderPrRec.EOF = False) Then
            ok% = Not (SonderPrRec!Gelöscht) And (SonderPrRec!Sonderpreis > 0#)
            If (ok%) Then
                ok% = (DateValue(SonderPrRec!GültigAb) <= DateValue(Now)) Or (DateValue(SonderPrRec!GültigAb) = DateValue("1.1.2000"))
            End If
            If (ok%) Then
                ok% = (DateValue(SonderPrRec!GültigBis) >= DateValue(Now) Or DateValue(SonderPrRec!GültigBis) = DateValue("1.1.2000"))
            End If
            If (ok%) Then
                ret# = SonderPrRec!Sonderpreis / 100#
            End If
        End If
    End If
End If

CheckSonderPreis# = ret#

Call DefErrPop
End Function

Function OpenCreatePoolDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenCreatePoolDB%")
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
Dim Td As TableDef
Dim Idx As index
Dim Fld As Field
Dim IxFld As Field
Dim i%, ret%, dummy%, DbNeu%, DOS_SONDERPR%, iDat%
Dim l&
Dim dPreis#
Dim h$

ret% = True

On Error Resume Next
Err.Clear
Set PoolDB = OpenDatabase(POOL_DB, False, False)
If Err.Number <> 0 Then
    On Error GoTo DefErr
    If Dir(POOL_DB) <> "" Then Kill POOL_DB
    Set PoolDB = CreateDatabase(POOL_DB, dbLangGeneral)
    
    'Tabelle ArtPool
    Set Td = PoolDB.CreateTableDef("ArtPool")
    
'    Set Fld = Td.CreateField("Pzn", dbText)
'    Fld.AllowZeroLength = False
'    Fld.Size = 7
    Set Fld = Td.CreateField("PZN", dbLong)
    Fld.DefaultValue = 0
    Td.Fields.Append Fld
    
    ' Indizes für ArtPool
    Set Idx = Td.CreateIndex()
    Idx.Name = "Unique"
    Idx.Primary = True
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Pzn")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx
    
    PoolDB.TableDefs.Append Td
    
    PoolDB.Close
    Set PoolDB = OpenDatabase(POOL_DB, False, False)
End If
Set PoolRec = PoolDB.OpenRecordset("ArtPool", dbOpenTable)
 
On Error Resume Next
l& = PoolRec!ListenId
If (Err.Number = 3265) Then
    PoolRec.Close
    Err.Clear
    Set Td = PoolDB.TableDefs("ArtPool")
    Set Fld = Td.CreateField("ListenId", dbLong)
    Td.Fields.Append Fld
    Set Fld = Td.CreateField("ListenName", dbText)
    Fld.AllowZeroLength = True
    Fld.Size = 50
    Td.Fields.Append Fld
    
    Set PoolRec = PoolDB.OpenRecordset("ArtPool", dbOpenTable)
End If
Err.Clear
    
On Error GoTo DefErr

OpenCreatePoolDB% = ret%

Call DefErrPop
End Function

Function AbschlussArtikelZeile%(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AbschlussArtikelZeile%")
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
Dim i%, lm%, ldat%, VnumLen%
Dim asatz&, Ssatz&, lKuNr&, KuNr&
Dim NewMatch$, NewEan$, sKurz$, hPzn$, sDebug$, txt$, h2$, OrgMatch$, OrgVersNr$, OrgEan$, NewVersNr$
Dim AbLieferDatum As Date
Dim MatchArt As clsMatchArtikel
Dim MatchHilfsTaxe As clsMatchHilfsTaxe

AbschlussArtikelZeile% = True

If (ProgrammTyp% = 0) Then
    If (DatenPflegeErg% = 2) Then
        If (ArtikelDbOk) Then
            If (ArtikelInMerkzettel%) Then
                SqlStr = "UPDATE Artikel SET"
                SqlStr = SqlStr + " LagerKz=" + CStr(0)
                SqlStr = SqlStr + ", AnlageDatum='" + Format(Now, "DD.MM.YYYY") + "'"
                SqlStr = SqlStr + " WHERE Pzn=" + pzn$
                Call Artikel.ActiveConn.Execute(SqlStr, lRecs&, adExecuteNoRecords)
            Else
                If (Artikel.SqlServerDB) Then
                    SqlStr$ = "DELETE ARTIKEL WHERE Pzn=" + pzn
                    Call Artikel.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                    SqlStr$ = "DELETE ABGABEN WHERE Pzn=" + pzn
                    Call Artikel.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                    SqlStr$ = "DELETE Lieferungen WHERE Pzn=" + pzn
                    Call Artikel.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                Else
                    SqlStr$ = "DELETE * FROM ARTIKEL WHERE Pzn=" + pzn
                    Call Artikel.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                    SqlStr$ = "DELETE * FROM ABGABEN WHERE Pzn=" + pzn
                    Call Artikel.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                    SqlStr$ = "DELETE * FROM Lieferungen WHERE Pzn=" + pzn
                    Call Artikel.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                End If
            End If
        Else
            Set MatchArt = New clsMatchArtikel
            Call MatchArt.InitMatch
            
            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                asatz& = FabsRecno&
                ast.GetRecord (FabsRecno& + 1)
                txt$ = ast.kurz + ast.meng + " " + ast.meh
                    
                FabsErrf% = ast.IndexDelete(0, asatz&, pzn$, FabsRecno&)
                If (FabsErrf% = 0) Then
                    sKurz$ = ast.kurz + ast.meng + ast.meh
                    If (para.Land = "D") Then
                        sKurz$ = sKurz$ + vbTab + ast.Vnr
                    End If
                    NewMatch$ = MatchArt.MakeMatchCode(sKurz$, 2)
                    h2$ = Mid$(NewMatch, 11, 3)
                    Call CharToOem(NewMatch$, NewMatch$)
                    If (para.Land = "D") Then
                        Mid$(NewMatch$, 11, 3) = h2$
                    End If
                    
                    FabsErrf% = ast.IndexDelete(1, asatz&, NewMatch$, FabsRecno&)
                End If
                If (FabsErrf% = 0) Then
                    If (para.Land = "A") Then
                        sKurz$ = Left$(ast.kurz, 10)
                        NewMatch$ = MatchArt.MakeMatchCode(sKurz$, 1)
                        Call CharToOem(NewMatch$, NewMatch$)
                        NewMatch$ = Left$(NewMatch$ + Space$(6), 6) + MatchArt.MakeVnum(ast.Vnr)
            
                        FabsErrf% = ast.IndexDelete(2, asatz&, NewMatch$, FabsRecno&)
                    End If
                End If
                
                If (FabsErrf% <> 0) Then
                    sDebug$ = "Löschen nicht durchführbar! Bitte Artikeldaten reorganisieren!"
                    Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
                    Call DefErrPop: Exit Function
                End If
                
                Call ast.DeleteRecord(asatz& + 1)
            End If
                
                
            FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                Ssatz& = FabsRecno&
                ass.GetRecord (FabsRecno& + 1)
                
                If (ArtikelInMerkzettel%) Then
                    AbLieferDatum = Format(Now, "DD.MM") + "." + Format(Year(Now) - 1, "0000")
                    For i% = 0 To 4
                        ldat% = ass.lldat(i%)
                        If (ldat% > 0) Then
                            h2$ = sDate(ldat%)
                            If (DateDiff("d", AbLieferDatum, Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + ".20" + Mid$(h2$, 5, 2)) >= 0) Then
                                lm% = ass.llrm(i%) + ass.llnm(i%)
                                If (lm% > 0) Then
                                    Call InsertArtikelInMerkzettel(pzn$, txt$, ldat%, ldat%, ass.llief(i%), lm%)
                                End If
                            End If
                        End If
                    Next i%
                End If
                
                FabsErrf% = ass.IndexDelete(0, Ssatz&, pzn$, FabsRecno&)
                If (FabsErrf% = 0) Then
                    NewEan$ = CheckEan$(ass.ean)
                    FabsErrf% = ass.IndexDelete(1, Ssatz&, NewEan$, FabsRecno&)
                End If
                    
                If (FabsErrf% <> 0) Then
                    sDebug$ = "Löschen nicht durchführbar! Bitte Statistikdaten reorganisieren!"
                    Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
                    Call DefErrPop: Exit Function
                End If
                
                Call ass.DeleteRecord(Ssatz& + 1)
            End If
        End If
    Else
        If (ArtikelDbOk) Then
            SqlStr = "UPDATE Artikel SET"
            SqlStr = SqlStr + " halt='" + "S" + "'"
            SqlStr = SqlStr + " WHERE Pzn=" + pzn$
            Call Artikel.ActiveConn.Execute(SqlStr, lRecs&, adExecuteNoRecords)
        Else
            FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ass.GetRecord (FabsRecno& + 1)
                ass.halt = "S"
                ass.PutRecord (FabsRecno& + 1)
            End If
        End If
    End If
Else
    KuNr = Val(pzn$)
    lKuNr& = KuNr
    
    If (KundenDbOk) Then
        If (DatenPflegeErg% = 1) Then
            If (KundenSQL) Then
                SqlStr$ = "DELETE ZahlungsKonditionen WHERE KundenNr =" + Str$(lKuNr)
                Call KundenAdoDB.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                SqlStr$ = "DELETE AdressenZusatz WHERE KundenNr =" + Str$(lKuNr)
                Call KundenAdoDB.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                SqlStr$ = "DELETE Kunden WHERE KundenNr =" + Str$(lKuNr)
                Call KundenAdoDB.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                SqlStr$ = "DELETE KundenInfo WHERE KundenNr =" + Str$(lKuNr)
                Call KundenAdoDB.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
            Else
                SqlStr$ = "DELETE * FROM ZahlungsKonditionen WHERE KundenNr =" + Str$(lKuNr)
                KundenDB.Execute (SqlStr$)
                SqlStr$ = "DELETE * FROM AdressenZusatz WHERE KundenNr =" + Str$(lKuNr)
                KundenDB.Execute (SqlStr$)
                SqlStr$ = "DELETE * FROM Kunden WHERE KundenNr =" + Str$(lKuNr)
                KundenDB.Execute (SqlStr$)
            End If
        End If
            
        If (KunBezugSQL) Then
            SqlStr$ = "DELETE Bezug"
            SqlStr$ = SqlStr$ + " WHERE KundenNr =" + Str$(lKuNr)
            Call KunBezugConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
        Else
            SqlStr$ = "DELETE * FROM Bezug"
            SqlStr$ = SqlStr$ + " WHERE KundenNr =" + Str$(lKuNr)
            KunBezugDB.Execute (SqlStr$)
        End If
    Else
        If (DatenPflegeErg% = 1) Then
            kund.GetRecord (KuNr + 1)
            kundzus.GetRecord (KuNr + 1)
    
            VnumLen% = 10
            If (para.Land = "D") Then
                VnumLen% = 12
            End If
        
            OrgMatch$ = kund.kurz
            Call CharToOem(OrgMatch$, OrgMatch$)
        
            OrgVersNr$ = kundzus.Vnr
            If (Val(OrgVersNr$) = 0) Then
                If (Trim(OrgVersNr) <> "0") Then
                    OrgVersNr$ = Space$(VnumLen%)
                End If
            End If
            
            OrgEan$ = kundzus.ean
            If (Val(OrgEan$) = 0) Then
                OrgEan$ = Space$(13)
            End If
            
            kund.DeleteRecord (KuNr + 1)
            
            NewMatch$ = Space$(6)
            FabsErrf% = kund.IndexReplace(0, lKuNr&, OrgMatch$, NewMatch$, FabsRecno&)
            If (FabsErrf% = 0) Then
                kundzus.DeleteRecord (KuNr + 1)
                
                If (para.Land = "D") Then
                    NewVersNr$ = Space$(12)
                    FabsErrf% = kund.IndexReplace(1, lKuNr&, OrgVersNr$, NewVersNr$, FabsRecno&)
                End If
            End If
                    
            If (FabsErrf% = 0) Then
                If (para.KuEan) Then
                    NewEan$ = Space$(13)
                    FabsErrf% = kund.IndexReplace(2, lKuNr&, OrgEan$, NewEan$, FabsRecno&)
                End If
            End If
        
            If (FabsErrf% <> 0) Then
                sDebug$ = "Löschen nicht durchführbar! Bitte Kundendaten reorganisieren!"
                Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
                
                AbschlussArtikelZeile% = 0
                Call DefErrPop: Exit Function
            End If
        End If
                
        Call KunBezugLöschen(KuNr)
    End If
End If

Call DefErrPop
End Function

Sub InsertArtikelInMerkzettel(pzn$, Text$, DAT%, dt%, Lief%, lm%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertArtikelInMerkzettel")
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
Dim i%, STAMMLOS%, Version%
Dim MzMax&
Dim satz!, xrec!, xrec1!
Dim h$, FELD$, match$, Cmnd$, ch$, SqlStr$

SqlStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr
TaxeRec.Open SqlStr, taxeAdoDB.ActiveConn
If (TaxeRec.EOF = False) Then Text$ = UCase(Text$)

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.index = "Pzn"

MerkzettelRec.AddNew

MerkzettelRec!pzn = pzn$
MerkzettelRec!txt = Text$
MerkzettelRec!BestellDatum = MakeDateStr$(DAT%)
MerkzettelRec!LieferDatum = MakeDateStr$(dt%)
MerkzettelRec!Lief = Lief%
MerkzettelRec!lm = lm%
MerkzettelRec!loesch = 0

MerkzettelRec.Update

Call DefErrPop
End Sub

Function CheckEan$(xEAN$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckEan$")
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

ret$ = Trim(xEAN$)
If (InStr(ret$, "\") > 0) Or (InStr(ret$, Chr$(0)) > 0) Then
    ret$ = ""
End If
CheckEan$ = Right$(Space$(13) + ret$, 13)

Call DefErrPop
End Function

Sub KunBezugLöschen(KuNr&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KunBezugLöschen")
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
Dim Erst%
Dim AltRecno&
Dim key$, AltKey$

key$ = Right$(Space$(5) + Format(KuNr, "0"), 5)

Erst% = True
Do
    If (Erst%) Then
        FabsErrf% = kundBezug.IndexGeneric(0, key$, FabsRecno&)
        Erst% = 0
    Else
        FabsErrf% = kundBezug.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
    End If
    
    If (FabsErrf% <> 0) Then
        Exit Do
    End If

    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(26)
        
    If (Left$(AltKey$, 5) <> key$) Then
        Exit Do
    End If

    kundBezug.DeleteRecord (FabsRecno& + 1)
    FabsErrf% = kundBezug.IndexDelete(0, AltRecno&, AltKey$, FabsRecno&)
    
    If (FabsErrf% <> 0) Then
        Exit Do
    End If
Loop
    
Call DefErrPop
End Sub


Sub KonvertListen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KonvertListen")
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
Dim i%, j%, k%, m%, n%, ab%, LaufNr%, FeldLaufNr%, ind%
Dim BoolInd%, FeldInd%, VglInd%, OpInd%
Dim l&
Dim sIniDatei$(1), sSection$, sKey$, h$

LaufNr = 1
For k = 0 To 1
    If (k = 0) Then
        Set ActProgram = New clsArtikelPflege
    Else
        Set ActProgram = New clsKundenPflege
    End If
    Call ActProgram.InitAuswahlFelder

    sIniDatei(0) = CurDir + "\" + ActProgram.ListenDatei + ".op"
    sIniDatei(1) = CurDir + "\" + ActProgram.ListenDatei + ".apo"
    
    For j% = 0 To 1
        For i% = 1 To 256
            h$ = Space$(100)
            l& = GetPrivateProfileString(Format(i%, "000"), "Name", h$, h$, 101, sIniDatei$(j))
            h$ = Trim$(Left$(h$, l&))
            If (h$ <> "") Then
                sSection = Format(LaufNr, "000")
                LaufNr = LaufNr + 1
                l& = WritePrivateProfileString(sSection$, "Typ", CStr(k), WINPFLEG_APO)
                l& = WritePrivateProfileString(sSection$, "Name", h, WINPFLEG_APO)
                
                FeldLaufNr = 1
                For m% = 1 To 7
                    h$ = Space$(100)
                    sKey$ = "Feld" + Format(m%, "00")
                    l& = GetPrivateProfileString(Format(i%, "000"), sKey$, h$, h$, 101, sIniDatei$(j))
                    If (Trim(h$) = "") Then
                        Exit For
                    End If
                
                    ind% = InStr(h$, ";")
                    If (ind% = 0) Then
                        Exit For
                    End If
                    
                    If (Right$(h$, 1) <> ",") Then
                        h$ = h$ + ";"
                    End If
                    
                    For n% = 0 To 5
                        ind% = InStr(h$, ";")
                        If (ind% = 0) Then
                            Exit For
                        End If
                    
                        AuswahlPara$(n%) = Left$(h$, ind% - 1)
                        h$ = Mid$(h$, ind% + 1)
                    Next n%
    
                    BoolInd% = HoleParaIndex%(0)
                    FeldInd% = HoleParaIndex%(1)
                    VglInd% = HoleParaIndex%(2)
                    OpInd% = HoleParaIndex%(3)
                    If (BoolInd% > 0) And (FeldInd% > 0) And (VglInd% > 0) Then
                        If (m > 1) Then
                            If (BoolInd = PARA_Oder) Then
                                h = CStr(ODER) + ";ODER"
                            Else
                                h = CStr(UND) + ";UND"
                            End If
                            If (h <> "") Then
                                sKey$ = "Feld" + Format(FeldLaufNr, "00")
                                l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
                                FeldLaufNr = FeldLaufNr + 1
                            End If
                        End If

                        h = CStr(FELD) + ";" + UCase(ActProgram.NewlineFeldName(FeldInd))
                        If (h <> "") Then
                            sKey$ = "Feld" + Format(FeldLaufNr, "00")
                            l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
                            FeldLaufNr = FeldLaufNr + 1
                        End If
                        
                        h = ""
                        If (VglInd = PARA_Kleiner) Then
                            h = CStr(KLEINER) + ";<"
                        ElseIf (VglInd = PARA_KleinerGleich) Then
                            h = CStr(KLEINERGLEICH) + ";<="
                        ElseIf (VglInd = PARA_Gleich) Then
                            h = CStr(GLEICH) + ";="
                        ElseIf (VglInd = PARA_GrösserGleich) Then
                            h = CStr(GROESSERGLEICH) + ";>="
                        ElseIf (VglInd = PARA_Grösser) Then
                            h = CStr(GROESSER) + ";>"
                        End If
                        If (h <> "") Then
                            sKey$ = "Feld" + Format(FeldLaufNr, "00")
                            l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
                            FeldLaufNr = FeldLaufNr + 1
                        End If

                        h$ = AuswahlPara$(3)
                        If (Left$(h$, 6) = "<WERT>") Then
                            h = CStr(WERT) + ";" + Mid$(h$, 7)
                        Else
                            h = CStr(FELD) + ";" + UCase(ActProgram.NewlineFeldName(Val(AuswahlPara(3))))
                        End If
                        sKey$ = "Feld" + Format(FeldLaufNr, "00")
                        l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
                        FeldLaufNr = FeldLaufNr + 1

                        OpInd% = HoleParaIndex%(4)
                        If (OpInd% > 0) Then
                            h = ""
                            If (OpInd = PARA_Plus) Then
                                h = CStr(PLUS) + ";+"
                            ElseIf (OpInd = PARA_Minus) Then
                                h = CStr(MINUS) + ";-"
                            ElseIf (OpInd = PARA_Mal) Then
                                h = CStr(MAL) + ";*"
                            ElseIf (OpInd = PARA_Dividiert) Then
                                h = CStr(DIV) + ";/"
                            ElseIf (OpInd = PARA_PlusTage) Then
                                h = CStr(PARA_PlusTage) + ";+  (Tage)"
                            ElseIf (OpInd = PARA_PlusMonate) Then
                                h = CStr(PARA_PlusMonate) + ";+  (Monate)"
                            ElseIf (OpInd = PARA_PlusJahre) Then
                                h = CStr(PARA_PlusJahre) + ";+  (Jahre)"
                            ElseIf (OpInd = PARA_MinusTage) Then
                                h = CStr(PARA_MinusTage) + ";-  (Tage)"
                            ElseIf (OpInd = PARA_MinusMonate) Then
                                h = CStr(PARA_MinusMonate) + ";-  (Monate)"
                            ElseIf (OpInd = PARA_MinusJahre) Then
                                h = CStr(PARA_MinusJahre) + ";-  (Jahre)"
                            Else
                                h = CStr(OpInd) + ";"
                            End If
                            If (h <> "") Then
                                sKey$ = "Feld" + Format(FeldLaufNr, "00")
                                l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
                                FeldLaufNr = FeldLaufNr + 1
                            End If

                            h$ = AuswahlPara$(5)
                            If (Left$(h$, 6) = "<WERT>") Then
                                h = CStr(WERT) + ";" + Mid$(h$, 7)
                            Else
                                h = CStr(FELD) + ";" + UCase(ActProgram.NewlineFeldName(Val(AuswahlPara(5))))
                            End If
                            sKey$ = "Feld" + Format(FeldLaufNr, "00")
                            l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
                            FeldLaufNr = FeldLaufNr + 1
                        End If
                    End If
                Next m%
                
            End If
        Next i
    Next j%
Next k
   
Call DefErrPop
End Sub

Function OpenLagerDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenLagerDB%")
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
Dim ret%, ErrNumber%, OpenErg%
Dim DBname$, s$

ret% = 0

If (InStr(para.Benutz, "q") > 0) Then
    DBname$ = "lager.mdb"   ' lager.Dateiname
    On Error Resume Next
    Err.Clear
    Set LagerDB = OpenDatabase(DBname$, False, False)
    ErrNumber% = Err.Number
    On Error GoTo DefErr
    If (ErrNumber% > 0) Then
        s$ = "ACHTUNG:" + vbCrLf + vbCrLf
        s$ = s$ + "LAGER-Datenbank NICHT bereit!" + vbCrLf + vbCrLf
        s$ = s$ + "Kontaktieren Sie bitte UMGEHEND die Hotline der Firma OPTIPHARM"
        Call MessageBox(s$, vbOKOnly Or vbCritical)
        OpenLagerDB% = False
        Call DefErrPop: Exit Function
    End If
    On Error GoTo DefErr
    
'    OpenErg% = lager.OpenDatenbank("", False, False, LagerDB)
    Set LagerRec = LagerDB.OpenRecordset("Lager", dbOpenTable)
    ret = True
End If

OpenLagerDB% = ret%

Call DefErrPop
End Function


