Attribute VB_Name = "modWinArt"
Option Explicit

'4.0.18  25-08-20   CheckSecurpPharm: chr(29) durch '|' ersetzen in op2_2025_3.dll
'4.0.17  25-07-21   Neu  kompiliert mit der neuen op2_2025_3 wegen ast.FreiePzn - Nummernkreis
'4.0.16  22-02-15   Neuer Nummernkreis für eigene Artikel: 8000000-84000000
'4.0.15  19-10-30   Einbau ausländ. GTIN, CheckSecurPharm von GS aus OpKasse übernommen -> '00' durch '01' ersetzen in Verfall
'4.0.14  19-10-24   Einbau ausländ. GTIN, CheckSecurPharm von GS aus OpKasse übernommen
'4.0.13  19-06-11   Absagen als SQL, Mdb2Sql
'4.0.12  19-05-02   SonderPreise: Abhilfe gegen F bei Neuanlage (LöschKz)
'4.0.11  19-03-11   SecurPharm: bei manuellen Tätigkeiten in Combobox 'SUPPLIED' durch 'DISPENSE' ersetzt
'                   HoleAltePreise: CheckNullLong statt CheckNullInt
'                   frmSecurPharm_Load: ermittlung .colwidth(3) in flxLagerBew(1) überarbeitet gegen negative Werte
'4.0.10  19-02-11   SecurPharm
'4.0.9   18-09-05   Bei ArtikelListen: Löschen eingebaut (frmListArt, F5)
'4.0.8   18-08-10   Einbau 'AltePreise'
'4.0.7   18-07-06   Konvertieren der Lagerbewegungen von MDB zu SQL -p> jetzt erst ab 1.1.2015
'4.0.6   18-06-11   Konvertieren der Lagerbewegungen von MDB zu SQL
'4.0.5   18-04-30   Newline: bei freien PZN wird die Prüfziffer programmintern berechnet und ggf. mit Hinweis die PZN umgewandelt (bei F2 und 'PZN' übertragen)
'4.0.4   18-04-24   Newline: 'PZN übertragen' eingebaut
'4.0.3   17-07-03   In Winop.ini/Artikelstamm: wenn Eintrag 'Gemuese=J' gesetzt ist, erfolgt beim Speichern von Artikeln zur Ermittling des Sortiernamens kein Zugriff auf Taxe!
'4.0.2   17-06-08   Einbau Aufrufparameter: 'gemuese': damit wird der Feldinhalt Komprimiert auf SortierName kopiert (weil sonst irrtümlich falscher Sortiername durch Mdb2Sql)
'4.0.1   17-03-23   RefreshTabControls: Einbau RowsForHeight eingeführt, weil ansonsten bei aufgeblendetem Artikel unter Minimieren und danach Maximieren Abgabezeilen uU abgeschnitten wurden
'4.0.0   17-02-22   Einbau Kunden als SQL
'3.0.28  16-09-02   Anzeige 'Letzte Änderung' für DocMorris
'3.0.27  15-12-23   Anzeige Lieferungen auf 10 erhöht (damit auch die Speicherung auf 10)
'3.0.26  15-05-19   ManuellErfassen: SqlString für ArtName, ArtMenge, ArtMeh
'3.0.25  15-04-28   GelöschteWeg in frmMerkzettel: Löschen von Artikel ohne Eintrag in Lieferungen deaktiviert -> weil sonst die Artikel mit NUR Anfragen beim Verlassen der Merkzettel-Form gelöscht werden
'3.0.24  15-02-21   CopyStat: jetzt auch LagerEinteilung in lager.mdb berücksichtigen
'3.0.23  15-02-01   Neue Tabelle 'Selbstangelegte': ATCCode,Indikation auch für Selbstangelegte
'3.0.22  15-01-14   SqlGetSuffix,Prüfung auf kunbezug.mdb adaptiert
'3.0.21  15-01-06   Einbau KunBezugSql
'3.0.20  15-01-05   Überarbeitung 'NeueRabattArtikel': jetzt Auswahl aus 50 KK
'3.0.19  14-10-18   Druckeradaptionen
'3.0.18  14-10-12   DatumsSperre eingebaut
'3.0.17  14-04-05   Aufruf WinStat; WarteAufTaskEnde und AppActivate unter Kommentar gesetzt; NeueRabattArtikel: wenn zwar kein Rabattartikel lagernd, aber ein AutIdem-Artikel lagernd, dann N-Grösse fett
'3.0.16  14-03-22   Sonderpreise - neu sF7: neues 'GültigBis' für ALLE Sonderpreis-Artikel
'3.0.15  14-03-21   Überarbeitung 'NeueRabattArtikel' - Ausdruck auch in csv-Datei
'3.0.14  14-03-21   Überarbeitung 'NeueRabattArtikel' - nur bei Newline aktiv
'3.0.13  14-03-14   Überarbeitung 'NeueRabattArtikel' - Lagernde jetzt nur dann, wenn halt<>'S' oder poslag>0; Checkbox 'Gefäß für ...' bei Hilfstaxe (Classic- und Newline)
'3.0.12  14-03-11   Überarbeitung 'NeueRabattArtikel' - Inhaltsstoffgruppen um NormGrösse erweitert, damit die Anzeige der Gruppen, wo zumindest ein Artikel auf Lager ist, genauer denn jetzt packungskonkret
'3.0.11  14-03-03   Überarbeitung 'NeueRabattArtikel' - jetzt die Inhaltsstoffgruppen, wo zumindest ein RabArtikel dieser Gruppe auf Lager ist, fett und hinten dran
'3.0.10  14-02-20   Einbau 'NeueRabattArtikel'
'3.0.9  13-12-10    Newline: hinter der Artikelbezeichnung jetzt: entweder Lagerartikel,Nichtlagerartikel,Merkzettelartikel
'3.0.8  13-10-17    WheelUnhook: 'On Error Resume Next' nach vorne verschoben, denn nach 'Unload frmAction' ist wpara nicht mehr gesetzt
'3.0.7  13-10-10    Bei Progstart Bereinigen der Tara-Lagerstände (hohe neg.Lagerstände, wegen F6 in DB2Dos)
'3.0.6  13-09-06    Merkzettel - Anfragen: Überall Auftrennung Belegdatum/Datum
'3.0.5  13-08-15    ArtikelLöschen: Prüfung auf Poslag>0; Rücksetzen Verfall,Lagercodes,Int.Streichung,übl.Lieferant;
'                   Merkzettel: Umschalten zw. Lieferungen und Anfragen
'3.0.4  13-08-08    Wenn LagerKz = RowaKz, dann in Lagereinteilung (lager.mdb) speichern
'3.0.3  12-06-25    Aufruf mittels REORG: Fehler wird jetzt nicht mehr als MessageBox angezeigt, sondern in die SysMgr.err geschrieben!
'3.0.2  12-06-18    Wegen Win7 SP1 BUG die Ado Library 2.7 vom alten Laptop eingespielt, jetzt ADO wieder funktionstüchtig!
'3.0.1  12-06-06    Ini-Handling für DBs überarbeitet (Databases); OpenLieferantenDB in sqlop.bas ausgelagert
'3.0.0  12-05-30    Lieferanten-Daten als Datenbank (Access bzw. SQL-Server)
'2.0.18 12-01-10    DruckeMerkzettel: MerkzettelDAORecEOF% eingebaut gegen Endlosschleife des letzten Artikels
'2.0.17 11-12-13    Matchcode neu in DLL
'2.0.16 11-09-26    Gegen F91 bei ProgEnde wenn vorher SonderPreise: lag an irrtümlichen InitEndSub in frmSonderPr, dadurch wurde im Matchcode die Form nochmals geladen und bei ProgEnde entladen
'2.0.15 11-07-14    Gegen F480: picStammdatenBackleer, picStammdatenBack - überall Autoredraw weg, Paint-Funktionen, PaintTab adaptiert
'2.0.14 11-07-10    Gegen F480: picStammdatenBack - wenn nicht der aktive Karteireiter, dann klein machen
'2.0.13 11-05-20    NNEK - Berücksichtigung RetMenge
'2.0.12 11-05-04    Artikellisten: Feld 'Filter' auf 30 erweitert (wegen mehrerer Hersteller)
'                   Ausdruck Teurer/Billiger: VkAlt, VkNeu eingebaut (statt BM, d*BM)
'                   'Avp neu kalk' in Newline: jetzt kommt Frage nicht mehr unnötig
'                   Handling KzAufschlag, Textanzeige dahinter
'2.0.11 11-05-01    wenn Avp geändert, dann KzAufschlag = 2 setzen
'2.0.10 11-04-19    '(nichtlagernd)' bei Aufruf Nichtlagerartikel, MesssageBoxen; CheckObDirektLieferant
'2.0.9  11-03-18    Hilfstaxe: Prüfung auf StammdatenPzn in VerfallBefuellen
'2.0.8  11-03-10    1009-756BA: Artikellisten - F5 (InterneStreichung): jetzt gleich richtig anzeigen (Spalte 16)
'                   1101-823BA: Sonderpreise - jetzt auch Listeneinlesen möglich
'                   1007-729JG: Erweiterung auf 50 Lagercodes
'2.0.7  11-03-01    Wenn Lagercode<>RowaLager und vorher =RowaLager, dann aus Lager.mdb entfernen
'2.0.6  11-02-24    Prog 17 (FlexKasse) in Lagerbewegungen eingebaut; 'Shuttle' in 'Automat' umgeändert
'2.0.5  11-02-09    PermanentInventur: zusätzlich jetzt auch der Lagercode eingebbar; eigener Laufkreis für jeden Lagercode
'2.0.4  10-08-02    Lagerbewegung: es wurden nur Prog 1+6 angezeigt, wieder auf korrekten Modus gesetzt
'2.0.3  10-07-24    Reorg Verfalldaten; Prüfung auf verfall.mdb für Verfalldatenkontrolle
'2.0.2  10-07-16    Neuer Karteireiter VerfallDaten: für Verfall.mdb
'2.0.1  10-05-11    Karteireiter VORRAT: auch negative Lagerstände, Automaten-Lagerstände editierbar
'2.0.0  10-04-14    NBNEU-Win7: neue DLL, SendKeys ersetzt durch Eigenumsetzung
'1.0.61 10-02-13    Spaltenbereiten bei Lagerbew.,NNEK ... NNEK Typ25
'1.0.60 10-01-04    Vorrat - Einzellager: jetzt das Handling mit den Byte-Werten in der DLL, deshalb hier unter Kommentar
'1.0.59 09-11-16    Vorrat - Automatenlager: EDIT gesperrt; Namensgebung für Auslagerungslisten
'1.0.58 09-11-03    Stammdatenspeichern: beim Neu Anlegen von Artikeln, ist flxStammdaten6(1) nicht ganz befüllt, beim Speichern abgefangen
'1.0.57 09-10-12    Auslagerungslisten abhängig von FistamKz 'q'
'1.0.56 09-09-22    Einbau 'Popup'
'1.0.55 09-09-03    Berücksichtigung 'q' für alle Zugriffe auf LagerDB; Prüfungen in LagerCheck auf Poslag, nur wenn in dem Lager überhaupt was eingetragen ist
'1.0.54 09-08-10    Einbau LagerDB; Adaption AuslagerungsListen
'1.0.53 09-08-03    Ausdruck PermanentInventur umgebaut: neue Spalten lt. Mail von OM
'1.0.52 09-05-27    Direkter Aufruf von PermanentInventur eingebaut: WinArt P
'1.0.51 09-05-27    Merkzettel: KundenNr eingeführt (DB,Anzeige, Ausdruck)
'1.0.50 09-05-26    ArtikelLöschen: jetzt nur noch Lieferungen der letzten 12 Monate in den Merkzettel stellen
'1.0.49 09-05-25    Anpassung an neues Fehlerhandling; Reorg Merkzettel: jetzt Prüfung ob F dabei
'1.0.48 09-05-12    Neuer Programmtyp für Lagerbewegung: 16 - Euromed
'1.0.47 09-03-27    Signatur (jetzt auch für Passworte ab 50 - op32test.dll), Start mit Karteireiter 1
'                   Ausdruck Infotexte: jetzt nur noch für Artikel drucken, die entweder in Stamm oder Taxe (gegen die 'falschen' Artikel am Beginn des Ausdrucks)
'1.0.46 09-01-20    Lagerbewegung: mit Strg+Shift+F9 - Lagerbewegung in Statistik speichern
'1.0.45 09-01-04    Neu: F7 permanent Inventur
'1.0.44 08-12-03    Neuer Programmtyp für Lagerbewegung: 15 - Corisamed
'1.0.43 08-11-19    'WinStat' nur aufrufen, #xxx im Matchcode, SonderPreis im Arbeitsbereich, sF9 in jeder Situation ok, Abfrage vor Erzeugung Merkzettel
'1.0.42 08-06-19    DruckeMerkzettel: Abfangen von F94 durch Prüfung IsNull(Bestelldatum)
'1.0.41 08-04-16    Hilfstaxe: nur Prüfung auf PhCare wenn (val(StammdatenPzn$)>0)  .. StammdatenBefuellen, StammdatenSpeichern
'1.0.40 07-11-06    machEtiketten: etik.KNr auf Integer angepasst
'1.0.39 07-11-06    flxstammdaten2(0) - NNEK: Spalte für Preis-Herkunft, Edit, Speichern; Preis-Herkunft als Text, ListBox-Edit
'1.0.38 07-08-23    KunBezug.MDB für PhCare
'1.0.37 07-05-02    Speichern des Erstellungsdatums von Listen in SysManag.ini
'1.0.36 07-04-30    Einbau Artikellisten-Auswahl/Speicherung; Aufruf mit Übergabe der auszuführenden Liste ...
'1.0.35 07-04-02    Änderung Taxe2Ast bei Aufruf Lauer-Siehe-Sätze (wegen F bei Zuzahlungen)
'                   FreiePzn: Algorithmus umgestellt (jetzt Nummern im Bereich 8000000-8390000 in D)
'1.0.34 07-01-31    Erweiterung auf 80 Benutzer (lagerbew)
'1.0.33 07-01-23    Aufschlagstabelle: Aufschlag jetzt double
'1.0.32 07-01-18    Stammdatenspeichern: bei einstelligen Meh (G) entstand Indexfehler6 bei ast.Indexreplace(1) wenn Meh rechtsbündig drinnenstand. Durch 'AlphaReplace' abgefangen.
'                   Kein Öffnen/Schliessen der Kundendaten mehr!
'1.0.31 07-01-02    ArtikelListen: Überschrift bei Umsatzwerten richtiggestellt (bisher fix 2005, 2006)
'1.0.30 06-12-18    ArtikelListen: Umsatzwerte der Jahre richtiggestellt (in HoleArtikelZeile)
'1.0.29 06-12-13    ArtikelLöschen: bei MakeMatchCode fehlte für D die VNr - deshalb 'Löschen nicht durchf. Bitte Reorg' - wenn in Freitext was eingetragen
'1.0.28 06-11-23    neg. Werte bei den Einzellagerplätzen; Neu in edit.frm: Ganzzahlig negativ (19);
'                   bei F2 Auf Lager nehmen: Sicherstellen dass danach Eingabe bei Name
'1.0.27 06-11-21    Anzeige/Edit/Speichern RowaUeberlagerKz bei Lagerdaten
'1.0.26 06-10-17    Reorg Stamm, Statistik, NNEK: Prüfung auf korrekte PZN
'1.0.25 06-08-21    Druck TeurerBilliger: wenn Hersteller, dann Auswahl Lieferant, Druck Lieferantenanschrift
'1.0.24 06-08-02    Artikelliste: mit F5 Int.Streichung; Druck TeurerBilliger: wenn Hersteller, dann kein d*BM
'1.0.23 06-08-01    lac2 (txtstammdaten(14)) editierbar (analog Warengruppen; nur wenn lagernd)
'1.0.22 06-06-28    SetMinMax (in op32test.dll)
'1.0.21 06-05-19    Reorg Hilfstaxe: Doppeltkontrolle
'1.0.20 06-04-28    HAP (HerstellerAbgabePreis) in D anzeigen; auch HAP-Spanne
'1.0.19 06-04-05    FAP für A: bei sF6 FAP-Tabelle, AlleKalk; Import; bei Preisen zus. FAP-Preis
'1.0.18 06-02-05    'Umsatzliste' bei Artikellisten; Teurer/Billiger werdende Artikel
'1.0.17 06-01-08    ProduktInfo: wenn Win95, dann inaktiv
'1.0.16 05-12-23    mnuArtikelInfo: damit auch 1.Karteireiter für Lagerartikel editierbar
'                   bei F2-Neu: WG 9, in D Rezzeichen P
'1.0.15 05-11-02    Einbau Reorg für Merkzettel.MDB, mittels CompactDatabase in op32test.dll; automat. bei OpenDatenbank
'1.0.14 05-10-29    Einbau ProduktInfo, Umbau Ermittlung AutIdem
'1.0.13 05-08-07    SonderPreise: F9 bei EinlesenSonderPreise: RecordCount bringt oft falsche Anzahl, abgeändert auf SQL-Statement
'1.0.12 05-07-06    Bestellen: jetzt Prüfung welche Preise genommen werden sollen (Taxe, Stamm)
'1.0.11 05-06-24    Überarbeiten InfoTexte (Holen/Edit/Speichern); passiert in DLL
'1.0.10 05-06-16    Wenn in astamm die MEH rechtsbündig war, dann kam F beim Speichern bei IndexReplace; behoben, indem beim Reorg die MEH linksbündig gemacht wird, damit ist OrgAlpha ok
'1.0.9  05-06-12    Für A - Einwieger: bei sF3 Bestellen PZN2 nehmen wie in WAMA; in Kasrteireiter1 - PZN in rechter Spalte: wenn dort Text, dann Auswahl für die zu suchende Menge
'1.0.8  05-06-07    Statistikfelder LLD, LLM wieder befüllen bei StammdatenSpeichern
'1.0.7  05-06-03    Für A: Feld 'Ablauf' immer freigeschalten (wenn Asatz>0)
'1.0.6  05-05-16    Bestellstatus: auch für WAMA-MDB; Ausdruck Artikellisten auch in Querformat möglich; - statt blank bei Statisitkliste
'                   sF6 in Merkzettel: druckt alle auf Lager genommenen Artikel, ev. löschen
'1.0.5  05-05-09    Merkzettel-Txt bei Aufruf mit Fokus, bei taste in Key txt nicht mehr befüllen
'                   ArtikelListen: MaxArtikelListeSize; nur Anzeige bis dahin; Ausdruck alle (aus Datei)
'1.0.4  05-04-26    Bei Anlegen aus Merkzettel wieder Lieferungen befüllen
'1.0.2  05-03-01    AE  Merkzettel; Einfügen EAN aus Taxe nur in D
'GS 24.08.04 DS nicht speichern, wenn zwischendurch verändert
'            ast.meh rechtsbündig, sonst Indexfehler in anderen Programmen

Public Const WINWAWI_INI = "\USER\WINWAWI.INI"
Public Const WAWI_DB = "wawidat.mdb"

Public Const LAGER_VK_PLÄTZE = 10000
Public Const LAGER_AUTOMAT = 10001
Public Const LAGER_FILIALE = 10002

Public Const MAX_LAGERCODES = 50
Public Const LAGERCODES_SECTION = "Lagercodes"

Public Const MAX_SIGNATUREN = 10
Public Const SIGNATUREN_SECTION = "Signaturen"
Type SignaturenStruct
    Taetigkeit As String * 20
    Aktiv As Byte
End Type
Public Signaturen(MAX_SIGNATUREN) As SignaturenStruct
Public AnzSignaturen%

Public KunBezugDB As Database
Public PhCareRec As Recordset
Public KunBezugDbOk%

Public KunBezugSQL%
Public KunBezugConn As New ADODB.Connection
Public PhCareAdoRec As New ADODB.Recordset


'Public AutIdemDB As Database
'Public AutIdemRec As Recordset
Public AutIdemDB As clsAutIdemDB
Public AutIdemRec As New ADODB.Recordset
Public AutIdemOk%


Public VerfallDB As Database
Public VerfallRec2 As Recordset
Public VerfallDbOk%

'Public CaveDB As Database
'Public CaveRec As Recordset
Public CaveOk%

'Public WawiDB As Database
'Public WawiRec As Recordset
'Public WawiParaRec As Recordset

Public MerkzettelDB As Database
Public MerkzettelDAORec As Recordset
Public MerkzettelParaRec As Recordset

Public LagerDB As Database
Public LagerRec As Recordset
Public LagerOk%

Public FapDB As Database
Public FapRec As Recordset
Public FapParaRec As Recordset

Public FabsErrf%
Public FabsRecno&

Public DruckSeite%
Public UserSection$
Public ActBenutzer%

Public ast As clsStamm
Public ass As clsStatistik
Public arttext As clsArttext
'Public taxe As clsTaxe
'Public lif As clsLieferanten
'Public lifzus As clsLiefZusatz
Public BESORGT As clsBesorgt
Public Merkzettel As clsMerkzettel
Public lager As clsLager
'Public lieftext As clsLieftext
Public para As clsOpPara
Public wpara As clsWinPara
Public RabTab As clsRabattTabellen
Public artstat As clsArtStatistik
Public MatchArt As clsMatchArtikelADO
Public MatchHilfsTaxe As clsMatchHilfsTaxeADO

Public ww As clsWawiDat
Public WawiMdb As clsWawiMdb
Public nnek As clsNNEK
Public hTaxe As clsHilfsTaxe

Public kund As clsKunden
Public kundzus As clsKundZusatz
Public kundText As clsKundText
Public kundBezug As clsKunBezug
Public kundVorlage As clsKundVorlagen

Public sqlop As clsSqlTools

Public lif As clsLieferanten
Public lifzus As clsLiefZusatz
Public lieftext As clsLieftext
Public Lieferanten As clsLieferantenDB
'Public LieferantenDB As Database
'Public LieferantenConn As New ADODB.Connection
'Public LieferantenComm As New ADODB.Command
Public LieferantenRec As New ADODB.Recordset
Public LieferantenzusatzRec As New ADODB.Recordset
Public AusnahmenRec As New ADODB.Recordset
Public RabattTabelleRec As New ADODB.Recordset
Public BmEkTabelleRec As New ADODB.Recordset
Public LieferantenDbOk%
    
'Public TaxeDB As Database
'Public TaxeRec As Recordset
Public taxeAdoDB As clsTaxeAdoDB
Public TaxeRec As New ADODB.Recordset
Public TaxeAdoDBok%

Public Artikel As clsArtikelDB
'Public ArtikelConn As New ADODB.Connection
'Public ArtikelComm As New ADODB.Command
Public ArtikelRec As New ADODB.Recordset
Public ArtikelInfoRec As New ADODB.Recordset
Public AbgabenRec As New ADODB.Recordset
Public LieferungenRec As New ADODB.Recordset
Public MerkzettelRec As New ADODB.Recordset
Public MerkzettelRec2 As New ADODB.Recordset
Public SonderPrRec As New ADODB.Recordset
'Public LieferantenzusatzRec As New ADODB.Recordset
'Public AusnahmenRec As New ADODB.Recordset
'Public RabattTabelleRec As New ADODB.Recordset
'Public BmEkTabelleRec As New ADODB.Recordset
Public ArtikelDbOk%
    
Public Hilfstaxe As clsHilfstaxeDB
Public HilfstaxeRec As New ADODB.Recordset

Public WawiDB As clsWawiDB
Public WawiRec As New ADODB.Recordset
Public WawiDBok%

Public fSamm As clsFaktSamm
Public fIdx As clsFaktIdx

Public PhCareMask As clsPhCmaske
Public LagerBew As clsLagerBewegung
Public LagerBewDB As clsLagerbewegungDB
Public ZusWv3 As clsZusWv3

Public EditModus%
Public EditErg%
Public EditTxt$
Public EditAnzGefunden%
Public EditGef%(49)

Public INI_DATEI As String

Public StammdatenPzn$
Public StammdatenModus%
Public StammdatenStart$
Public StammdatenWert#
Public StammdatenListe$

Public AufrufMitLief%

Public AnzDruckSpalten%
Public DruckSpalte() As DruckSpalteStruct
Public DruckFontSize%
Public AktDruckModus%

Public DruckTyp%

Public DruckKunde%(1)
Public DruckDatum%(1)
Public DruckBezugTyp$
Public DruckBezeichnung%
Public DruckKundenNr%

Public AktDruckNr%

Public IstVorlage%
Public VorlagenNr%
Public VorlagenName$

Public KundenBlattModus%

Public DruckParamName$

Public SQLStr$
Public lRecs&

Public LiefNamen$(250)
Public AnzLiefNamen%

Public Asatz&, Ssatz&, Tsatz&, Nsatz&, Hsatz&
Public ArtikelAusMerkzettel%

Public BezugTitel$, BezugKopfTxt$

Public XtypeModus%

Public KeinRowColChange%

Public VerfallAb%, VerfallBis%
Public VerfallTyp%
Public VerfallLager%
Public VerfallStreichung%

Public KontrollenModus%
Public KontrollenTyp%

Public IntegritaetModus%
Public IntegritaetReorg%

Public Rowa%
Public RowaLac$, RowaLacKuehl$

Public FortschrittAbbruch%
Public FortschrittModus%

Public SrcPzn$
Public SrcTxt$

Public EsvdaAufschläge#(6)
Public EsvdaNamen$(6)
Public EsvdaErg%

Public AltAsatz$
Public AltSsatz$

Public Lagercodes(MAX_LAGERCODES) As LagerCodeStruct
Public FixLagercodes(4) As LagerCodeStruct
Public AnzLagercodes%
Public AnzFixLagercodes%

Public SignaturBeiPoslag%

Public StartKarteiReiter%
Public MaxArtikelListeSize%

Public ProduktInfoOk%

Public TaxeDir$, VorabTaxeDir$

Public Type FapErstSatz
    ErstMax As Integer
    erstrest As String * 13
End Type
Public Type FapStruct
    pzn As String * 7
    fap As Double
End Type
Public fapErst As FapErstSatz
Public fap As FapStruct

Private Type FapParaErstSatz
    ErstMax As Integer
    erstrest As String * 30
End Type
Private Type FapParaStruct
    von As Double
    bis As Double
    Aufschlag As Double
    Typ As String * 1
    rest As String * 7
End Type
Dim fapParaErst As FapParaErstSatz
Dim FapPara As FapParaStruct

Public AktListenName$

Public frmAction As Form

Public OrgFontName$
Public ArtikelKonvAbbruch%

Public MerkzettelAktiv%

Dim ArtikelKonvStr$

Public DruckAuswahlErg%
Public DruckAuswahlTxt$
Public DruckFormat%, DruckCheckBox%
Public EXPORT_ID%

Public Gemuese%

Public KonvAbbruch%

'Public OldWinProc As Long
'Private x1 As Long, x2 As Long, Y1 As Long, Y2 As Long

Private Const DefErrModul = "WinArt.bas"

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
Dim i%, erg%, tmp%, ind%, t%, m%, j%, c%, sMax%, stInd%, CheckAufruf%, dHandle%
Dim h$, h2$, SQLStr$, DirRet$, FuDate$, CdInfoVer$, s$, pzn$, txt$, sErg$, Uebergabe$

'If (App.PrevInstance) Then End

'ChDrive "P"
'ChDrive "Z"

StammdatenPzn$ = ""
StammdatenModus% = 0
StammdatenStart$ = Format(0, "0000")
StammdatenWert = 0
StammdatenListe$ = ""

Uebergabe$ = Trim(Command$)
'Uebergabe$ = "H0310083"
If (Uebergabe$ <> "") Then
    Uebergabe$ = Uebergabe$ + " "
    ind% = InStr(Uebergabe$, " ")
    StammdatenPzn$ = Left$(Uebergabe$, ind% - 1)
    Uebergabe$ = Trim(Mid$(Uebergabe$, ind% + 1))
End If
If (Uebergabe$ <> "") Then
    Uebergabe$ = Uebergabe$ + " "
    ind% = InStr(Uebergabe$, " ")
    stInd% = Val(Left$(Uebergabe$, ind% - 1))
'    StammdatenModus% = stInd% Mod 10
    StammdatenStart$ = Format(stInd% \ 10, "0000")
    Uebergabe$ = Trim(Mid$(Uebergabe$, ind% + 1))
End If
If (Uebergabe$ <> "") Then
    Uebergabe$ = Uebergabe$ + " "
    ind% = InStr(Uebergabe$, " ")
    StammdatenWert# = xVal(Left$(Uebergabe$, ind% - 1))
End If

CheckAufruf = True
If (Left$(StammdatenPzn$, 1) = "H") Then
    StammdatenModus% = 3
    StammdatenStart$ = "0600"
    StammdatenPzn$ = Mid$(StammdatenPzn$, 2)
End If
If (StammdatenPzn$ = "LB") Then
    StammdatenListe$ = "LB"
    StammdatenPzn$ = ""
    CheckAufruf = False
End If
If (Left$(StammdatenPzn$, 1) = "L") Then
    StammdatenListe$ = Mid$(StammdatenPzn$, 2)
    StammdatenPzn$ = ""
End If
If (StammdatenPzn$ = "P") Then
    StammdatenListe$ = "P"
    StammdatenPzn$ = ""
    CheckAufruf = False
End If
If (StammdatenPzn$ = "M") Then
    StammdatenListe$ = "M"
    StammdatenPzn$ = ""
End If
If (StammdatenPzn$ = "REORG") Then
    StammdatenListe$ = "REORG"
    StammdatenPzn$ = ""
End If


If (CheckAufruf) And (App.PrevInstance) Then End

AufrufMitLief% = (StammdatenPzn$ <> "")

If (Dir$("fistam.dat") = "") Then ChDir "\user"
INI_DATEI = CurDir + "\winop.ini"

Set para = New clsOpPara
If (StammdatenListe$ = "REORG") Then
    para.Newline = (Val(StammdatenStart) > 0)
    
    dHandle% = FreeFile
    On Error Resume Next
    Open RTrim$("artikel.tax") For Random Access Read Write Lock Read Write As #dHandle% Len = 255
    If (Err) Then
'        s$ = "Die Datei ist noch geöffnet - Reorganisieren nicht möglich!"
'        Call MsgBox(s$, vbInformation)
        
        Dim SysMgr%
        SysMgr = FreeFile
        Open "SysMgr.err" For Append As #SysMgr
        Print #SysMgr, "Reorganisieren NICHT durchführbar;" + Str(Err.Number) + " (" + Err.Description + ") beim exklusiven Öffnen der Datei Artikel.tax"
        Close #SysMgr
        
        End
    End If
    Close #dHandle%
    
    On Error Resume Next
    Kill "artikel1.idx"
    Kill "astatis.idx"
    Kill "ew-taxe1.idx"
    On Error GoTo DefErr
End If


Set wpara = New clsWinPara
Load frmEndeDll
Call wpara.HoleWindowsParameter

'If (SqlInit = 0) Then
'    End
'End If
Set sqlop = New clsSqlTools
If (sqlop.SqlInit(True) = 0) Then
    End
End If



Call para.HoleFirmenStamm
If (InStr(para.Benutz, "@@@@@") > 0) Then
    Err.Raise 429
    End
End If

If (InStr(para.Benutz, "t") <= 0) Then
    Call MessageBox("Problem: Dieses Programm hat Ihre Apotheke nicht gekauft!", vbCritical)
    End
End If

CaveOk% = 0
'If (para.Land = "D") And (InStr(para.Benutz, "t") > 0) Then
If (InStr(para.Benutz, "p") > 0) Then
    CaveOk% = True
'    erg% = OpenCreateDBs
End If

Call para.AuslesenPdatei
Call para.EinlesenPersonal
Call para.HoleRezGeb

ActBenutzer% = HoleActBenutzer%

ProduktInfoOk% = (InStr(para.Benutz, "H") > 0)
If (ProduktInfoOk%) Then
    ProduktInfoOk% = (Dir(para.TaxeLw + ":\taxe\prodinfo.chm") <> "")
End If
If (ProduktInfoOk%) Then
    ProduktInfoOk% = (IsWin95 = 0)
End If
   

Set ast = New clsStamm
Set ass = New clsStatistik
Set arttext = New clsArttext
Set Artikel = New clsArtikelDB
'Set taxe = New clsTaxe
Set taxeAdoDB = New clsTaxeAdoDB
Set AutIdemDB = New clsAutIdemDB

Set lif = New clsLieferanten
Set lifzus = New clsLiefZusatz
Set Lieferanten = New clsLieferantenDB
Set BESORGT = New clsBesorgt
Set Merkzettel = New clsMerkzettel
Set lager = New clsLager
Set lieftext = New clsLieftext
'Set wpara = New clsWinPara
Set RabTab = New clsRabattTabellen
Set artstat = New clsArtStatistik

Set ww = New clsWawiDat
Set WawiMdb = New clsWawiMdb
Set WawiDB = New clsWawiDB
Set nnek = New clsNNEK
Set hTaxe = New clsHilfsTaxe
Set Hilfstaxe = New clsHilfstaxeDB

Set kund = New clsKunden
Set kundzus = New clsKundZusatz
Set kundText = New clsKundText
Set kundBezug = New clsKunBezug
Set kundVorlage = New clsKundVorlagen

Set fSamm = New clsFaktSamm
Set fIdx = New clsFaktIdx

Set PhCareMask = New clsPhCmaske
Set LagerBew = New clsLagerBewegung
Set LagerBewDB = New clsLagerbewegungDB
Set ZusWv3 = New clsZusWv3

'UserSection$ = "Computer" + Format(Val(para.user) Mod 10)
UserSection$ = "Computer" + Format(Val(para.User))

'Call wpara.HoleWindowsParameter
Call wpara.HoleGlobalIniWerte(UserSection$, INI_DATEI, "WinArt")

Call CheckRowa


'Call CheckIndex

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


'lif.OpenDatei
'lifzus.OpenDatei
'lieftext.OpenDatei
'LieferantenDbOk = 0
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


'ast.OpenDatei
'ass.OpenDatei
'arttext.OpenDatei
'hTaxe.OpenDatei ("RW")
'nnek.OpenDatei
'erg% = OpenCreateMerkzettelDB%

ArtikelDbOk = 0
If (Artikel.DBvorhanden) Then
    ArtikelDbOk = Artikel.OpenDB
    If (ArtikelDbOk) Then
        ArtikelDbOk = Hilfstaxe.OpenDB
    End If
Else
    erg = CreateArtikelDB
'    If (Artikel.SqlServerDB) Then
'        erg% = OpenCreateArtikelSQL%
'    Else
'        erg% = OpenCreateArtikelMDB%
'    End If
End If
If (ArtikelDbOk% = 0) Then
    End
End If

h = "BestellSperren"
SQLStr = "SELECT NAME FROM SYS.TABLES WHERE Name='" + h + "'"
FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr, 0)
If (ArtikelRec.EOF) Then
    SQLStr = "CREATE TABLE " + h + " ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", GültigAb  datetime"
    SQLStr = SQLStr + ", LöschKz  TinyInt"
    SQLStr = SQLStr + ")"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    SQLStr$ = "CREATE INDEX Pzn ON " + h + " (PZN,GültigAb)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

    Dim lRec2 As New ADODB.Recordset
    On Error Resume Next
    SQLStr = "SELECT c.name AS column_name, t.name AS type_name"
    SQLStr = SQLStr + " FROM sys.columns AS c"
    SQLStr = SQLStr + " JOIN sys.types AS t ON c.user_type_id=t.user_type_id"
    SQLStr = SQLStr + " WHERE c.object_id = OBJECT_ID('" + h + "')"
    SQLStr = SQLStr + " ORDER BY c.column_id;"
    lRec2.Open SQLStr, Artikel.ActiveConn
    Do
        If (lRec2.EOF) Then
            Exit Do
        End If

        h2 = UCase(lRec2!type_name)
        If (h2 = "CHAR") Or (h2 = "VARCHAR") Then
            SQLStr = "ALTER TABLE " + h + " ADD  DEFAULT '' FOR [" + lRec2!column_name + "]"
        Else
            SQLStr = "ALTER TABLE " + h + " ADD  DEFAULT ((0)) FOR [" + lRec2!column_name + "]"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
        
        lRec2.MoveNext
    Loop
    lRec2.Close
    Err.Clear
    On Error GoTo DefErr
End If

h = "Selbstangelegte"
SQLStr = "SELECT NAME FROM SYS.TABLES WHERE Name='" + h + "'"
FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr, 0)
If (ArtikelRec.EOF) Then
    SQLStr = "CREATE TABLE " + h + " ("
    SQLStr = SQLStr + "PZN  int PRIMARY KEY"
    SQLStr = SQLStr + ", Indikation VarChar(5)"
    SQLStr = SQLStr + ", ATCCode VarChar(7)"
    SQLStr = SQLStr + ")"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
'    Dim lRec2 As New ADODB.Recordset
    On Error Resume Next
    SQLStr = "SELECT c.name AS column_name, t.name AS type_name"
    SQLStr = SQLStr + " FROM sys.columns AS c"
    SQLStr = SQLStr + " JOIN sys.types AS t ON c.user_type_id=t.user_type_id"
    SQLStr = SQLStr + " WHERE c.object_id = OBJECT_ID('" + h + "')"
    SQLStr = SQLStr + " ORDER BY c.column_id;"
    lRec2.Open SQLStr, Artikel.ActiveConn
    Do
        If (lRec2.EOF) Then
            Exit Do
        End If

        h2 = UCase(lRec2!type_name)
        If (h2 = "CHAR") Or (h2 = "VARCHAR") Then
            SQLStr = "ALTER TABLE " + h + " ADD  DEFAULT '' FOR [" + lRec2!column_name + "]"
        Else
            SQLStr = "ALTER TABLE " + h + " ADD  DEFAULT ((0)) FOR [" + lRec2!column_name + "]"
        End If
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        
        lRec2.MoveNext
    Loop
    lRec2.Close
    Err.Clear
    On Error GoTo DefErr
End If

SQLStr = "UPDATE Artikel SET"
SQLStr = SQLStr + " TaraLager=" + CStr(0)
For i = 1 To 4
    SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "=" + CStr(0)
Next i
SQLStr = SQLStr + " WHERE (TaraLager<-50)"
Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

' SQL-Statement zum Prüfen auf Vorhandensein des Feldes
Dim sField$
sField = "BesorgerVorrat"
SQLStr = "SELECT * FROM Information_Schema.Columns WHERE " & "Table_Name LIKE '" & "Artikel" & "' AND " & "Column_Name LIKE '" & sField & "'"
FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr, 0)
If (FabsErrf <> 0) Then
    SQLStr = "ALTER TABLE Artikel ADD " + sField + " Int DEFAULT ((0))"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    SQLStr = "UPDATE Artikel SET " + sField + "=0"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
End If

If (UCase(StammdatenPzn$) = "GEMUESE") Then
    SQLStr = "UPDATE Artikel SET SortierName=Komprimiert"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    StammdatenPzn$ = ""
End If

AutIdemOk% = 0
'If (para.Land = "D") Then
'    h$ = para.TaxeLw + ":\taxe\autidem.mdb"
'    If (Dir$(h$) <> "") Then
'        AutIdemOk% = True
'        Set AutIdemDB = OpenDatabase(h$, False, True)
''        Set AutIdemRec = AutIdemDB.OpenRecordset("PznIndik", dbOpenTable)
'    End If
'End If
If (AutIdemDB.DBvorhanden) Then
    AutIdemOk = AutIdemDB.OpenDB
End If
    
VerfallDbOk% = 0
h$ = "verfall.mdb"
If (Dir$(h$) <> "") Then
    VerfallDbOk% = True
    Set VerfallDB = OpenDatabase(h$, False, False)

    SQLStr$ = "DELETE * FROM VerfallDaten WHERE Year(Verfall)>=2050"
    VerfallDB.Execute (SQLStr$)
End If
    
'CaveOk% = 0
'If (para.Land = "D") Then
'    h$ = "opcave.mdb"
'    If (Dir$(h$) <> "") Then
'        CaveOk% = True
'        Set CaveDB = OpenDatabase(h$, False, True)
'    End If
'End If

LagerOk% = OpenLagerDB%

'If (Dir(WAWI_DB) <> "") Then
'    Set WawiDB = WawiMdb.OpenDatenbank(WAWI_DB, False, False)
'    Set WawiRec = WawiDB.OpenRecordset("WawiDat", dbOpenTable)
'Else
'    ww.OpenDatei
'End If
WawiDBok = 0
If (WawiDB.DBvorhanden) Then
    WawiDBok = WawiDB.OpenDB
End If
If (WawiDBok% = 0) Then
    End
End If


'kund.OpenDatei
'kundzus.OpenDatei
'kundText.OpenDatei
'kundBezug.OpenDatei
'kundVorlage.OpenDatei
    
fSamm.OpenDatei
fIdx.OpenDatei

If (para.Land = "D") Then
    KunBezugDbOk% = True
Else
    KunBezugDbOk% = (Dir("KunBezug.mdb") <> "")
End If
If (KunBezugDbOk = 0) Then
    PhCareMask.OpenDatei ("RW")
End If

If (para.Land = "A") Then
    ZusWv3.OpenDatei
    Call HoleEsvdaAufschläge
End If

Call HoleIniLagercodes
Call HoleIniSignaturen

If (para.Land = "A") Then
    erg% = OpenCreateFAPDB%
End If

If (para.Newline) Then
    frmnlArtStamm.Show
Else
    frmArtStamm.Show
End If

'Call frmArtStamm.InitForm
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


On Error Resume Next
'MerkzettelDB.Close
LagerDB.Close
On Error GoTo DefErr

If (AutIdemOk%) Then
'    AutIdemDB.Close
    AutIdemDB.CloseDB
End If

If (VerfallDbOk%) Then
    VerfallDB.Close
End If

If (para.Land = "A") Then
    FapDB.Close
End If

'If (CaveOk%) Then
'    CaveDB.Close
'End If

If (ProduktInfoOk%) Then
    h$ = para.TaxeLw + ":\taxe\prodinfo.chm"
    lErg& = HtmlHelp(0, h$, HH_CLOSE_ALL, 0)
End If

If (ArtikelDbOk%) Then
    Artikel.CloseDB
Else
    ast.CloseDatei
    ass.CloseDatei
    arttext.CloseDatei
    nnek.CloseDatei
    hTaxe.CloseDatei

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
    lieftext.CloseDatei
End If

'If (Dir(WAWI_DB) <> "") Then
'    WawiDB.Close
'Else
'    ww.CloseDatei
'End If
If (WawiDBok%) Then
    WawiDB.CloseDB
End If

'kund.CloseDatei
'kundzus.CloseDatei
'kundText.CloseDatei
'kundBezug.CloseDatei
'kundVorlage.CloseDatei

fSamm.CloseDatei
fIdx.CloseDatei

If (KunBezugDbOk = 0) Then
    PhCareMask.CloseDatei
End If
    
If (para.Land = "A") Then
    ZusWv3.CloseDatei
End If


ast.FreeClass
ass.FreeClass
lif.FreeClass
lifzus.FreeClass
BESORGT.FreeClass
arttext.FreeClass
lieftext.FreeClass
RabTab.FreeClass

ww.FreeClass
nnek.FreeClass
hTaxe.FreeClass

kund.FreeClass
kundzus.FreeClass
kundText.FreeClass
kundBezug.FreeClass
kundVorlage.FreeClass

fSamm.FreeClass
fIdx.FreeClass

PhCareMask.FreeClass
LagerBew.FreeClass
ZusWv3.FreeClass

Set ast = Nothing
Set ass = Nothing
'Set taxe = Nothing
Set lif = Nothing
Set lifzus = Nothing
Set BESORGT = Nothing
Set Merkzettel = Nothing
Set lager = Nothing
Set arttext = Nothing
Set lieftext = Nothing
Set para = Nothing
Set wpara = Nothing
Set RabTab = Nothing
Set artstat = Nothing

Set ww = Nothing
Set WawiMdb = Nothing
Set nnek = Nothing
Set hTaxe = Nothing

Set kund = Nothing
Set kundzus = Nothing
Set kundText = Nothing
Set kundBezug = Nothing
Set kundVorlage = Nothing

Set fSamm = Nothing
Set fIdx = Nothing

Set PhCareMask = Nothing
Set LagerBew = Nothing
Set ZusWv3 = Nothing

Call frmAction.frmActionUnload
'End

Call DefErrPop
End Sub

Sub InitDruckZeile(Optional ZentrierX% = False)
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
Dim l&, he&, i%, pos%, X%, y%, GesBreite&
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
            X% = DruckSpalte(i%).StartX
        ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
            X% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
        Else
            X% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
        End If
        .CurrentX = X%
        Printer.Print h$;
    Next i%
    
    Printer.Print " "
    
    y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, y%)-(GesBreite&, y%)

    y% = Printer.CurrentY
    Printer.CurrentY = y% + 60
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
Dim l&, h&, y%
Dim s$

With Printer
    .Font.Bold = False
    .Font.Size = 12
    l& = .TextWidth(para.Fistam(0))
    h& = .TextHeight("A")
    
    .CurrentX = 0
    .CurrentY = .ScaleHeight - 2 * h& - 90
    y% = .CurrentY
    
'    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
'    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)

    Printer.Line (0, y%)-(.ScaleWidth, y% + 15)
    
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
Dim i%, ind%, X%
Dim h$, tx$

h$ = ZeilenText$

For i% = 0 To (AnzDruckSpalten% - 1)
    ind% = InStr(h$, vbTab)
    If (ind% <= 0) Then
        Exit For
    End If
    tx$ = Left$(h$, ind% - 1)
    h$ = Mid$(h$, ind% + 1)
    
    If (tx$ = Chr$(214)) Then
        Printer.Font.Name = "Symbol"
    End If
    
    If (DruckSpalte(i%).Ausrichtung = "L") Then
        X% = DruckSpalte(i%).StartX
    ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
        X% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)) / 2
    Else
        X% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)
    End If
    Printer.CurrentX = X%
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

Sub StartAnimation(hForm As Object, Optional text$ = "Aufgabe wird bearbeitet ...")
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
Dim y%

With hForm
    .MousePointer = vbHourglass
    .aniAnimation.Open "findfile.avi"
    .lblAnimation.Caption = text$
    
    With .picAnimationBack
        If (para.Newline) Then
'            hForm.aniAnimation.BackColor = RGB(200, 200, 200)
        
            .Height = hForm.aniAnimation.Top + hForm.aniAnimation.Height + 1200
            
            y = .Height - 600
            hForm.picAnimationBack.Line (0, y)-(.ScaleWidth, .ScaleHeight), RGB(177, 177, 177), BF
            Call wpara.FillGradient(hForm.picAnimationBack, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, y / Screen.TwipsPerPixelY, RGB(177, 177, 177), RGB(225, 225, 225))
        
            y = y - 300 * wpara.FaktorY
            .ForeColor = RGB(177, 177, 177)
            hForm.picAnimationBack.Line (15, y)-(.ScaleWidth - 15, y)
        End If
        
        .Left = (hForm.ScaleWidth - .Width) / 2
        .Top = (hForm.ScaleHeight - .Height) / 2
        .Visible = True
    End With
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
    If (LieferantenDbOk) Then
        SQLStr = "SELECT * FROM Lieferanten"
        'Set LieferantenRec = LieferantenDB.OpenRecordset(SQLStr$)
        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
        Do
            If (LieferantenRec.EOF) Then
                Exit Do
            End If
            
            h$ = CheckNullStr(LieferantenRec!kurz)
            h$ = Trim$(h$)
            If (h$ <> "") Then
                If (Asc(Left$(h$, 1)) >= 32) Then
        '            h$ = h$ + " (" + Mid$(Str$(i%), 2) + ")"
                    h$ = h$ + " (" + Mid$(Str$(LieferantenRec!LiefNr), 2) + ")"
                    .AddItem h$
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
                End If
            End If
        Next i%
    End If
    
    LiefNamen$(0) = ""
    j% = 1
    For i% = 0 To (.ListCount - 1)
        .ListIndex = i%
        LiefNamen$(j%) = RTrim$(.text)
        j% = j% + 1
    Next i%
    AnzLiefNamen% = j%
End With

Call DefErrPop
End Sub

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

Function IstKalkulierbar%(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IstKalkulierbar%")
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
Dim Aufschlag%, wg%, ret%
Dim SQLStr$, sAbgabe$

ret% = True

If (StammdatenPzn$ = "") Then
    IstKalkulierbar% = ret%
    Call DefErrPop: Exit Function
End If

If (para.Land = "A") Then
    If (pzn$ <> "9999999") Then
        ret% = False
        FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            ast.GetRecord (FabsRecno& + 1)
        Else
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
            'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            On Error Resume Next
            TaxeRec.Close
            Err.Clear
            On Error GoTo DefErr
            TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
            If (TaxeRec.EOF = False) Then
                FabsErrf = 0
                Call Taxe2ast(pzn$)
            End If
        End If

        If (FabsErrf% = 0) Then
            wg% = Val(ast.wg1)
            Aufschlag% = Val(ast.ka)
            
'            If (wg% <> 1) And (wg% <> 2) And (wg% <> 5) Then ret% = True
            If (wg% <> 1) And (wg% <> 2) Then ret% = True
            If (InStr(ast.kasz, "P") <> 0) Then ret% = True
            If (Aufschlag% = 9) Then ret% = True
            If (ast.Aep = 0) Or (ast.avp = 0) Then ret% = True
        End If
    End If
'    ret% = True 'Zwischenlösung
ElseIf (Val(pzn$) <> 9999999) Then
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
    'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    On Error Resume Next
    TaxeRec.Close
    Err.Clear
    On Error GoTo DefErr
    TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
    If (TaxeRec.EOF = False) Then
'        If (InStr("23", Chr$(TaxeRec!AbgabeBest)) = 0) And (TaxeRec!EK > 0) And (TaxeRec!VK > 0) Then ret% = False
        sAbgabe$ = "023478"
        If (InStr(sAbgabe$, Format(TaxeRec!AbgabeBest, "0")) = 0) And (TaxeRec!Ek > 0) And (TaxeRec!VK > 0) Then
            ret% = False
        End If
    End If
End If
 
IstKalkulierbar% = ret%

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
Dim l&, he&, i%, pos%, X%, y%, GesBreite&, KuNr%, ind%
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
                    X% = DruckSpalte(i%).StartX
                ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
                    X% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
                Else
                    X% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
                End If
                .CurrentX = X%
                Printer.Print h$;
            Next i%
            
            Printer.Print " "
            
            y% = Printer.CurrentY
            GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
            Printer.Line (DruckSpalte(0).StartX, y%)-(GesBreite&, y%)
        
            y% = Printer.CurrentY
            Printer.CurrentY = y% + 60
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
Dim i%, X%, y%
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
            X% = DruckSpalte(i%).StartX
        ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
            X% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
        Else
            X% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
        End If
        .CurrentX = X%
        Printer.Print h$;
    Next i%
    
    Printer.Print " "
    
    y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, y%)-(GesBreite&, y%)
    
    y% = Printer.CurrentY
    Printer.CurrentY = y% + 60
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
'Call WarteAufTaskEnde(TaskId&, frmArtStamm)

'AppActivate frmArtStamm.Caption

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

Sub ZeigeWinCave()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeWinCave")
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
Dim TaskId&
Dim s$

s$ = "0"
If (frmAction.tabStammdaten.Enabled) Then
    s$ = StammdatenPzn$
End If

TaskId& = Shell("WinCave.exe " + "0 " + s$ + " 1", vbNormalFocus)
Call WarteAufTaskEnde(TaskId&, frmAction)
AppActivate frmAction.Caption

Call DefErrPop
End Sub

Sub SpeicherLagerBewegung(pzn$, LagAlt%, LagNeu%, BenutzerNr%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherLagerBewegung")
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
Dim lRecs&
Dim Zeiger!, Groesse!, zeit!
Dim s$
Dim Lb1 As clsLagerBewegung

With LagerBew
    If (LagerBewDB.DBvorhanden) Then
        LagerBewDB.OpenDB
        
        .datum = iDate(Format(Now, "DDMMYY"))
        .zeit = Int(((Val(Left$(Time$, 2)) * 60! + Val(Mid$(Time$, 4, 2))) * 60! + Val(Right$(Time$, 2))) / 3!)
        .pzn = pzn$
        .LagAlt = LagAlt%
        .LagNeu = LagNeu%
        .User = Val(para.User)
        .prog = 3   'STAMA
        .pers = BenutzerNr% ' ActBenutzer%
    
        zeit! = .zeit * 3!
        s = sDate(.datum)
        s = Left(s, 2) + "." + Mid(s, 3, 2) + ".20" + Mid(s, 5, 2) + " " + Format(zeit! \ 3600!, "00") + ":" + Format((zeit! Mod 3600!) \ 60, "00")
        
        SQLStr = "INSERT INTO Lagerbewegungen (Pzn,Datum,LagAlt,LagNeu,Computer,Programm,Benutzer)"
        SQLStr = SQLStr + " VALUES (" + .pzn + ",'" + s + "'," + CStr(.LagAlt) + "," + CStr(.LagNeu) + "," + CStr(.User) + "," + CStr(.prog) + "," + CStr(.pers)
        SQLStr = SQLStr + ")"
        Call LagerBewDB.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        
        LagerBewDB.CloseDB
    Else
        .OpenDatei
            
        .datum = iDate(Format(Now, "DDMMYY"))
        .zeit = Int(((Val(Left$(Time$, 2)) * 60! + Val(Mid$(Time$, 4, 2))) * 60! + Val(Right$(Time$, 2))) / 3!)
        .pzn = pzn$
        .LagAlt = LagAlt%
        .LagNeu = LagNeu%
        .User = Val(para.User)
        .prog = 3   'STAMA
        .pers = BenutzerNr% ' ActBenutzer%
    
        .SatzLock (1)
        .GetRecord (1)
        Zeiger! = .erstzeiger
        Groesse! = .erstgroesse
        If (Groesse! <= 0.1) Then
            Groesse! = 100000!
            Zeiger! = 0!
        End If
        If (Zeiger! <= 0.1) Or (Zeiger! > 100000.1) Then Zeiger! = 0
        Zeiger! = Zeiger! + 1
        If (Zeiger! > Groesse!) Then Zeiger! = 1
        .PutRecord (Zeiger! + 1)
        .erstzeiger = Zeiger!
        .erstgroesse = Groesse!
        .PutRecord (1)
        .SatzUnLock (1)
        .CloseDatei
    End If
End With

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

Sub HoleEsvdaAufschläge()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleEsvdaAufschläge")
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
Dim i%, EsvdaAuf_ID%, X%
Dim h$, z$, AgNeu$, ret$

EsvdaNamen$(0) = "Applikationsmittel"
EsvdaNamen$(1) = "Verbandmaterialien"
EsvdaNamen$(2) = "Desinfektionsmittel"
EsvdaNamen$(3) = "Heilnahrung"
EsvdaNamen$(4) = "Moor- und Mineralprodukte"
EsvdaNamen$(5) = "Reagentien"
EsvdaNamen$(6) = "Sonstige"

For i% = 0 To 6
    EsvdaAufschläge#(i%) = 0#
Next i%

h$ = "EsvdaAuf.DAT"
If (Dir$(h$) <> "") Then
    EsvdaAuf_ID% = FreeFile
    Open h$ For Input As #EsvdaAuf_ID%
    For i% = 0 To 6
        If (EOF(EsvdaAuf_ID%)) Then
            Exit For
        End If
        Line Input #EsvdaAuf_ID%, z$
        EsvdaAufschläge#(i%) = xVal(z$)
    Next i%
    Close #EsvdaAuf_ID%
End If

Call DefErrPop
End Sub

Sub SpeicherEsvdaAufschläge()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherEsvdaAufschläge")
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
Dim i%, EsvdaAuf_ID%, X%
Dim h$, z$, AgNeu$, ret$

h$ = "EsvdaAuf.DAT"
EsvdaAuf_ID% = FreeFile
Open h$ For Output As #EsvdaAuf_ID%
For i% = 0 To 6
    Print #EsvdaAuf_ID%, Format(EsvdaAufschläge(i%), "0.00")
Next i%
Close #EsvdaAuf_ID%

Call DefErrPop
End Sub

Sub Ast2String(s$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Ast2String")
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

s$ = ast.abl + MKD(ast.Aep) + Chr$(ast.ArtGruppe) + MKD(ast.avp) + ast.gc + ast.herst + ast.ka + ast.kas + ast.kasz + MKD(ast.kp) + ast.kurz + ast.kz + ast.Lac
s$ = s$ + ast.lic + ast.meh + ast.meng + ast.meng2 + ast.mw + ast.pzn + ast.pzn2 + ast.rez + ast.vc + ast.Vnr + ast.wg + CStr(ast.zuza)

Call DefErrPop
End Sub
Sub Ass2String(s$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Ass2String")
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

s$ = MKI(ass.abl1) + MKI(ass.abl2)
For i% = 0 To 3
    s$ = s$ + Chr$(Abs(ass.akt(i%))) + Chr$(Abs(ass.Max(i%))) + Chr$(Abs(ass.min(i%))) + MKI(ass.quart(i%))
Next i%
s$ = s$ + MKI(ass.anlage) + MKI(ass.bm) + ass.ean + MKI(ass.flager) + MKI(ass.fmm) + MKI(ass.fplatz)
s$ = s$ + ass.halt + ass.Lac2 + MKI(ass.lag) + ass.lagbew + Chr(ass.Lief) + MKD(ass.lld)
For i% = 0 To 4
    s$ = s$ + MKI(ass.lldat(i%)) + MKI(ass.llief(i%)) + MKI(ass.llnm(i%)) + MKI(ass.llrm(i%))
Next i%
s$ = s$ + MKI(ass.llm) + MKI(ass.mm) + MKD(ass.opt) + MKI(ass.pk) + MKI(ass.poslag) + ass.pp + ass.pzn
s$ = s$ + MKI(ass.quarttag) + ass.rest + MKI(ass.tlager) + MKI(ass.tmm) + MKI(ass.tplatz) + MKI(ass.vbm)
For i% = 0 To 9
    s$ = s$ + MKI(ass.vkdat(i%)) + MKI(ass.vkmng(i%))
Next i%
For i% = 0 To 17
    s$ = s$ + MKI(ass.vkmmng(i%)) + MKI(ass.vkmon(i%))
Next i%
s$ = s$ + MKI(ass.vmm)
Call DefErrPop
End Sub

Sub HoleIniLagercodes()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniLagercodes")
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
Dim wert1$, h$, Key$

If (para.Land = "A") Then
    AnzFixLagercodes% = 3
    
    With FixLagercodes(0)
        .Code = "E"
        .Bezeichnung = "Kühlschrank (2° bis 8°C)"
    End With
    With FixLagercodes(1)
        .Code = "K"
        .Bezeichnung = "Kühl lagern (8° bis 15°C)"
    End With
    With FixLagercodes(2)
        .Code = "T"
        .Bezeichnung = "Tiefkühl (-15° bis 0°C)"
    End With
Else
    AnzFixLagercodes% = 5
    
    With FixLagercodes(0)
        .Code = "0"
        .Bezeichnung = "Keine Lagervorschrift"
    End With
    With FixLagercodes(1)
        .Code = "1"
        .Bezeichnung = "Lagerung bis 8°C"
    End With
    With FixLagercodes(2)
        .Code = "2"
        .Bezeichnung = "Lagerung bis 20°C"
    End With
    With FixLagercodes(3)
        .Code = "3"
        .Bezeichnung = "Lagerung bis 25°C"
    End With
    With FixLagercodes(4)
        .Code = "4"
        .Bezeichnung = "Kühlkette"
    End With
End If


INI_DATEI = CurDir + "\winop.ini"

j% = 0
For i% = 1 To MAX_LAGERCODES
    h$ = Space$(100)
    Key$ = "Lagercode" + Format(i%, "00")
    l& = GetPrivateProfileString(LAGERCODES_SECTION, Key$, " ", h$, 101, INI_DATEI)
    h$ = Trim$(Left$(h$, l&))
    If (Len(h$) <= 1) Then Exit For
    
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        wert1$ = Trim$(Left$(h$, ind% - 1))
        If (wert1$ <> "") Then
            With Lagercodes(j%)
                .Code = wert1$
                .Bezeichnung = Trim(Mid$(h$, ind% + 1))
            End With
            j% = j% + 1
        End If
    End If
Next i%
AnzLagercodes% = j%

Call DefErrPop
End Sub

Sub SpeicherIniLagercodes()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherIniLagercodes")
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

For i% = 1 To MAX_LAGERCODES
    If (i% <= AnzLagercodes) Then
        h$ = Lagercodes(i% - 1).Code
        h$ = h$ + "," + Trim$(Lagercodes(i% - 1).Bezeichnung)
    Else
        h$ = ""
    End If
    
    Key$ = "Lagercode" + Format(i%, "00")
    l& = WritePrivateProfileString(LAGERCODES_SECTION, Key$, h$, INI_DATEI)
Next i%

Call DefErrPop
End Sub

Sub HoleIniSignaturen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniSignaturen")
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
Dim wert1$, h$, Key$, Aktiv$


j% = 0
For i% = 1 To MAX_SIGNATUREN
    h$ = Space$(100)
    Key$ = "Signatur" + Format(i%, "00")
    l& = GetPrivateProfileString(SIGNATUREN_SECTION$, Key$, " ", h$, 101, INI_DATEI)
    h$ = Trim$(h$)
    If (Len(h$) <= 1) Then Exit For
    
    h$ = Left$(h$, Len(h$) - 1)
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        wert1$ = RTrim$(Left$(h$, ind% - 1))
        Aktiv$ = LTrim$(RTrim$(Mid$(h$, ind% + 1)))
        If (wert1$ <> "") Then
            Signaturen(j%).Taetigkeit = wert1$
            Signaturen(j%).Aktiv = Val(Aktiv$)
            j% = j% + 1
        End If
    End If
Next i%
AnzSignaturen% = j%

SignaturBeiPoslag% = 0
For i% = 0 To (AnzSignaturen% - 1)
    If (UCase(Trim(Signaturen(i%).Taetigkeit)) = "WINART POSLAG") Then
        SignaturBeiPoslag% = Signaturen(i%).Aktiv
        Exit For
    End If
Next i%

Call DefErrPop
End Sub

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
Dim j%, ret%, DbNeu%, Max%, OpenErg%, ErrNumber%, HatWinWawi%
Dim i&, l&, DateiMax&
Dim DbName$, h$, s$
Dim Td As TableDef
Dim idx As index
Dim fld As Field
Dim IxFld As Field

ret% = True
DbNeu% = False

HatWinWawi% = False
h$ = Space(255)
j% = GetPrivateProfileString("Allgemein", "WinWawi", "", h$, 255, "\USER\DP.INI")
If (j% > 0) Then
    HatWinWawi% = (Val(Left(h$, j%)) <> 0)
End If


DbName$ = Merkzettel.DateiName
On Error Resume Next
Err.Clear
Set MerkzettelDB = OpenDatabase(DbName$, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    s$ = "ACHTUNG:" + vbCrLf + vbCrLf
    s$ = s$ + "MERKZETTEL-Datenbank NICHT vorhanden!" + vbCrLf + vbCrLf
    s$ = s$ + " Falls Sie die Windows-Stammdaten erstmalig starten, bestätigen Sie bitte mit JA." + vbCrLf + vbCrLf
    s$ = s$ + " Ansonsten bestätigen Sie bitte mit NEIN und kontaktieren Sie bitte UMGEHEND die Hotline der Firma OPTIPHARM"
    If (MessageBox(s$, vbYesNo Or vbCritical Or vbDefaultButton2) = vbNo) Then
        Call DefErrPop: Exit Function
    End If

    DbNeu% = True
    If Dir(DbName$) <> "" Then Kill DbName$
    Set MerkzettelDB = CreateDatabase(DbName$, dbLangGeneral)

'Tabelle Merkzettel
    Set Td = MerkzettelDB.CreateTableDef("Merkzettel")

    Set fld = Td.CreateField("Pzn", dbText)
    fld.AllowZeroLength = False
    fld.Size = 7
    Td.Fields.Append fld

    Set fld = Td.CreateField("Txt", dbText)
    fld.AllowZeroLength = False
    fld.Size = 36
    Td.Fields.Append fld

    Set fld = Td.CreateField("BestellDatum", dbDate)
    Td.Fields.Append fld

    Set fld = Td.CreateField("LieferDatum", dbDate)
    Td.Fields.Append fld

    Set fld = Td.CreateField("Lief", dbInteger)
    Td.Fields.Append fld

    Set fld = Td.CreateField("Lm", dbInteger)
    Td.Fields.Append fld

    Set fld = Td.CreateField("Loesch", dbByte)
    Td.Fields.Append fld

    ' Indizes für Merkzettel
    Set idx = Td.CreateIndex()
    idx.Name = "Pzn"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("Pzn")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "Txt"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("Txt")
    idx.Fields.Append IxFld
    Set IxFld = idx.CreateField("Pzn")
    idx.Fields.Append IxFld
    Set IxFld = idx.CreateField("BestellDatum")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    MerkzettelDB.TableDefs.Append Td


'Tabelle Parameter
    Set Td = MerkzettelDB.CreateTableDef("Parameter")

    Set fld = Td.CreateField("Name", dbText)
    fld.AllowZeroLength = False
    fld.Size = 30
    Td.Fields.Append fld

    Set fld = Td.CreateField("Wert", dbInteger)
    Td.Fields.Append fld

    ' Indizes für Parameter
    Set idx = Td.CreateIndex()
    idx.Name = "Name"
    idx.Primary = True
    idx.Unique = False
    Set IxFld = idx.CreateField("Name")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    MerkzettelDB.TableDefs.Append Td
End If
MerkzettelDB.Close
On Error GoTo DefErr

OpenErg% = Merkzettel.OpenDatenbank("", False, False, MerkzettelDB)
Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
Set MerkzettelParaRec = MerkzettelDB.OpenRecordset("Parameter", dbOpenTable)
MerkzettelParaRec.index = "Name"

On Error Resume Next
l& = MerkzettelDAORec!KuNr
If (Err.Number = 3265) Then
    MerkzettelDAORec.Close
    Err.Clear
    Set Td = MerkzettelDB.TableDefs("Merkzettel")
    Set fld = Td.CreateField("KuNr", dbLong)
    Td.Fields.Append fld
    Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
End If
Err.Clear
On Error GoTo DefErr

If (DbNeu%) Or (HatWinWawi% = 0) Then
    BESORGT.OpenDatei

    DateiMax& = (BESORGT.DateiLen / BESORGT.RecordLen) - 1
    For i& = 1 To DateiMax&
        BESORGT.GetRecord (i& + 1)
        If (InStr("* ", BESORGT.Flag) > 0) And (BESORGT.dat > 0) Then
            MerkzettelDAORec.AddNew

            MerkzettelDAORec!pzn = BESORGT.pzn
            MerkzettelDAORec!txt = BESORGT.text
            MerkzettelDAORec!BestellDatum = MakeDateStr$(BESORGT.dat)

            If (BESORGT.dt > 0) Then
                MerkzettelDAORec!LieferDatum = MakeDateStr$(BESORGT.dt)
            Else
                MerkzettelDAORec!LieferDatum = "01.01.1980"
            End If

            MerkzettelDAORec!Lief = BESORGT.Lief
            MerkzettelDAORec!lm = BESORGT.lm

            MerkzettelDAORec!loesch = 0

            MerkzettelDAORec.Update

            BESORGT.Flag = "#"
            BESORGT.PutRecord (i& + 1)
        End If
    Next i&

    BESORGT.CloseDatei
End If

OpenCreateMerkzettelDB% = ret%

Call DefErrPop
End Function

Function OpenCreateFAPDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenCreateFAPDB%")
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
Dim j%, ret%, DbNeu%, ParaOk%, Max%, OpenErg%, ErrNumber%, FAP_PZN%, FAP_PARA%, iTyp%
Dim dFap#, dVon#, dBis#, dAufschlag#
Dim i&, DateiMax&
Dim DbName$, h$
Dim Td As TableDef
Dim idx As index
Dim fld As Field
Dim IxFld As Field


ret% = True
DbNeu% = False

DbName$ = "fap.mdb"
On Error Resume Next
Err.Clear
Set FapDB = OpenDatabase(DbName$, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    DbNeu% = True

    If Dir(DbName$) <> "" Then Kill DbName$
    Set FapDB = CreateDatabase(DbName$, dbLangGeneral)

'Tabelle FAP
    Set Td = FapDB.CreateTableDef("FAP")

    Set fld = Td.CreateField("Pzn", dbText)
    fld.AllowZeroLength = False
    fld.Size = 7
    Td.Fields.Append fld

    Set fld = Td.CreateField("Fap", dbDouble)
    Td.Fields.Append fld

    ' Indizes für FAP
    Set idx = Td.CreateIndex()
    idx.Name = "Pzn"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("Pzn")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    FapDB.TableDefs.Append Td


'Tabelle Parameter
    Set Td = FapDB.CreateTableDef("Parameter")

    Set fld = Td.CreateField("Bis", dbDouble)
    Td.Fields.Append fld

    Set fld = Td.CreateField("Aufschlag", dbDouble)
    Td.Fields.Append fld

    Set fld = Td.CreateField("Typ", dbByte)
    Td.Fields.Append fld

    ' Indizes für Parameter
    Set idx = Td.CreateIndex()
    idx.Name = "Bis"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("Bis")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    FapDB.TableDefs.Append Td
End If
'FapDB.Close

Set FapRec = FapDB.OpenRecordset("FAP", dbOpenTable)
FapRec.index = "Pzn"
Set FapParaRec = FapDB.OpenRecordset("Parameter", dbOpenTable)
FapParaRec.index = "Bis"

If (DbNeu%) Then
    If (Dir("fappzn.dat") <> "") Then
        FAP_PZN% = FileOpen("fappzn.dat", "R")
        
        Get #FAP_PZN%, , fapErst
        DateiMax& = fapErst.ErstMax
        For i& = 1 To DateiMax&
            Get #FAP_PZN%, , fap
            
            dFap# = fap.fap
            Call DxToIEEEd(dFap#)
            
            If (dFap# > 0) Then
                FapRec.AddNew
                FapRec!pzn = fap.pzn
                FapRec!fap = dFap#
                FapRec.Update
            End If
        Next i&
        
        Close #FAP_PZN%
    End If

    ParaOk% = 0
    If (Dir("faptab.dat") <> "") Then
        FAP_PARA% = FileOpen("faptab.dat", "R")
        
        Get #FAP_PARA%, , fapParaErst
        DateiMax& = fapParaErst.ErstMax
        If (DateiMax& > 50) Then
            DateiMax& = 50
        End If
        For i& = 1 To DateiMax&
            Get #FAP_PARA%, , FapPara
            
            dVon# = FapPara.von
            Call DxToIEEEd(dVon#)
            dBis# = FapPara.bis
            Call DxToIEEEd(dBis#)
            dAufschlag# = FapPara.Aufschlag
            Call DxToIEEEd(dAufschlag#)
            iTyp% = InStr("ASF", FapPara.Typ)
            If (iTyp% = 0) Then
                iTyp% = 1
            End If
            If (dVon# >= 0) And (dBis# >= 0) And (dVon# < dBis#) Then
                ParaOk% = True
                
                FapParaRec.AddNew
                FapParaRec!bis = FNX(dBis#)
                FapParaRec!Aufschlag = FNX(dAufschlag#)
                FapParaRec!Typ = iTyp%
                FapParaRec.Update
            End If
        Next i&
        
        Close #FAP_PARA%
    End If
    
    If (ParaOk% = 0) Then
        FapParaRec.AddNew
        FapParaRec!bis = 83.33
        FapParaRec!Aufschlag = 20
        FapParaRec!Typ = 3
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 84.74
        FapParaRec!Aufschlag = 100
        FapParaRec!Typ = 2
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 166.67
        FapParaRec!Aufschlag = 18
        FapParaRec!Typ = 3
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 169.54
        FapParaRec!Aufschlag = 196.67
        FapParaRec!Typ = 2
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 333.33
        FapParaRec!Aufschlag = 16
        FapParaRec!Typ = 3
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 339.18
        FapParaRec!Aufschlag = 386.66
        FapParaRec!Typ = 2
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 1250
        FapParaRec!Aufschlag = 14
        FapParaRec!Typ = 3
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 1272.32
        FapParaRec!Aufschlag = 1425!
        FapParaRec!Typ = 2
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 2500
        FapParaRec!Aufschlag = 12
        FapParaRec!Typ = 3
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 2545.45
        FapParaRec!Aufschlag = 2800
        FapParaRec!Typ = 2
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 4500
        FapParaRec!Aufschlag = 10
        FapParaRec!Typ = 3
        FapParaRec.Update

        FapParaRec.AddNew
        FapParaRec!bis = 99999
        FapParaRec!Aufschlag = 450
        FapParaRec!Typ = 1
        FapParaRec.Update
    End If

End If

OpenCreateFAPDB% = ret%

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
        

'Sub CheckIndex()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("CheckIndex")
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
'Dim INDCHECK%
'Dim AltRecno&
'Dim AltKey$
'
'INDCHECK% = FileOpen("indcheck.dat", "O")
'
'FabsErrf% = ast.IndexFirst(1, FabsRecno&)
'Do
'    If (FabsErrf% <> 0) Then
'        Exit Do
'    End If
'
'    AltRecno& = FabsRecno&
'    AltKey$ = GetLastKey(38)
'    Print #INDCHECK%, AltKey$
'
'    FabsErrf% = ast.IndexNext(1, AltRecno&, AltKey$, FabsRecno&)
'Loop
'
'Call DefErrPop
'End Sub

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

Function HatProduktInfo%(tRec As ADODB.Recordset)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HatProduktInfo%")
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
Dim ret%, dummy%

ret% = ProduktInfoOk%
If (ret%) Then
    ret% = (Dir(para.TaxeLw + ":\taxe\prodinfo.chm") <> "")
End If
If (ret%) Then
    On Error Resume Next
    dummy% = tRec!BeratKz
    ret% = (Err.Number = 0)
    On Error GoTo DefErr
End If
If (ret%) Then
    ret% = CheckNullInt(tRec!BeratKz)
End If

HatProduktInfo% = ret%

Call DefErrPop
End Function
            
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

Function GibtsOpAutIdem%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GibtsOpAutIdem%")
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
Dim i%, ret%, ok%, ind%, tmp%
Dim h$, h2$, SQLStr$, OrgPznIndik$, PznIndik$
Dim iRec As New ADODB.Recordset
        
ret% = False

SQLStr$ = "SELECT * FROM TAXE WHERE IDENTGRUPPE = " + Str$(TaxeRec!IdentGruppe)
SQLStr$ = SQLStr$ + " and Menge = '" + TaxeRec!menge + "' And Einheit = '" + TaxeRec!einheit + "'"
If (para.Land = "D") Then
    SQLStr$ = SQLStr$ + " and Festbetrag = " + Str$(TaxeRec!FESTBETRAG)
End If
SQLStr$ = SQLStr$ + " ORDER BY VK"
'Set iRec = TaxeDB.OpenRecordset(SQLStr$)
On Error Resume Next
iRec.Close
Err.Clear
On Error GoTo DefErr
iRec.Open SQLStr, taxeAdoDB.ActiveConn
If Not (iRec.EOF) Then
    iRec.MoveLast
End If
If (iRec.RecordCount > 1) Then
    iRec.MoveFirst
    OrgPznIndik$ = GetPznIndik(TaxeRec!pzn)
    If (OrgPznIndik$ = "") Then
        ret% = True
    Else
        iRec.MoveFirst
        Do
            If (iRec.EOF) Then
                Exit Do
            End If
            
            If (iRec!pzn <> TaxeRec!pzn) Then
                PznIndik$ = GetPznIndik(iRec!pzn)
                If (PznIndik$ <> "") Then
                    PznIndik$ = "," + PznIndik$
                End If
                
                ok% = True
                h$ = OrgPznIndik$
                Do
                    ind% = InStr(h$, ",")
                    If (ind% = 0) Then
                        Exit Do
                    Else
                        h2$ = "," + Left$(h$, ind%)
                        h$ = Mid$(h$, ind% + 1)
                        If (InStr(PznIndik$, h2$) = 0) Then
                            ok% = 0
                            Exit Do
                        End If
                    End If
                Loop
                If (ok%) Then
                    ret% = True
                    Exit Do
                End If
            End If
            
            iRec.MoveNext
        Loop
    End If
End If

GibtsOpAutIdem% = ret%
       
Call DefErrPop
End Function

Function GetPznIndik$(pzn&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetPznIndik$")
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
Dim ret$, SQLStr$
Dim iRec As New ADODB.Recordset

ret$ = ""
    
SQLStr$ = "SELECT * FROM PZNINDIK WHERE PZN = " + Str$(pzn&)
SQLStr$ = SQLStr$ + " ORDER BY INDIKBEREICHNR"
'Set iRec = AutIdemDB.OpenRecordset(SQLStr$)
iRec.Open SQLStr, AutIdemDB.ActiveConn
Do
    If (iRec.EOF) Then
        Exit Do
    End If
    
    ret$ = ret$ + Format(iRec!IndikbereichNr, "0") + ","
    
    iRec.MoveNext
Loop
iRec.Close
'If (ret$ <> "") Then
'    ret$ = ret$ + ","
'End If

GetPznIndik$ = ret$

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
Dim DbName$, s$

ret% = 0

If (InStr(para.Benutz, "q") > 0) Then
    DbName$ = lager.DateiName
    On Error Resume Next
    Err.Clear
    Set LagerDB = OpenDatabase(DbName$, False, False)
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
    
    OpenErg% = lager.OpenDatenbank("", False, False, LagerDB)
    Set LagerRec = LagerDB.OpenRecordset("Lager", dbOpenTable)
    ret = True
End If

OpenLagerDB% = ret%

Call DefErrPop
End Function

Sub CheckObDirektLief()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckObDirektLief")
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
Dim i%, ind%, SollLief%
Dim SollHerst$, h$

Call StartAnimation(frmAction, "Prüfung auf Direktlieferanten ...")

SollLief% = 0
SollHerst = Trim(frmAction.txtStammdaten(2).text)
If (Trim(SollHerst) <> "") Then
    SQLStr$ = "SELECT * FROM Artikel WHERE HerstellerKB = '" + SqlString(SollHerst) + "'"
    SQLStr = SQLStr + " AND LagerKz<>0"
    On Error Resume Next
    ArtikelRec.Close
    Err.Clear
    On Error GoTo DefErr
    ArtikelRec.Open SQLStr, Artikel.ActiveConn
    Do
        If (ArtikelRec.EOF) Then
            Exit Do
        End If
        
        If (ArtikelRec!Lief > 0) Then
            SollLief = ArtikelRec!Lief
            Exit Do
        End If
        
        ArtikelRec.MoveNext
    Loop
    ArtikelRec.Close
    
'    ast.GetFirstRecord
'    For i% = 1 To ast.ErstMax
'        ast.GetRecord (i% + 1)
'
'        If (ast.herst = SollHerst) Then
'            FabsErrf% = ass.IndexSearch(0, ast.pzn, FabsRecno&)
'            If (FabsErrf% = 0) Then
'                ass.GetRecord (FabsRecno& + 1)
'                If (ass.Lief > 0) Then
'                    SollLief = ass.Lief
'                    Exit For
'                End If
'            End If
'        End If
'    Next i
End If

Call StopAnimation(frmAction)
       
If (SollLief > 0) Then
    h$ = Format(SollLief, "0")
    ind% = -1
    With frmAction.cboStammdaten3(1)
        h$ = "(" + h$ + ")"
        For i% = 0 To (.ListCount - 1)
            If (InStr(.List(i%), h$) > 0) Then
                ind% = i%
                Exit For
            End If
        Next i%
    
        If (ind >= 0) Then
            h$ = "Andere Artikel dieses Herstellers " + SollHerst + vbCrLf
            h$ = h$ + " sind dem Direktlieferanten " + .List(ind%) + " zugeordnet." + vbCrLf + vbCrLf
            h$ = h$ + "Auch diesen Artikel zuordnen?"
            If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton2) = vbYes) Then
                h$ = Format(SollLief, "0")
                frmAction.txtStammdaten3(12).text = h$
                .ListIndex = ind%
            End If
        End If
    End With
End If
    
Call DefErrPop
End Sub

Function CreateArtikelDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CreateArtikelDB%")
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
Dim i%, ret%, DbOk%, KonvertAusDOS%
Dim ErrNumber&, lRecs&
Dim h$, h2$, s$, DbName$

Dim DB As Database
Dim Td As TableDef
Dim idx As index
Dim fld As Field
Dim IxFld As Field
Dim lRec2 As New ADODB.Recordset

ret% = True

'DBname$ = Artikel.DateiBezeichnung
'DbOk = SqlCheckDatabase(DBname)
'If (DbOk) Then
'    h = SqlConnectionstring(1)
'    ArtikelConn.ConnectionString = Left(h, Len(h) - 1) + DBname + "; Data Source=" + SqlServer
'    h = Left(h, Len(h) - 1) + DBname + "; Data Source=" + SqlServer
'    OpenCreateArtikelSQL% = Artikel.OpenDatenbank("", ArtikelConn)
'    ArtikelComm.ActiveConnection = ArtikelConn
'    OpenCreateArtikelSQL = True
'    Call DefErrPop: Exit Function
'End If

KonvertAusDOS = True
h2 = "DOS"
If (Artikel.SqlServerDB) Then
    If (Dir(Artikel.DateiName) <> "") Then
        h2 = "ACCESS"
        KonvertAusDOS = 0
    End If
End If

s$ = "ACHTUNG:" + vbCrLf + vbCrLf
s$ = s$ + "ARTIKEL-Datenbank NICHT vorhanden!" + vbCrLf + vbCrLf
s$ = s$ + " Falls Sie die vorhandenen " + h2 + "-Artikeldaten konvertieren wollen, bestätigen Sie bitte mit JA." + vbCrLf + vbCrLf
s$ = s$ + " Ansonsten bestätigen Sie bitte mit NEIN und kontaktieren Sie bitte UMGEHEND die Hotline der Firma OPTIPHARM"
If (MessageBox(s$, vbYesNo Or vbCritical Or vbDefaultButton2) = vbNo) Then
    CreateArtikelDB = 0
    Call DefErrPop: Exit Function
End If

Load frmArtikelKonv
frmArtikelKonv.Show
frmArtikelKonv.picStatus.Cls

Dim erg%
s = Artikel.DateiBezeichnung
erg = sqlop.SqlCreateDatabase(s, s)
If (erg) Then
    s = Hilfstaxe.DateiBezeichnung
    erg = sqlop.SqlCreateDatabase(s, s)
End If
If (erg) Then
    If (sqlop.SqlInit(True) = 0) Then
        End
    End If
    Call Artikel.DBvorhanden
    Call Hilfstaxe.DBvorhanden
End If

If (Artikel.SqlServerDB) Then
    With frmArtikelKonv.picStatus
        .CurrentY = .CurrentY + 150
        ArtikelKonvStr = "Erzeugen der SQL-Datenbank"
        .CurrentX = 450
        frmArtikelKonv.picStatus.Print ArtikelKonvStr;
        DoEvents
    End With
    
'    Artikel.CreateDB
    Artikel.OpenDB (False)
    
    'Tabelle Artikel
    ''''''''''
    SQLStr = "CREATE TABLE Artikel ("

    SQLStr = SQLStr + "LagerKz TinyInt"
    
    SQLStr = SQLStr + ", PZN  int  PRIMARY KEY"
    SQLStr = SQLStr + ", Name  VarChar(48)"
    SQLStr = SQLStr + ", Menge  VarChar(7)"
    SQLStr = SQLStr + ", Einheit  VarChar(2)"
    SQLStr = SQLStr + ", EK  decimal(10,2)"
    SQLStr = SQLStr + ", KP  decimal(10,2)"
    SQLStr = SQLStr + ", VK  decimal(10,2)"
    SQLStr = SQLStr + ", MWST  char(1)"
    SQLStr = SQLStr + ", KzAufschlag char(1)"
    
    SQLStr = SQLStr + ", SortierName  VarChar(48)"
    SQLStr = SQLStr + ", Komprimiert  VarChar(48)"
    
    SQLStr = SQLStr + ", HerstellerKB  VarChar(5)"
    SQLStr = SQLStr + ", Lic  char(1)"
    SQLStr = SQLStr + ", VC  char(1)"
    SQLStr = SQLStr + ", GC  VarChar(2)"
    SQLStr = SQLStr + ", Lac  char(1)"
    SQLStr = SQLStr + ", Rez  VarChar(2)"
    SQLStr = SQLStr + ", Kas  VarChar(3)"
    SQLStr = SQLStr + ", Kasz  VarChar(2)"
    SQLStr = SQLStr + ", VNr  VarChar(10)"
    SQLStr = SQLStr + ", Kz  char(1)"
    SQLStr = SQLStr + ", Abl  char(1)"
    SQLStr = SQLStr + ", WG  int"
    SQLStr = SQLStr + ", Zuza  int"
    
    SQLStr = SQLStr + ", Poslag  int"
    SQLStr = SQLStr + ", OptBM  decimal(10,1)"
    SQLStr = SQLStr + ", Lief  int"    'SmallInt"
    SQLStr = SQLStr + ", BM  int"
    SQLStr = SQLStr + ", MM  int"
    SQLStr = SQLStr + ", vBM  int"
    SQLStr = SQLStr + ", vMM  int"
    SQLStr = SQLStr + ", halt char(1)"
    SQLStr = SQLStr + ", LetztLieferDatum  datetime"
    SQLStr = SQLStr + ", LetztLieferMenge  int"
    SQLStr = SQLStr + ", AblaufDatum1  datetime"
    SQLStr = SQLStr + ", AblaufDatum2  datetime"
    SQLStr = SQLStr + ", Lag  int"
    SQLStr = SQLStr + ", pp char(1)"
    SQLStr = SQLStr + ", Ean  char(13)"
    SQLStr = SQLStr + ", AnlageDatum  datetime"
    SQLStr = SQLStr + ", TaraPlatz  int"
    SQLStr = SQLStr + ", TaraLager  int"
    SQLStr = SQLStr + ", TaraMM  int"
    SQLStr = SQLStr + ", FilialePlatz  int"
    SQLStr = SQLStr + ", FilialeLager  int"
    SQLStr = SQLStr + ", FilialeMM  int"
    SQLStr = SQLStr + ", Pk  int"
    SQLStr = SQLStr + ", LagerBew char(1)"
    SQLStr = SQLStr + ", Lac2  char(1)"
    SQLStr = SQLStr + ", RowaÜberlagerKz char(1)"
    
    For i = 1 To 4
        SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "  int"
        SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "  int"
        SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "  int"
    Next i
    
    SQLStr = SQLStr + ", ArtGruppe  SmallInt"
    SQLStr = SQLStr + ", PZN2  int"
    SQLStr = SQLStr + ", Menge2  VarChar(5)"
    SQLStr = SQLStr + ", Kontrolle char(2)"

    SQLStr = SQLStr + ", NGrösse  VarChar(2)"
    SQLStr = SQLStr + ", StdMenge  int"
    SQLStr = SQLStr + ", Zuzahlung  VarChar(7)"
    
    SQLStr = SQLStr + ", WG1  char(1)"
    SQLStr = SQLStr + ", WG2  char(1)"
    SQLStr = SQLStr + ", Lief2  int"    'SmallInt"
    
    SQLStr = SQLStr + ")"
'    ArtikelComm.CommandText = SQLStr$
'    ArtikelComm.CommandTimeout = 120
'    ArtikelComm.Execute
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

    For i = 1 To 4
        Select Case i
            Case 1
                SQLStr$ = "CREATE INDEX KOMPRIMIERT ON Artikel(Komprimiert,SortierName)"
            Case 2
                SQLStr$ = "CREATE INDEX NAME ON Artikel(SortierName)"
            Case 3
'                SQLStr$ = "CREATE INDEX MATCHCODE ON Artikel(MatchCode,Menge,HerstellerKB)"
                SQLStr$ = "CREATE INDEX HERSTELLER ON Artikel(HerstellerKB)"
            Case 4
                SQLStr$ = "CREATE INDEX BARCODE ON Artikel(Ean)"
        End Select
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    Next i

    
    SQLStr = "CREATE TABLE Abgaben ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", Datum  datetime"
    SQLStr = SQLStr + ", AbgabeMenge  int"
    SQLStr = SQLStr + ", Link  int"
    SQLStr = SQLStr + ", LöschKz  TinyInt"
    SQLStr = SQLStr + ")"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    SQLStr$ = "CREATE INDEX Pzn ON Abgaben(PZN,Datum)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)


    SQLStr = "CREATE TABLE Lieferungen ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", BelegDatum  datetime"
    SQLStr = SQLStr + ", LiefNr int"
    SQLStr = SQLStr + ", LM  int"
    SQLStr = SQLStr + ", RM  int"
    SQLStr = SQLStr + ", NR  int"
    SQLStr = SQLStr + ", RetMenge  int"
    SQLStr = SQLStr + ", Art  SmallInt"
    SQLStr = SQLStr + ", NNAEP  decimal(10,2)"
    SQLStr = SQLStr + ", Beleg  VarChar(10)"
    SQLStr = SQLStr + ", KuNr int"
    SQLStr = SQLStr + ")"
    
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    SQLStr$ = "CREATE INDEX Pzn ON Lieferungen(PZN,BelegDatum)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    
    'Tabelle ArtikelInfo
    ''''''''''
    SQLStr = "CREATE TABLE ArtikelInfo ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", Pzn int NOT NULL"
    SQLStr = SQLStr + ", LaufNr int NOT NULL"
    SQLStr = SQLStr + ", TextZeile char(60) NOT NULL"
    SQLStr = SQLStr + ")"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

'    SQLStr = "ALTER TABLE LieferantenInfo ADD PRIMARY KEY (Id);"
''    SQLStr = "CREATE INDEX Id on LieferantenInfo (Id)"
'    LieferantenDB.Execute (SQLStr)
'    DBEngine.Idle dbRefreshCache

    SQLStr = "CREATE INDEX Pzn on ArtikelInfo (Pzn, LaufNr)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    
    SQLStr = "CREATE TABLE SonderPreise ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", GültigAb  datetime"
    SQLStr = SQLStr + ", GültigBis  datetime"
    SQLStr = SQLStr + ", AuswahlKz  VarChar(20)"
    SQLStr = SQLStr + ", SonderPreis  decimal(10,2)"
    SQLStr = SQLStr + ", LöschKz  TinyInt"
    SQLStr = SQLStr + ")"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    SQLStr$ = "CREATE INDEX Pzn ON SonderPreise(PZN,GültigAb)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)


    
    On Error Resume Next
    SQLStr = "SELECT * FROM sys.tables"
    ArtikelRec.Open SQLStr, Artikel.ActiveConn
    Do
        If (ArtikelRec.EOF) Then
            Exit Do
        End If
    
        SQLStr = "SELECT c.name AS column_name"
    '    SQLStr = SQLStr + "    ,c.column_id"
    '    SQLStr = SQLStr + "    ,SCHEMA_NAME(t.schema_id) AS type_schema"
        SQLStr = SQLStr + "    ,t.name AS type_name"
    '    SQLStr = SQLStr + "    ,t.is_user_defined"
    '    SQLStr = SQLStr + "    ,t.is_assembly_type"
    '    SQLStr = SQLStr + "    ,c.max_length"
    '    SQLStr = SQLStr + "    ,c.precision"
    '    SQLStr = SQLStr + "    ,c.scale"
        SQLStr = SQLStr + " FROM sys.columns AS c"
        SQLStr = SQLStr + " JOIN sys.types AS t ON c.user_type_id=t.user_type_id"
        SQLStr = SQLStr + " WHERE c.object_id = OBJECT_ID('" + ArtikelRec!Name + "')"
        SQLStr = SQLStr + " ORDER BY c.column_id;"
        lRec2.Open SQLStr, Artikel.ActiveConn
        Do
            If (lRec2.EOF) Then
                Exit Do
            End If
    
            h2 = UCase(lRec2!type_name)
            If (h2 = "CHAR") Or (h2 = "VARCHAR") Then
                SQLStr = "ALTER TABLE " + ArtikelRec!Name + " ADD  DEFAULT '' FOR [" + lRec2!column_name + "]"
            Else
                SQLStr = "ALTER TABLE " + ArtikelRec!Name + " ADD  DEFAULT ((0)) FOR [" + lRec2!column_name + "]"
    '            ArtikelComm.CommandText = SQLStr$
    '            ArtikelComm.CommandTimeout = 120
    '            ArtikelComm.Execute
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
    
    '        h = h + LieferantenRec!column_name + "   " + LieferantenRec!type_name + vbCrLf
    
            lRec2.MoveNext
        Loop
        lRec2.Close
    '    MsgBox (h)
    
    '    h = h + LieferantenRec!Name + vbCrLf
    
        ArtikelRec.MoveNext
    Loop
    ArtikelRec.Close
    Err.Clear
    On Error GoTo DefErr
    'MsgBox (h)
    
    
'    Hilfstaxe.CreateDB
    Hilfstaxe.OpenDB (False)
    
    'Tabelle Artikel
    ''''''''''
    SQLStr = "CREATE TABLE Artikel ("

    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", Name  VarChar(48)"
    SQLStr = SQLStr + ", Menge  VarChar(7)"
    SQLStr = SQLStr + ", Einheit  VarChar(2)"
    SQLStr = SQLStr + ", EK  decimal(10,2)"
    SQLStr = SQLStr + ", KP  decimal(10,2)"
    SQLStr = SQLStr + ", VK  decimal(10,2)"
    SQLStr = SQLStr + ", Gstufe  VarChar(8)"
    
    SQLStr = SQLStr + ", MWST  VarChar(1)"
    SQLStr = SQLStr + ", ArzneiBuch  VarChar(2)"
    SQLStr = SQLStr + ", MinAns      VarChar(1)"
    SQLStr = SQLStr + ", wg          VarChar(1)"
    SQLStr = SQLStr + ", vc          VarChar(1)"
    SQLStr = SQLStr + ", vDatum      VarChar(4)"
    SQLStr = SQLStr + ", lichts      VarChar(1)"
    SQLStr = SQLStr + ", SepVen      VarChar(1)"
    SQLStr = SQLStr + ", cave        VarChar(1)"
    SQLStr = SQLStr + ", aufbew      VarChar(2)"
    SQLStr = SQLStr + ", sucht       VarChar(1)"
    SQLStr = SQLStr + ", vet         VarChar(1)"
    SQLStr = SQLStr + ", rez         VarChar(2)"
    SQLStr = SQLStr + ", gal         VarChar(1)"
    SQLStr = SQLStr + ", Status      VarChar(1)"
    SQLStr = SQLStr + ", lager1      VarChar(1)"
    SQLStr = SQLStr + ", lager2      VarChar(1)"
    SQLStr = SQLStr + ", alkohol     VarChar(1)"
    SQLStr = SQLStr + ", TextSatz    Float"
    SQLStr = SQLStr + ", Abgrenz     VarChar(2)"
    SQLStr = SQLStr + ", kas         VarChar(3)"
    SQLStr = SQLStr + ", Gruppe      VarChar(1)"
    
    SQLStr = SQLStr + ", SortierName  VarChar(48)"
    SQLStr = SQLStr + ", Komprimiert  VarChar(48)"
    
    SQLStr = SQLStr + ")"
    Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

    For i = 1 To 3
        Select Case i
            Case 1
                SQLStr$ = "CREATE INDEX KOMPRIMIERT ON Artikel(Komprimiert,SortierName)"
            Case 2
                SQLStr$ = "CREATE INDEX NAME ON Artikel(SortierName)"
            Case 3
                SQLStr$ = "CREATE INDEX PZN ON Artikel(PZN)"
        End Select
        Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    Next i
Else
    With frmArtikelKonv.picStatus
        .CurrentY = .CurrentY + 150
        ArtikelKonvStr = "Erzeugen der Access-Datenbank"
        .CurrentX = 450
        frmArtikelKonv.picStatus.Print ArtikelKonvStr;
        DoEvents
    End With
    
    DbName$ = Artikel.DateiName
    
    If Dir(DbName$) <> "" Then Kill DbName$
    Set DB = CreateDatabase(DbName$, dbLangGeneral)

    'Tabelle Artikel
    ''''''''''
    Set Td = DB.CreateTableDef("Artikel")

    Set fld = Td.CreateField("LagerKz", dbByte)
    Td.Fields.Append fld
    
    Set fld = Td.CreateField("PZN", dbLong)     'PRIMARY KEY
    Td.Fields.Append fld
    Set fld = Td.CreateField("Name", dbText)
    fld.Size = 48
    Td.Fields.Append fld
    Set fld = Td.CreateField("Menge", dbText)
    fld.Size = 7
    Td.Fields.Append fld
    Set fld = Td.CreateField("Einheit", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("EK", dbCurrency)
    Td.Fields.Append fld
    Set fld = Td.CreateField("KP", dbCurrency)
    Td.Fields.Append fld
    Set fld = Td.CreateField("VK", dbCurrency)
    Td.Fields.Append fld
    Set fld = Td.CreateField("MWST", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("KzAufschlag", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    
    Set fld = Td.CreateField("SortierName", dbText)
    fld.Size = 48
    Td.Fields.Append fld
    Set fld = Td.CreateField("Komprimiert", dbText)
    fld.Size = 48
    Td.Fields.Append fld
    
    Set fld = Td.CreateField("HerstellerKB", dbText)
    fld.Size = 5
    Td.Fields.Append fld
    Set fld = Td.CreateField("Lic", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("VC", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("GC", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("Lac", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("Rez", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("Kas", dbText)
    fld.Size = 3
    Td.Fields.Append fld
    Set fld = Td.CreateField("Kasz", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("VNr", dbText)
    fld.Size = 10
    Td.Fields.Append fld
    Set fld = Td.CreateField("Kz", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("Abl", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("WG", dbInteger)
    Td.Fields.Append fld
    Set fld = Td.CreateField("WG1", dbText)
    fld.Size = 1
    Set fld = Td.CreateField("WG2", dbText)
    fld.Size = 1
    Set fld = Td.CreateField("Zuza", dbLong)
    Td.Fields.Append fld

    Set fld = Td.CreateField("Poslag", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("OptBM", dbDouble)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Lief", dbInteger)
    Td.Fields.Append fld
    Set fld = Td.CreateField("BM", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("MM", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("vBM", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("vMM", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("halt", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("LetztLieferDatum", dbDate)
    Td.Fields.Append fld
    Set fld = Td.CreateField("LetztLieferMenge", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("AblaufDatum1", dbDate)
    Td.Fields.Append fld
    Set fld = Td.CreateField("AblaufDatum2", dbDate)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Lag", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("pp", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("Ean", dbText)
    fld.Size = 13
    Td.Fields.Append fld
    Set fld = Td.CreateField("AnlageDatum", dbDate)
    Td.Fields.Append fld
    Set fld = Td.CreateField("TaraPlatz", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("TaraLager", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("TaraMM", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("FilialePlatz", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("FilialeLager", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("FilialeMM", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Pk", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("LagerBew", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("Lac2", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("RowaÜberlagerKz", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    
    For i = 1 To 4
        h = "TaraEinzelPlatz" + CStr(i)
        Set fld = Td.CreateField(h, dbLong)
        Td.Fields.Append fld
        h = "TaraEinzelLager" + CStr(i)
        Set fld = Td.CreateField(h, dbLong)
        Td.Fields.Append fld
        h = "TaraEinzelMM" + CStr(i)
        Set fld = Td.CreateField(h, dbLong)
        Td.Fields.Append fld
    Next i
    
    Set fld = Td.CreateField("ArtGruppe", dbInteger)
    Td.Fields.Append fld
    Set fld = Td.CreateField("PZN2", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Menge2", dbText)
    fld.Size = 5
    Td.Fields.Append fld
    Set fld = Td.CreateField("Kontrolle", dbText)
    fld.Size = 2
    Td.Fields.Append fld

    Set fld = Td.CreateField("NGrösse", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("StdMenge", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Zuzahlung", dbText)
    fld.Size = 7
    Td.Fields.Append fld
    
    ' Indizes für Artikel
    Set idx = Td.CreateIndex()
    idx.Name = "PZN"
    idx.Primary = True
    idx.Unique = False
    Set IxFld = idx.CreateField("PZN")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "KOMPRIMIERT"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("Komprimiert")
    idx.Fields.Append IxFld
    Set IxFld = idx.CreateField("SortierName")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "NAME"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("SortierName")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "HERSTELLER"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("HerstellerKB")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "BARCODE"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("Ean")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    DB.TableDefs.Append Td

    
    'Tabelle Abgaben
    ''''''''''
    Set Td = DB.CreateTableDef("Abgaben")

    Set fld = Td.CreateField("Id", dbLong)
    fld.Attributes = dbAutoIncrField
    Td.Fields.Append fld
    Set fld = Td.CreateField("PZN", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Datum", dbDate)
    Td.Fields.Append fld
    Set fld = Td.CreateField("AbgabeMenge", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Link", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("LöschKz", dbByte)
    Td.Fields.Append fld
    
    ' Indizes für Abgaben
    Set idx = Td.CreateIndex()
    idx.Name = "Id"
    idx.Primary = True
    idx.Unique = True
    Set IxFld = idx.CreateField("Id")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "PZN"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("PZN")
    idx.Fields.Append IxFld
    Set IxFld = idx.CreateField("Datum")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    DB.TableDefs.Append Td
    
    
    'Tabelle Lieferungen
    ''''''''''
    Set Td = DB.CreateTableDef("Lieferungen")

    Set fld = Td.CreateField("Id", dbLong)
    fld.Attributes = dbAutoIncrField
    Td.Fields.Append fld
    Set fld = Td.CreateField("PZN", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("BelegDatum", dbDate)
    Td.Fields.Append fld
    Set fld = Td.CreateField("LiefNr", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("LM", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("RM", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("NR", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("RetMenge", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Art", dbInteger)
    Td.Fields.Append fld
    Set fld = Td.CreateField("NNAEP", dbCurrency)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Beleg", dbText)
    fld.Size = 10
    Td.Fields.Append fld
    Set fld = Td.CreateField("KuNr", dbLong)
    Td.Fields.Append fld
    
    ' Indizes für Lieferungen
    Set idx = Td.CreateIndex()
    idx.Name = "Id"
    idx.Primary = True
    idx.Unique = True
    Set IxFld = idx.CreateField("Id")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "PZN"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("PZN")
    idx.Fields.Append IxFld
    Set IxFld = idx.CreateField("BelegDatum")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    DB.TableDefs.Append Td
    
    
    'Tabelle ArtikelInfo
    ''''''''''
    Set Td = DB.CreateTableDef("ArtikelInfo")

    Set fld = Td.CreateField("Id", dbLong)
    fld.Attributes = dbAutoIncrField
    Td.Fields.Append fld
    Set fld = Td.CreateField("PZN", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("LaufNr", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("TextZeile", dbText)
    fld.Size = 60
    Td.Fields.Append fld
    
    ' Indizes für ArtikelInfo
    Set idx = Td.CreateIndex()
    idx.Name = "Id"
    idx.Primary = True
    idx.Unique = True
    Set IxFld = idx.CreateField("Id")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "PZN"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("PZN")
    idx.Fields.Append IxFld
    Set IxFld = idx.CreateField("LaufNr")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    DB.TableDefs.Append Td
    
    
    For Each Td In DB.TableDefs
        For i = 1 To Td.Fields.Count
            Set fld = Td.Fields(i - 1)
            If (fld.Type = dbText) Then
                fld.AllowZeroLength = True
            ElseIf (fld.Type = dbDate) Then
                fld.DefaultValue = DateValue("01.01.1900 00:00")
            Else
                fld.DefaultValue = 0
            End If
        Next i
    Next
    DB.Close
    
    
    
    DbName$ = Hilfstaxe.DateiName
    
    If Dir(DbName$) <> "" Then Kill DbName$
    Set DB = CreateDatabase(DbName$, dbLangGeneral)

    'Tabelle Artikel
    ''''''''''
    Set Td = DB.CreateTableDef("Artikel")

    Set fld = Td.CreateField("Id", dbLong)
    fld.Attributes = dbAutoIncrField
    Td.Fields.Append fld
    
    Set fld = Td.CreateField("PZN", dbLong)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Name", dbText)
    fld.Size = 48
    Td.Fields.Append fld
    Set fld = Td.CreateField("Menge", dbText)
    fld.Size = 7
    Td.Fields.Append fld
    Set fld = Td.CreateField("Einheit", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("EK", dbCurrency)
    Td.Fields.Append fld
    Set fld = Td.CreateField("KP", dbCurrency)
    Td.Fields.Append fld
    Set fld = Td.CreateField("VK", dbCurrency)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Gstufe", dbText)
    fld.Size = 8
    Td.Fields.Append fld
    Set fld = Td.CreateField("MWST", dbText)
    fld.Size = 1
    Td.Fields.Append fld

    Set fld = Td.CreateField("ArzneiBuch", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("MinAns", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("wg", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("vc", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("vDatum", dbText)
    fld.Size = 4
    Td.Fields.Append fld
    Set fld = Td.CreateField("lichts", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("SepVen", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("cave", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("aufbew", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("sucht", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("vet", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("rez", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("gal", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("Status", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("lager1", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("lager2", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("alkohol", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    Set fld = Td.CreateField("TextSatz", dbDouble)
    Td.Fields.Append fld
    Set fld = Td.CreateField("Abgrenz", dbText)
    fld.Size = 2
    Td.Fields.Append fld
    Set fld = Td.CreateField("kas", dbText)
    fld.Size = 3
    Td.Fields.Append fld
    Set fld = Td.CreateField("Gruppe", dbText)
    fld.Size = 1
    Td.Fields.Append fld
    
    Set fld = Td.CreateField("SortierName", dbText)
    fld.Size = 48
    Td.Fields.Append fld
    Set fld = Td.CreateField("Komprimiert", dbText)
    fld.Size = 48
    Td.Fields.Append fld
    
    ' Indizes für Artikel
    Set idx = Td.CreateIndex()
    idx.Name = "Id"
    idx.Primary = True
    idx.Unique = True
    Set IxFld = idx.CreateField("Id")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "PZN"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("PZN")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "KOMPRIMIERT"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("Komprimiert")
    idx.Fields.Append IxFld
    Set IxFld = idx.CreateField("SortierName")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    Set idx = Td.CreateIndex()
    idx.Name = "NAME"
    idx.Primary = False
    idx.Unique = False
    Set IxFld = idx.CreateField("SortierName")
    idx.Fields.Append IxFld
    Td.Indexes.Append idx

    DB.TableDefs.Append Td
    
    For Each Td In DB.TableDefs
        For i = 1 To Td.Fields.Count
            Set fld = Td.Fields(i - 1)
            If (fld.Type = dbText) Then
                fld.AllowZeroLength = True
            ElseIf (fld.Type = dbDate) Then
                fld.DefaultValue = DateValue("01.01.1900 00:00")
            Else
                fld.DefaultValue = 0
            End If
        Next i
    Next
    DB.Close
    
    
    Artikel.OpenDB
    Hilfstaxe.OpenDB
End If

With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents

If (KonvertAusDOS) Then
    Call KonvertDosArtikel
Else
    Call KonvertMdb2Sql
End If

CreateArtikelDB = 99

Call DefErrPop
End Function
'

Function KonvertMdb2Sql%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KonvertMdb2Sql%")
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
'Dim j%, k%, l%, m%, val2%, wg%, X%, iMenge%, erg%, xAktiv%, SchonDa%, Prozent%, iLm%, iAnz%, iVal%(4)
'Dim iSum%, iDt%, iLief%, menge%, ind%
'Dim LetztLiefDat%, LetztLM%, iLlDat%, iLLM%
'Dim i&, AltRecno&, lRecs&, MaxDS&, AktPzn&
'Dim dBm!
'Dim h$, h2$, Key$, txt$, AltKey$, pzn$, SortierName$, Komprimiert$, sKurz$, bText$

Dim j%, k%, l%, m%, erg%, Prozent%, SchonDa%, xAktiv%, iLm%
Dim i&, MaxDS&, AltRecno&, lRecs&, AktPzn&
Dim AltKey$, pzn$, bText$, h$, h2$, DbName$, sTabelle$
Dim SqlInsertStr$, SqlValuesStr$
Dim MdbRec As Recordset
Dim DB As Database
Dim Td As TableDef
Dim fld As Field
Dim iConn As ADODB.Connection

For m = 0 To 1
    If (m = 0) Then
        DbName$ = Artikel.DateiName
        Set iConn = Artikel.ActiveConn
    Else
        DbName$ = Hilfstaxe.DateiName
        Set iConn = Hilfstaxe.ActiveConn
    End If
    
    Set DB = OpenDatabase(DbName$, False, True)
    
    With frmArtikelKonv.lstMerkzettel
        .Clear
        
        Set ArtikelRec = iConn.OpenSchema(adSchemaTables, Array(Empty, Empty, Empty, "Table"))
        Do While Not ArtikelRec.EOF
            .AddItem ArtikelRec!TABLE_NAME
            ArtikelRec.MoveNext
        Loop
        ArtikelRec.Close
        
        For i = 1 To .ListCount
            sTabelle = .List(i - 1)
            With frmArtikelKonv.picStatus
                .CurrentY = .CurrentY + 150
                .CurrentX = 450
                frmArtikelKonv.picStatus.Print sTabelle;
                DoEvents
            End With
            
            Set MdbRec = DB.OpenRecordset(sTabelle, dbOpenTable)
            
            If (MdbRec.RecordCount > 0) Then
                MdbRec.MoveFirst
                Do
                    If (MdbRec.EOF) Then
                        Exit Do
                    End If
                    
                    SqlInsertStr = "INSERT INTO " + sTabelle + " ("
                    SqlValuesStr = " VALUES ("
                    
                    k = 0
                    For j = 1 To MdbRec.Fields.Count
                        Set fld = MdbRec.Fields(j - 1)
                        
                        If (fld.Attributes And dbAutoIncrField) Then
                        Else
                            If (k > 0) Then
                                SqlInsertStr = SqlInsertStr + ","
                                SqlValuesStr = SqlValuesStr + ","
                            End If
                            k = k + 1
                            SqlInsertStr = SqlInsertStr + fld.Name
                            
                            If (fld.Type = dbText) Then
                                SqlValuesStr = SqlValuesStr + "'" + SqlString(CheckNullStr(fld.Value)) + "'"
                            ElseIf (fld.Type = dbDate) Then
                                SqlValuesStr = SqlValuesStr + "'" + Format(fld.Value, "DD.MM.YYYY") + "'"
                            ElseIf (fld.Type = dbDouble) Or (fld.Type = dbCurrency) Then
                                SqlValuesStr = SqlValuesStr + uFormat(CheckNullDouble(fld.Value), "0.00")
                            Else
                                SqlValuesStr = SqlValuesStr + CStr(CheckNullLong(fld.Value))
                            End If
                        End If
                    Next j
    
                    SqlInsertStr = SqlInsertStr + ")"
                    SqlValuesStr = SqlValuesStr + ")"
                    SQLStr = SqlInsertStr + SqlValuesStr
                    Call iConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                    
                    MdbRec.MoveNext
                Loop
            End If
    
            With frmArtikelKonv.picStatus
                .CurrentX = 90
                .FontName = "Symbol"
                frmArtikelKonv.picStatus.Print Chr$(214)
                .FontName = OrgFontName
            End With
            DoEvents
        Next i
    End With
Next m

Call MessageBox("Konvertieren der Access-Artikeldaten ABGESCHLOSSEN !", vbInformation)

Call DefErrPop
End Function

Function KonvertDosArtikel%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KonvertDosArtikel%")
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
'Dim j%, k%, l%, m%, val2%, wg%, X%, iMenge%, erg%, xAktiv%, SchonDa%, Prozent%, iLm%, iAnz%, iVal%(4)
'Dim iSum%, iDt%, iLief%, menge%, ind%
'Dim LetztLiefDat%, LetztLM%, iLlDat%, iLLM%
'Dim i&, AltRecno&, lRecs&, MaxDS&, AktPzn&
'Dim dBm!
'Dim h$, h2$, Key$, txt$, AltKey$, pzn$, SortierName$, Komprimiert$, sKurz$, bText$

Dim j%, l%, erg%, Prozent%, SchonDa%, xAktiv%, iLm%, DATEI_ID%, gef%, X%
Dim i&, MaxDS&, AltRecno&, lRecs&, AktPzn&, ErrNumber&
Dim AltKey$, pzn$, bText$, h$, h2$

With frmArtikelKonv.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der Artikeldaten"
    .CurrentX = 450
    frmArtikelKonv.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

Set MatchArt = New clsMatchArtikelADO
Call MatchArt.InitMatch

ast.OpenDatei
ass.OpenDatei

With frmArtikelKonv.picProgress
    .Width = 3000
    .Height = frmArtikelKonv.picStatus.TextHeight("Äg") + 30
    .Left = frmArtikelKonv.picStatus.CurrentX + 300
    .Top = frmArtikelKonv.picStatus.CurrentY
    .Cls
    .Visible = True
End With

FabsErrf = ast.IndexCountRecords(0, MaxDS)
i = 0
FabsErrf% = ast.IndexFirst(0, FabsRecno&)
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If

    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(7)

    ast.GetRecord (FabsRecno + 1)
    pzn$ = CStr(Val(ast.pzn7))
    
    If (Val(pzn) = 129) Then
        Beep
    End If

    FabsErrf% = ass.IndexSearch(0, ast.pzn7, FabsRecno&)
    If (FabsErrf% = 0) Then
        ass.GetRecord (FabsRecno& + 1)
    End If
    
    erg = InsertDosArtikel(pzn, 1, (FabsErrf = 0))
    
    i = i + 1
    If (i Mod 100& = 0&) Then
        Prozent = (i / MaxDS) * 100
        With frmArtikelKonv.picProgress
            frmArtikelKonv.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
            DoEvents
            
            If (ArtikelKonvAbbruch% = True) Then
                Exit Do
            End If
        End With
    End If

    FabsErrf% = ast.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
Loop
ast.CloseDatei
ass.CloseDatei

With frmArtikelKonv.picProgress
    .Visible = False
End With

With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents



With frmArtikelKonv.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der NNEK-Daten"
    .CurrentX = 450
    frmArtikelKonv.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

nnek.OpenDatei

With frmArtikelKonv.picProgress
    .Width = 3000
    .Height = frmArtikelKonv.picStatus.TextHeight("Äg") + 30
    .Left = frmArtikelKonv.picStatus.CurrentX + 300
    .Top = frmArtikelKonv.picStatus.CurrentY
    .Cls
    .Visible = True
End With

FabsErrf = nnek.IndexCountRecords(0, MaxDS)
i = 0
FabsErrf% = nnek.IndexFirst(0, FabsRecno&)
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If

    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(7)

    nnek.GetRecord (FabsRecno + 1)
    pzn$ = CStr(Val(nnek.pzn))

    gef% = 0
    SQLStr$ = "SELECT * FROM Lieferungen WHERE PZN = " + SqlPzn(pzn$)
    ArtikelRec.Open SQLStr, Artikel.ActiveConn
    Do
        If (ArtikelRec.EOF) Then
            Exit Do
        End If
        
        gef = True
        
        For j = 0 To 4
            If (nnek.LiefNr(j) = ArtikelRec!LiefNr) And (nnek.lm(j) = ArtikelRec!lm) Then
                If (sDate(nnek.BelegDat(j)) = Format(ArtikelRec!BelegDatum, "DDMMYY")) Then
                    SQLStr = "UPDATE Lieferungen SET"
                    SQLStr = SQLStr + " RetMenge=" + CStr(nnek.RetMenge(j))
                    SQLStr = SQLStr + ", Art=" + CStr(nnek.art(j))
                    SQLStr = SQLStr + ", NNAEP=" + uFormat(nnek.NNAEP(j), "0.00")
                    SQLStr = SQLStr + ", Beleg='" + SqlString(nnek.Beleg(j)) + "'"
                    SQLStr = SQLStr + " WHERE Id=" + CStr(ArtikelRec!Id)
                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                    
                    Exit For
                End If
            End If
        Next j
        
        ArtikelRec.MoveNext
    Loop
    ArtikelRec.Close
    
    If (gef = 0) Then
        For j = 0 To 4
            X% = nnek.BelegDat(j)
            If (X <> 0) Then
                If (nnek.NNAEP(j) < 1000000) Then
            '            h = sDate(X)
            '            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
                    h = OpDatum2String(X)
                    SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR,RetMenge,Art,NNAEP,Beleg)"
                    SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(nnek.LiefNr(j))
                    SQLStr = SQLStr + "," + CStr(nnek.lm(j)) + "," + CStr(nnek.rm(j))
                    SQLStr = SQLStr + "," + CStr(nnek.lm(j) - nnek.rm(j)) + "," + CStr(nnek.RetMenge(j))
                    SQLStr = SQLStr + "," + CStr(nnek.art(j)) + "," + uFormat(nnek.NNAEP(j), "0.00") + "," + "'" + SqlString(nnek.Beleg(j)) + "'"
                    SQLStr = SQLStr + ")"
                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                End If
            End If
        Next j
    End If
    
    i = i + 1
    If (i Mod 100& = 0&) Then
        Prozent = (i / MaxDS) * 100
        With frmArtikelKonv.picProgress
            frmArtikelKonv.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
            DoEvents
            
            If (ArtikelKonvAbbruch% = True) Then
                Exit Do
            End If
        End With
    End If

    FabsErrf% = nnek.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
Loop
nnek.CloseDatei

With frmArtikelKonv.picProgress
    .Visible = False
End With

With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents



With frmArtikelKonv.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren des Merkzettels"
    .CurrentX = 450
    frmArtikelKonv.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr

With frmArtikelKonv.picProgress
    .Width = 3000
    .Height = frmArtikelKonv.picStatus.TextHeight("Äg") + 30
    .Left = frmArtikelKonv.picStatus.CurrentX + 300
    .Top = frmArtikelKonv.picStatus.CurrentY
    .Cls
    .Visible = True
End With

erg% = OpenCreateMerkzettelDB%

frmArtikelKonv.lstMerkzettel.Clear
MaxDS = 0
SQLStr = "SELECT COUNT(*) AS Anz FROM Merkzettel"
Set MerkzettelDAORec = MerkzettelDB.OpenRecordset(SQLStr)
If (MerkzettelDAORec.RecordCount > 0) Then
    MaxDS = MerkzettelDAORec!anz

    AktPzn = -1
    i = 0
    Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
    MerkzettelDAORec.index = "Pzn"
    Do
        If (MerkzettelDAORec.EOF) Then
            Exit Do
        End If
        
        pzn$ = MerkzettelDAORec!pzn
        If (pzn = "7233776") Then
            Beep
        End If
        
        If (Val(pzn) <> AktPzn) Then
            If (AktPzn >= 0) Then
                erg = InsertDosMerkzettel(PznString(AktPzn))
                frmArtikelKonv.lstMerkzettel.Clear
            End If
            AktPzn = Val(pzn)
                
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(pzn$)
            ArtikelRec.Open SQLStr, Artikel.ActiveConn
            SchonDa = (ArtikelRec.EOF = False)
            ArtikelRec.Close
            
            If Not (SchonDa) Then
                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
                If (TaxeRec.EOF = False) Then
                    Call Taxe2ast(pzn$)
                Else
                    Call ast.DeleteRecord(0, pzn, 0)
                    
                    bText$ = MerkzettelDAORec!txt
                    If (pzn$ = "9999999") Then
                        h$ = RTrim(bText)
                        Call OemToChar(h$, h$)
                        ast.kurz = h$
                        ast.meng = ""
                        ast.meh = ""
                    Else
                        h$ = RTrim(Left$(bText, 34))
                        Call OemToChar(h$, h$)
                        l% = Len(h$)
                        xAktiv% = False
                        For j% = l% To 2 Step -1
                            h2$ = Mid$(h$, j%, 1)
                            If (h2$ = " ") Then Exit For
                            If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
                            If (InStr("xX", h2$) > 0) Then xAktiv% = True
                        Next j%
                        If (j% > 2) Then
                            ast.kurz = Left$(h$, j%)
                            ast.meng = Mid$(h$, j% + 1)
                        Else
                            ast.kurz = h$
                            ast.meng = ""
                        End If
                        ast.meh = Mid$(bText$, 35)
                    End If
                End If
                TaxeRec.Close
                
                erg = InsertDosArtikel(pzn, 0, 0)
            End If
        End If
        
        If (SchonDa) Then
    '        Beep
        Else
            iLm% = MerkzettelDAORec!lm
            h2$ = Format(MerkzettelDAORec!LieferDatum, "DDMMYY")
'            h$ = "1" + vbTab + Format(iDate(h2$), "00000")
            h$ = CStr(Abs(iLm <> 0)) + vbTab + Format(iDate(h2$), "00000")
            h$ = h$ + vbTab + Format(iLm%, "0") + vbTab + Format(MerkzettelDAORec!Lief, "0")
            h$ = h$ + vbTab + Format(MerkzettelDAORec!KuNr, "0")
            h$ = h$ + vbTab + Format(MerkzettelDAORec!Ek, "0.00") + vbTab
            frmArtikelKonv.lstMerkzettel.AddItem h$
        End If
    
        i = i + 1
        If (i Mod 10& = 0&) Then
            Prozent = (i / MaxDS) * 100
            With frmArtikelKonv.picProgress
                frmArtikelKonv.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
                DoEvents
                
                If (ArtikelKonvAbbruch% = True) Then
                    Exit Do
                End If
            End With
        End If

        MerkzettelDAORec.MoveNext
    Loop
End If
If (frmArtikelKonv.lstMerkzettel.ListCount > 0) Then
    erg = InsertDosMerkzettel(PznString(AktPzn))
End If
MerkzettelDB.Close

With frmArtikelKonv.picProgress
    .Visible = False
End With

With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents


With frmArtikelKonv.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der Sonderpreise"
    .CurrentX = 450
    frmArtikelKonv.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr

With frmArtikelKonv.picProgress
    .Width = 3000
    .Height = frmArtikelKonv.picStatus.TextHeight("Äg") + 30
    .Left = frmArtikelKonv.picStatus.CurrentX + 300
    .Top = frmArtikelKonv.picStatus.CurrentY
    .Cls
    .Visible = True
End With

Dim SonderPrDB As Database
Dim SonderPrDaoRec As Recordset

On Error Resume Next
Err.Clear
Set SonderPrDB = OpenDatabase("SONDERPR.MDB", False, True)
ErrNumber = Err.Number
On Error GoTo DefErr
If (ErrNumber = 0) Then
    MaxDS = 0
    SQLStr = "SELECT COUNT(*) AS Anz FROM SonderPreise"
    Set SonderPrDaoRec = SonderPrDB.OpenRecordset(SQLStr)
    If (SonderPrDaoRec.RecordCount > 0) Then
        MaxDS = SonderPrDaoRec!anz
    
        AktPzn = -1
        i = 0
        Set SonderPrDaoRec = SonderPrDB.OpenRecordset("SonderPreise", dbOpenTable)
        SonderPrDaoRec.index = "Pzn"
        Do
            If (SonderPrDaoRec.EOF) Then
                Exit Do
            End If
            
            SQLStr = "INSERT INTO SonderPreise (Pzn,GültigAb,GültigBis,AuswahlKz,SonderPreis)"
            SQLStr = SQLStr + " VALUES (" + PznString(SonderPrDaoRec!pzn)
            
            h = "01.01.1900"
            If (Not (IsNull(SonderPrDaoRec!GültigAb))) Then
                If (Year(SonderPrDaoRec!GültigAb) > 2000) Then
                    h$ = Format(SonderPrDaoRec!GültigAb, "DD.MM.YYYY")
                End If
            End If
            SQLStr = SQLStr + "," + "'" + h$ + "'"
            
            h = "01.01.1900"
            If (Not (IsNull(SonderPrDaoRec!GültigBis))) Then
                If (Year(SonderPrDaoRec!GültigBis) > 2000) Then
                    h$ = Format(SonderPrDaoRec!GültigBis, "DD.MM.YYYY")
                End If
            End If
            SQLStr = SQLStr + "," + "'" + h$ + "'"
            
            h$ = Trim(SonderPrDaoRec!AuswahlKz)
            SQLStr = SQLStr + "," + "'" + h$ + "'"
            
            h$ = uFormat(SonderPrDaoRec!SonderPreis / 100!, "0.00")
            SQLStr = SQLStr + "," + h$
            
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            
            i = i + 1
            If (i Mod 10& = 0&) Then
                Prozent = (i / MaxDS) * 100
                With frmArtikelKonv.picProgress
                    frmArtikelKonv.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
                    DoEvents
                    
                    If (ArtikelKonvAbbruch% = True) Then
                        Exit Do
                    End If
                End With
            End If
    
            SonderPrDaoRec.MoveNext
        Loop
    End If
    SonderPrDB.Close
End If

With frmArtikelKonv.picProgress
    .Visible = False
End With

With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents


With frmArtikelKonv.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der Infotexte"
    .CurrentX = 450
    frmArtikelKonv.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

With frmArtikelKonv.picProgress
    .Width = 3000
    .Height = frmArtikelKonv.picStatus.TextHeight("Äg") + 30
    .Left = frmArtikelKonv.picStatus.CurrentX + 300
    .Top = frmArtikelKonv.picStatus.CurrentY
    .Cls
    .Visible = True
End With

arttext.OpenDatei
FabsErrf = arttext.IndexCountRecords(0, MaxDS)
i = 0
FabsErrf% = arttext.IndexFirst(0, FabsRecno&)
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If

    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(7)

    arttext.GetRecord (FabsRecno& + 1)
    pzn$ = CStr(Val(arttext.pzn))

    For j% = 0 To 4
        h$ = Trim(arttext.zusatz(j%))
        If (h$ <> "") Then
            Call OemToChar(h$, h$)
            
            SQLStr = "INSERT INTO ArtikelInfo (Pzn,LaufNr,TextZeile)"
            SQLStr = SQLStr + " VALUES (" + pzn + "," + CStr(j + 1) + "," + "'" + SqlString(h) + "'"
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Next j%
    
    i = i + 1
    If (i Mod 10& = 0&) Then
        Prozent = (i / MaxDS) * 100
        With frmArtikelKonv.picProgress
            frmArtikelKonv.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
            DoEvents
            
            If (ArtikelKonvAbbruch% = True) Then
                Exit Do
            End If
        End With
    End If

    FabsErrf% = arttext.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
Loop
arttext.CloseDatei
        
With frmArtikelKonv.picProgress
    .Visible = False
End With

With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents



Set MatchHilfsTaxe = New clsMatchHilfsTaxeADO
Call MatchHilfsTaxe.InitMatch

With frmArtikelKonv.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der Hilfstaxe"
    .CurrentX = 450
    frmArtikelKonv.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

With frmArtikelKonv.picProgress
    .Width = 3000
    .Height = frmArtikelKonv.picStatus.TextHeight("Äg") + 30
    .Left = frmArtikelKonv.picStatus.CurrentX + 300
    .Top = frmArtikelKonv.picStatus.CurrentY
    .Cls
    .Visible = True
End With

hTaxe.OpenDatei ("RW")
FabsErrf = hTaxe.IndexCountRecords(0, MaxDS)
i = 0
FabsErrf% = hTaxe.IndexFirst(0, FabsRecno&)
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If

    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(7)

    hTaxe.GetRecord (FabsRecno + 1)
    pzn$ = CStr(Val(hTaxe.pzn7))

    erg = InsertDosHilfstaxe(pzn)
    
    i = i + 1
    If (i Mod 10& = 0&) Then
        Prozent = (i / MaxDS) * 100
        With frmArtikelKonv.picProgress
            frmArtikelKonv.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
            DoEvents
            
            If (ArtikelKonvAbbruch% = True) Then
                Exit Do
            End If
        End With
    End If

    FabsErrf% = hTaxe.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
Loop
hTaxe.CloseDatei

With frmArtikelKonv.picProgress
    .Visible = False
End With

With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents


On Error Resume Next
Kill "menglist.dat"
Kill "haltbar.dat"
Kill "haltbarv.dat"
Kill "rowahalt.dat"
Kill "rowalist.dat"
Kill "rowafakt.dat"
Kill "menglxxx.dat"
Kill "rowainv.dat"
Kill CurDir + "\rowa\*.*"

h$ = "lageranf.dat"
If (Dir(h$) <> "") Then
    DATEI_ID = FileOpen(h$, "RW")
    h = Chr$(0) + Chr$(0)
    Put #DATEI_ID, , h
    Close #DATEI_ID
End If

h$ = "message.dat"
If (Dir(h$) <> "") Then
    DATEI_ID = FileOpen(h$, "RW")
    h = Chr$(0) + Chr$(0)
    Put #DATEI_ID, , h
    Close #DATEI_ID
End If
On Error GoTo DefErr

Call MessageBox("Konvertieren der DOS-Artikeldaten ABGESCHLOSSEN !", vbInformation)

Call DefErrPop
End Function

Function InsertDosArtikel%(pzn$, LagerKz%, Optional AssDa% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertDosArtikel%")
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
Dim j%, k%, m%, val2%, wg%, X%, iMenge%
Dim i&, AltRecno&, lRecs&, StdMenge&
Dim h$, h2$, Key$, txt$, AltKey$, SortierName$, Komprimiert$, sKurz$, NGrösse$, Zuzahlung$
Dim ArtName$, ArtMenge$, ArtMeh$

On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr
    
SortierName = ""
Komprimiert = ""
ArtName$ = ast.kurz
ArtMenge$ = ast.meng
ArtMeh$ = ast.meh

'SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
'TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'If (TaxeRec.EOF = False) Then
'    ArtName$ = CheckNullStr(TaxeRec!Name)
'    ArtMenge$ = CheckNullStr(TaxeRec!menge)
'    ArtMeh$ = CheckNullStr(TaxeRec!einheit)
'    SortierName = CheckNullStr(TaxeRec!SortierName)
'    Komprimiert = CheckNullStr(TaxeRec!Komprimiert)
'    StdMenge = CheckNullLong(TaxeRec!StdMenge)
'    NGrösse = CheckNullStr(TaxeRec!NGrösse)
'    Zuzahlung = CheckNullStr(TaxeRec!Zuzahlung)
'End If
'TaxeRec.Close

If (SortierName = "") Then
    StdMenge = Val(ast.meng)
    NGrösse = "  "
    Zuzahlung = "       "
    
    sKurz$ = ast.kurz + Format(StdMenge, "00000")
    Komprimiert = MatchArt.MakeMatchCode(sKurz$, 2)
    SortierName = MakeSortierName(Komprimiert)
End If

SQLStr = "INSERT INTO Artikel (Pzn)"
SQLStr = SQLStr + " VALUES (" + pzn$
SQLStr = SQLStr + ")"
Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

SQLStr = "UPDATE Artikel SET"
SQLStr = SQLStr + " LagerKz=" + CStr(LagerKz)
SQLStr = SQLStr + ", SortierName='" + SortierName + "'"
'SQLStr = SQLStr + ", Name='" + SqlString(Trim(ast.kurz)) + "'"
'SQLStr = SQLStr + ", Menge='" + Trim(ast.meng) + "'"
'SQLStr = SQLStr + ", Einheit='" + ast.meh + "'"
SQLStr = SQLStr + ", Name='" + SqlString(Trim(ArtName)) + "'"
SQLStr = SQLStr + ", Menge='" + Trim(ArtMenge) + "'"
SQLStr = SQLStr + ", Einheit='" + ArtMeh + "'"
SQLStr = SQLStr + ", Komprimiert='" + Komprimiert + "'"
SQLStr = SQLStr + ", EK=" + uFormat(ast.Aep, "0.00")
SQLStr = SQLStr + ", VK=" + uFormat(ast.avp, "0.00")
SQLStr = SQLStr + ", KP=" + uFormat(ast.kp, "0.00")
SQLStr = SQLStr + ", MWST='" + SqlString(ast.mw) + "'"
SQLStr = SQLStr + ", KzAufschlag='" + CStr(Val(ast.ka)) + "'"
SQLStr = SQLStr + ", WG=" + CStr(Val(ast.wg))
SQLStr = SQLStr + ", WG1='" + SqlString(ast.wg1) + "'"
SQLStr = SQLStr + ", WG2='" + SqlString(ast.wg2) + "'"
SQLStr = SQLStr + ", HerstellerKB='" + SqlString(Trim(ast.herst)) + "'"
SQLStr = SQLStr + ", NGrösse='" + NGrösse + "'"
SQLStr = SQLStr + ", StdMenge=" + CStr(StdMenge)
SQLStr = SQLStr + ", Zuzahlung='" + Zuzahlung + "'"
SQLStr = SQLStr + ", Lic='" + SqlString(ast.lic) + "'"
SQLStr = SQLStr + ", VC='" + SqlString(ast.vc) + "'"
SQLStr = SQLStr + ", GC='" + SqlString(ast.gc) + "'"
SQLStr = SQLStr + ", Lac='" + SqlString(ast.Lac) + "'"
SQLStr = SQLStr + ", Rez='" + SqlString(ast.rez) + "'"
SQLStr = SQLStr + ", Kas='" + SqlString(ast.kas) + "'"
SQLStr = SQLStr + ", Kasz='" + SqlString(ast.kasz) + "'"
SQLStr = SQLStr + ", Zuza=" + CStr(ast.zuza)
SQLStr = SQLStr + ", VNr='" + SqlString(ast.Vnr) + "'"
SQLStr = SQLStr + ", Kz='" + SqlString(ast.kz) + "'"
SQLStr = SQLStr + ", Abl='" + SqlString(ast.abl) + "'"
If (para.Land = "A") Then
    SQLStr = SQLStr + ", ArtGruppe=" + CStr(ast.ArtGruppe)
    If (Left(ast.wg, 1) = "3") Then
        SQLStr = SQLStr + ", PZN2=" + CStr(Val(ast.pzn2))
        SQLStr = SQLStr + ", Menge2='" + ast.meng2 + "'"
    End If
End If

If (AssDa) Then
    SQLStr = SQLStr + ", Poslag=" + CStr(ass.poslag)
    SQLStr = SQLStr + ", OptBM=" + uFormat(ass.opt, "0.0")
    SQLStr = SQLStr + ", Lief=" + CStr(ass.Lief)
    SQLStr = SQLStr + ", BM=" + CStr(ass.bm)
    SQLStr = SQLStr + ", MM=" + CStr(ass.mm)
    SQLStr = SQLStr + ", vBM=" + CStr(ass.vbm)
    SQLStr = SQLStr + ", vMM=" + CStr(ass.vmm)
    SQLStr = SQLStr + ", halt='" + SqlString(ass.halt) + "'"
            
'    h = sDate(ass.lld)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.lld)
    SQLStr = SQLStr + ", LetztLieferDatum='" + h + "'"
    
    SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(ass.llm)
    
'    h = sDate(ass.abl1)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.abl1)
    SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
    
'    h = sDate(ass.abl2)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.abl2)
    SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
    
    SQLStr = SQLStr + ", Lag=" + CStr(ass.lag)
    SQLStr = SQLStr + ", pp='" + SqlString(ass.pp) + "'"
    SQLStr = SQLStr + ", Ean='" + SqlString(ass.ean) + "'"

 '   h = sDate(ass.anlage)
 '   If (h = "") Then
 '       h = "01.01.1980"
 '   Else
 '       h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
 '   End If
    h = OpDatum2String(ass.anlage)
    SQLStr = SQLStr + ", AnlageDatum='" + h + "'"

    SQLStr = SQLStr + ", TaraPlatz=" + CStr(ass.tplatz)
    SQLStr = SQLStr + ", TaraLager=" + CStr(ass.tlager)
    SQLStr = SQLStr + ", TaraMM=" + CStr(ass.tmm)
    SQLStr = SQLStr + ", FilialePlatz=" + CStr(ass.fplatz)
    SQLStr = SQLStr + ", FilialeLager=" + CStr(ass.flager)
    SQLStr = SQLStr + ", FilialeMM=" + CStr(ass.fmm)
    SQLStr = SQLStr + ", Pk=" + CStr(ass.pk)
    SQLStr = SQLStr + ", LagerBew='" + SqlString(ass.lagbew) + "'"
    SQLStr = SQLStr + ", Lac2='" + SqlString(ass.Lac2) + "'"
    SQLStr = SQLStr + ", RowaÜberlagerKz='" + SqlString(ass.RowaUeberLagerKz) + "'"

    For i = 1 To 4
        SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "=" + CStr(ass.Max(i - 1))
        SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "=" + CStr(ass.akt(i - 1))
        SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "=" + CStr(ass.min(i - 1))
    Next i
End If

SQLStr = SQLStr + " WHERE Pzn=" + pzn$
Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)


If (AssDa) Then
    For j% = 1 To 10
        iMenge% = ass.vkmng(j% - 1)
        If (iMenge% <> 0) Then
'            h = sDate(ass.vkdat(j% - 1))
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
            h = OpDatum2String(ass.vkdat(j% - 1))
            SQLStr = "INSERT INTO Abgaben (Pzn,Datum,AbgabeMenge)"
            SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(iMenge)
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Next j%

    For j% = 18 To 1 Step -1
        iMenge% = ass.vkmmng(j% - 1)
        If (iMenge% <> 0) Then
'            h = sDate(ass.vkmon(j% - 1))
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
            h = OpDatum2String(ass.vkmon(j% - 1))
            SQLStr = "INSERT INTO Abgaben (Pzn,Datum,AbgabeMenge)"
            SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(iMenge)
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Next j

    For j% = 1 To 5
        X% = ass.lldat(j% - 1)
        If (X <> 0) Then
'            h = sDate(X)
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
            h = OpDatum2String(X)
            SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR)"
            SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(ass.llief(j - 1))
            SQLStr = SQLStr + "," + CStr(ass.llrm(j - 1) + ass.llnm(j - 1))
            SQLStr = SQLStr + "," + CStr(ass.llrm(j - 1)) + "," + CStr(ass.llnm(j - 1))
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Next j%
End If

Call DefErrPop
End Function

Function InsertDosMerkzettel%(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertDosMerkzettel%")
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
Dim j%, k%, iSum%, iDt%, iLm%, iLief%, menge%, iAnz%, ind%, iLlDat%, iLLM%, iMenge%
Dim LetztLiefDat%, LetztLM%
Dim lRecs&, lVal&(4)
Dim dBm!, dVal#
Dim h$, h2$
                    
iSum% = 0
iDt% = 0
iLm% = 0
iLief% = 0
menge% = 0

For j = 1 To 2
    With frmArtikelKonv.flxStammdaten4(j)
        .Rows = .FixedRows
        .AddItem ""
    End With
Next j

With frmArtikelKonv.lstMerkzettel
    iAnz% = .ListCount
    If (iAnz = 0) Then
        Call DefErrPop: Exit Function
    End If
    
    For k = 1 To .ListCount
        h$ = .List(k - 1)
        For j% = 1 To 6
            ind% = InStr(h$, vbTab)
            If (j = 6) Then
                dVal = xVal(Left$(h$, ind% - 1))
            Else
                lVal(j% - 1) = Val(Left$(h$, ind% - 1))
            End If
            h$ = Mid$(h$, ind% + 1)
        Next j%
        
        iLm% = lVal(2)
        If (iLm% = 0) Then
            With frmArtikelKonv.flxStammdaten4(1)
                h$ = sDate((lVal(1)))
                h$ = h$ + vbTab + Format(lVal(3), "0")
                h$ = h$ + vbTab + Format(lVal(2), "0")
                .AddItem h$, 1
            End With
        Else
            With frmArtikelKonv.flxStammdaten4(1)
                If (iDt% = lVal(1)) And (iLief% = lVal(3)) And (Val(.TextMatrix(1, 2)) <> 0) Then
                    iLm% = iLm% + Val(.TextMatrix(1, 2))
                    .TextMatrix(1, 2) = Format(iLm%, "0")
                Else
                    h$ = sDate((lVal(1)))
                    h$ = h$ + vbTab + Format(lVal(3), "0")
                    h$ = h$ + vbTab + Format(lVal(2), "0")
                    .AddItem h$, 1
                End If
            End With
            
            With frmArtikelKonv.flxStammdaten4(2)
                If (iDt% = lVal(1)) And (iLief% = lVal(3)) Then
                    iLm% = iLm% + Val(.TextMatrix(1, 2))
                    .TextMatrix(1, 2) = Format(iLm%, "0")
                    .TextMatrix(1, 5) = CStr(dVal)
                Else
                    h2$ = ""
                    If (LieferantenDbOk) Then
                        h = ""
                        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(lVal(3))
                        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
                        If (LieferantenRec.RecordCount <> 0) Then
                            h$ = CheckNullStr(LieferantenRec!kurz)
                        End If
                        LieferantenRec.Close
                    Else
                        Call lif.GetRecord(lVal(3) + 1)
                        h$ = lif.kurz
                    End If
                    h$ = Trim$(h$)
'                                        If (h$ <> "") Then
'                                            If (Asc(Left$(h$, 1)) >= 32) Then
                            h$ = h$ + " (" + Mid$(Str$(lVal(3)), 2) + ")"
                            h2$ = h$
'                                            End If
'                                        End If
                    
                    h$ = sDate((lVal(1)))
                    h$ = h$ + vbTab + h2$
                    h$ = h$ + vbTab + Format(lVal(2), "0") + vbTab + "0"
                    h$ = h$ + vbTab + CStr(lVal(4))
                    h$ = h$ + vbTab + CStr(dVal)
'                                        .RemoveItem (.Rows - 1)
                    .AddItem h$, 1
                End If
            End With
            
            iDt% = lVal(1)
            iLm% = lVal(2)
            iLief% = lVal(3)
            menge% = menge% + iLm%
            iSum% = iSum% + iLm%
        End If
    Next k

    With frmArtikelKonv.flxStammdaten4(1)
        For j% = 1 To (.Rows - 1)
            iLlDat% = iDate(.TextMatrix(j, 0))
            If (iLlDat <> 0) Then
                iMenge% = xVal(.TextMatrix(j%, 2))
''                If (iMenge% <> 0) Then
'                    h = sDate(iDate(.TextMatrix(j%, 0)))
'                    h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
                    h = OpDatum2String(iDate(.TextMatrix(j%, 0)))
                    SQLStr = "INSERT INTO Abgaben (Pzn,Datum,AbgabeMenge,Link)"
                    SQLStr = SQLStr + " VALUES (" + pzn + "," + "'" + h + "'" + "," + CStr(iMenge)
                    SQLStr = SQLStr + "," + CStr(xVal(.TextMatrix(j%, 1)))
                    SQLStr = SQLStr + ")"
                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
''                End If
            End If
        Next j%
    End With
    
    With frmArtikelKonv.flxStammdaten4(2)
        LetztLiefDat% = 0
        LetztLM% = 0
        For j% = 1 To (.Rows - 1)
            iLlDat% = iDate(.TextMatrix(j, 0))
            
            iLief% = 0
            h$ = .TextMatrix(j, 1)
            ind% = InStr(h$, "(")
            If (ind% > 0) Then
                h$ = Mid$(h$, ind% + 1)
                h$ = Left$(h$, Len(h$) - 1)
                iLief% = Val(h$)
            End If
            
            iLLM% = xVal(.TextMatrix(j%, 2)) + xVal(.TextMatrix(j%, 3))
            If (iLLM% > 0) Then
                If (iLlDat% > LetztLiefDat%) Then
                    LetztLiefDat% = iLlDat%
                    LetztLM% = iLLM%
                End If
            End If
        
            If (iLlDat <> 0) Then
'                h = sDate(iLlDat)
'                h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
                h = OpDatum2String(iLlDat)
                SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR,KuNr,NNAEP)"
                SQLStr = SQLStr + " VALUES (" + pzn + "," + "'" + h + "'" + "," + CStr(iLief)
                SQLStr = SQLStr + "," + CStr(xVal(.TextMatrix(j%, 2)) + xVal(.TextMatrix(j%, 3)))
                SQLStr = SQLStr + "," + CStr(xVal(.TextMatrix(j%, 2))) + "," + CStr(xVal(.TextMatrix(j%, 3)))
                SQLStr = SQLStr + "," + CStr(xVal(.TextMatrix(j%, 4)))
                SQLStr = SQLStr + "," + uFormat(xVal(.TextMatrix(j%, 5)), "0.00")
                SQLStr = SQLStr + ")"
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
        Next j
        
        If (LetztLiefDat% > 0) Then
'            h = sDate(LetztLiefDat%)
'            If (h = "") Then
'                h = "01.01.1980"
'            Else
'                h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'            End If
            h = OpDatum2String(LetztLiefDat%)
            
            SQLStr = "UPDATE Artikel SET"
            SQLStr = SQLStr + " LetztLieferDatum='" + h + "'"
            SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(LetztLM%)
            SQLStr = SQLStr + " WHERE Pzn=" + pzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    End With

    If (iSum% > 0) Then
        'Ermitteln einer Bestellstaffel
        dBm! = iSum% / .ListCount
        ind% = 1
        For j% = 1 To 9
            If (dBm! >= para.bbm(j%)) And (dBm! <= para.bbm(j% + 1)) Then
                ind% = j%
                Exit For
            End If
        Next j%
    
        SQLStr = "UPDATE Artikel SET"
        SQLStr = SQLStr + " BM=" + CStr(para.bbm(ind%))
        SQLStr = SQLStr + ", MM=" + CStr(para.mm(ind%))
        SQLStr = SQLStr + " WHERE Pzn=" + pzn
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
End With

Call DefErrPop
End Function

Function InsertDosHilfstaxe%(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertDosHilfstaxe%")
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
Dim j%, k%, m%, val2%, wg%, X%, iMenge%
Dim i&, AltRecno&, lRecs&
Dim h$, h2$, Key$, txt$, AltKey$, SortierName$, Komprimiert$, sKurz$
Dim ArtName$, ArtMenge$, ArtMeh$

On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr
    
SortierName = ""
Komprimiert = ""
ArtName$ = SqlString(hTaxe.kurz)
ArtMenge$ = SqlString(hTaxe.meng)
ArtMeh$ = SqlString(hTaxe.meh)

SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
If (TaxeRec.EOF = False) Then
    ArtName$ = CheckNullStr(TaxeRec!Name)
    ArtMenge$ = CheckNullStr(TaxeRec!menge)
    ArtMeh$ = CheckNullStr(TaxeRec!einheit)
    SortierName = CheckNullStr(TaxeRec!SortierName)
    Komprimiert = CheckNullStr(TaxeRec!Komprimiert)
End If
TaxeRec.Close

If (SortierName = "") Then
    sKurz$ = ArtName + Format(xVal(ArtMenge), "00000")
    Komprimiert = MatchHilfsTaxe.MakeMatchCode(sKurz$)
    SortierName = MakeSortierName(Komprimiert)
''    sKurz$ = hTaxe.kurz + hTaxe.meng + hTaxe.meh
'    sKurz$ = ArtName + ArtMenge + ArtMeh
'    sKurz$ = MatchHilfsTaxe.MakeMatchCode(sKurz$)
''        SortierName = Left(sKurz, 10) + Mid(sKurz, 14)
'    SortierName = sKurz
'    Komprimiert = SortierName
End If

SQLStr = "INSERT INTO Artikel (Pzn,SortierName)"
SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + SortierName + "'"
SQLStr = SQLStr + ")"
Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

SQLStr = "UPDATE Artikel SET"
'SQLStr = SQLStr + " LagerKz=" + CStr(LagerKz)
'SQLStr = SQLStr + " SortierName='" + SortierName + "'"
SQLStr = SQLStr + " Name='" + SqlString(Trim(ArtName)) + "'"
SQLStr = SQLStr + ", Menge='" + Trim(ArtMenge) + "'"
SQLStr = SQLStr + ", Einheit='" + ArtMeh + "'"
SQLStr = SQLStr + ", Komprimiert='" + Komprimiert + "'"
SQLStr = SQLStr + ", EK=" + uFormat(hTaxe.Aep, "0.00")
SQLStr = SQLStr + ", VK=" + uFormat(hTaxe.avp, "0.00")
SQLStr = SQLStr + ", KP=" + uFormat(hTaxe.kp, "0.00")
'SQLStr = SQLStr + ", GSTUFE=" + SqlString(hTaxe.Gstufe)
SQLStr = SQLStr + ", GSTUFE='" + Right$(Space$(Len(hTaxe.Gstufe)) + uFormat(xVal(hTaxe.Gstufe), "0.000"), Len(hTaxe.Gstufe)) + "'"


'SQLStr = SQLStr + ", MWST='" + SqlString(ast.mw) + "'"
'SQLStr = SQLStr + ", KzAufschlag='" + CStr(Val(ast.ka)) + "'"
'SQLStr = SQLStr + ", WG=" + CStr(Val(ast.wg))
'SQLStr = SQLStr + ", Herst='" + SqlString(ast.herst) + "'"
'SQLStr = SQLStr + ", Lic='" + SqlString(ast.lic) + "'"
'SQLStr = SQLStr + ", VC='" + SqlString(ast.vc) + "'"
'SQLStr = SQLStr + ", GC='" + SqlString(ast.gc) + "'"
'SQLStr = SQLStr + ", Lac='" + SqlString(ast.Lac) + "'"
'SQLStr = SQLStr + ", Rez='" + SqlString(ast.rez) + "'"
'SQLStr = SQLStr + ", Kas='" + SqlString(ast.kas) + "'"
'SQLStr = SQLStr + ", Kasz='" + SqlString(ast.kasz) + "'"
'SQLStr = SQLStr + ", Zuza=" + CStr(ast.zuza)
'SQLStr = SQLStr + ", VNr='" + SqlString(ast.Vnr) + "'"
'SQLStr = SQLStr + ", Kz='" + SqlString(ast.kz) + "'"
'SQLStr = SQLStr + ", Abl='" + SqlString(ast.abl) + "'"

If (xVal(pzn) = 0) Then
    SQLStr = SQLStr + " WHERE Sortiername='" + SortierName + "'"
Else
    SQLStr = SQLStr + " WHERE Pzn=" + pzn$
End If
Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

Call DefErrPop
End Function

'Function uFormat(ByVal Wert As Double, ByVal maske As String) As String
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("uFormat")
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
'Dim s As String
'Dim i As Integer
'Dim Stellen As Integer
'
'Stellen = Len(maske)
's = Format(Abs(Wert), maske)
's = LTrim(s)
'If Wert < 0 Then s = "-" + s
'''GS: LTRIM genügt nicht bei negativen Zahlen, da minus ganz vorne steht --> Leerzeichen fressen
''i = InStr(s, " ")
''While Len(s) > Stellen And i > 0
''  s = Left(s, i - 1) + Mid(s, i + 1)
''  i = InStr(s, " ")
''Wend
'If Len(s) < Stellen Then s = Right(Space(Stellen) + s, Stellen)
'i = InStr(s, ","): If i > 0 Then Mid(s, i, 1) = "."
'uFormat = s
'
'Call DefErrPop
'End Function
'
'Function SqlBackup%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SqlBackup%")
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
'Dim i%, j%, ind%, erg%, ret%, ok%
'Dim SearchHandle&, lRecs&
'Dim h$, s$, BackupPath$, DirMask$, DBname$
'Dim FindDataRec As WIN32_FIND_DATA
'
'BackupPath$ = Trim(MyInputBox("Sicherungs-Pfad:", "Sicherung der SQL-Datenbanken", "c:\sqldaten"))
'If (BackupPath$ = "") Then
'    SqlBackup = False
'    Call DefErrPop: Exit Function
'End If
'If (Right(BackupPath, 1) <> "\") Then
'    BackupPath = BackupPath + "\"
'End If
'
'i = 0
'DirMask$ = sqlop.NetworkDataPath + "\*.mdf"
'SearchHandle& = FindFirstFile(DirMask$, FindDataRec)
'If (SearchHandle& <> INVALID_HANDLE_VALUE) Then
'    Do
'        h$ = FindDataRec.cFileName
'        ind% = InStr(h$, Chr$(0))
'        If (ind% > 0) Then h$ = Left$(h$, ind% - 1)
'
'        ind% = InStr(h$, ".")
'        If (ind% > 0) Then h$ = Left$(h$, ind% - 1)
'        DBname$ = h$
'
'        If (sqlop.SqlCheckDatabase(DBname, True)) Then
'            sqlop.ActiveConn.CommandTimeout = 300
'            SQLStr = "BACKUP DATABASE " + DBname
'            SQLStr = SQLStr + " TO DISK='" + BackupPath + DBname + ".bak" + "'"
'            Call sqlop.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'            i = i + 1
'        End If
'
''        .AddItem EntryName$
'
'        erg% = FindNextFile(SearchHandle, FindDataRec)
'        If (erg% = 0) Then Exit Do
'
'    Loop
'    erg% = FindClose(SearchHandle&)
'End If
'
'Call MsgBox(CStr(i) + " Datenbanken in " + BackupPath + " gesichert!", vbInformation)
'
'SqlBackup% = ret
'
'Call DefErrPop
'End Function

'Function SqlRestore%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SqlRestore%")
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
'Dim i%, j%, ind%, erg%, ret%, ok%
'Dim SearchHandle&, lRecs&
'Dim h$, s$, BackupPath$, DirMask$, DBname$
'Dim FindDataRec As WIN32_FIND_DATA
'
'BackupPath$ = Trim(MyInputBox("Sicherungs-Pfad:", "Rück-Sicherung der SQL-Datenbanken", "c:\sqldaten"))
'If (BackupPath$ = "") Then
'    SqlRestore = False
'    Call DefErrPop: Exit Function
'End If
'If (Right(BackupPath, 1) <> "\") Then
'    BackupPath = BackupPath + "\"
'End If
'
'i = 0
'DirMask$ = BackupPath + "*.bak"
'SearchHandle& = FindFirstFile(DirMask$, FindDataRec)
'If (SearchHandle& <> INVALID_HANDLE_VALUE) Then
'    Do
'        h$ = FindDataRec.cFileName
'        ind% = InStr(h$, Chr$(0))
'        If (ind% > 0) Then h$ = Left$(h$, ind% - 1)
'
'        ind% = InStr(h$, ".")
'        If (ind% > 0) Then h$ = Left$(h$, ind% - 1)
'        DBname$ = h$
'
'        If (sqlop.SqlDeleteDatabase(DBname, True)) Then
'            sqlop.ActiveConn.CommandTimeout = 300
'            SQLStr = "RESTORE DATABASE " + DBname
'            SQLStr = SQLStr + " FROM DISK='" + BackupPath + DBname + ".bak" + "'"
'            SQLStr = SQLStr + " WITH "
'            SQLStr = SQLStr + "MOVE '" + DBname + "' TO '" + sqlop.SqlServerDataPath + "\" + DBname + ".mdf',"
'            SQLStr = SQLStr + "MOVE '" + DBname + "_log' TO '" + sqlop.SqlServerDataPath + "\" + DBname + "_log.ldf'"
'            Call sqlop.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'            i = i + 1
'        End If
'
''        .AddItem EntryName$
'
'        erg% = FindNextFile(SearchHandle, FindDataRec)
'        If (erg% = 0) Then Exit Do
'
'    Loop
'    erg% = FindClose(SearchHandle&)
'End If
'
'Call MsgBox(CStr(i) + " Datenbanken von " + BackupPath + " rückgesichert!", vbInformation)
'
'SqlRestore% = ret
'
'Call DefErrPop
'End Function



Sub PermanentInventur()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PermanentInventur")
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
Dim i%, AnzDS%, ErstZeile%, iKeyLen%, abl%
Dim AltRecno&, OrgRecno&, l&
Dim AltKey$, h$, h2$, pzn$, SollLac$, IniKey$(1), OrgKey$

Do
    h$ = Trim(MyInputBox("Anzahl der zu inventierenden Artikel:", "PermanentInventur", "50"))
    If (h$ = "") Then
        Call DefErrPop: Exit Sub
    End If
    
    If (Val(h$) > 0) Then
        Exit Do
    End If
Loop
AnzDS = Val(h$)

Do
    h$ = Trim(MyInputBox("Lagercode der zu inventierenden Artikel:", "PermanentInventur", "(alle Lagercodes)"))
    If (h$ = "") Then
        Call DefErrPop: Exit Sub
    End If
    
    If (h$ = "(alle Lagercodes)") Then
        SollLac = ""
        Exit Do
    ElseIf (Len(h$) = 1) Then
        SollLac = h$
        Exit Do
    End If
Loop

Call StartAnimation(frmAction, "Ausdruck wird erstellt ...")

'BezugTitel$ = "Permanent-Inventur"

AnzDruckSpalten% = 9
ReDim DruckSpalte(AnzDruckSpalten% - 1)
With DruckSpalte(0)
    .Titel = "Pzn"
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "Artikel"
    .TypStr = String$(28, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    .Titel = ""
    .TypStr = String$(6, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(3)
    .Titel = ""
    .TypStr = String$(4, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(4)
    .Titel = "l.LieferDat"
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(5)
    .Titel = "Verfall"
    .TypStr = String$(6, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(6)
    'Avp
    .Titel = "Avp"
    .TypStr = String$(8, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(7)
    .Titel = "Lac"
    .TypStr = String$(3, "X")
    .Ausrichtung = "Z"
End With
With DruckSpalte(8)
    .Titel = "POS"
    .TypStr = String$(6, "9")
    .Ausrichtung = "R"
End With
'With DruckSpalte(9)
'    .Titel = ""
'    .TypStr = String$(7, "9")
'    .Ausrichtung = "R"
'End With

Call InitDruckZeile(True)
'DruckFontSize% = 10

If (para.Land = "D") Then
    iKeyLen% = 38
Else
    iKeyLen% = 35   '10
End If

IniKey(0) = "LastKey"
IniKey(1) = "LastRecno"
If (SollLac <> "") Then
    IniKey(0) = IniKey(0) + "_" + SollLac
    IniKey(1) = IniKey(1) + "_" + SollLac
End If

h$ = Space$(50)
l& = GetPrivateProfileString("PermanentInventur", IniKey(0), h$, h$, 51, INI_DATEI)
AltKey = Trim(Left$(h$, l&))
If (AltKey = "") Then
    AltKey = " "
End If
OrgKey = AltKey

'h$ = "00000"
'l& = GetPrivateProfileString("PermanentInventur", IniKey(1), h$, h$, 6, INI_DATEI)
'h$ = Left$(h$, l&)
'AltRecno = Val(h$)

DruckSeite% = 0
ErstZeile = True

h2$ = "Permanent-Inventur"
If (SollLac <> "") Then
    h2 = h2 + ", Lagercode " + SollLac
End If

If (Artikel.SqlServerDB) Then
    SQLStr$ = "SELECT TOP(" + CStr(AnzDS) + ")* FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
Else
    SQLStr$ = "SELECT TOP " + CStr(AnzDS) + " * FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
End If
SQLStr = SQLStr + " AND LagerKz<>0"
If (SollLac <> "") Then
    SQLStr = SQLStr + " AND Lac='" + SollLac + "'"
End If
SQLStr = SQLStr + " ORDER BY SortierName"
On Error Resume Next
ArtikelRec.Close
Err.Clear
On Error GoTo DefErr
ArtikelRec.Open SQLStr, Artikel.ActiveConn

i% = 0
Do
    If (ArtikelRec.EOF) Then
        AltKey = " "
        If (Artikel.SqlServerDB) Then
            SQLStr$ = "SELECT TOP(" + CStr(AnzDS) + ")* FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
        Else
            SQLStr$ = "SELECT TOP " + CStr(AnzDS) + " * FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
        End If
        SQLStr = SQLStr + " AND LagerKz<>0"
        If (SollLac <> "") Then
            SQLStr = SQLStr + " AND Lac='" + SollLac + "'"
        End If
        SQLStr = SQLStr + " ORDER BY SortierName"
        On Error Resume Next
        ArtikelRec.Close
        Err.Clear
        On Error GoTo DefErr
        ArtikelRec.Open SQLStr, Artikel.ActiveConn
    End If
    
    AltKey$ = ArtikelRec!SortierName
    Call Artikel.DB2DOS(ArtikelRec)
    
    If (AltKey = OrgKey) Then
        Exit Do
    End If
    
    pzn$ = ast.pzn
    
'    If (SollLac = "") Or (ast.Lac = SollLac) Then
        If (ErstZeile%) Then
            Call DruckKopf(h2$)
            ErstZeile% = 0
        End If
        
        h$ = pzn
        h$ = h$ + vbTab + ast.kurz
        h$ = h$ + vbTab + ast.meng
        h$ = h$ + vbTab + ast.meh
        If (ass.lld > 0) Then
            h$ = h$ + vbTab + sDate(ass.lld)
        Else
            h$ = h$ + vbTab
        End If
        
        abl% = ass.abl2
        If (abl <= 0) Then
            abl = ass.abl1
        ElseIf (ass.abl1 > 0) And (ass.abl1 < abl) Then
            abl = ass.abl1
        End If
        
        If (abl% > 0) Then
            h$ = h$ + vbTab + Right$(sDate(abl%), 4)
        Else
            h$ = h$ + vbTab
        End If
        
        h$ = h$ + vbTab + Format(ast.avp, "0.00")
        h$ = h$ + vbTab + ast.Lac + ass.Lac2
        h$ = h$ + vbTab + Format(ass.poslag, "0")
        h$ = h$ + vbTab
                    
        Call DruckZeile(h$)
        If (i% Mod 3 = 2) Then
            Printer.CurrentY = Printer.CurrentY + 60
        End If
    
        If (Printer.CurrentY > Printer.ScaleHeight - 1100) Then
            Call DruckFuss
            Call DruckKopf(h2$)
        End If
        
        i% = i% + 1
        If (i% >= AnzDS) Then
            Exit Do
        End If
'    End If
    
    ArtikelRec.MoveNext
Loop

l& = WritePrivateProfileString("PermanentInventur", IniKey(0), AltKey$, INI_DATEI)
'l& = WritePrivateProfileString("PermanentInventur", IniKey(1), Str$(AltRecno), INI_DATEI)

If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If

Call StopAnimation(frmAction)

Call DefErrPop
End Sub

Sub ArtikelLöschen(LöschPzn$, Optional LöschModus% = 15)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ArtikelLöschen")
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
Dim i%, lm%, ldat%
Dim NewMatch$, NewEan$, sKurz$, hPzn$, sDebug$, txt$, h$, h2$
Dim AbLieferDatum As Date
Dim MatchArt As clsMatchArtikel
Dim MatchHilfsTaxe As clsMatchHilfsTaxe

If (LöschModus% = 15) Then
    With ast
        .kurz = Left$(Trim(frmAction.txtHeader(1).text) + Space$(50), Len(.kurz))
        .meng = Right$(Space$(50) + Trim(frmAction.txtHeader(2).text), Len(.meng))
        .meh = Left$(Trim(frmAction.txtHeader(3).text) + Space$(50), Len(.meh))
        .KurzNeu = Trim(frmAction.txtHeader(1).text)
        .MengNeu = Trim(frmAction.txtHeader(2).text)
    End With
    txt$ = ast.KurzNeu + " " + ast.MengNeu + " " + ast.meh
    
    If (xVal(frmAction.txtStammdaten3(13).text) > 0) Then
        Call MessageBox("Problem: '" + txt + "' kann nicht gelöscht werden, solange ein POS-Bestand eingetragen ist !", vbCritical)
        Call DefErrPop: Exit Sub
    End If
    
    If (MessageBox("'" + txt + "' löschen ?", vbYesNo Or vbDefaultButton2 Or vbQuestion) <> vbYes) Then
        Call DefErrPop: Exit Sub
    End If
End If

sDebug$ = ""
Call WinArtDebug(sDebug$)
sDebug$ = "Löschen von " + LöschPzn$
Call WinArtDebug(sDebug$)
'
txt$ = Space$(36)
'FabsErrf% = ast.IndexSearch(0, LöschPzn$, FabsRecno&)
'If (FabsErrf% = 0) Then
'    ast.GetRecord (FabsRecno& + 1)
'    txt$ = ast.kurz + ast.meng + " " + ast.meh
'End If
'SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + LöschPzn
'FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
'ArtikelRec.Close
'If (FabsErrf = 0) Then
'    txt$ = ast.kurz + ast.meng + " " + ast.meh
'End If

If (StammdatenModus% = 0) Then
    If (LöschModus = 1) Then
        If (Artikel.SqlServerDB) Then
            SQLStr$ = "DELETE ARTIKEL WHERE Pzn=" + LöschPzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
            SQLStr$ = "DELETE ABGABEN WHERE Pzn=" + LöschPzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
            SQLStr$ = "DELETE Lieferungen WHERE Pzn=" + LöschPzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
        Else
            SQLStr$ = "DELETE * FROM ARTIKEL WHERE Pzn=" + LöschPzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
            SQLStr$ = "DELETE * FROM ABGABEN WHERE Pzn=" + LöschPzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
            SQLStr$ = "DELETE * FROM Lieferungen WHERE Pzn=" + LöschPzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
        End If
            
        If (LagerOk) Then
            SQLStr = "DELETE * FROM Lagereinteilung "
            SQLStr = SQLStr + " WHERE PZN=" + LöschPzn
            LagerDB.Execute (SQLStr)
            DBEngine.Idle dbRefreshCache
        End If
    Else
        SQLStr = "UPDATE Artikel SET"
        SQLStr = SQLStr + " LagerKz=" + CStr(0)
        SQLStr = SQLStr + ", AnlageDatum='" + Format(Now, "DD.MM.YYYY") + "'"
        If (LöschModus = 2) Then
            SQLStr = SQLStr + ", Poslag=" + CStr(0)
        ElseIf (LöschModus = 15) Then
            SQLStr = SQLStr + ", Poslag=0"
            SQLStr = SQLStr + ", AblaufDatum1='" + OpDatum2String(0) + "'"
            SQLStr = SQLStr + ", AblaufDatum2='" + OpDatum2String(0) + "'"
            SQLStr = SQLStr + ", Lac=' '"
            SQLStr = SQLStr + ", Lac2=' '"
            SQLStr = SQLStr + ", halt=' '"
            SQLStr = SQLStr + ", Lief=0"
        End If
        SQLStr = SQLStr + " WHERE Pzn=" + LöschPzn$
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        
        If (LagerOk) Then
            SQLStr = "UPDATE Lagereinteilung SET Ist=0"
            SQLStr = SQLStr + " WHERE PZN=" + LöschPzn
            LagerDB.Execute (SQLStr)
            DBEngine.Idle dbRefreshCache
        End If
    
    End If
    
'    If (LöschModus% And 1) Then
'        If (Artikel.SqlServerDB) Then
'            SQLStr$ = "DELETE ARTIKEL WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE ABGABEN WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE Lieferungen WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'        Else
'            SQLStr$ = "DELETE * FROM ARTIKEL WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE * FROM ABGABEN WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE * FROM Lieferungen WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'        End If
'    Else
'        SQLStr = "UPDATE Artikel SET"
'        SQLStr = SQLStr + " LagerKz=" + CStr(0)
'        SQLStr = SQLStr + ", Poslag=" + CStr(0)
'        SQLStr = SQLStr + ", OptBM=" + uFormat(0, "0.0")
'        SQLStr = SQLStr + ", Lief=" + CStr(0)
'        SQLStr = SQLStr + ", BM=" + CStr(0)
'        SQLStr = SQLStr + ", MM=" + CStr(0)
'        SQLStr = SQLStr + ", vBM=" + CStr(0)
'        SQLStr = SQLStr + ", vMM=" + CStr(0)
'        SQLStr = SQLStr + ", halt='" + SqlString(Space(Len(ass.halt))) + "'"
'
'        h = "01.01.1900"
'        SQLStr = SQLStr + ", LetztLieferDatum='" + h + "'"
'
'        SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(0)
'
'        h = "01.01.1900"
'        SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
'
'        h = "01.01.1900"
'        SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
'
'        SQLStr = SQLStr + ", Lag=" + CStr(0)
'        SQLStr = SQLStr + ", pp='" + SqlString(Space(Len(ass.pp))) + "'"
'        SQLStr = SQLStr + ", Ean='" + SqlString(Space(Len(ass.ean))) + "'"
'
'        h = sDate(ass.anlage)
'        If (h = "") Then
'            h = "01.01.1900"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
'        SQLStr = SQLStr + ", AnlageDatum='" + h + "'"
'
'        SQLStr = SQLStr + ", TaraPlatz=" + CStr(0)
'        SQLStr = SQLStr + ", TaraLager=" + CStr(0)
'        SQLStr = SQLStr + ", TaraMM=" + CStr(0)
'        SQLStr = SQLStr + ", FilialePlatz=" + CStr(0)
'        SQLStr = SQLStr + ", FilialeLager=" + CStr(0)
'        SQLStr = SQLStr + ", FilialeMM=" + CStr(0)
'        SQLStr = SQLStr + ", Pk=" + CStr(0)
'        SQLStr = SQLStr + ", LagerBew='" + SqlString(Space(Len(ass.lagbew))) + "'"
'        SQLStr = SQLStr + ", Lac2='" + SqlString(Space(Len(ass.Lac2))) + "'"
'        SQLStr = SQLStr + ", RowaÜberlagerKz='" + SqlString(Space(Len(ass.RowaUeberLagerKz))) + "'"
'
'        For i = 1 To 4
'            SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "=" + CStr(0)
'            SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "=" + CStr(0)
'            SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "=" + CStr(0)
'        Next i
'
'        SQLStr = SQLStr + " WHERE Pzn=" + LöschPzn$
'        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'    End If
Else
    If (Val(LöschPzn$) = 0) Then
        If (Artikel.SqlServerDB) Then
            SQLStr$ = "DELETE ARTIKEL WHERE Id=" + CStr(Hsatz)
        Else
            SQLStr$ = "DELETE * FROM ARTIKEL WHERE Id=" + CStr(Hsatz)
        End If
    Else
        If (Artikel.SqlServerDB) Then
            SQLStr$ = "DELETE ARTIKEL WHERE Pzn=" + LöschPzn
        Else
            SQLStr$ = "DELETE * FROM ARTIKEL WHERE Pzn=" + LöschPzn
        End If
    End If
    Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    
'    Set MatchHilfsTaxe = New clsMatchHilfsTaxe
'    Call MatchHilfsTaxe.InitMatch
'
'    hPzn$ = LöschPzn$
'    If (Trim(hPzn$) = "") Then
'        hPzn$ = Trim(txtHeader(0).text)
'    End If
'    If (Trim(hPzn$) = "") Then
'        hPzn$ = Space$(7)
'    End If
'
'    If (Trim(hPzn$) = "") Then
'        FabsErrf% = 0
'        FabsRecno = Hsatz&
'    Else
'        FabsErrf% = hTaxe.IndexSearch(0, hPzn$, FabsRecno&)
'    End If
'
'    If (FabsErrf% = 0) Then
'        Hsatz& = FabsRecno&
'        hTaxe.GetRecord (FabsRecno& + 1)
'
'        FabsErrf% = hTaxe.IndexDelete(0, Hsatz&, hPzn$, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            sKurz$ = hTaxe.kurz '+ ast.meng + ast.meh
'            NewMatch$ = MatchHilfsTaxe.MakeMatchCode(sKurz$, 2)
'            Call CharToOem(NewMatch$, NewMatch$)
'            FabsErrf% = hTaxe.IndexDelete(1, Hsatz&, NewMatch$, FabsRecno&)
'        End If
'
'        If (FabsErrf% <> 0) Then
'            sDebug$ = "Löschen nicht durchführbar! Bitte Hilfstaxe reorganisieren!"
'            Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
'            Call DefErrPop: Exit Sub
'        End If
'
'        Call hTaxe.DeleteRecord(Hsatz& + 1)
'    End If
End If
        
If (LöschModus% = 15) Then
    Call frmAction.EnableAuswahl
End If

Call DefErrPop
End Sub

Function ArtikelAufLagernehmen%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ArtikelAufLagernehmen%")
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
Dim OrgAsatz&, OrgSsatz&

ret% = 0

If (MessageBox("Artikel auf Lager nehmen ?", vbYesNo Or vbDefaultButton2) = vbYes) Then
    If (StammdatenModus% > 0) And (Hsatz& = 0) Then
        Hsatz& = 1
        ret% = True
    ElseIf (Asatz& > 0) And (Ssatz& > 0) Then
        ret = MerkzettelAktiv
    Else
        Asatz& = 1
        Ssatz = 1
        ret% = True
        
    '    OrgAsatz& = Asatz&
    '    OrgSsatz& = Ssatz&
    '
    '    ArtikelAusMerkzettel% = 1
    '    frmInStamm.Show 1
    '
    '    If (OrgAsatz& <> Asatz&) Or (OrgSsatz& <> Ssatz&) Then
    '        ret% = True
    '    End If
    End If
End If

ArtikelAufLagernehmen% = ret%

Call DefErrPop
End Function


Function InfoTexteAusdruck%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InfoTexteAusdruck%")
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
Dim i%, j%, ErstZeile%, drucken%, ze%, KuNr%, y%
Dim Alphabetisch%, ab%, bis%, lauf%, SerienBrief%
Dim AltRecno&, kAltRecno&, uAltRecno&
Dim h$, Key$

Dim KuMax%, KundeNeu%, p%, gedruckt%, NextMulti%, InklKopf%, LastInkl%, DruckSortierung%
Dim SollStartMonat%, SERIEN_BRIEF%
Dim ok%, iGeb%, jahr%, NurInTaxe%
Dim proz!
Dim Rabatt#
Dim KunNam$, KunAdr$, h2$, AuswahlKz$, TrennChar1$, TrennChar2$, pzn$

Call StartAnimation(frmAction, "Ausdruck wird erstellt ...")

Alphabetisch% = True

BezugTitel$ = "Infotexte"

AnzDruckSpalten% = 5
ReDim DruckSpalte(AnzDruckSpalten% - 1)
With DruckSpalte(0)
    .Titel = "Pzn"
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "Artikel"
    .TypStr = String$(38, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    .Titel = ""
    .TypStr = String$(7, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(3)
    .Titel = ""
    .TypStr = String$(4, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(4)
    .Titel = "NurTaxe"
    .TypStr = String$(5, "X")
    .Ausrichtung = "Z"
End With

Call InitDruckZeile(True)

DruckSeite% = 0
            

With frmAction.flxDruckSort
    .Rows = 0
    .Cols = 3
End With

For AktDruckModus% = 0 To 1
    ErstZeile% = True
    ze% = 0
    
    If (AktDruckModus% = 0) Then
    Else
        ab% = 0
        bis% = frmAction.flxDruckSort.Rows - 1
    End If
    
    lauf% = ab% - 1
    Do
        If (AktDruckModus% = 0) Then
            If (ErstZeile%) Then
                SQLStr$ = "SELECT DISTINCT Pzn FROM ArtikelInfo"
                On Error Resume Next
                ArtikelInfoRec.Close
                Err.Clear
                On Error GoTo DefErr
                ArtikelInfoRec.Open SQLStr, Artikel.ActiveConn
            Else
                ArtikelInfoRec.MoveNext
            End If
            ErstZeile = 0
        
            If (ArtikelInfoRec.EOF) Then
                Exit Do
            End If
            
            pzn = PznString(ArtikelInfoRec!pzn)
        Else
            With frmAction.flxDruckSort
                lauf% = lauf% + 1
                If (lauf% >= .Rows) Then
                    Exit Do
                End If
                pzn$ = .TextMatrix(lauf%, 0)
            End With
        End If
        
        drucken% = True
        If (drucken%) Then
            If (ErstZeile%) And (AktDruckModus% = 1) Then
                Call DruckKopf
                ErstZeile% = 0
            End If
            
            NurInTaxe% = 0
            FabsErrf = 99
            
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            If (FabsErrf <> 0) Then
                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn
                'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
                On Error Resume Next
                TaxeRec.Close
                Err.Clear
                On Error GoTo DefErr
                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
                If (TaxeRec.EOF = False) Then
                    FabsErrf = 0
                    NurInTaxe% = True
                    Call Taxe2ast(pzn$)
                End If
            End If
            ArtikelRec.Close
            
            If (AktDruckModus% = 0) Then
'                h2$ = ""
                If (FabsErrf% = 0) Then
                    h2$ = ast.kurz + ast.meng + ast.meh
                    h$ = pzn$ + vbTab + h2$ + vbTab
                    frmAction.flxDruckSort.AddItem h$
                End If
            Else
                h$ = ast.pzn
                h$ = h$ + vbTab + ast.KurzNeu
                h$ = h$ + vbTab + ast.MengNeu
                h$ = h$ + vbTab + ast.meh
                h$ = h$ + vbTab
                
                If (NurInTaxe%) Then
                    h$ = h$ + Chr$(214)
                End If
                h$ = h$ + vbTab
                
                Call DruckZeile(h$)
            
                Printer.FontSize = DruckFontSize% - 2
                SQLStr$ = "SELECT * FROM ArtikelInfo WHERE PZN=" + ast.pzn + " ORDER BY LaufNr"
                On Error Resume Next
                ArtikelInfoRec.Close
                Err.Clear
                On Error GoTo DefErr
                ArtikelInfoRec.Open SQLStr, Artikel.ActiveConn
                Do
                    If (ArtikelInfoRec.EOF) Then
                        Exit Do
                    End If
                    
                    h = CheckNullStr(ArtikelInfoRec!TextZeile)
                    If (h <> "") Then
                        h$ = vbTab + h$ + vbTab + vbTab + vbTab
                        Call DruckZeile(h$)
                    End If
                    
                    ArtikelInfoRec.MoveNext
                Loop
                ArtikelInfoRec.Close
                Printer.FontSize = DruckFontSize%
                
                Printer.CurrentY = Printer.CurrentY + 90
                
                If (Printer.CurrentY > Printer.ScaleHeight - 1100) Then
                    Call DruckFuss
                    Call DruckKopf
                End If
            End If
        End If
    Loop
    
    With frmAction.flxDruckSort
        If (.Rows = 0) Then
            Exit For
        End If
        
        .row = 0
        If (Alphabetisch%) Then
            .col = 1
        End If
        .RowSel = .Rows - 1
        .ColSel = .col
        .Sort = 5
    End With
Next AktDruckModus%

If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If

InfoTexteAusdruck% = Not (ErstZeile%)

Call StopAnimation(frmAction)

Call DefErrPop
End Function

Function VerfallSpeichern%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("VerfallSpeichern%")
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
Dim i%, AblMonat%, AblJahr%, xAbl%, Ssatz%
Dim ActMenge%
Dim h$

SQLStr$ = "DELETE * FROM VerfallDaten WHERE Pzn=" + StammdatenPzn
VerfallDB.Execute (SQLStr$)

With frmAction.flxStammdaten8(0)
    For i = .FixedRows To (.Rows - 1)
        ActMenge = Val(.TextMatrix(i, 3))
        If (ActMenge > 0) Then
            h$ = .TextMatrix(i, 1)
            
            AblMonat% = Mid$(h$, 1, 2)
            AblJahr% = Mid$(h$, 3, 2)
            AblMonat% = AblMonat% + 1
            If (AblMonat% > 12) Then
                AblMonat% = 1
                AblJahr% = AblJahr% + 1
            End If
            h$ = "01" + Format(AblMonat%, "00") + Format(AblJahr%, "00")
            xAbl% = iDate(h$) - 1
            h$ = sDate(xAbl)
            
            
            h = "'" + Left$(h, 2) + "." + Mid$(h, 3, 2) + ".20" + Mid(h, 5, 2) + " 00:00" + "'"
            SQLStr = "INSERT INTO Verfalldaten (Pzn,Verfall,Menge) VALUES (" + StammdatenPzn + "," + h + "," + CStr(ActMenge) + ")"
            VerfallDB.Execute (SQLStr)
            DBEngine.Idle dbRefreshCache
        End If
    Next i
End With

'FabsErrf% = ass.IndexSearch(0, VerfallPzn$, FabsRecno&)
'If (FabsErrf% = 0) Then
'    ssatz% = CInt(FabsRecno&)
'    ass.GetRecord (ssatz% + 1)
    
    'Ablauf eintragen ------------------------------------------------------------
    ass.abl1 = 0
    ass.abl2 = 0
    
    SQLStr$ = "SELECT * FROM VerfallDaten WHERE Pzn=" + StammdatenPzn
    SQLStr$ = SQLStr$ + " AND (Menge>0)"
    SQLStr$ = SQLStr$ + " ORDER BY Verfall"
    Set VerfallRec2 = VerfallDB.OpenRecordset(SQLStr$)
    For i = 1 To 2
        If (VerfallRec2.EOF) Then
            Exit For
        End If
        
        ActMenge = CheckNullInt(VerfallRec2!menge)
        If (ActMenge > 0) Then
            h = Format(VerfallRec2!Verfall, "DDMMYY")
            xAbl = iDate(h)
            If (i = 1) Then
                ass.abl1 = xAbl
                ass.abl2 = xAbl
            Else
                ass.abl2 = xAbl
            End If
        End If
        
        VerfallRec2.MoveNext
    Next i
    
'    ass.PutRecord (ssatz + 1)
'End If


VerfallSpeichern% = True

Call DefErrPop
End Function

Sub VerfallReorg()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("VerfallReorg")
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
Dim i%, j%, ActMenge%, xAbl%, AnzDS%
Dim ok%
Dim h$, pzn$, AltKey$

Call StartAnimation(frmAction, "Verfalldaten werden reorganisiert ...")

AnzDS% = 300 ' opBereich.ArbeitAnzZeilen * 10
If (Artikel.SqlServerDB) Then
    SQLStr$ = "SELECT TOP(" + CStr(AnzDS) + ")* FROM " + "Artikel"
Else
    SQLStr$ = "SELECT TOP " + CStr(AnzDS) + " * FROM " + "Artikel"
End If
'SQLStr = SQLStr + " AND LagerKz<>0"
SQLStr = SQLStr + " ORDER BY SortierName"
On Error Resume Next
ArtikelRec.Close
Err.Clear
On Error GoTo DefErr
ArtikelRec.Open SQLStr, Artikel.ActiveConn

Do
    If (ArtikelRec.EOF) Then
        If (Artikel.SqlServerDB) Then
            SQLStr$ = "SELECT TOP(" + CStr(AnzDS) + ")* FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
        Else
            SQLStr$ = "SELECT TOP " + CStr(AnzDS) + " * FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
        End If
'        SQLStr = SQLStr + " AND LagerKz<>0"
        SQLStr = SQLStr + " ORDER BY SortierName"
        On Error Resume Next
        ArtikelRec.Close
        Err.Clear
        On Error GoTo DefErr
        ArtikelRec.Open SQLStr, Artikel.ActiveConn
    End If
    
    If (ArtikelRec.EOF) Then
        Exit Do
    End If
    
    AltKey$ = ArtikelRec!SortierName
    Call Artikel.DB2DOS(ArtikelRec)
    
    pzn$ = ass.pzn
    
    ok% = True
    If (Val(ass.pzn) = 0) Or (ass.pzn = "9999999") Then
        ok% = 0
    End If
    
    If (ok) Then
        'Ablauf eintragen ------------------------------------------------------------
        ass.abl1 = 0
        ass.abl2 = 0
        
        SQLStr$ = "SELECT * FROM VerfallDaten WHERE Pzn=" + pzn
        SQLStr$ = SQLStr$ + " AND (Menge>0)"
        SQLStr$ = SQLStr$ + " ORDER BY Verfall"
        Set VerfallRec2 = VerfallDB.OpenRecordset(SQLStr$)
        For j = 1 To 2
            If (VerfallRec2.EOF) Then
                Exit For
            End If
            
            ActMenge = CheckNullInt(VerfallRec2!menge)
            If (ActMenge > 0) Then
                h = Format(VerfallRec2!Verfall, "DDMMYY")
                xAbl = iDate(h)
                If (j = 1) Then
                    ass.abl1 = xAbl
                    ass.abl2 = xAbl
                Else
                    ass.abl2 = xAbl
                End If
            End If
            
            VerfallRec2.MoveNext
        Next j
    
        SQLStr = "UPDATE Artikel SET"
                
'        h = sDate(ass.abl1)
'        If (h = "") Then
'            h = "01.01.1900"
'        Else
'           h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
        h = OpDatum2String(ass.abl1)
        SQLStr = SQLStr + " AblaufDatum1='" + h + "'"
        
'        h = sDate(ass.abl2)
'        If (h = "") Then
'            h = "01.01.1900"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
        h = OpDatum2String(ass.abl2)
        SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
            
        SQLStr = SQLStr + " WHERE Pzn=" + pzn
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
    
    ArtikelRec.MoveNext
Loop
ArtikelRec.Close

Call StopAnimation(frmAction)

Call DefErrPop
End Sub

Function Artikelgruppe$(ag%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Artikelgruppe$")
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
Dim i%, ARTGRUPPEN_ID%, X%
Dim h$, z$, AgNeu$, ret$

ret$ = ""

h$ = "ARTGRP.DAT"
If (Dir$(h$) <> "") Then
    ARTGRUPPEN_ID% = FreeFile
    Open h$ For Input As #ARTGRUPPEN_ID%
    Do
        If (EOF(ARTGRUPPEN_ID%)) Then
            Exit Do
        End If
        Line Input #ARTGRUPPEN_ID%, z$
        If (ag% < 0) Then
            ret$ = ret$ + Left$(z$, 2) + "@" + Mid$(z$, 4) + "@" + vbCr
        ElseIf (Val(Left$(z$, 2)) = ag%) Then
            ret$ = Mid$(z$, 4)
            Exit Do
        End If
    Loop
    Close #ARTGRUPPEN_ID%
End If

Artikelgruppe$ = ret$

Call DefErrPop
End Function

Function GetMindestAnsatz!(MinCode$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetMindestAnsatz!")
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
Dim ret!

If MinCode$ = "1" Then
    '1 Code nur für Wasser
    ret! = 5
Else
    'alle anderen
    ret! = 30
End If

GetMindestAnsatz! = ret!

Call DefErrPop
End Function

Sub MachEtiketten()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachEtiketten")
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
Dim pp%, ppMax%, ppGes%
Dim lRecs&
Dim s$
Dim etik As clsEtiketten
Dim etikettenDB As clsEtikettenDB

pp% = 0
If (Asatz& > 0) And (Ssatz& > 0) Then
    If (Val(StammdatenPzn$) <> 9999999) And (ass.poslag > 0) Then
        pp% = PosArtikel%
    End If
End If
If (pp%) Then
    pp% = Abs(MessageBox("Etiketten für diesen Artikel erzeugen?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes)
End If

If (pp% = 0) Then
    Call DefErrPop: Exit Sub
End If

Set etik = New clsEtiketten
Set etikettenDB = New clsEtikettenDB

If (etikettenDB.DBvorhanden) Then
    Call etikettenDB.OpenDB
    
    etik.pzn = StammdatenPzn$
    etik.menge = ass.poslag
    etik.druck = " "
    etik.zusatz = "  "
    etik.Asatz = 0
    etik.Lief = 0
    etik.datum = 0
    etik.Knr = 0    'String(2, 0)
    etik.rest = String(44, 0)
    ppMax% = ppMax% + 1
    
    With etik
        If (.datum > 0) Then
            s = sDate(.datum)
        Else
            s = "010100"
        End If
        s = Left(s, 2) + "." + Mid(s, 3, 2) + ".20" + Mid(s, 5, 2) '+ " " + Format(zeit! \ 3600!, "00") + ":" + Format((zeit! Mod 3600!) \ 60, "00")
        
        SQLStr = "INSERT INTO Etiketten (Pzn,Typ,Datum,Menge,Knr,Lief,Druck)"
        SQLStr = SQLStr + " VALUES (" + .pzn + "," + CStr(.Typ) + ",'" + s + "'," + CStr(.menge) + "," + CStr(.Knr) + "," + CStr(.Lief)
        SQLStr = SQLStr + ",'" + .druck + "'"
        SQLStr = SQLStr + ")"
        Call etikettenDB.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End With
    
    etikettenDB.CloseDB
Else
    etik.OpenDatei
    If (etik.DateiLen = 0) Then
        etik.ErstMax = 0
        etik.erstges = 0
        etik.erstrest = String(etik.DateiLen, 0)
        etik.PutRecord (1)
    End If
    
    Call etik.SatzLock(1)
    Call etik.GetRecord(1)
    ppMax% = etik.ErstMax
    ppGes% = etik.erstges
    
    etik.pzn = StammdatenPzn$
    etik.menge = ass.poslag
    etik.druck = " "
    etik.zusatz = "  "
    etik.Asatz = 0
    etik.Lief = 0
    etik.datum = 0
    etik.Knr = 0    'String(2, 0)
    etik.rest = String(44, 0)
    ppMax% = ppMax% + 1
    etik.PutRecord (ppMax% + 1)
    ppGes% = ppGes% + ass.poslag
    
    Call etik.GetRecord(1)
    etik.ErstMax = ppMax%
    etik.erstges = ppGes%
    Call etik.PutRecord(1)
    Call etik.SatzUnLock(1)
    
    etik.CloseDatei
End If

Call DefErrPop
End Sub

Function KompletterLagerName$(Id&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KompletterLagerName$")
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
Dim lId&
Dim ret$
Dim lRec As Recordset

ret$ = ""
lId = Id

'If (lId = LAGER_VK_PLÄTZE) Then
'    ret = "Vk-Plätze"
'ElseIf (lId = LAGER_FILIALE) Then
'    ret = "Filiale"
'ElseIf (lId = LAGER_AUTOMAT) Then
'    ret = "Automaten-Lager"
'Else
    Do
        SQLStr = "SELECT * FROM Lager WHERE Id=" + CStr(lId)
        Set lRec = LagerDB.OpenRecordset(SQLStr)
        If (lRec.EOF) Then
            Exit Do
        End If
        
        If (ret <> "") Then
'            ret = " / " + ret
            ret = vbCr + ret
        End If
        ret = Trim(lRec!Bezeichnung) + ret
        
        lId = lRec!ParentId
        If (lId = 0) Then
            Exit Do
        End If
    Loop
'End If

KompletterLagerName = ret

Call DefErrPop
End Function

Function MakeSortierName$(sKomprimiert$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MakeSortierName$")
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
    
ret = sKomprimiert
    
If (Gemuese) Then
Else
    SQLStr$ = "SELECT TOP 1 * FROM TAXE WHERE Komprimiert<'" + sKomprimiert + "'"
    SQLStr = SQLStr + " ORDER BY Komprimiert DESC, SortierName DESC"
    TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
    If Not (TaxeRec.EOF) Then
        ret = TaxeRec!SortierName + "01"
    End If
    TaxeRec.Close
End If

MakeSortierName = ret

Call DefErrPop
End Function

Function Mdb2Sql%(sDatabase$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Mdb2Sql%")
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
Dim j%, k%, l%, m%, erg%, Prozent%, SchonDa%, xAktiv%, iLm%, ind%, MitFehlern%, ErrNumber%
Dim i&, MaxDS&, AltRecno&, lRecs&, AktPzn&, ErrorNr&
Dim dVal#
Dim AltKey$, pzn$, bText$, h$, h2$, DbName$, sTabelle$, s$
Dim SqlInsertStr$, SqlValuesStr$, EuroFelder$, KonvStr$, PrimaryKey$, PrimaryKeyErsatz$, SQLStr$
Dim MdbRec As Recordset
Dim MdbRec2 As Recordset
Dim DB As Database
Dim Td As TableDef
Dim fld As Field
Dim idx As index
Dim FaktConn As New ADODB.Connection
Dim AdoRec As New ADODB.Recordset
'Dim VerkaufDB As New clsVerkaufDB
'Dim BezugDB As New clsBezugDB
Dim Mdb2SqlLog%

'Call sqlop.SqlDeleteDatabase(sDatabase)

s$ = s$ + " Falls Sie die vorhandenen Access-" + sDatabase + " zu SQL-Daten konvertieren wollen, bestätigen Sie bitte mit JA." + vbCrLf + vbCrLf
s$ = s$ + " Ansonsten bestätigen Sie bitte mit NEIN."
If (MessageBox(s$, vbYesNo Or vbCritical Or vbDefaultButton2) <> vbYes) Then
    Mdb2Sql = 0
    Call DefErrPop: Exit Function
End If

Mdb2SqlLog = FreeFile
Open "Mdb2Sql.LOG" For Append As #Mdb2SqlLog%

MitFehlern = 0

Load frmMdb2Sql
frmMdb2Sql.Show
'frmMdb2Sql.Caption = "Konvertieren Lagerbew.mdb"
frmMdb2Sql.Caption = "Konvertieren " + sDatabase
frmMdb2Sql.picStatus.Cls

If (UCase(sDatabase) = "LAGERBEWEGUNGEN") Or (UCase(sDatabase) = "ABSAGEN") Then
    sDatabase = sDatabase + sqlop.SqlGetSuffix
    
    Dim SqlServerInd%
    SqlServerInd = 1
    If (Trim(sqlop.SqlServer(3)) <> "") Then
        SqlServerInd = 3
    End If
    erg = sqlop.SqlCreateDatabase(sDatabase, sDatabase, SqlServerInd)
    If (erg) Then
        h = sqlop.SqlConnectionString(SqlServerInd)
        FaktConn.ConnectionString = Left(h, Len(h) - 1) + sDatabase + "; Data Source=" + sqlop.SqlServer(SqlServerInd)

        FaktConn.CursorLocation = adUseClient
        FaktConn.CommandTimeout = 300
        On Error Resume Next
        Err.Clear
        FaktConn.Open
        ErrNumber = Err.Number
        On Error GoTo DefErr
        erg = (ErrNumber = 0)
    End If
    If (erg = 0) Then
    End If

    Set DB = OpenDatabase(IIf(UCase(sDatabase) = "LAGERBEWEGUNGEN", "lagerbew.mdb", "absagen.mdb"), False, True)
    
    EuroFelder = ",Preis,Aconto,Offen,OrgPreis,PreisGes,Kp,ActPreis,"
    EuroFelder = UCase(EuroFelder)
    
    PrimaryKeyErsatz = ""   '",Verkauf:Unique,"
    PrimaryKeyErsatz = UCase(PrimaryKeyErsatz)
    
    For Each Td In DB.TableDefs
        sTabelle = Td.Name
        If (Left(UCase(sTabelle), 4) <> "MSYS") Then
            SQLStr = ""
            j = 0
            For Each fld In Td.Fields
                h = fld.Name
                If (UCase(h) = "DEFAULT") Then
                    h = "DefaultX"
                End If
                If (InStr(EuroFelder, "," + UCase(h) + ",") > 0) And (fld.Type <> dbLong) Then
                    h2 = "decimal(12, 2)"
                ElseIf (UCase(h) = "ID") And (fld.Type = dbLong) Then
        '            h2 = "int IDENTITY PRIMARY KEY"
        '            h2 = "UNIQUEIDENTIFIER DEFAULT NEWID() PRIMARY KEY"
        '            h2 = "CAST(CAST(newid() AS binary(3)) AS int)"
    '                h2 = "INT  DEFAULT Checksum(NEWID()) PRIMARY KEY"
                    h2 = "int IDENTITY PRIMARY KEY"
                ElseIf (fld.Attributes And dbAutoIncrField) Then
                    h2 = "int IDENTITY PRIMARY KEY"
                ElseIf (fld.Type = dbBoolean) Then
                    h2 = "Bit"
                ElseIf (fld.Type = dbByte) Then
                    h2 = "TinyInt"
                ElseIf (fld.Type = dbInteger) Then
                    h2 = "SmallInt"
                ElseIf (fld.Type = dbLong) Then
                    h2 = "Int"
                ElseIf (fld.Type = dbSingle) Then
                    h2 = "Float"
                ElseIf (fld.Type = dbDouble) Then
                    h2 = "Float"
                ElseIf (fld.Type = dbDate) Then
                    h2 = "Datetime"
                ElseIf (fld.Type = dbText) Then
                    If (fld.Size = 1) Then
                        h2 = "char(1)"
                    Else
                        h2 = "VarChar(" + CStr(fld.Size) + ")"
                    End If
                End If
                
                SQLStr = SQLStr + h + " " + h2 + ","
            Next
            
            If (UCase(sTabelle) = "ABSAGEN") Then
                SQLStr = SQLStr + " BF Datetime,"
                SQLStr = SQLStr + " ATCcode VarChar(7),"
                SQLStr = SQLStr + " GhKz TinyInt,"
            End If
            
'            If (UCase(sTabelle) = "VERKAUF") Then
'                h2 = "TinyInt"
'                h = "Verfügbarkeit"
'                SQLStr = SQLStr + h + " " + h2 + ","
'                h = "AutIdemKreuz"
'                SQLStr = SQLStr + h + " " + h2 + ","
'            End If
            
            If (SQLStr <> "") Then
                With frmMdb2Sql.picStatus
                    .CurrentY = .CurrentY + 150
                    KonvStr = sTabelle
                    .CurrentX = 450
                    frmMdb2Sql.picStatus.Print KonvStr;
                    DoEvents
                End With
                
                SQLStr = Left(SQLStr, Len(SQLStr) - 1)
                SQLStr = "CREATE TABLE " + sTabelle + " (" + SQLStr + ")"
                Call FaktConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
        
                PrimaryKey = ""
                For Each idx In Td.Indexes
                    h = idx.Name
                    If (idx.Primary) Then
                        PrimaryKey = h
                    End If
                    If (UCase(h) = "UNIQUE") Then
                        h = "UniqueMDB"
                    End If
                    SQLStr = "CREATE INDEX " + h + " ON " + sTabelle + "("
                    For Each fld In idx.Fields
                        SQLStr = SQLStr + fld.Name
                        If (fld.Attributes And dbDescending) Then
                            SQLStr = SQLStr + " DESC"
                        End If
                        SQLStr = SQLStr + ","
                    Next
                    SQLStr = Left(SQLStr, Len(SQLStr) - 1) + ")"
                    Call FaktConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
                Next
                ind = InStr(PrimaryKeyErsatz, "," + UCase(sTabelle) + ":")
                If (ind > 0) Then
                    h = Mid$(PrimaryKeyErsatz, ind + 1)
                    ind = InStr(h, ",")
                End If
                If (ind > 0) Then
                    h = Left(h, ind - 1)
                    ind = InStr(h, ":")
                End If
                If (ind > 0) Then
                    PrimaryKey = Mid(h, ind + 1)
                End If
                
        ''''''''''''''''''
                On Error Resume Next
                SQLStr = "SELECT c.name AS column_name"
            '    SQLStr = SQLStr + "    ,c.column_id"
            '    SQLStr = SQLStr + "    ,SCHEMA_NAME(t.schema_id) AS type_schema"
                SQLStr = SQLStr + "    ,t.name AS type_name"
            '    SQLStr = SQLStr + "    ,t.is_user_defined"
            '    SQLStr = SQLStr + "    ,t.is_assembly_type"
            '    SQLStr = SQLStr + "    ,c.max_length"
            '    SQLStr = SQLStr + "    ,c.precision"
            '    SQLStr = SQLStr + "    ,c.scale"
                SQLStr = SQLStr + " FROM sys.columns AS c"
                SQLStr = SQLStr + " JOIN sys.types AS t ON c.user_type_id=t.user_type_id"
                SQLStr = SQLStr + " WHERE c.object_id = OBJECT_ID('" + sTabelle + "')"
                SQLStr = SQLStr + " ORDER BY c.column_id;"
                AdoRec.Open SQLStr, FaktConn
                Do
                    If (AdoRec.EOF) Then
                        Exit Do
                    End If
            
                    h2 = UCase(AdoRec!type_name)
                    If (h2 = "CHAR") Or (h2 = "VARCHAR") Then
                        SQLStr = "ALTER TABLE " + sTabelle + " ADD  DEFAULT '' FOR [" + AdoRec!column_name + "]"
                    Else
                        SQLStr = "ALTER TABLE " + sTabelle + " ADD  DEFAULT ((0)) FOR [" + AdoRec!column_name + "]"
                    End If
                    Call FaktConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
            
                    AdoRec.MoveNext
                Loop
                AdoRec.Close
                Err.Clear
                On Error GoTo DefErr
        ''''''''''''''''''
                
                MaxDS = 0
                SQLStr = "SELECT COUNT(*) AS Anz FROM " + sTabelle
                Set MdbRec = DB.OpenRecordset(SQLStr)
                If Not (MdbRec.EOF) Then
                    MaxDS = MdbRec!anz
                End If
                If (MaxDS > 0) Then
                    With frmMdb2Sql.picProgress
                        .Width = 3000
                        .Height = frmMdb2Sql.picStatus.TextHeight("Äg") + 30
                        .Left = frmMdb2Sql.picStatus.CurrentX + 300
                        .Top = frmMdb2Sql.picStatus.CurrentY
                        .Cls
                        .Visible = True
                    End With
                
                    Set MdbRec = DB.OpenRecordset(sTabelle, dbOpenTable)
                    MdbRec.index = PrimaryKey
        
                    i = 0
                    SqlValuesStr = ""
                    MdbRec.MoveFirst
                    
                    Do
                        If (MdbRec.EOF) Then
                            If (SqlValuesStr <> "") Then
                                SQLStr = SqlInsertStr + SqlValuesStr
                            
                                On Error Resume Next
                                Err.Clear
                                For k = 1 To 1000
                                    lRecs = 0
                                    Call FaktConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                                    If (lRecs > 0) Then
                                        Exit For
                                    ElseIf (InStr(UCase(Err.Description), "PRIMARY KEY") > 0) Then
                                        Beep
                                    Else
                                        ErrorNr = Err.Number
                                        On Error GoTo DefErr
                                        Err.Raise ErrorNr
                                    End If
                                Next k
                                
                                Err.Clear
                                On Error GoTo DefErr
                                
                                SqlValuesStr = ""
                            End If
                            
                            Exit Do
                        End If
                        
                        If (DateDiff("d", CDate("01.01.2015"), MdbRec!datum) >= 0) Then
                            If (i = 0) Then
                                SqlInsertStr = "INSERT INTO " + sTabelle + " ("
                            
                                k = 0
                                For j = 1 To MdbRec.Fields.Count
                                    Set fld = MdbRec.Fields(j - 1)
                
                                    If (fld.Attributes And dbAutoIncrField) Then
                                    ElseIf (UCase(fld.Name) = "ID") And (fld.Type = dbLong) Then
                                    Else
                                        If (k > 0) Then
                                            SqlInsertStr = SqlInsertStr + ","
                                        End If
                                        k = k + 1
                                        
    '                                    SqlInsertStr = SqlInsertStr + Fld.Name
                                        h = fld.Name
                                        If (UCase(h) = "DEFAULT") Then
                                            h = "DefaultX"
                                        End If
                                        SqlInsertStr = SqlInsertStr + h
                                    End If
                                Next j
                                SqlInsertStr = SqlInsertStr + ") VALUES "
                            End If
            
                            If (SqlValuesStr = "") Then
                            Else
                                SqlValuesStr = SqlValuesStr + ", "
                            End If
                            SqlValuesStr = SqlValuesStr + "("
                            
                            k = 0
                            For j = 1 To MdbRec.Fields.Count
                                Set fld = MdbRec.Fields(j - 1)
            
                                If (fld.Attributes And dbAutoIncrField) Then
                                ElseIf (UCase(fld.Name) = "ID") And (fld.Type = dbLong) Then
                                Else
                                    If (k > 0) Then
            '                            SqlInsertStr = SqlInsertStr + ","
                                        SqlValuesStr = SqlValuesStr + ","
                                    End If
                                    k = k + 1
            '                        SqlInsertStr = SqlInsertStr + Fld.Name
            
                                    If (fld.Type = dbText) Then
                                        SqlValuesStr = SqlValuesStr + "'" + SqlString(CheckNullStr(fld.Value)) + "'"
                                    ElseIf (fld.Type = dbDate) Then
                                        SqlValuesStr = SqlValuesStr + "'" + Format(fld.Value, "DD.MM.YYYY HH:MM:SS") + "'"
                                    ElseIf (fld.Type = dbDouble) Or (fld.Type = dbCurrency) Then
                                        dVal = CheckNullDouble(fld.Value)
                                        If (dVal < -1000000000) Then
                                            dVal = 0
                                        ElseIf (dVal >= 1000000000) Then
                                            dVal = 0
                                        End If
            '                            SqlValuesStr = SqlValuesStr + uFormat(CheckNullDouble(Fld.Value), "0.00")
                                        SqlValuesStr = SqlValuesStr + uFormat(dVal, "0.00")
                                    Else
                                        If (UCase(sTabelle) = "FZAHL") And (UCase(fld.Name) = "FBUCHID") Then
                                            h = CStr(CheckNullLong(fld.Value))
                                            SQLStr = "SELECT * FROM FBuch WHERE Id=" + CStr(CheckNullLong(fld.Value))
                                            Set MdbRec2 = DB.OpenRecordset(SQLStr)
                                            If Not (MdbRec2.EOF) Then
                                                SQLStr = "SELECT * FROM FBuch WHERE BelegTyp='" + CheckNullStr(MdbRec2!BelegTyp) + "'"
                                                SQLStr = SQLStr + " AND BelegNr='" + CheckNullStr(MdbRec2!BelegNr) + "'"
                                                AdoRec.Open SQLStr, FaktConn
                                                If Not (AdoRec.EOF) Then
                                                    h = CStr(CheckNullLong(AdoRec!Id))
                                                End If
                                                AdoRec.Close
                                            End If
                                            SqlValuesStr = SqlValuesStr + h
                                        Else
                                            SqlValuesStr = SqlValuesStr + CStr(CheckNullLong(fld.Value))
                                        End If
                                    End If
                                End If
                            Next j
                            
                            SqlValuesStr = SqlValuesStr + ")"
                            
                            i = i + 1
                            If (i Mod 10& = 0&) Then
                                SQLStr = SqlInsertStr + SqlValuesStr
                            
                                On Error Resume Next
                                Err.Clear
                                For k = 1 To 1000
                                    lRecs = 0
                                    Call FaktConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                                    If (lRecs > 0) Then
                                        Exit For
                                    ElseIf (InStr(UCase(Err.Description), "PRIMARY KEY") > 0) Then
                                        Beep
                                    Else
                                        s$ = Format(Now, "dd.mm.yyyy") + " " + Format(Now, "hh:nn:ss") + "     " + CStr(Err.Number) + " " + Err.Description
                                        s = s + vbCrLf + SQLStr
                                        Print #Mdb2SqlLog%, s
                                        MitFehlern = True
                                        
            '                            ErrorNr = Err.Number
            '                            On Error GoTo DefErr
            '                            Err.Raise ErrorNr
                                        
                                        Exit For
                                    End If
                                Next k
                                
                                Err.Clear
                                On Error GoTo DefErr
                                
                                SqlValuesStr = ""
                            End If
                        End If
        
                        MdbRec.MoveNext
                        
        '                i = i + 1
                        If (i Mod 10& = 0&) Then
                            Prozent = (i / MaxDS) * 100
                            With frmMdb2Sql.picProgress
                                frmMdb2Sql.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
                                DoEvents
                                
                                If (KonvAbbruch% = True) Then
                                    Exit Do
                                End If
                            End With
                        End If
                    Loop
                
                    If (UCase(sTabelle) = "ABSAGEN") Then
                        SQLStr = "UPDATE Absagen SET BF=Datum"
                        Call FaktConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
                    End If

                    With frmMdb2Sql.picProgress
                        .Visible = False
                    End With
        
                End If
            
                With frmMdb2Sql.picStatus
                    .CurrentX = 90
                    .FontName = "Symbol"
                    frmMdb2Sql.picStatus.Print Chr$(214)
                    .FontName = OrgFontName
                End With
                DoEvents
            End If
        End If
    Next
    
'    SQLStr = "CREATE INDEX Pzn ON Verkauf(Pzn,Datum)"
'    Call VerkaufDB.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    
    FaktConn.Close
    
    DB.Close
    
'    s = "Konvertieren der Access-Lagerbewegungs-Daten ABGESCHLOSSEN !"
    s = "Konvertieren der Access-" + sDatabase + " ABGESCHLOSSEN !"
    If (MitFehlern) Then
        s = s + vbCrLf + "(zusätzliche Informationen verfügbar)"
    End If
    Call MessageBox(s, vbInformation)
    
    Unload frmMdb2Sql
End If

Close Mdb2SqlLog%

Call DefErrPop
End Function


