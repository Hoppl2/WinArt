Attribute VB_Name = "modWinArt"
Option Explicit

'1.0.40 09-11-06    machEtiketten: etik.KNr auf Integer angepasst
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

Public Const MAX_LAGERCODES = 20
Public Const LAGERCODES_SECTION = "Lagercodes"

Public Const MAX_SIGNATUREN = 10
Public Const SIGNATUREN_SECTION = "Signaturen"
Type SignaturenStruct
    Taetigkeit As String * 20
    Aktiv As Byte
End Type
Public Signaturen(MAX_SIGNATUREN) As SignaturenStruct
Public AnzSignaturen%

Public TaxeDB As Database
Public TaxeRec As Recordset
Public TaxeOk%

Public KunBezugDB As Database
Public PhCareRec As Recordset
Public KunBezugDbOk%

Public AutIdemDB As Database
Public AutIdemRec As Recordset
Public AutIdemOk%

'Public CaveDB As Database
'Public CaveRec As Recordset
Public CaveOk%

Public WawiDB As Database
Public WawiRec As Recordset
Public WawiParaRec As Recordset

Public MerkzettelDB As Database
Public MerkzettelRec As Recordset
Public MerkzettelParaRec As Recordset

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
Public taxe As clsTaxe
Public lif As clsLieferanten
Public lifzus As clsLiefZusatz
Public BESORGT As clsBesorgt
Public Merkzettel As clsMerkzettel
Public arttext As clsArttext
Public lieftext As clsLieftext
Public para As clsOpPara
Public wpara As clsWinPara
Public RabTab As clsRabattTabellen
Public artstat As clsArtStatistik

Public ww As clsWawiDat
Public WawiMdb As clsWawiMdb
Public nnek As clsNNEK
Public hTaxe As clsHilfsTaxe

Public kund As clsKunden
Public kundzus As clsKundZusatz
Public kundText As clsKundText
Public kundBezug As clsKunBezug
Public kundVorlage As clsKundVorlagen

Public fSamm As clsFaktSamm
Public fIdx As clsFaktIdx

Public PhCareMask As clsPhCmaske
Public LagerBew As clsLagerBewegung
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

Public Lagercodes(MAX_RUNDUNGEN) As LagerCodeStruct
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
Dim i%, erg%, tmp%, ind%, t%, m%, j%, c%, sMax%, stInd%
Dim h$, SQLStr$, DirRet$, FuDate$, CdInfoVer$, s$, pzn$, txt$, sErg$, Uebergabe$

If (App.PrevInstance) Then End

'ChDrive "P"
'ChDrive "C"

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

If (Left$(StammdatenPzn$, 1) = "H") Then
    StammdatenModus% = 3
    StammdatenStart$ = "0600"
    StammdatenPzn$ = Mid$(StammdatenPzn$, 2)
End If
If (Left$(StammdatenPzn$, 1) = "L") Then
    StammdatenListe$ = Mid$(StammdatenPzn$, 2)
    StammdatenPzn$ = ""
End If

AufrufMitLief% = (StammdatenPzn$ <> "")

If (Dir$("fistam.dat") = "") Then ChDir "\user"
INI_DATEI = CurDir + "\winop.ini"


Set para = New clsOpPara
Call para.HoleFirmenStamm
If (InStr(para.Benutz, "@@@@@") > 0) Then
    Err.Raise 429
    End
End If

If (InStr(para.Benutz, "t") <= 0) Then
    Call MsgBox("Problem: Dieses Programm hat Ihre Apotheke nicht gekauft!", vbCritical)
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
Set taxe = New clsTaxe
Set lif = New clsLieferanten
Set lifzus = New clsLiefZusatz
Set BESORGT = New clsBesorgt
Set Merkzettel = New clsMerkzettel
Set arttext = New clsArttext
Set lieftext = New clsLieftext
Set wpara = New clsWinPara
Set RabTab = New clsRabattTabellen
Set artstat = New clsArtStatistik

Set ww = New clsWawiDat
Set WawiMdb = New clsWawiMdb
Set nnek = New clsNNEK
Set hTaxe = New clsHilfsTaxe

Set kund = New clsKunden
Set kundzus = New clsKundZusatz
Set kundText = New clsKundText
Set kundBezug = New clsKunBezug
Set kundVorlage = New clsKundVorlagen

Set fSamm = New clsFaktSamm
Set fIdx = New clsFaktIdx

Set PhCareMask = New clsPhCmaske
Set LagerBew = New clsLagerBewegung
Set ZusWv3 = New clsZusWv3

'UserSection$ = "Computer" + Format(Val(para.user) Mod 10)
UserSection$ = "Computer" + Format(Val(para.User))

Call wpara.HoleGlobalIniWerte(UserSection$, INI_DATEI, "WinArt")
Call wpara.HoleWindowsParameter

Call CheckRowa

ast.OpenDatei
ass.OpenDatei

'Call CheckIndex

TaxeOk% = False
        
erg% = 0
h$ = para.TaxeLw + ":\taxe\taxe.mdb"
Set TaxeDB = taxe.OpenDatenbank(h$, False, True)

TaxeOk% = True
Set TaxeRec = TaxeDB.OpenRecordset("Taxe", dbOpenTable)

AutIdemOk% = 0
If (para.Land = "D") Then
    h$ = para.TaxeLw + ":\taxe\autidem.mdb"
    If (Dir$(h$) <> "") Then
        AutIdemOk% = True
        Set AutIdemDB = OpenDatabase(h$, False, True)
'        Set AutIdemRec = AutIdemDB.OpenRecordset("PznIndik", dbOpenTable)
    End If
End If
    
'CaveOk% = 0
'If (para.Land = "D") Then
'    h$ = "opcave.mdb"
'    If (Dir$(h$) <> "") Then
'        CaveOk% = True
'        Set CaveDB = OpenDatabase(h$, False, True)
'    End If
'End If

lif.OpenDatei
lifzus.OpenDatei

arttext.OpenDatei
lieftext.OpenDatei

erg% = OpenCreateMerkzettelDB%

If (Dir(WAWI_DB) <> "") Then
    Set WawiDB = WawiMdb.OpenDatenbank(WAWI_DB, False, False)
    Set WawiRec = WawiDB.OpenRecordset("WawiDat", dbOpenTable)
Else
    ww.OpenDatei
End If

nnek.OpenDatei
hTaxe.OpenDatei ("RW")

'kund.OpenDatei
'kundzus.OpenDatei
'kundText.OpenDatei
'kundBezug.OpenDatei
'kundVorlage.OpenDatei
    
fSamm.OpenDatei
fIdx.OpenDatei

KunBezugDbOk% = (Dir("KunBezug.mdb") <> "")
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

frmArtStamm.Show

Call frmArtStamm.InitForm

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

wpara.ExitEndSub

TaxeDB.Close
MerkzettelDB.Close

If (AutIdemOk%) Then
    AutIdemDB.Close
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

ast.CloseDatei
ass.CloseDatei
lif.CloseDatei
lifzus.CloseDatei
arttext.CloseDatei
lieftext.CloseDatei

If (Dir(WAWI_DB) <> "") Then
    WawiDB.Close
Else
    ww.CloseDatei
End If
nnek.CloseDatei
hTaxe.CloseDatei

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
Set taxe = Nothing
Set lif = Nothing
Set lifzus = Nothing
Set BESORGT = Nothing
Set Merkzettel = Nothing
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

Call frmArtStamm.frmActionUnload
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
    
    If (tx$ = Chr$(214)) Then
        Printer.Font.Name = "Symbol"
    End If
    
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
    pzn$ = Right$(String(7, "0") + Format(lPzn&, "0"), 7)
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

With hForm
    .MousePointer = vbHourglass
    .aniAnimation.Open "findfile.avi"
    .lblAnimation.Caption = text$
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
    Call MsgBox("Fehler" + Str$(Err) + " beim Öffnen von " + fName$ + vbCr + Err.Description, vbCritical, "FileOpen")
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

With frmArtStamm.lstSortierung
    .Clear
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
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
            Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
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
ElseIf (pzn$ <> "9999999") Then
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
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
Dim l&, he&, i%, pos%, x%, Y%, GesBreite&, KuNr%, ind%
Dim h$, h2$, heute$, SeitenNr$

heute$ = Format(Day(Date), "00") + "-"
heute$ = heute$ + Format(Month(Date), "00") + "-"
heute$ = heute$ + Format(Year(Date), "0000")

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
Call WarteAufTaskEnde(TaskId&, frmArtStamm)
AppActivate frmArtStamm.Caption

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
If (frmArtStamm.tabStammdaten.Enabled) Then
    s$ = StammdatenPzn$
End If

TaskId& = Shell("WinCave.exe " + "0 " + s$ + " 1", vbNormalFocus)
Call WarteAufTaskEnde(TaskId&, frmArtStamm)
AppActivate frmArtStamm.Caption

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
Dim Zeiger!, Groesse!
Dim Lb1 As clsLagerBewegung

With LagerBew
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
Dim i%, EsvdaAuf_ID%, x%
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
Dim i%, EsvdaAuf_ID%, x%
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
    s$ = s$ + Chr$(ass.akt(i%)) + Chr$(ass.Max(i%)) + Chr$(ass.min(i%)) + MKI(ass.quart(i%))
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
Dim wert%, ind%, l&, lWert&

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
Dim i&, DateiMax&
Dim DBname$, h$
Dim Td As TableDef
Dim Idx As index
Dim Fld As Field
Dim IxFld As Field

ret% = True
DbNeu% = False

HatWinWawi% = False
h$ = Space(255)
j% = GetPrivateProfileString("Allgemein", "WinWawi", "", h$, 255, "\USER\DP.INI")
If (j% > 0) Then
    HatWinWawi% = (Val(Left(h$, j%)) <> 0)
End If


DBname$ = Merkzettel.DateiName
On Error Resume Next
Err.Clear
Set MerkzettelDB = OpenDatabase(DBname$, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    DbNeu% = True

    If Dir(DBname$) <> "" Then Kill DBname$
    Set MerkzettelDB = CreateDatabase(DBname$, dbLangGeneral)

'Tabelle Merkzettel
    Set Td = MerkzettelDB.CreateTableDef("Merkzettel")

    Set Fld = Td.CreateField("Pzn", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 7
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Txt", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 36
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("BestellDatum", dbDate)
    Td.Fields.Append Fld
    
    Set Fld = Td.CreateField("LieferDatum", dbDate)
    Td.Fields.Append Fld
    
    Set Fld = Td.CreateField("Lief", dbInteger)
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Lm", dbInteger)
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Loesch", dbByte)
    Td.Fields.Append Fld

    ' Indizes für Merkzettel
    Set Idx = Td.CreateIndex()
    Idx.Name = "Pzn"
    Idx.Primary = False
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Pzn")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx

    Set Idx = Td.CreateIndex()
    Idx.Name = "Txt"
    Idx.Primary = False
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Txt")
    Idx.Fields.Append IxFld
    Set IxFld = Idx.CreateField("Pzn")
    Idx.Fields.Append IxFld
    Set IxFld = Idx.CreateField("BestellDatum")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx

    MerkzettelDB.TableDefs.Append Td


'Tabelle Parameter
    Set Td = MerkzettelDB.CreateTableDef("Parameter")

    Set Fld = Td.CreateField("Name", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 30
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Wert", dbInteger)
    Td.Fields.Append Fld

    ' Indizes für Parameter
    Set Idx = Td.CreateIndex()
    Idx.Name = "Name"
    Idx.Primary = True
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Name")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx

    MerkzettelDB.TableDefs.Append Td
End If
MerkzettelDB.Close
On Error GoTo DefErr

OpenErg% = Merkzettel.OpenDatenbank("", False, False, MerkzettelDB)
Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
Set MerkzettelParaRec = MerkzettelDB.OpenRecordset("Parameter", dbOpenTable)
MerkzettelParaRec.index = "Name"

If (DbNeu%) Or (HatWinWawi% = 0) Then
    BESORGT.OpenDatei
    
    DateiMax& = (BESORGT.DateiLen / BESORGT.RecordLen) - 1
    For i& = 1 To DateiMax&
        BESORGT.GetRecord (i& + 1)
        If (InStr("* ", BESORGT.Flag) > 0) And (BESORGT.DAT > 0) Then
            MerkzettelRec.AddNew
            
            MerkzettelRec!pzn = BESORGT.pzn
            MerkzettelRec!txt = BESORGT.text
            MerkzettelRec!BestellDatum = MakeDateStr$(BESORGT.DAT)
            
            If (BESORGT.dt > 0) Then
                MerkzettelRec!LieferDatum = MakeDateStr$(BESORGT.dt)
            Else
                MerkzettelRec!LieferDatum = "01.01.1980"
            End If
            
            MerkzettelRec!Lief = BESORGT.Lief
            MerkzettelRec!lm = BESORGT.lm
            
            MerkzettelRec!loesch = 0
            
            MerkzettelRec.Update
            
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
Dim DBname$, h$
Dim Td As TableDef
Dim Idx As index
Dim Fld As Field
Dim IxFld As Field


ret% = True
DbNeu% = False

DBname$ = "fap.mdb"
On Error Resume Next
Err.Clear
Set FapDB = OpenDatabase(DBname$, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    DbNeu% = True

    If Dir(DBname$) <> "" Then Kill DBname$
    Set FapDB = CreateDatabase(DBname$, dbLangGeneral)

'Tabelle FAP
    Set Td = FapDB.CreateTableDef("FAP")

    Set Fld = Td.CreateField("Pzn", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 7
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Fap", dbDouble)
    Td.Fields.Append Fld

    ' Indizes für FAP
    Set Idx = Td.CreateIndex()
    Idx.Name = "Pzn"
    Idx.Primary = False
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Pzn")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx

    FapDB.TableDefs.Append Td


'Tabelle Parameter
    Set Td = FapDB.CreateTableDef("Parameter")

    Set Fld = Td.CreateField("Bis", dbDouble)
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Aufschlag", dbDouble)
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Typ", dbByte)
    Td.Fields.Append Fld

    ' Indizes für Parameter
    Set Idx = Td.CreateIndex()
    Idx.Name = "Bis"
    Idx.Primary = False
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Bis")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx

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
        

Sub CheckIndex()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckIndex")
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
Dim INDCHECK%
Dim AltRecno&
Dim AltKey$

INDCHECK% = FileOpen("indcheck.dat", "O")
    
FabsErrf% = ast.IndexFirst(1, FabsRecno&)
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If
    
    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(38)
    Print #INDCHECK%, AltKey$
        
    FabsErrf% = ast.IndexNext(1, AltRecno&, AltKey$, FabsRecno&)
Loop

Call DefErrPop
End Sub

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

Function HatProduktInfo%(tRec As Recordset)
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
Dim iRec As Recordset
        
ret% = False

SQLStr$ = "SELECT * FROM TAXE WHERE IDENTGRUPPE = " + Str$(TaxeRec!IdentGruppe)
SQLStr$ = SQLStr$ + " and Menge = """ + TaxeRec!menge + """ and Einheit = """ + TaxeRec!einheit + """"
If (para.Land = "D") Then
    SQLStr$ = SQLStr$ + " and Festbetrag = " + Str$(TaxeRec!FESTBETRAG)
End If
SQLStr$ = SQLStr$ + " ORDER BY VK"
Set iRec = TaxeDB.OpenRecordset(SQLStr$)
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
Dim iRec As Recordset

ret$ = ""
    
SQLStr$ = "SELECT * FROM PZNINDIK WHERE PZN = " + Str$(pzn&)
SQLStr$ = SQLStr$ + " ORDER BY INDIKBEREICHNR"
Set iRec = AutIdemDB.OpenRecordset(SQLStr$)
Do
    If (iRec.EOF) Then
        Exit Do
    End If
    
    ret$ = ret$ + Format(iRec!IndikBereichNr, "0") + ","
    
    iRec.MoveNext
Loop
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


