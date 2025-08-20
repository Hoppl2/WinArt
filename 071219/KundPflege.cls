VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsKundenPflege"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Const INI_SECTION = "KundenPflege"
Const INFO_SECTION = "Infobereich KundenPflege"

Const PROG_KENNUNG = "Datenpflege KUNDEN"

Dim ParentForm As Form
Dim ParentToolbar As clsToolbar
Dim ParentInfo As clsInfoBereich
Dim ParentBereich As clsOpBereiche

Dim ArtikelStatistik%
Dim InfoBereich%
Dim Summen%

Dim ListArtRec As ListArtStruct

Dim AnzeigeTyp%
Dim AnzeigeTypStr$(3)
Dim PreisgrundlageStr$(7)

Dim SortTypen$

Dim AuswahlFeld$(58)

Dim AktKuNr%

Dim SkontoTage%(2)
Dim SkontoProz#(2)

Private Const DefErrModul = "KUNDENPFLEGE.CLS"

Property Get Kennung$()
Kennung$ = PROG_KENNUNG
End Property

Property Get ListenDatei$()
ListenDatei$ = "KndPfleg"
End Property

Property Get SortTyp%(col%)
SortTyp% = Val(Mid$(SortTypen$, col%, 1))
End Property

Property Get ZusatzInfoAktiv%()
ZusatzInfoAktiv% = ArtikelStatistik%
End Property
Property Let ZusatzInfoAktiv(iVal%)
Dim l&
Dim h$

ArtikelStatistik% = iVal%
If (ArtikelStatistik%) Then
    h$ = "J"
Else
    h$ = "N"
End If
l& = WritePrivateProfileString(INI_SECTION, "ArtikelStatistik", h$, INI_DATEI)

End Property

Property Get InfoBereichAktiv%()
InfoBereichAktiv% = InfoBereich%
End Property
Property Let InfoBereichAktiv(iVal%)
Dim l&
Dim h$

InfoBereich% = iVal%
If (InfoBereich%) Then
    h$ = "J"
Else
    h$ = "N"
End If
l& = WritePrivateProfileString(INI_SECTION, "InfoBereich", h$, INI_DATEI)

End Property

Property Get SummenAktiv%()
SummenAktiv% = Summen%
End Property
Property Let SummenAktiv(iVal%)
Dim l&
Dim h$

Summen% = iVal%
If (Summen%) Then
    h$ = "J"
Else
    h$ = "N"
End If
l& = WritePrivateProfileString(INI_SECTION, "Summen", h$, INI_DATEI)
    
End Property

Property Get AktAnzeige%()
AktAnzeige% = AnzeigeTyp%
End Property

Property Get AnzAuswahlFelder%()
AnzAuswahlFelder% = UBound(AuswahlFeld$)
End Property

Property Get MaxDS&()
If (KundenDbOk) Then
    MaxDS& = MyRecordCount(KundenDB, "Kunden")
Else
    kund.GetFirstRecord
    MaxDS& = kund.erstmax
End If
End Property

Sub Init(iForm As Object, iToolbar As Object, iInfo As Object, iBereich As Object)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Init")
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
Dim i%, j%, erg%, ind%
Dim h$

Set ParentForm = iForm
Set ParentToolbar = iToolbar
Set ParentInfo = iInfo
Set ParentBereich = iBereich

'''''''''''''''''''''''''''''''''

Call InitAuswahlFelder

Call HoleProgIniWerte

Call ParentToolbar.InitToolbar(ParentForm, INI_DATEI, INI_SECTION, "2913")

With ParentForm
    .mnuBearbeitenInd(MENU_SF5).Caption = "Ermittlung des VIP-S&tatus"

    .cmdToolbar(0).ToolTipText = "ESC Zurück: Zurückschalten auf vorige Bildschirmmaske"
    .cmdToolbar(1).ToolTipText = "F2"
    .cmdToolbar(2).ToolTipText = "F3"
    .cmdToolbar(3).ToolTipText = "F4"
    .cmdToolbar(4).ToolTipText = "F5"
    .cmdToolbar(5).ToolTipText = "F6"
    .cmdToolbar(6).ToolTipText = "F7"
    .cmdToolbar(7).ToolTipText = "F8"
    .cmdToolbar(8).ToolTipText = "F9"
    .cmdToolbar(9).ToolTipText = "shift+F2"
    .cmdToolbar(10).ToolTipText = "shift+F3"
    .cmdToolbar(11).ToolTipText = "shift+F4"
    .cmdToolbar(12).ToolTipText = "shift+F5"
    .cmdToolbar(13).ToolTipText = "shift+F6"
    .cmdToolbar(14).ToolTipText = "shift+F7"
    .cmdToolbar(15).ToolTipText = "shift+F8"
    .cmdToolbar(16).ToolTipText = "shift+F9"
    'cmdToolbar(19).ToolTipText = "Programm beenden"
    
    On Error Resume Next
    For i% = MENU_F2 To MENU_SF9
        If (i% < MENU_SF2) Then
            j% = i% + 1
        Else
            j% = i%
        End If
        h$ = .mnuBearbeitenInd(i%).Caption
        ind% = InStr(h$, "&")
        If (ind% > 0) Then
            h$ = Left$(h$, ind% - 1) + Mid$(h$, ind% + 1)
        End If
        .cmdToolbar(j%).ToolTipText = .cmdToolbar(j%).ToolTipText + " " + h$
    Next i%
    On Error GoTo DefErr
    
    Call ParentInfo.InitInfoBereich(.flxInfo(0), INI_DATEI, INFO_SECTION, 5)
    Call ParentInfo.ZeigeInfoBereich("", False)
    .flxInfo(0).row = 0
    .flxInfo(0).col = 0
    
    Call ParentBereich.InitBereich(iForm, iToolbar)
    ParentBereich.ArbeitTitel = False
    ParentBereich.ArbeitLeerzeileOben = True
    ParentBereich.ArbeitWasDarunter = Summen%
    ParentBereich.InfoTitel = False
    ParentBereich.InfoZusatz = ArtikelStatistik%
    ParentBereich.InfoAnzZeilen = ParentInfo.AnzInfoZeilen
    If (InfoBereich%) Then
        ParentBereich.InfoAnzZeilen = ParentInfo.AnzInfoZeilen
    Else
        ParentBereich.InfoAnzZeilen = 0
    End If
    ParentBereich.AnzahlButtons = 0 '-2
    
    .mnuZusatzInfo.Checked = ArtikelStatistik%
    .mnuZusatzInfo.Enabled = False
    
    .mnuInfoBereich.Checked = InfoBereich%
    .mnuSummen.Checked = Summen%
    
    
    With .tabF3
        .TabsPerRow = UBound(AnzeigeTypStr) + 1
        .Tabs = .TabsPerRow
        For i% = 1 To (.TabsPerRow)
            .TabCaption(i% - 1) = "&" + Format(i%, "0") + " - " + AnzeigeTypStr$(i% - 1)
        Next i%
    End With
    AnzeigeTyp% = 0

    With .flxarbeit(0)
        .Rows = 2
        .FixedRows = 1
        .Rows = .FixedRows
        .AddItem vbTab + vbTab + vbTab + "(leere Liste)"
        
        .SelectionMode = flexSelectionByRow
        .HighLight = flexHighlightWithFocus
    End With
        
    With .flxSummen
        .Cols = 4
        .Rows = 1
        .FixedCols = 0
        .FixedRows = 0
    End With
    
    .mnuBearbeitenInd(MENU_F5).Enabled = False
    .mnuBearbeitenInd(MENU_F7).Enabled = False
    .mnuBearbeitenInd(MENU_SF2).Enabled = False
    .mnuBearbeitenInd(MENU_SF3).Enabled = True
    .mnuBearbeitenInd(MENU_SF4).Enabled = True
    .mnuBearbeitenInd(MENU_SF5).Enabled = True
    .mnuBearbeitenInd(MENU_SF7).Enabled = True
    For i% = 0 To 7
        .cmdToolbar(i% + 1).Enabled = .mnuBearbeitenInd(i%).Enabled
    Next i%
    For i% = 8 To 15
        .cmdToolbar(i% + 1).Enabled = .mnuBearbeitenInd(i% + 1).Enabled
    Next i%
End With

Call DefErrPop
End Sub

Sub HoleProgIniWerte()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleProgIniWerte")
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
Dim i%, ind%, iVal%
Dim l&, f&
Dim h$, h2$, key$
    
AnzeigeTypStr$(0) = "Standard"
AnzeigeTypStr$(1) = "Persönlich"
AnzeigeTypStr$(2) = "Fakturierung"
AnzeigeTypStr$(3) = "Apotheke"

PreisgrundlageStr$(0) = ""
PreisgrundlageStr$(1) = "AEP (Stamm)"
PreisgrundlageStr$(2) = "Festbetrag (Stamm)"
PreisgrundlageStr$(3) = "AVP (Stamm)"
If (para.Land = "D") Then
    h$ = "NNEK (l. Lieferung)"
Else
    h$ = "FAP (Stamm)"
End If
PreisgrundlageStr$(4) = h$
PreisgrundlageStr$(5) = "gemischt"
PreisgrundlageStr$(6) = "AEP (Taxe)"
PreisgrundlageStr$(7) = "AVP (Taxe)"

'h$ = "N"
'l& = GetPrivateProfileString(INI_SECTION, "ArtikelStatistik", "N", h$, 2, INI_DATEI)
'h$ = Left$(h$, l&)
'If (h$ = "J") Then
'    ArtikelStatistik% = True
'Else
'    ArtikelStatistik% = False
'End If
ArtikelStatistik% = False
    
h$ = "J"
l& = GetPrivateProfileString(INI_SECTION, "InfoBereich", "J", h$, 2, INI_DATEI)
h$ = Left$(h$, l&)
If (h$ = "J") Then
    InfoBereich% = True
Else
    InfoBereich% = False
End If
    
h$ = "J"
l& = GetPrivateProfileString(INI_SECTION, "Summen", "J", h$, 2, INI_DATEI)
h$ = Left$(h$, l&)
If (h$ = "J") Then
    Summen% = True
Else
    Summen% = False
End If
    
Call DefErrPop
End Sub

Sub RefreshFlxArbeitSpalten()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("RefreshFlxArbeitSpalten")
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
Dim i%, j%, spBreite%, iColWidth%, wi%, row%
Dim sp&
Dim FormStr$
            
With ParentForm.flxarbeit(0)
    .Redraw = False
    
    ParentForm.Font.Name = wpara.FontName(0)
    ParentForm.Font.Size = wpara.FontSize(0)
    .Font.Size = ParentForm.Font.Size

    row% = .row
    
    ParentForm.Font.Bold = True
'    ParentForm.FontSize = .FontSize
    
    FormStr$ = "^" + Chr(214) + "|^|>Ku-Nr|<Anrede|<Name|"
    
    'AnzeigeTyp=0
    FormStr$ = FormStr$ + "<Strasse|<PLZ/Ort|<Telefon|<Kurz|"

    'AnzeigeTyp=1
    FormStr$ = FormStr$ + "^Geboren am|<Hausarzt|<Krankenkasse|<VersNr|^Befreit bis|"

    'AnzeigeTyp=2
    FormStr$ = FormStr$ + ">Sammel-KNr|^Preisgrundlage|>Fakt-Rabatt|>Lfd. Umsatz|>Off. Posten|^l.Re-Datum|>l.Re-Betrag|"

    'AnzeigeTyp=3
    FormStr$ = FormStr$ + "<Auswahl-Kz|<Kunden-EAN|^Liefer-Profil|^l.Bezug am||"

    .FormatString = FormStr$
    
    SortTypen$ = Left$("3310000002000210111310102" + String(.Cols, "1"), .Cols)
'    KeyCol% = .Cols - 2
    
    For i% = 0 To (.Cols - 1)
        .ColWidth(i%) = 0
    Next i%
    
    .ColWidth(0) = ParentForm.TextWidth(String(2, "X"))
    .ColWidth(2) = ParentForm.TextWidth(String(7, "9"))
    .ColWidth(3) = 0    'ParentForm.TextWidth(String(20, "X"))
    .ColWidth(4) = ParentForm.TextWidth(String(25, "X"))
    
    Select Case AnzeigeTyp%
        Case 0
            .ColWidth(5) = ParentForm.TextWidth(String(20, "X"))
            .ColWidth(6) = ParentForm.TextWidth(String(15, "X"))
            .ColWidth(7) = ParentForm.TextWidth(String(15, "9"))
            .ColWidth(8) = ParentForm.TextWidth(String(9, "X"))

        Case 1
            .ColWidth(9) = ParentForm.TextWidth(String(10, "9"))
            .ColWidth(10) = ParentForm.TextWidth(String(12, "X"))
            .ColWidth(11) = ParentForm.TextWidth(String(11, "X"))
            .ColWidth(12) = ParentForm.TextWidth(String(13, "9"))
            .ColWidth(13) = ParentForm.TextWidth(String(10, "9"))

        Case 2
            .ColWidth(14) = ParentForm.TextWidth(String(11, "9"))
            .ColWidth(15) = ParentForm.TextWidth(String(12, "X"))
            .ColWidth(16) = ParentForm.TextWidth(String(10, "9"))
            .ColWidth(17) = ParentForm.TextWidth(String(10, "9"))
            .ColWidth(18) = ParentForm.TextWidth(String(10, "9"))
            .ColWidth(19) = ParentForm.TextWidth(String(10, "9"))
            .ColWidth(20) = ParentForm.TextWidth(String(10, "9"))

        Case 3
            .ColWidth(21) = ParentForm.TextWidth(String(15, "X"))
            .ColWidth(22) = ParentForm.TextWidth(String(15, "9"))
            .ColWidth(23) = ParentForm.TextWidth(String(15, "X"))
            .ColWidth(24) = ParentForm.TextWidth(String(10, "9"))
    End Select
            
    .ColWidth(.Cols - 1) = wpara.FrmScrollHeight
        
    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) > 0) And (i% < (.Cols - 1)) Then
            .ColWidth(i%) = .ColWidth(i%) + ParentForm.TextWidth("x")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    iColWidth% = .Width - spBreite% - 90
    If (iColWidth% < 0) Then
        iColWidth% = 0
    End If
    .ColWidth(3) = iColWidth%
    
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) = 0) Then
            .TextMatrix(0, i%) = ""
            .ColAlignment(i%) = flexAlignRightCenter
        End If
    Next i%
    
'    ParentForm.FlexShowPicture ParentForm.imgToolbar(0).ListImages(28).Picture, 0, 1

    ParentForm.Font.Bold = False

    If (.Rows > 1) Then
        .row = row%
        .col = 0
        .ColSel = .Cols - 1
    End If
    
    .Redraw = True
    
    If (.Visible) Then
        .SetFocus
    End If
End With
    
With ParentForm.flxSummen
    .Cols = 4
    .Rows = 1
    .FixedCols = 0
    .FixedRows = 0
    .row = 0

    wi% = 0
    For i% = 0 To 2
        wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
    Next i%
    .ColWidth(0) = wi%

    .ColWidth(1) = (.Width - 2 * wi% - 90) / 2
    .ColWidth(2) = .ColWidth(0)
    .ColWidth(3) = .ColWidth(1)

    .FillStyle = flexFillRepeat
    .row = 0
    .col = 2
    .RowSel = .row
    .ColSel = .Cols - 1
    .CellBackColor = vbCyan
    .FillStyle = flexFillSingle

'    .GridLines = flexGridFlat

    For i% = 0 To (.Cols - 1)
        .ColAlignment(i%) = flexAlignRightCenter
    Next i%

    Call SumArtikelListe
End With

Call DefErrPop
End Sub

Sub TabF3Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabF3Click")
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

AnzeigeTyp% = ParentForm.tabF3.Tab
Call RefreshFlxArbeitSpalten

Call DefErrPop
End Sub

Sub SumArtikelListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SumArtikelListe")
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
Dim i%, j%, ind%, anz%
Dim AnzGes%, AnzSelek%
Dim dWert#, dWerte#(1)
Dim h$

With ParentForm.flxSummen
    .Clear
    
    .FillStyle = flexFillRepeat
    .row = 0
    .col = 2
    .RowSel = .row
    .ColSel = .Cols - 1
    .CellBackColor = vbCyan
    .FillStyle = flexFillSingle
    
    .TextMatrix(0, 0) = "Liste "
    .TextMatrix(0, 2) = "Auswahl "
End With

With ParentForm.flxarbeit(0)
    AnzGes% = .Rows - 1
    
    AnzSelek% = 0
    For i% = 1 To (.Rows - 1)
        If (.TextMatrix(i%, 0) <> "") Then
            AnzSelek% = AnzSelek% + 1
        End If
    Next i%
    With ParentForm.flxSummen
        .TextMatrix(0, 1) = Format(AnzGes%, "0") + " Positionen "
        .TextMatrix(0, 3) = Format(AnzSelek%, "0") + " Positionen "
    End With
End With

ParentForm.mnuBearbeitenInd(MENU_SF6).Enabled = (AnzSelek% > 0)
ParentForm.cmdToolbar(13).Enabled = ParentForm.mnuBearbeitenInd(MENU_SF6).Enabled

Call DefErrPop
End Sub

Private Sub InitAuswahlFelder()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitAuswahlFelder")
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

'0  Text
'1  Preise
'2  Zahlen
'3  Datum
'4  Hersteller,Lagercode
'5  Mengen
'6  ja/nein
'7  Preisgrundlage

AuswahlFeld$(0) = "0" + " "

''''''''''''
AuswahlFeld$(1) = "2" + "Kunden-Nr"
AuswahlFeld$(2) = "0" + "Kurz-Bezeichnung"
AuswahlFeld$(3) = "0" + "Anrede"
AuswahlFeld$(4) = "0" + "Name"
AuswahlFeld$(5) = "0" + "Strasse"
AuswahlFeld$(6) = "0" + "PLZ/Ort"
AuswahlFeld$(7) = "0" + "Telefon-Nr"
AuswahlFeld$(8) = "3" + "Geburtsdatum"
AuswahlFeld$(9) = "0" + "Hausarzt"
AuswahlFeld$(10) = "0" + "UID"
AuswahlFeld$(11) = "0" + "Auswahl-Kz"
AuswahlFeld$(12) = "2" + "Kunden-EAN"
AuswahlFeld$(13) = "0" + "Krankenkasse"
AuswahlFeld$(14) = "0" + "Versicherungs-Nr"
AuswahlFeld$(15) = "3" + "Gültig Bis"
AuswahlFeld$(16) = "0" + "Vermerk-Nr"
AuswahlFeld$(17) = "2" + "LieferProfil"
AuswahlFeld$(18) = "2" + "Sammel-Quittung"
AuswahlFeld$(19) = "6" + "Gebührenbefreit"
AuswahlFeld$(20) = "6" + "Pharm. Care"
AuswahlFeld$(21) = "6" + "Payback"
AuswahlFeld$(22) = "6" + "HappyDigits"
AuswahlFeld$(23) = "2" + "Geschlecht"
AuswahlFeld$(24) = "2" + "Payback-Nr"
AuswahlFeld$(25) = "2" + "HappyDigits-Nr"

AuswahlFeld$(26) = "7" + "Preisgrundlage"
AuswahlFeld$(27) = "2" + "+ %"
AuswahlFeld$(28) = "2" + "Fakturenrabatt"
AuswahlFeld$(29) = "2" + "Prozentgruppe"
AuswahlFeld$(30) = "2" + "Rabatt"
AuswahlFeld$(31) = "2" + "Anzahl Kopien"
AuswahlFeld$(32) = "2" + "Ausdruck"
AuswahlFeld$(33) = "2" + "Sammelkunden-Nr"
AuswahlFeld$(34) = "2" + "Startmonat Rabatt"

For i% = 0 To 2
    AuswahlFeld$(35 + 2 * i) = "2" + "Zahlungsziel (Tage) ..." + Str$(i% + 1)
    AuswahlFeld$(36 + 2 * i) = "1" + "Skonto (%) ..." + Str$(i% + 1)
Next i%

AuswahlFeld$(41) = "0" + "BLZ (Einzug)"
AuswahlFeld$(42) = "0" + "Konto-Nr (Einzug)"
AuswahlFeld$(43) = "0" + "Konto-Inhaber (Einzug)"
AuswahlFeld$(44) = "1" + "Vorschlag Skonto"
AuswahlFeld$(45) = "0" + "Vorschlag Zahlung"
AuswahlFeld$(46) = "6" + "Umsatz-Liste"
AuswahlFeld$(47) = "6" + "Automat. Mahnen"
AuswahlFeld$(48) = "6" + "Lieferschein ohne Preis"
AuswahlFeld$(49) = "6" + "Wechselnde Kunden"
AuswahlFeld$(50) = "6" + "Statistik buchen"

AuswahlFeld$(51) = "1" + "" '"Offene Bezüge"
AuswahlFeld$(52) = "1" + "" '"Lfd. Jahresumsatz"
AuswahlFeld$(53) = "1" + "Offene Posten (FAKT)"
AuswahlFeld$(54) = "3" + "Letzte Rechnung - Datum"
AuswahlFeld$(55) = "0" + "Letzte Rechnung - BelegNr"
AuswahlFeld$(56) = "1" + "Letzte Rechnung - Betrag"
AuswahlFeld$(57) = "3" + "Heute"
AuswahlFeld$(58) = "3" + "Letzter Bezug"

Call DefErrPop
End Sub

Property Get FeldTyp%(ParaIndex%)
FeldTyp% = Val(Left$(AuswahlFeld$(ParaIndex%), 1))
End Property

Property Get FeldName$(ParaIndex%)
FeldName$ = Mid$(AuswahlFeld$(ParaIndex%), 2)
End Property

Function DecodParaIndex$(ParaIndex%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DecodParaIndex$")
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
Dim iWg%, ind%
Dim NettoVk#, RohAufschlag#
Dim ret$
    
ret$ = ""

If (KundenDbOk) Then
    If (ParaIndex% = 1) Then
        ret$ = Format(KundenRec!KundenNr, "0")
    ElseIf (ParaIndex% = 2) Then
        ret$ = CheckNullStr(KundenRec!kurz)
    ElseIf (ParaIndex% = 3) Then
        ret$ = Trim(CheckNullStr(KundenRec!Anrede))
        ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenRec!Titel)))
    ElseIf (ParaIndex% = 4) Then
        ret$ = Trim(CheckNullStr(KundenRec!VorName))
        ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenRec!Name)))
    ElseIf (ParaIndex% = 5) Then
        ret$ = Trim(CheckNullStr(KundenRec!Strasse))
        ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenRec!HausNr)))
    ElseIf (ParaIndex% = 6) Then
        ret$ = Trim(CheckNullStr(KundenRec!PLZ))
        ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenRec!Ort)))
    ElseIf (ParaIndex% = 7) Then
        ret$ = CheckNullStr(KundenRec!FonPrivat)
    ElseIf (ParaIndex% = 8) Then
        If (IsNull(KundenRec!GeburtsDatum) = False) Then
            ret$ = Format(KundenRec!GeburtsDatum, "DD.MM.YYYY")
        End If
    ElseIf (ParaIndex% = 9) Then
        ret$ = CheckNullStr(KundenRec!HausArzt)
    ElseIf (ParaIndex% = 10) Then
        ret$ = CheckNullStr(KundenRec!uId)
    ElseIf (ParaIndex% = 11) Then
        ret$ = CheckNullStr(KundenRec!AuswahlKz)
    ElseIf (ParaIndex% = 12) Then
        ret$ = CheckNullStr(KundenRec!KundenEAN)
    ElseIf (ParaIndex% = 13) Then
        ret$ = CheckNullStr(KundenRec!KkName)
    ElseIf (ParaIndex% = 14) Then
        ret$ = CheckNullStr(KundenRec!VersichertenNummer)
    ElseIf (ParaIndex% = 15) Then
        If (IsNull(KundenRec!KundenRec!BefreiungBis) = False) Then
            ret$ = Format(KundenRec!KundenRec!BefreiungBis, "DD.MM.YYYY")
        End If
    ElseIf (ParaIndex% = 16) Then
        ret$ = CheckNullStr(KundenRec!BefreiungInfo)
    ElseIf (ParaIndex% = 17) Then
        ret$ = Format(CheckNullLong(KundenRec!LieferProfil), "0")
    ElseIf (ParaIndex% = 18) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!SammelQuittung)), "0")
    ElseIf (ParaIndex% = 19) Then
        ret$ = "0"
        If (IsNull(KundenRec!BefreiungBis) = False) Then
            ret$ = Format(Abs(Now <= KundenRec!BefreiungBis), "0")
        End If
    ElseIf (ParaIndex% = 20) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!PharmCare)), "0")
    ElseIf (ParaIndex% = 21) Then
        If (para.Land = "D") Then
            ret$ = Format(Abs(Trim(CheckNullStr(KundenRec!PayBackNr)) <> ""), "0")
        Else
            ret$ = Format(Abs(CheckNullLong(KundenRec!ApoPlus)), "0")
        End If
    ElseIf (ParaIndex% = 22) Then
        ret$ = Format(Abs(Trim(CheckNullStr(KundenRec!HappyDigitsNr)) <> ""), "0")
    ElseIf (ParaIndex% = 23) Then
        ret$ = Format(CheckNullLong(KundenRec!Geschlecht), "0")
    ElseIf (ParaIndex% = 24) Then
        If (para.Land = "D") Then
            ret$ = CheckNullStr(KundenRec!PayBackNr)
        Else
            ret$ = Format(Abs(CheckNullLong(KundenRec!ApoPlus)), "0")
        End If
    ElseIf (ParaIndex% = 25) Then
        ret$ = CheckNullStr(KundenRec!HappyDigitsNr)
    ElseIf (ParaIndex% = 26) Then
        ret$ = Format(CheckNullLong(KundenRec!PreisGrundlage) + 1, "0")
    ElseIf (ParaIndex% = 27) Then
        ret$ = Format(CheckNullDouble(KundenRec!PlusMinusProzent), "0.00")
    ElseIf (ParaIndex% = 28) Then
        ret$ = Format(CheckNullDouble(KundenRec!FakturenRabatt), "0.00")
    ElseIf (ParaIndex% = 29) Then
        ret$ = Format(CheckNullLong(KundenRec!ProzentGruppe), "0")
    ElseIf (ParaIndex% = 30) Then
        ind% = CheckNullLong(KundenRec!RabattTyp) + 1
        ret$ = Mid$("ES", ind%, 1)
    ElseIf (ParaIndex% = 31) Then
        ret$ = Format(CheckNullLong(KundenRec!AnzKopien), "0")
    ElseIf (ParaIndex% = 32) Then
        ind% = CheckNullLong(KundenRec!AusdruckTyp) + 1
        ret$ = Mid$("BNTEI", ind%, 1)
    ElseIf (ParaIndex% = 33) Then
        ret$ = Format(CheckNullLong(KundenRec!SammelKundenNr), "0")
    ElseIf (ParaIndex% = 34) Then
        ret$ = Format(CheckNullLong(KundenRec!StartMonatRabatt), "0")
    ElseIf (ParaIndex% = 35) Then
        ret$ = Format(SkontoTage(0), "0")
    ElseIf (ParaIndex% = 36) Then
        ret$ = Format(SkontoProz(0), "0.00")
    ElseIf (ParaIndex% = 37) Then
        ret$ = Format(SkontoTage(1), "0")
    ElseIf (ParaIndex% = 38) Then
        ret$ = Format(SkontoProz(1), "0.00")
    ElseIf (ParaIndex% = 39) Then
        ret$ = Format(SkontoTage(2), "0")
    ElseIf (ParaIndex% = 40) Then
        ret$ = Format(SkontoProz(2), "0.00")
    ElseIf (ParaIndex% = 41) Then
        ret$ = CheckNullStr(KundenRec!EinzugBLZ)
    ElseIf (ParaIndex% = 42) Then
        ret$ = CheckNullStr(KundenRec!EinzugKontoNr)
    ElseIf (ParaIndex% = 43) Then
        ret$ = CheckNullStr(KundenRec!KontoInhaber)
    ElseIf (ParaIndex% = 44) Then
        ret$ = Format(CheckNullDouble(KundenRec!VorschlagSkonto), "0.00")
    ElseIf (ParaIndex% = 45) Then
        ret$ = CheckNullStr(KundenRec!VorschlagKonto)
    ElseIf (ParaIndex% = 46) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!UmsatzListe)), "0")
    ElseIf (ParaIndex% = 47) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!AutomatischMahnen)), "0")
    ElseIf (ParaIndex% = 48) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!LieferscheinOhnePreis)), "0")
    ElseIf (ParaIndex% = 49) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!MischKunde)), "0")
    ElseIf (ParaIndex% = 50) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!StatistikBuchen)), "0")
    ElseIf (ParaIndex% = 51) Then
        ret$ = Format(CheckNullDouble(KundenRec!OffeneBezüge), "0.00")
    ElseIf (ParaIndex% = 52) Then
        ret$ = Format(CheckNullDouble(KundenRec!JahresUmsatz), "0.00")
    ElseIf (ParaIndex% = 53) Then
        ret$ = Format(CheckNullDouble(KundenRec!OffenePosten), "0.00")
    ElseIf (ParaIndex% = 54) Then
        If (IsNull(KundenRec!LeReDatum) = False) Then
            ret$ = Format(KundenRec!LeReDatum, "DD.MM.YYYY")
        End If
    ElseIf (ParaIndex% = 55) Then
        ret$ = CheckNullStr(KundenRec!LeReBeleg)
    ElseIf (ParaIndex% = 56) Then
        ret$ = Format(CheckNullDouble(KundenRec!LeReEndbetrag), "0.00")
    ElseIf (ParaIndex% = 57) Then
        ret$ = DecodOpDatum(Format(Now, "DDMMYY"))
    ElseIf (ParaIndex% = 58) Then
        ret$ = DecodOpDatum(LetzterBezugAm$)
    ElseIf (ParaIndex% = PARA_Und) Then
        ret$ = "und"
    ElseIf (ParaIndex% = PARA_Oder) Then
        ret$ = "oder"
    ElseIf (ParaIndex% = PARA_UndNicht) Then
        ret$ = "und nicht"
    ElseIf (ParaIndex% = PARA_Kleiner) Then
        ret$ = "<"
    ElseIf (ParaIndex% = PARA_KleinerGleich) Then
        ret$ = "<="
    ElseIf (ParaIndex% = PARA_Gleich) Then
        ret$ = "="
    ElseIf (ParaIndex% = PARA_GrösserGleich) Then
        ret$ = ">="
    ElseIf (ParaIndex% = PARA_Grösser) Then
        ret$ = ">"
    ElseIf (ParaIndex% = PARA_PlusTage) Then
        ret$ = "+  (Tage)"
    ElseIf (ParaIndex% = PARA_PlusMonate) Then
        ret$ = "+  (Monate)"
    ElseIf (ParaIndex% = PARA_PlusJahre) Then
        ret$ = "+  (Jahre)"
    ElseIf (ParaIndex% = PARA_MinusTage) Then
        ret$ = "-  (Tage)"
    ElseIf (ParaIndex% = PARA_MinusMonate) Then
        ret$ = "-  (Monate)"
    ElseIf (ParaIndex% = PARA_MinusJahre) Then
        ret$ = "-  (Jahre)"
    ElseIf (ParaIndex% = PARA_Plus) Then
        ret$ = "+"
    ElseIf (ParaIndex% = PARA_Minus) Then
        ret$ = "-"
    ElseIf (ParaIndex% = PARA_Mal) Then
        ret$ = "*"
    ElseIf (ParaIndex% = PARA_Dividiert) Then
        ret$ = "/"
    End If
Else
    If (ParaIndex% = 1) Then
        ret$ = Format(FabsRecno&, "0")
    ElseIf (ParaIndex% = 2) Then
        ret$ = kund.kurz
    ElseIf (ParaIndex% = 3) Then
        ret$ = kund.Name(0)
    ElseIf (ParaIndex% = 4) Then
        ret$ = kund.Name(1)
    ElseIf (ParaIndex% = 5) Then
        ret$ = kund.Name(2)
    ElseIf (ParaIndex% = 6) Then
        ret$ = kund.Name(3)
    ElseIf (ParaIndex% = 7) Then
        ret$ = kundzus.Telefon
    ElseIf (ParaIndex% = 8) Then
        ret$ = DecodOpDatum(kund.geburt) ' Format(DatumZahl(kund.geburt), "0")
    ElseIf (ParaIndex% = 9) Then
        ret$ = kundzus.HausArzt
    ElseIf (ParaIndex% = 10) Then
        ret$ = kundzus.uId
    ElseIf (ParaIndex% = 11) Then
        ret$ = kund.Auswahl
    ElseIf (ParaIndex% = 12) Then
        ret$ = kundzus.ean
    ElseIf (ParaIndex% = 13) Then
        ret$ = kundzus.KK
    ElseIf (ParaIndex% = 14) Then
        ret$ = kundzus.Vnr
    ElseIf (ParaIndex% = 15) Then
        ret$ = DecodOpDatum(kundzus.BefBis, True)
    ElseIf (ParaIndex% = 16) Then
        ret$ = kundzus.BefNr
    ElseIf (ParaIndex% = 17) Then
        ret$ = Format(kund.Profil, "0")
    ElseIf (ParaIndex% = 18) Then
        ret$ = Format(Abs(kundzus.SamQ), "0")
    ElseIf (ParaIndex% = 19) Then
        ret$ = Format(Abs(kundzus.BefStat), "0")
    ElseIf (ParaIndex% = 20) Then
        ret$ = Format(Abs(kund.PhCare), "0")
    ElseIf (ParaIndex% = 21) Then
        If (para.Land = "D") Then
            ret$ = Format(Abs(kundzus.PayBack), "0")
        Else
            ret$ = Format(Abs(kundzus.ApoPlus), "0")
        End If
    ElseIf (ParaIndex% = 22) Then
        ret$ = Format(Abs(kundzus.HappyDigits), "0")
    ElseIf (ParaIndex% = 23) Then
        ret$ = Format(kundzus.Geschlecht, "0")
    ElseIf (ParaIndex% = 24) Then
        If (para.Land = "D") Then
            ret$ = kundzus.PayBackNr
        Else
            ret$ = Format(Abs(kundzus.ApoPlus), "0")
        End If
    ElseIf (ParaIndex% = 25) Then
        ret$ = kundzus.HappyDigitsNr
    ElseIf (ParaIndex% = 26) Then
        ret$ = kund.KuPr
    ElseIf (ParaIndex% = 27) Then
        ret$ = Format(kund.Prozente, "0.00")
    ElseIf (ParaIndex% = 28) Then
        ret$ = Format(kund.Rabatt, "0.00")
    ElseIf (ParaIndex% = 29) Then
        ret$ = kund.ProzentGruppe
    ElseIf (ParaIndex% = 30) Then
        ret$ = kundzus.RabattES
    ElseIf (ParaIndex% = 31) Then
        ret$ = Format(kund.kopien, "0")
    ElseIf (ParaIndex% = 32) Then
        ret$ = kund.ausdruck
    ElseIf (ParaIndex% = 33) Then
        ret$ = Format(kund.SammelKnr, "0")
    ElseIf (ParaIndex% = 34) Then
        ret$ = Format(kundzus.StartMonat, "0")
    ElseIf (ParaIndex% = 35) Then
        ret$ = Format(kund.ZahlungBis(0), "0")
    ElseIf (ParaIndex% = 36) Then
        ret$ = Format(kund.ZahlungSkonto(0), "0.00")
    ElseIf (ParaIndex% = 37) Then
        ret$ = Format(kund.ZahlungBis(1), "0")
    ElseIf (ParaIndex% = 38) Then
        ret$ = Format(kund.ZahlungSkonto(1), "0.00")
    ElseIf (ParaIndex% = 39) Then
        ret$ = Format(kund.ZahlungBis(2), "0")
    ElseIf (ParaIndex% = 40) Then
        ret$ = Format(kund.ZahlungSkonto(2), "0.00")
    ElseIf (ParaIndex% = 41) Then
        ret$ = kundzus.BLZ
    ElseIf (ParaIndex% = 42) Then
        ret$ = kundzus.KontoNr
    ElseIf (ParaIndex% = 43) Then
        ret$ = kundzus.KontoInhaber
    ElseIf (ParaIndex% = 44) Then
        ret$ = Format(kund.SkontoVorschlag, "0.00")
    ElseIf (ParaIndex% = 45) Then
        ret$ = kund.KtoVor
    ElseIf (ParaIndex% = 46) Then
        ret$ = Format(Abs(kund.UmsatzListe), "0")
    ElseIf (ParaIndex% = 47) Then
        ret$ = Format(Abs(kund.AutoMahn), "0")
    ElseIf (ParaIndex% = 48) Then
        ret$ = Format(kundzus.LieferscheinOhnePreis, "0")
    ElseIf (ParaIndex% = 49) Then
        ret$ = Format(kundzus.MischKunde, "0")
    ElseIf (ParaIndex% = 50) Then
        ret$ = Format(kundzus.StatistikBuchen, "0")
    ElseIf (ParaIndex% = 51) Then
        ret$ = Format(kund.Offen, "0.00")
    ElseIf (ParaIndex% = 52) Then
        ret$ = Format(kund.UmsatzIst, "0.00")
    ElseIf (ParaIndex% = 53) Then
        ret$ = Format(kund.OffenePosten, "0.00")
    ElseIf (ParaIndex% = 54) Then
        ret$ = DecodOpDatum(kund.leRecDat)  ' Format(DatumZahl(kund.leRecDat), "0")
    ElseIf (ParaIndex% = 55) Then
        ret$ = kund.Beleg
    ElseIf (ParaIndex% = 56) Then
        ret$ = Format(kund.EndBetrag, "0.00")
    ElseIf (ParaIndex% = 57) Then
        ret$ = DecodOpDatum(Format(Now, "DDMMYY"))
    ElseIf (ParaIndex% = 58) Then
        ret$ = DecodOpDatum(LetzterBezugAm$)
    ElseIf (ParaIndex% = PARA_Und) Then
        ret$ = "und"
    ElseIf (ParaIndex% = PARA_Oder) Then
        ret$ = "oder"
    ElseIf (ParaIndex% = PARA_UndNicht) Then
        ret$ = "und nicht"
    ElseIf (ParaIndex% = PARA_Kleiner) Then
        ret$ = "<"
    ElseIf (ParaIndex% = PARA_KleinerGleich) Then
        ret$ = "<="
    ElseIf (ParaIndex% = PARA_Gleich) Then
        ret$ = "="
    ElseIf (ParaIndex% = PARA_GrösserGleich) Then
        ret$ = ">="
    ElseIf (ParaIndex% = PARA_Grösser) Then
        ret$ = ">"
    ElseIf (ParaIndex% = PARA_PlusTage) Then
        ret$ = "+  (Tage)"
    ElseIf (ParaIndex% = PARA_PlusMonate) Then
        ret$ = "+  (Monate)"
    ElseIf (ParaIndex% = PARA_PlusJahre) Then
        ret$ = "+  (Jahre)"
    ElseIf (ParaIndex% = PARA_MinusTage) Then
        ret$ = "-  (Tage)"
    ElseIf (ParaIndex% = PARA_MinusMonate) Then
        ret$ = "-  (Monate)"
    ElseIf (ParaIndex% = PARA_MinusJahre) Then
        ret$ = "-  (Jahre)"
    ElseIf (ParaIndex% = PARA_Plus) Then
        ret$ = "+"
    ElseIf (ParaIndex% = PARA_Minus) Then
        ret$ = "-"
    ElseIf (ParaIndex% = PARA_Mal) Then
        ret$ = "*"
    ElseIf (ParaIndex% = PARA_Dividiert) Then
        ret$ = "/"
    End If
End If

DecodParaIndex$ = UCase(Trim(ret$))

Call DefErrPop
End Function

Function CheckDS%(ind%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckDS%")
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
Dim i%, ok%
Dim pzn$, h$
Dim zZielRec As Recordset
    
ok% = True
If (KundenDbOk) Then
    If (ind% = 1) Then
        Set KundenRec = KundenDB.OpenRecordset("Kunden", dbOpenTable)
        KundenRec.Index = "KundenNr"
        KundenRec.MoveFirst
    Else
        KundenRec.MoveNext
    End If
        
    AktKuNr% = KundenRec!KundenNr
    
    For i% = 0 To 2
        SkontoTage%(i%) = 0
        SkontoProz#(i%) = 0
    Next i%
    SQLStr$ = "SELECT * FROM ZahlungsKonditionen WHERE KundenNr =" + Str$(KundenRec!KundenNr)
    SQLStr$ = SQLStr$ + " ORDER BY Id"
    Set zZielRec = KundenDB.OpenRecordset(SQLStr$)
    For i% = 0 To 2
        If (zZielRec.EOF) Then
            Exit For
        End If
        
        SkontoTage%(i%) = zZielRec!ZahlungsZiel
        SkontoProz#(i%) = zZielRec!Skonto
        
        zZielRec.MoveNext
    Next i%
Else
    AktKuNr% = ind%
    
    kund.GetRecord (ind% + 1)
    kundzus.GetRecord (ind% + 1)
    
    ok% = Not (kund.IstFrei(ind%))
End If

If (ok%) Then
    FabsRecno& = ind%
    ok% = CheckListArt%
End If

If (ok%) Then
    h$ = HoleArtikelZeile$
    If (h$ <> "") Then
        ParentForm.flxarbeit(0).AddItem vbTab + vbTab + h$
    End If
End If

CheckDS% = ok%

Call DefErrPop
End Function

Function HoleArtikelZeile$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleArtikelZeile$")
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
Dim i%, j%, l%, drucken%, erg%
Dim Termin&, jahr&
Dim fWert!, fMenge!, GesMenge!
Dim NettoVk#, RohAufschlag#
Dim h$, h2$, key$, AltKey$, s$, vbm$, ret$

ret$ = ""

If (AktKuNr% = 1554) Then
    Beep
End If

h$ = Format(AktKuNr%, "0")

If (KundenDbOk) Then
    h2$ = Trim(CheckNullStr(KundenRec!Anrede))
    h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenRec!Titel)))
    h$ = h$ + vbTab + h2$
        
    h2$ = Trim(CheckNullStr(KundenRec!VorName))
    h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenRec!Name)))
    h$ = h$ + vbTab + h2$
        
    h2$ = Trim(CheckNullStr(KundenRec!Strasse))
    h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenRec!HausNr)))
    h$ = h$ + vbTab + h2$
        
    h2$ = Trim(CheckNullStr(KundenRec!PLZ))
    h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenRec!Ort)))
    h$ = h$ + vbTab + h2$
    
    h$ = h$ + vbTab
    
    h$ = h$ + Trim(CheckNullStr(KundenRec!FonPrivat))
    h$ = h$ + vbTab + CheckNullStr(KundenRec!kurz)
    
    h$ = h$ + vbTab
    If (IsNull(KundenRec!GeburtsDatum) = False) Then
        h$ = h$ + Format(KundenRec!GeburtsDatum, "DDMMYY")
    End If
    
    'h$ = h$ + vbTab + kundzus.HausArzt + vbTab + kundzus.KK + vbTab + kundzus.Vnr + vbTab
    
    h$ = h$ + vbTab
    h$ = h$ + Trim(CheckNullStr(KundenRec!HausArzt))
    
    h$ = h$ + vbTab
    h$ = h$ + Trim(CheckNullStr(KundenRec!KkName))
    
    h$ = h$ + vbTab
    h$ = h$ + Trim(CheckNullStr(KundenRec!VersichertenNummer))
    
    h$ = h$ + vbTab
    If (IsNull(KundenRec!BefreiungBis) = False) Then
        h$ = h$ + Format(KundenRec!BefreiungBis, "DDMMYY")
    End If
    
    h$ = h$ + vbTab
    If (CheckNullLong(KundenRec!SammelKundenNr) > 0) Then
        h$ = h$ + Format(CheckNullLong(KundenRec!SammelKundenNr), "0")
    End If
    
    h$ = h$ + vbTab
    If (CheckNullLong(KundenRec!PreisGrundlage) >= 0) Then
        h$ = h$ + PreisgrundlageStr$(CheckNullLong(KundenRec!PreisGrundlage) + 1)
    End If
            
    h$ = h$ + vbTab
    If (CheckNullDouble(KundenRec!FakturenRabatt) > 0) Then
        h$ = h$ + Format(CheckNullDouble(KundenRec!FakturenRabatt), "0.0")
    End If
    
    h$ = h$ + vbTab
    If (CheckNullDouble(KundenRec!JahresUmsatz) > 0) Then
        h$ = h$ + Format(CheckNullDouble(KundenRec!JahresUmsatz), "0.00")
    End If
    
    h$ = h$ + vbTab
    If (CheckNullDouble(KundenRec!OffenePosten) > 0) Then
        h$ = h$ + Format(CheckNullDouble(KundenRec!OffenePosten), "0.00")
    End If
    
    h$ = h$ + vbTab
    If (IsNull(KundenRec!LeReDatum) = False) Then
        h$ = h$ + Format(KundenRec!LeReDatum, "DDMMYY")
    End If
    
    h$ = h$ + vbTab
    If (CheckNullDouble(KundenRec!LeReEndbetrag) <> 0) Then
        h$ = h$ + Format(CheckNullDouble(KundenRec!LeReEndbetrag), "0.00")
    End If
    
    h$ = h$ + vbTab
    h$ = h$ + Trim(CheckNullStr(KundenRec!AuswahlKz))
    
    h$ = h$ + vbTab
    h$ = h$ + Trim(CheckNullStr(KundenRec!KundenEAN))
    
    h$ = h$ + vbTab
    If (CheckNullLong(KundenRec!LieferProfil) > 0) Then
        h$ = h$ + Format(CheckNullLong(KundenRec!LieferProfil), "0")
    End If
Else
    For i% = 0 To 3
        h$ = h$ + vbTab + kund.Name(i%)
    Next i%
    
    h$ = h$ + vbTab
    h2$ = Trim(kundzus.Telefon)
    If (h2$ <> "") Then
    '    If (InStr(h2$, vbTab) > 0) Then
        If (Asc(h2$) >= 32) Then
            h$ = h$ + h2$
        End If
    End If
    
    h$ = h$ + vbTab + kund.kurz
    
    h$ = h$ + vbTab
    h2$ = DecodOpDatum(kund.geburt)
    If (h2$ <> "") Then
        h$ = h$ + Left$(h2$, 2) + Mid$(h2$, 4, 2) + Right$(h2$, 2)
    End If
    
    'h$ = h$ + vbTab + kundzus.HausArzt + vbTab + kundzus.KK + vbTab + kundzus.Vnr + vbTab
    h$ = h$ + vbTab
    h2$ = Trim(kundzus.HausArzt)
    If (h2$ <> "") Then
    '    If (InStr(h2$, vbTab) > 0) Then
        If (Asc(h2$) >= 32) Then
            h$ = h$ + h2$
        End If
    End If
    
    h$ = h$ + vbTab
    h2$ = Trim(kundzus.KK)
    If (h2$ <> "") Then
    '    If (InStr(h2$, vbTab) > 0) Then
        If (Asc(h2$) >= 32) Then
            h$ = h$ + h2$
        End If
    End If
    
    h$ = h$ + vbTab
    h2$ = Trim(kundzus.Vnr)
    If (h2$ <> "") Then
    '    If (InStr(h2$, vbTab) > 0) Then
        If (Asc(h2$) >= 32) Then
            h$ = h$ + h2$
        End If
    End If
    
    h$ = h$ + vbTab
    If (kundzus.BefStat) Then
        h$ = h$ + kundzus.BefBis
    End If
    
    h$ = h$ + vbTab
    If (kund.SammelKnr > 0) Then
        h$ = h$ + Format(kund.SammelKnr, "0")
    End If
    
    h$ = h$ + vbTab
    If (Val(kund.KuPr) > 0) Then
        h$ = h$ + PreisgrundlageStr$(Val(kund.KuPr))
    End If
    
    h$ = h$ + vbTab
    If (kund.Rabatt > 0) Then
        h$ = h$ + Format(kund.Rabatt, "0.0")
    End If
    
    h$ = h$ + vbTab
    If (kund.UmsatzIst > 0) Then
        h$ = h$ + Format(kund.UmsatzIst, "0.0")
    End If
    
    h$ = h$ + vbTab
    If (kund.OffenePosten > 0) Then
        h$ = h$ + Format(kund.OffenePosten, "0.0")
    End If
    
    h$ = h$ + vbTab
    If (iDate(kund.leRecDat) > 0) Then
        h$ = h$ + kund.leRecDat
    End If
    
    h$ = h$ + vbTab
    If (kund.EndBetrag <> 0) Then
        h$ = h$ + Format(kund.EndBetrag, "0.00")
    End If
    
    h$ = h$ + vbTab
    h2$ = Trim(kund.Auswahl)
    If (h2$ <> "") Then
        If (Asc(h2$) >= 32) Then
            h$ = h$ + h2$
        End If
    End If
    
    h$ = h$ + vbTab
    h$ = h$ + kundzus.ean
    
    h$ = h$ + vbTab
    If (kund.Profil > 0) Then
        h$ = h$ + Format(kund.Profil, "0")
    End If
End If

h$ = h$ + vbTab
h2$ = LetzterBezugAm
If (h2$ <> "") Then
    h$ = h$ + h2$
End If

h$ = h$ + vbTab
h$ = h$ + vbTab

ret = h$

HoleArtikelZeile$ = ret$

Call DefErrPop
End Function

Function DatumZahl&(sDatum$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DatumZahl&")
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
Dim x%, dd%, mm%, yy%
Dim ret&
Dim xDatum$

ret& = 0

xDatum$ = sDatum$
If (Trim(xDatum$) = "") Then
ElseIf (Len(xDatum$) = 6) Then
    Do
        x% = InStr(xDatum$, " ")
        If (x% > 0) Then
            Mid$(xDatum$, x%, 1) = "0"
        End If
    Loop While (x% > 0)
    dd% = Val(Mid$(xDatum$, 1, 2))
    mm% = Val(Mid$(xDatum$, 3, 2))
    yy% = 2000 + Val(Mid$(xDatum$, 5, 2))
    If (yy% > Year(Now)) Then
        yy% = yy% - 100
    End If
    xDatum$ = Format(dd%, "00") + "." + Format(mm%, "00") + "." + Format(yy%, "0000")
    
    If (IsDate(xDatum$)) Then
        ret& = DateDiff("d", "01.01.1900", xDatum$)
    End If
End If

DatumZahl& = ret&

Call DefErrPop
End Function

Public Sub ZeigeInfoBereich(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeInfoBereich")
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
    
Call ParentInfo.ZeigeInfoBereich(pzn$, True)

Call DefErrPop
End Sub

Function DruckeSummenZeilen%(AlleZeilen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeSummenZeilen%")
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
Dim h$

With ParentForm.flxSummen
    h$ = vbTab + vbTab
    If (AlleZeilen%) Then
        h$ = h$ + .TextMatrix(0, 0) + "     " + .TextMatrix(0, 1) + vbTab
    End If
    h$ = h$ + .TextMatrix(0, 2) + "     " + .TextMatrix(0, 3) + vbTab
    For i% = 1 To AnzDruckSpalten%
        h$ = h$ + vbTab
    Next i%
    
    Call DruckZeile(h$)
End With

Call DefErrPop
End Function

Function LetzterBezugAm$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LetzterBezugAm$")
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
Dim iDatum%
Dim ret$, key$, AltKey$, kunde$

ret$ = ""

If (KundenDbOk) Then
    SQLStr$ = "SELECT * FROM Bezug WHERE KundenNr =" + Str$(AktKuNr)
    SQLStr$ = SQLStr$ + " ORDER BY Datum DESC"
    Set KunBezugRec = KunBezugDB.OpenRecordset(SQLStr$)
    If (KunBezugRec.EOF = False) Then
        iDatum = iDate(Format(KunBezugRec!datum, "DDMMYY"))
        If (iDatum > 0) Then
            ret$ = sDate(iDatum%)
        End If
    End If
Else
    key$ = Right$(Space$(5) + Str$(AktKuNr% + 1), 5) + String(8, "0")
    FabsErrf% = kundBezug.IndexGeneric(0, key$, FabsRecno&)
    
    AltKey$ = GetLastKey(26)
    FabsErrf% = kundBezug.IndexSearch(0, AltKey$, FabsRecno&)
    If (FabsErrf% = 0) Then
        kunde$ = Right$(Space$(5) + Str$(AktKuNr%), 5)
        
        kundBezug.GetRecord (FabsRecno& + 1)
        If (kundBezug.KnrIdx = kunde$) Then
            iDatum% = kundBezug.datum
            ret$ = sDate(iDatum%)
        End If
    End If
End If

LetzterBezugAm$ = ret$

Call DefErrPop
End Function
