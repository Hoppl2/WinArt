VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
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

Dim AuswahlFeld$(90)
Dim AusgabeFeldLen%(90)
Dim AusgabeFeldTitel$(90)

Dim NewlineFeld$(90)

Dim AktKuNr&

Dim SkontoTage%(2)
Dim SkontoProz#(2)

Dim iNameCol%, iFixCol%

Private Const DefErrModul = "KUNDENPFLEGE.CLS"

Property Get Kennung$()
Kennung$ = PROG_KENNUNG
End Property

Property Get ListenDatei$()
ListenDatei$ = "KndPfleg"
End Property

Property Get BasisDateien$()
BasisDateien$ = ",KUN.,"
End Property

Property Get SortTyp%(col%)
SortTyp% = Val(Mid$(SortTypen$, col%, 1))
End Property

Property Get NewlineFeldName$(ind%)
NewlineFeldName = NewlineFeld(ind)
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

Property Get NameCol%()
NameCol% = iNameCol
End Property
Property Get FixCol%()
FixCol% = iFixCol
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

If (para.Newline) Then
    Call ParentToolbar.InitToolbar(ParentForm, App.EXEName, INI_SECTION, ",1217")
Else
    Call ParentToolbar.InitToolbar(ParentForm, INI_DATEI, INI_SECTION, "2913")
End If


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
    
    
    If (para.Newline = 0) Then
        AnzeigeTypStr$(0) = "Standard"
        AnzeigeTypStr$(1) = "Persönlich"
        AnzeigeTypStr$(2) = "Fakturierung"
        AnzeigeTypStr$(3) = "Apotheke"
        With .tabF3
            .TabsPerRow = UBound(AnzeigeTypStr) + 1
            .Tabs = .TabsPerRow
            For i% = 1 To (.TabsPerRow)
                .TabCaption(i% - 1) = "&" + Format(i%, "0") + " - " + AnzeigeTypStr$(i% - 1)
            Next i%
        End With
    End If
    AnzeigeTyp% = 0

    With .flxarbeit(0)
        .Rows = 2
        .FixedRows = 1
        .Rows = .FixedRows
        .AddItem vbTab + vbTab + vbTab + "(leere Liste)"
        
        .SelectionMode = flexSelectionByRow
        .HighLight = flexHighlightWithFocus
    End With
        
'    With .flxSummen
'        .Cols = 4
'        .Rows = 1
'        .FixedCols = 0
'        .FixedRows = 0
'    End With
    With .flxSummen
        .Cols = 7
        .Rows = 2
        .FixedCols = 0
        .FixedRows = 0
    End With
    
    
    .mnuBearbeitenInd(MENU_F5).Enabled = False
    .mnuBearbeitenInd(MENU_F7).Enabled = para.Newline   'false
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
Call ParentForm.ShowToolbar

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
Dim i%, j%, spBreite%, iColWidth%, iColWidth2%, wi%, row%, ind%, AusgabeTyp%, ab%, bis%, FeldInd%
Dim sp&, lWert&(2)
Dim FormStr$, h$, h2$
            
If (para.Newline) Then
    With ParentForm.flxarbeit(0)
        .Redraw = False
        
        ParentForm.Font.Name = wpara.FontName(0)
        ParentForm.Font.Size = wpara.FontSize(0)
        .Font.Size = ParentForm.Font.Size
    
        row% = .row
        
        ParentForm.Font.Bold = True
        
        iNameCol = 4
        iFixCol = 4
        
        FormStr$ = "^" + Chr(214) + "|^|>Ku-Nr|<Anrede|<Name|"
        SortTypen = "33100"
        
        ParaModus = 1
        For i = 0 To (AnzAusgabePara - 1)
            ab = AusgabeParaInd(i, 0)
            bis = AusgabeParaInd(i, 1)
            h = ""
                
            AusgabeTyp = TYP_GANZ
            For j = ab To bis
                h2 = AnalyseParaName(ParaModus, j)
                If (AnalyseParaId(ParaModus, j) = FELD) Then
                    AusgabeTyp = FeldType(j, 0)
'                    lWert(0) = FeldType(j)
'                    If (lWert(0) = adChar) Or (lWert(0) = adVarChar) Then
'                        AusgabeTyp = TYP_CHAR
'                    ElseIf (lWert(0) = adDBDate) Or (lWert(0) = adDBTimeStamp) Then
'                        AusgabeTyp = TYP_DATUM
'                    End If
'                    Exit For

                    FeldInd = FeldIndex(j)
                    If (FeldInd >= 0) Then
                        h2 = FeldAnzeige(FeldInd)
                    End If
                End If
                h = h + h2
            Next j
            If (AusgabeParaHeader(i) <> "") Then
                h = AusgabeParaHeader(i)
            End If
            
            If (AusgabeTyp = TYP_CHAR) Or (AusgabeTyp = 4) Then
                h2 = "<"
            Else
                h2 = ">"
            End If

            FormStr = FormStr + h2 + h + "|"

            h2 = "0" 'Text
            If (AusgabeTyp = TYP_DATUM) Then
                h2 = "2"    'Datum
            ElseIf (AusgabeTyp = TYP_GANZ) Or (AusgabeTyp = TYP_KOMMA) Or (AusgabeTyp = 5) Then
                h2 = "1"    'Zahl
            End If
            SortTypen = SortTypen + h2
        Next i
        
'        For i = 0 To 19
'            If (AusgabeParaId(i) = "") Then
'                Exit For
'            End If
'
'            ind = 0
'            h = AusgabeParaId(i)
'            ind = InStr(h, "+")
'            If (ind = 0) Then
'                ind = InStr(h, "-")
'            End If
'            If (ind = 0) Then
'                ind = InStr(h, "*")
'            End If
'            If (ind = 0) Then
'                ind = InStr(h, "/")
'            End If
'            If (ind = 0) Then
'                h = AuswahlFeld$(Val(AusgabeParaId(i)))
'                AusgabeTyp = Val(Left(h, 1))
'                If (AusgabeTyp = 0) Or (AusgabeTyp = 4) Then
'                    h2 = "<"
'                Else
'                    h2 = ">"
'                End If
'
'                FormStr = FormStr + h2 + AusgabeFeldTitel(Val(AusgabeParaId(i))) + "|"
'
'                h2 = "0" 'Text
'                If (AusgabeTyp = 3) Then
'                    h2 = "2"    'Datum
'                ElseIf (AusgabeTyp = 1) Or (AusgabeTyp = 2) Or (AusgabeTyp = 5) Then
'                    h2 = "1"    'Zahl
'                End If
'                SortTypen = SortTypen + h2
'            Else
'                h2 = ">"
'                FormStr = FormStr + h2 + AusgabeFeldTitel(Val(Left(h, ind - 1))) + Mid(h, ind, 1) + AusgabeFeldTitel(Val(Mid(h, ind + 1))) + "|"
'            End If
'        Next i
        .Cols = 5 + AnzAusgabePara
        .FormatString = FormStr$
    
        For i% = 0 To (.Cols - 1)
            .ColWidth(i%) = 0
        Next i%
        
        .ColWidth(0) = ParentForm.TextWidth(String(2, "X"))
        .ColWidth(2) = ParentForm.TextWidth(String(8, "9"))
        .ColWidth(3) = ParentForm.TextWidth(String(25, "X"))
        .ColWidth(4) = 0    'ParentForm.TextWidth(String(25, "X"))
        For i = 5 To (.Cols - 2)
'            .ColWidth(i) = ParentForm.TextWidth(String(AusgabeFeldLen(Val(AusgabeParaId(i - 6))), "X"))
            
            iColWidth = ParentForm.TextWidth(String(10, "X"))
            iColWidth2 = 0
            If (AusgabeParaHeader(i - 5) <> "") Then
                iColWidth2 = ParentForm.TextWidth(AusgabeParaHeader(i - 5))
            End If
            
            ab = AusgabeParaInd(i - 5, 0)
            bis = AusgabeParaInd(i - 5, 1)
                
            For j = ab To bis
                If (AnalyseParaId(ParaModus, j) = FELD) Then
                    AusgabeTyp = FeldType(j)
                    FeldInd = FeldIndex(j)
                    If (FeldInd >= 0) Then
                        If (AusgabeTyp = TYP_CHAR) Then
                            iColWidth = ParentForm.TextWidth(String(FeldLen(FeldInd), "X"))
                        ElseIf (AusgabeTyp = TYP_GANZ) Then
                            iColWidth = ParentForm.TextWidth(String(7, "9"))
                        ElseIf (AusgabeTyp = TYP_KOMMA) Then
                            iColWidth = ParentForm.TextWidth(String(10, "9"))
                        Else
                            iColWidth = ParentForm.TextWidth(String(11, "9"))
                        End If
                        
                        If (AusgabeParaHeader(i - 5) = "") Then
                            h2 = FeldAnzeige(FeldInd)
                            iColWidth2 = ParentForm.TextWidth(h2)
                        End If
'                        If (iColWidth2 > iColWidth) Then
'                            iColWidth = iColWidth2
'                        End If
                        Exit For
                    End If
                End If
            Next j
            If (iColWidth2 > iColWidth) Then
                iColWidth = iColWidth2
            End If
            
            .ColWidth(i) = iColWidth
        Next i
        .ColWidth(.Cols - 1) = wpara.FrmScrollHeight
            
        spBreite = 0
        For i% = 0 To (.Cols - 1)
            If (.ColWidth(i%) > 0) And (i% < (.Cols - 1)) Then
                .ColWidth(i%) = .ColWidth(i%) + ParentForm.TextWidth("x")
            End If
            spBreite = spBreite + .ColWidth(i%)
        Next i%
        iColWidth% = .Width - spBreite
        If (para.Newline = 0) Then
            iColWidth% = iColWidth% - 90
        End If
    
        If (iColWidth% < 0) Then
            iColWidth% = 0
        End If
        .ColWidth(iNameCol) = iColWidth%
        
        For i% = 1 To (.Cols - 1)
            If (.ColWidth(i%) = 0) Then
                .TextMatrix(0, i%) = ""
                .ColAlignment(i%) = flexAlignRightCenter
            End If
        Next i%
        
        ParentForm.Font.Bold = False
    
        If (.Rows > 1) Then
            .row = row%
            .col = 0
            .ColSel = .Cols - 1
        End If
            
        .Redraw = True
        
        If (.Visible) And (.Enabled) Then
            .SetFocus
        End If
    End With
        
    With ParentForm.flxSummen
        .Cols = ParentForm.flxarbeit(0).Cols - 3
        .Rows = 2
        .FixedCols = 0
        .FixedRows = 0
        .row = 0
        
        wi% = 0
        For i% = 0 To 2
            wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(0) = wi%
        
        wi% = 0
        For i% = 3 To 4
            wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(1) = wi%
        
        For i% = 0 To (.Cols - 3)
            .ColWidth(2 + i%) = ParentForm.flxarbeit(0).ColWidth(5 + i%)
        Next i%
        
        .FillStyle = flexFillRepeat
        .row = 1
        .col = 0
        .RowSel = .row
        .ColSel = .Cols - 1
        .CellBackColor = vbCyan
        .FillStyle = flexFillSingle
        
        For i% = 0 To (.Cols - 1)
            .ColAlignment(i%) = flexAlignRightCenter
        Next i%
        
        Call SumArtikelListe
    End With
Else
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
        iColWidth% = .Width - spBreite%
        If (para.Newline = 0) Then
            iColWidth% = iColWidth% - 90
        End If
        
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
    
    '    .FillStyle = flexFillRepeat
    '    .row = 0
    '    .col = 2
    '    .RowSel = .row
    '    .ColSel = .Cols - 1
    '    .CellBackColor = vbCyan
    '    .FillStyle = flexFillSingle
        
        .FillStyle = flexFillRepeat
        For i = 0 To (.Rows - 1)
            .row = i
            .col = 0
            .RowSel = .row
            .ColSel = .Cols - 1
            .CellForeColor = vbWhite
            If (i = 0) Then
                .CellBackColor = RGB(201, 123, 58)
            Else
                .CellBackColor = RGB(135, 61, 52)
            End If
        Next i
        .FillStyle = flexFillSingle
        
    '    .GridLines = flexGridFlat
    
        For i% = 0 To (.Cols - 1)
            .ColAlignment(i%) = flexAlignRightCenter
        Next i%
    
        Call SumArtikelListe
    End With
End If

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
Dim i%, j%, ind%, anz%, AusgabeTyp%, iAnz%(1)
Dim AnzGes%, AnzSelek%
Dim dWert#, dWerte#(1)
Dim h$

If (para.Newline) Then
    With ParentForm.flxSummen
        .Clear
        
        .FillStyle = flexFillRepeat
        For i = 0 To (.Cols - 1)
            .row = 0
            .col = i
            .RowSel = .Rows - 1
            .ColSel = i
            .CellForeColor = vbBlack
    '            If (i Mod 2 = 0) Then
    '                .CellBackColor = RGB(199, 176, 123)
    '            Else
                .CellBackColor = RGB(232, 217, 172)
    '            End If
        Next i
        .FillStyle = flexFillSingle
        
        .TextMatrix(0, 0) = "Liste "
        .TextMatrix(1, 0) = "Auswahl "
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
            .TextMatrix(1, 1) = Format(AnzSelek%, "0") + " Positionen "
        End With
        
        ind = 2
        For j = 5 To (.Cols - 2)
            If (AusgabeParaAggregate(j - 5) = SUM) Or (AusgabeParaAggregate(j - 5) = AVG) Then
                AusgabeTyp = TYP_GANZ
                dWerte#(0) = 0
                dWerte#(1) = 0
                iAnz(0) = 0
                iAnz(1) = 0
                For i% = 1 To (.Rows - 1)
                    If (InStr(.TextMatrix(i%, j%), ",") > 0) Then
                        AusgabeTyp = TYP_KOMMA
                    End If
                    dWert# = xVal(.TextMatrix(i%, j%))
                    dWerte#(0) = dWerte#(0) + dWert#
                    iAnz(0) = iAnz(0) + 1
                    If (.TextMatrix(i%, 0) <> "") Then
                        dWerte#(1) = dWerte#(1) + dWert#
                        iAnz(1) = iAnz(1) + 1
                    End If
                Next i%
                If (AusgabeParaAggregate(j - 5) = AVG) Then
                    If (iAnz(0) > 0) Then
                        dWerte#(0) = dWerte#(0) / iAnz(0)
                    End If
                    If (iAnz(1) > 0) Then
                        dWerte#(1) = dWerte#(1) / iAnz(1)
                    End If
                End If
                With ParentForm.flxSummen
                    If (AusgabeTyp = TYP_GANZ) Then
                        h$ = "0 "
                    Else
                        h$ = "0.00 "
                    End If
                    For i% = 0 To 1
                        If (dWerte#(i%) = 0) Then
                            .TextMatrix(i%, ind%) = ""
                        Else
                            .TextMatrix(i%, ind%) = Format(dWerte#(i%), h$)
                        End If
                    Next i%
                End With
            End If
            ind% = ind% + 1
        Next j
        
        
'        ind = 2
'        For j = 5 To (.Cols - 2)
'            If (AusgabeParaSum(j - 5)) Then
'                AusgabeTyp = 2
'                dWerte#(0) = 0
'                dWerte#(1) = 0
'                For i% = 1 To (.Rows - 1)
'                    If (InStr(.TextMatrix(i%, j%), ",") > 0) Then
'                        AusgabeTyp = 1
'                    End If
'                    dWert# = xVal(.TextMatrix(i%, j%))
'                    dWerte#(0) = dWerte#(0) + dWert#
'                    If (.TextMatrix(i%, 0) <> "") Then
'                        dWerte#(1) = dWerte#(1) + dWert#
'                    End If
'                Next i%
'                With ParentForm.flxSummen
'                    If (AusgabeTyp = 2) Then
'                        h$ = "0 "
'                    Else
'                        h$ = "0.00 "
'                    End If
'                    For i% = 0 To 1
'                        If (dWerte#(i%) = 0) Then
'                            .TextMatrix(i%, ind%) = ""
'                        Else
'                            .TextMatrix(i%, ind%) = Format(dWerte#(i%), h$)
'                        End If
'                    Next i%
'                End With
'            End If
'            ind% = ind% + 1
'        Next j
    End With
Else
    With ParentForm.flxSummen
        .Clear
        
        If (para.Newline) Then
            .FillStyle = flexFillRepeat
            For i = 0 To (.Cols - 1)
                .row = 0
                .col = i
                .RowSel = .row
                .ColSel = i
                .CellForeColor = vbBlack
                If (i Mod 2 = 0) Then
                    .CellBackColor = RGB(199, 176, 123)
                Else
                    .CellBackColor = RGB(232, 217, 172)
                End If
            Next i
            .FillStyle = flexFillSingle
        Else
            .FillStyle = flexFillRepeat
            .row = 0
            .col = 2
            .RowSel = .row
            .ColSel = .Cols - 1
            .CellBackColor = vbCyan
            .FillStyle = flexFillSingle
        End If
        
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
End If

ParentForm.mnuBearbeitenInd(MENU_SF6).Enabled = (AnzSelek% > 0)
ParentForm.cmdToolbar(13).Enabled = ParentForm.mnuBearbeitenInd(MENU_SF6).Enabled
Call ParentForm.ShowToolbar

Call DefErrPop
End Sub

Sub InitAuswahlFelder()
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
Dim i%, ind%
Dim l&
Dim h$, h2$, sKey$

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

AuswahlFeld$(51) = "1" + "Offene Bezüge"
AuswahlFeld$(52) = "1" + "Lfd. Jahresumsatz"
AuswahlFeld$(53) = "1" + "Offene Posten (FAKT)"
AuswahlFeld$(54) = "3" + "Letzte Rechnung - Datum"
AuswahlFeld$(55) = "0" + "Letzte Rechnung - BelegNr"
AuswahlFeld$(56) = "1" + "Letzte Rechnung - Betrag"
AuswahlFeld$(57) = "3" + "Heute"
AuswahlFeld$(58) = "3" + "Letzter Bezug"

AuswahlFeld$(59) = "2" + "Kundentyp"
AuswahlFeld$(60) = "0" + "Nachname"
AuswahlFeld$(61) = "0" + "Vorname"
AuswahlFeld$(62) = "0" + "Station"
AuswahlFeld$(63) = "0" + "PLZ"
AuswahlFeld$(64) = "0" + "Ort"
AuswahlFeld$(65) = "0" + "Land"
AuswahlFeld$(66) = "0" + "Telefon (privat)"
AuswahlFeld$(67) = "0" + "Telefon (dienst)"
AuswahlFeld$(68) = "0" + "Mobil (privat)"
AuswahlFeld$(69) = "0" + "Mobil (dienst)"
AuswahlFeld$(70) = "0" + "Fax (privat)"
AuswahlFeld$(71) = "0" + "Fax (dienst)"

For i% = 0 To 2
    AuswahlFeld$(72 + i) = "0" + "Email ..." + Str$(i% + 1)
Next i%

AuswahlFeld$(75) = "0" + "Homepage"
AuswahlFeld$(76) = "2" + "Hausarzt-KundenNr"
AuswahlFeld$(77) = "2" + "Krankenkassen-Nr"
AuswahlFeld$(78) = "0" + "Soz.Versicherungs-Nr"

AuswahlFeld$(79) = "6" + "Alternative Lieferadresse-Kz"
AuswahlFeld$(80) = "6" + "Alternative Rechnungsadresse-Kz"

AuswahlFeld$(81) = "2" + "VIP-Status"
AuswahlFeld$(82) = "3" + "Anlagedatum"
AuswahlFeld$(83) = "3" + "Letzte Aussendung"
AuswahlFeld$(84) = "2" + "Status"

AuswahlFeld$(85) = "0" + "IBAN"
AuswahlFeld$(86) = "0" + "BIC"
AuswahlFeld$(87) = "0" + "SepaMandatReferenz"
AuswahlFeld$(88) = "3" + "SepaMandatDatum"
AuswahlFeld$(89) = "6" + "SepaMandatEinmal"
AuswahlFeld$(90) = "2" + "SepaVorschlagPreNotification"

For i% = 1 To 90
    h$ = Space$(100)
    sKey$ = "Feld" + Format(i%, "00")
    l& = GetPrivateProfileString("Felder", sKey$, h$, h$, 101, CurDir + "\" + ListenDatei + ".op")
    
    h = Trim(Left(h, l))

    ind = InStr(h, ",")
    If (ind > 0) Then
        AusgabeFeldTitel(i) = Left(h, ind - 1)
        h = Mid(h, ind + 1)
        ind = InStr(h, ",")
    End If
    If (ind > 0) Then
        h2 = Mid(h, ind + 1)
        If (Trim(h2) <> "") Then
            AusgabeFeldTitel(i) = h2
        End If
        AusgabeFeldLen(i) = Val(Left(h, ind - 1))
    End If

    h$ = Space$(100)
    sKey$ = "Feld" + Format(i%, "00")
    l& = GetPrivateProfileString("Felder", sKey$, h$, h$, 101, CurDir + "\" + ListenDatei + ".apo")
    h = Trim(Left(h, l))
    
    If (h <> "") Then
        ind = InStr(h, ",")
        If (ind > 0) Then
            h2 = Mid(h, ind + 1)
            If (Trim(h2) <> "") Then
                AusgabeFeldTitel(i) = h2
            End If
            AusgabeFeldLen(i) = Val(Left(h, ind - 1))
        Else
            AusgabeFeldLen(i) = Val(h)
        End If
    End If

    If (AusgabeFeldLen(i) = 0) Then
        AusgabeFeldLen(i) = 10
    End If
Next i%


''''''''''''
NewlineFeld$(1) = "KUN.KUNDENNR"
NewlineFeld$(2) = "KUN.KURZ"
NewlineFeld$(3) = "KUN.ANREDE/TITEL"
NewlineFeld$(4) = "KUN.VORNAME/NAME"
NewlineFeld$(5) = "KUN.STRASSE/HAUSNR"
NewlineFeld$(6) = "KUN.PLZ/ORT"
NewlineFeld$(7) = "KUN.FonPrivat"
NewlineFeld$(8) = "KUN.GEBURTSDATUM"
NewlineFeld$(9) = "KUN.HausArzt"
NewlineFeld$(10) = "KUN.uId"
NewlineFeld$(11) = "KUN.AUSWAHLKZ"
NewlineFeld$(12) = "KUN.KundenEAN"
NewlineFeld$(13) = "KUN.KkName"
NewlineFeld$(14) = "KUN.VersichertenNummer"
NewlineFeld$(15) = "KUN.BefreiungBis"
NewlineFeld$(16) = "KUN.BefreiungInfo"
NewlineFeld$(17) = "KUN.LieferProfil"
NewlineFeld$(18) = "KUN.SammelQuittung"
NewlineFeld$(19) = "KUN.Gebührenbefreit"
NewlineFeld$(20) = "KUN.PharmCare"
NewlineFeld$(21) = "KUN.Payback"
NewlineFeld$(22) = "KUN.HappyDigits"
NewlineFeld$(23) = "KUN.Geschlecht"
NewlineFeld$(24) = "KUN.PaybackNr"
NewlineFeld$(25) = "KUN.HappyDigitsNr"
NewlineFeld$(26) = "KUN.Preisgrundlage"
NewlineFeld$(27) = "KUN.PlusMinusProzent"
NewlineFeld$(28) = "KUN.FakturenRabatt"
NewlineFeld$(29) = "KUN.ProzentGruppe"
NewlineFeld$(30) = "KUN.RabattTyp"
NewlineFeld$(31) = "KUN.AnzKopien"
NewlineFeld$(32) = "KUN.AusdruckTyp"
NewlineFeld$(33) = "KUN.SAMMELKUNDENNR"
NewlineFeld$(34) = "KUN.StartMonatRabatt"
NewlineFeld$(35) = "KUN.SkontoTage(0)"
NewlineFeld$(36) = "KUN.SkontoProz(0)"
NewlineFeld$(37) = "KUN.SkontoTage(1)"
NewlineFeld$(38) = "KUN.SkontoProz(1)"
NewlineFeld$(39) = "KUN.SkontoTage(2)"
NewlineFeld$(40) = "KUN.SkontoProz(2)"
NewlineFeld$(41) = "KUN.EinzugBLZ"
NewlineFeld$(42) = "KUN.EinzugKontoNr"
NewlineFeld$(43) = "KUN.KontoInhaber"
NewlineFeld$(44) = "KUN.VorschlagSkonto"
NewlineFeld$(45) = "KUN.VorschlagKonto"
NewlineFeld$(46) = "KUN.UmsatzListe"
NewlineFeld$(47) = "KUN.AutomatischMahnen"
NewlineFeld$(48) = "KUN.LieferscheinOhnePreis"
NewlineFeld$(49) = "KUN.MischKunde"
NewlineFeld$(50) = "KUN.StatistikBuchen"
NewlineFeld$(51) = "KUN.OffeneBezüge"
NewlineFeld$(52) = "KUN.JahresUmsatz"
NewlineFeld$(53) = "KUN.OffenePosten"
NewlineFeld$(54) = "KUN.LeReDatum"
NewlineFeld$(55) = "KUN.LeReBeleg"
NewlineFeld$(56) = "KUN.LeReEndbetrag"
NewlineFeld$(57) = "MAKRO01"
NewlineFeld$(58) = "KUN.LetzterBezugAm"
NewlineFeld$(59) = "KUN.Kundentyp"
NewlineFeld$(60) = "KUN.NAME"
NewlineFeld$(61) = "KUN.VORNAME"
NewlineFeld$(62) = "KUN.STATION"
NewlineFeld$(63) = "KUN.PLZ"
NewlineFeld$(64) = "KUN.ORT"
NewlineFeld$(65) = "KUN.Land"
NewlineFeld$(66) = "KUN.FonPrivat"
NewlineFeld$(67) = "KUN.FonDienst"
NewlineFeld$(68) = "KUN.MobilPrivat"
NewlineFeld$(69) = "KUN.MobilDienst"
NewlineFeld$(70) = "KUN.FaxPrivat"
NewlineFeld$(71) = "KUN.FaxDienst"
NewlineFeld$(72) = "KUN.Mail1"
NewlineFeld$(73) = "KUN.Mail2"
NewlineFeld$(74) = "KUN.Mail3"
NewlineFeld$(75) = "KUN.Homepage"
NewlineFeld$(76) = "KUN.HausarztKundenNr"
NewlineFeld$(77) = "KUN.KkNummer"
NewlineFeld$(78) = "KUN.SozVersNummer"
NewlineFeld$(79) = "KUN.LieferAdresseKz"
NewlineFeld$(80) = "KUN.RechnungsAdresseKz"
NewlineFeld$(81) = "KUN.VIPkunde"
NewlineFeld$(82) = "KUN.Anlagedatum"
NewlineFeld$(83) = "KUN.LetztesAussendungsDatum"
NewlineFeld$(84) = "KUN.Status"
NewlineFeld$(85) = "KUN.IBAN"
NewlineFeld$(86) = "KUN.BIC"
NewlineFeld$(87) = "KUN.SepaMandatReferenz"
NewlineFeld$(88) = "KUN.SepaMandatDatum"
NewlineFeld$(89) = "KUN.SepaMandatEinmal"
NewlineFeld$(90) = "KUN.SepaVorschlagPreNotification"
''''''''''''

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
        ret$ = Trim(CheckNullStr(KundenRec!Vorname))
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
        If (IsNull(KundenRec!Geburtsdatum) = False) Then
            ret$ = Format(KundenRec!Geburtsdatum, "DD.MM.YYYY")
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
        ret$ = Format(CheckNullLong(KundenRec!Preisgrundlage) + 1, "0")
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
    ElseIf (ParaIndex% = 59) Then
        ret$ = Format(CheckNullLong(KundenRec!Kundentyp), "0")
    ElseIf (ParaIndex% = 60) Then
        ret$ = Trim(CheckNullStr(KundenRec!Name))
    ElseIf (ParaIndex% = 61) Then
        ret$ = Trim(CheckNullStr(KundenRec!Vorname))
    ElseIf (ParaIndex% = 62) Then
        ret$ = Trim(CheckNullStr(KundenRec!Station))
    ElseIf (ParaIndex% = 63) Then
        ret$ = Trim(CheckNullStr(KundenRec!PLZ))
    ElseIf (ParaIndex% = 64) Then
        ret$ = Trim(CheckNullStr(KundenRec!Ort))
    ElseIf (ParaIndex% = 65) Then
        ret$ = Trim(CheckNullStr(KundenRec!Land))
    ElseIf (ParaIndex% = 66) Then
        ret$ = CheckNullStr(KundenRec!FonPrivat)
    ElseIf (ParaIndex% = 67) Then
        ret$ = CheckNullStr(KundenRec!FonDienst)
    ElseIf (ParaIndex% = 68) Then
        ret$ = CheckNullStr(KundenRec!MobilPrivat)
    ElseIf (ParaIndex% = 69) Then
        ret$ = CheckNullStr(KundenRec!MobilDienst)
    ElseIf (ParaIndex% = 70) Then
        ret$ = CheckNullStr(KundenRec!FaxPrivat)
    ElseIf (ParaIndex% = 71) Then
        ret$ = CheckNullStr(KundenRec!FaxDienst)
    ElseIf (ParaIndex% = 72) Then
        ret$ = CheckNullStr(KundenRec!Mail1)
    ElseIf (ParaIndex% = 73) Then
        ret$ = CheckNullStr(KundenRec!Mail2)
    ElseIf (ParaIndex% = 74) Then
        ret$ = CheckNullStr(KundenRec!Mail3)
    ElseIf (ParaIndex% = 75) Then
        ret$ = CheckNullStr(KundenRec!Homepage)
    ElseIf (ParaIndex% = 76) Then
        ret$ = Format(CheckNullLong(KundenRec!HausArztKundenNr), "0")
    ElseIf (ParaIndex% = 77) Then
        ret$ = Format(CheckNullLong(KundenRec!KkNummer), "0")
    ElseIf (ParaIndex% = 78) Then
        ret$ = CheckNullStr(KundenRec!SozVersNummer)
    ElseIf (ParaIndex% = 79) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!LieferAdresseKz)), "0")
    ElseIf (ParaIndex% = 80) Then
        ret$ = Format(Abs(CheckNullLong(KundenRec!RechnungsAdresseKz)), "0")
    ElseIf (ParaIndex% = 81) Then
        ret$ = Format(CheckNullLong(KundenRec!VIPkunde), "0")
    ElseIf (ParaIndex% = 82) Then
        If (IsNull(KundenRec!AnlageDatum) = False) Then
            ret$ = Format(KundenRec!AnlageDatum, "DD.MM.YYYY")
        End If
    ElseIf (ParaIndex% = 83) Then
        If (IsNull(KundenRec!LetztesAussendungsDatum) = False) Then
            ret$ = Format(KundenRec!LetztesAussendungsDatum, "DD.MM.YYYY")
        End If
    ElseIf (ParaIndex% = 84) Then
        ret$ = Format(CheckNullLong(KundenRec!Status), "0")
    ElseIf (ParaIndex% = 85) Then
        ret$ = CheckNullStr(KundenRec!IBAN)
    ElseIf (ParaIndex% = 86) Then
        ret$ = CheckNullStr(KundenRec!BIC)
    ElseIf (ParaIndex% = 87) Then
        ret$ = CheckNullStr(KundenRec!SepaMandatReferenz)
    ElseIf (ParaIndex% = 88) Then
        If (IsNull(KundenRec!SepaMandatDatum) = False) Then
            ret$ = Format(KundenRec!SepaMandatDatum, "DD.MM.YYYY")
        End If
    ElseIf (ParaIndex% = 89) Then
        ret$ = Format(CheckNullLong(KundenRec!SepaMandatEinmal), "0")
    ElseIf (ParaIndex% = 90) Then
        ret$ = Format(CheckNullLong(KundenRec!SepaVorschlagPreNotification), "0")
    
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

Function CheckDS%(ind&)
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
Dim i%, k%, ok%, KundenPrüfungVorabBisInd%, ParaId%
Dim pzn$, h$, h2$, SQLStr2$, sVgl$
Dim iDat As Date
Dim zZielRec As Recordset
Dim zZielAdoRec As New adodb.Recordset
    
ok% = True
If (KundenDbOk) Then
    If (KundenSQL) Then
        If (ind = 1) Then
            SqlStr$ = "SELECT * FROM Kunden"
            SqlStr$ = SqlStr$ + " ORDER BY KundenNr"
            On Error Resume Next
            KundenAdoRec.Close
            Err.Clear
            On Error GoTo DefErr
            KundenAdoRec.Open SqlStr, KundenAdoDB.ActiveConn
        Else
            KundenAdoRec.MoveNext
        End If
            
        AktKuNr = KundenAdoRec!KundenNr
    '    If (AktKuNr > 40000) Then
    '        Beep
    '    End If
        
        For i% = 0 To 2
            SkontoTage%(i%) = 0
            SkontoProz#(i%) = 0
        Next i%
        SqlStr$ = "SELECT * FROM ZahlungsKonditionen WHERE KundenNr =" + Str$(KundenAdoRec!KundenNr)
        SqlStr$ = SqlStr$ + " ORDER BY Id"
        On Error Resume Next
        zZielAdoRec.Close
        Err.Clear
        On Error GoTo DefErr
        zZielAdoRec.Open SqlStr, KundenAdoDB.ActiveConn
        For i% = 0 To 2
            If (zZielAdoRec.EOF) Then
                Exit For
            End If
            
            SkontoTage%(i%) = zZielAdoRec!Zahlungsziel
            SkontoProz#(i%) = zZielAdoRec!Skonto
            
            zZielAdoRec.MoveNext
        Next i%
    Else
        If (ind = 1) Then
            Set KundenRec = KundenDB.OpenRecordset("Kunden", dbOpenTable)
            KundenRec.index = "KundenNr"
            KundenRec.MoveFirst
        Else
            KundenRec.MoveNext
        End If
            
        AktKuNr = KundenRec!KundenNr
    '    If (AktKuNr > 40000) Then
    '        Beep
    '    End If
        
        For i% = 0 To 2
            SkontoTage%(i%) = 0
            SkontoProz#(i%) = 0
        Next i%
        SqlStr$ = "SELECT * FROM ZahlungsKonditionen WHERE KundenNr =" + Str$(KundenRec!KundenNr)
        SqlStr$ = SqlStr$ + " ORDER BY Id"
        Set zZielRec = KundenDB.OpenRecordset(SqlStr$)
        For i% = 0 To 2
            If (zZielRec.EOF) Then
                Exit For
            End If
            
            SkontoTage%(i%) = zZielRec!Zahlungsziel
            SkontoProz#(i%) = zZielRec!Skonto
            
            zZielRec.MoveNext
        Next i%
        
    '    If (KundenRec!KundenNr = 55) Then
    '        Beep
    '    End If
    End If
    
    If (para.Newline) And (BezügeAktiv) Then
        KundenPrüfungVorabBisInd = 0
        SQLStr2 = ""
        
        ok = True
        For i = 0 To (AnzAnalysePara(0) - 1)
            If (AnalyseParaId(ParaModus, i) = KLAMMERAUF) Then
                ok = 0
                Exit For
            End If
        Next i
        If (ok) Then
            For i = 0 To (AnzAnalysePara(0) - 1)
                ParaId = AnalyseParaId(0, i)
                If (ParaId = FELD) Then
                    If (InStr(AnalyseParaName(0, i), "KBEZ.") > 0) Then
                        If (i >= 4) Then
                            KundenPrüfungVorabBisInd = i - 2
                        End If
                        Exit For
                    End If
                    If (InStr(AnalyseParaKey(0, i), "KBEZ.") > 0) Then
                        If (i >= 4) Then
                            KundenPrüfungVorabBisInd = i - 2
                        End If
                        Exit For
                    End If
                End If
            Next i
        
            h = "UND"
            For i = 0 To (AnzAnalysePara(0) - 1)
                ParaId = AnalyseParaId(0, i)
                If (ParaId = FELD) Then
                    If (AnalyseParaName(0, i) = "KBEZ.DATUM") Then
                        If (i > 0) Then
                            h = AnalyseParaName(0, i - 1)
                        End If
                        h2 = AnalyseParaName(0, i + 2)
                        If (Len(h2) = 8) Then
                            If (h = "ODER") Then
                                SQLStr2 = SQLStr2 + " OR "
                            Else
                                SQLStr2 = SQLStr2 + " AND "
                            End If
                            SQLStr2 = SQLStr2 + "("
                            
                            h2 = Left(h2, 2) + "." + Mid(h2, 3, 2) + "." + Mid(h2, 5)
                            iDat = h2
                            sVgl = AnalyseParaName(0, i + 1)
                            If (KunBezugSQL) Then
                                If (sVgl = "<") Then
                                    SQLStr2 = SQLStr2 + "Datum<='" + Format(iDat, "DD.MM.YYYY") + "'"
                                ElseIf (sVgl = "<=") Then
                                    SQLStr2 = SQLStr2 + "Datum<'" + Format(iDat + 1, "DD.MM.YYYY") + "'"
                                ElseIf (sVgl = "=") Then
                                    SQLStr2 = SQLStr2 + "Datum>'" + Format(iDat - 1, "DD.MM.YYYY") + "'"
                                    SQLStr2 = SQLStr2 + " AND Datum<'" + Format(iDat + 1, "DD.MM.YYYY") + "'"
                                ElseIf (sVgl = "<>") Then
                                    SQLStr2 = SQLStr2 + "(Datum>='" + Format(iDat + 1, "DD.MM.YYYY") + "'"
                                    SQLStr2 = SQLStr2 + " OR Datum<'" + Format(iDat, "DD.MM.YYYY") + "')"
                                ElseIf (sVgl = ">=") Then
                                    SQLStr2 = SQLStr2 + "Datum>'" + Format(iDat - 1, "DD.MM.YYYY") + "'"
                                ElseIf (sVgl = ">") Then
                                    SQLStr2 = SQLStr2 + "Datum>='" + Format(iDat + 1, "DD.MM.YYYY") + "'"
                                End If
                            Else
                                If (sVgl = "<") Then
                                    SQLStr2 = SQLStr2 + "Datum<=DateValue('" + Format(iDat, "DD.MM.YYYY") + "')"
                                ElseIf (sVgl = "<=") Then
                                    SQLStr2 = SQLStr2 + "Datum<DateValue('" + Format(iDat + 1, "DD.MM.YYYY") + "')"
                                ElseIf (sVgl = "=") Then
                                    SQLStr2 = SQLStr2 + "Datum>DateValue('" + Format(iDat - 1, "DD.MM.YYYY") + "')"
                                    SQLStr2 = SQLStr2 + " AND Datum<DateValue('" + Format(iDat + 1, "DD.MM.YYYY") + "')"
                                ElseIf (sVgl = "<>") Then
                                    SQLStr2 = SQLStr2 + "(Datum>=DateValue('" + Format(iDat + 1, "DD.MM.YYYY") + "')"
                                    SQLStr2 = SQLStr2 + " OR Datum<DateValue('" + Format(iDat, "DD.MM.YYYY") + "'))"
                                ElseIf (sVgl = ">=") Then
                                    SQLStr2 = SQLStr2 + "Datum>DateValue('" + Format(iDat - 1, "DD.MM.YYYY") + "')"
                                ElseIf (sVgl = ">") Then
                                    SQLStr2 = SQLStr2 + "Datum>=DateValue('" + Format(iDat + 1, "DD.MM.YYYY") + "')"
                                End If
                            End If
                            SQLStr2 = SQLStr2 + ")"
                            
'                            If (h = "ODER") Then
'                                SQLstr2 = SQLstr2 + " OR "
'                            Else
'                                SQLstr2 = SQLstr2 + " AND "
'                            End If
'                            SQLstr2 = SQLstr2 + " Datum" + sVgl
'                            If (KunBezugSQL) Then
'                                SQLstr2 = SQLstr2 + "'" + h2 + "'"
'                            Else
'                                SQLstr2 = SQLstr2 + "DateValue('" + h2 + "')"
'                            End If
                        End If
                    End If
                End If
            Next i
        End If
        
        
        ok = True
        If (KundenPrüfungVorabBisInd > 0) Then
            For i = 0 To 11
                AktKey(i) = ""
                DSok(i) = 0
            Next i
            AktKey(IND_Kun) = KundenRec!KundenNr
            DSok(IND_Kun) = True
            
            ParaModus = 0
            FabsRecno& = ind
            ok = CheckListArt2(0, KundenPrüfungVorabBisInd, True)
        End If

        CheckDS% = 0
        If (ok) Then
            If (KundenSQL) Then
                SqlStr$ = "SELECT * FROM Bezug WHERE KundenNr =" + Str$(KundenAdoRec!KundenNr)
            Else
                SqlStr$ = "SELECT * FROM Bezug WHERE KundenNr =" + Str$(KundenRec!KundenNr)
            End If
            SqlStr = SqlStr + SQLStr2
            SqlStr$ = SqlStr$ + " ORDER BY Datum,BezZeile"
            If (KunBezugSQL) Then
                On Error Resume Next
                KunBezugAdoRec.Close
                Err.Clear
                On Error GoTo DefErr
                KunBezugAdoRec.Open SqlStr, KunBezugConn
                Do
                    If (KunBezugAdoRec.EOF) Then
                        Exit Do
                    End If
                    
                    ParaModus = 0
                    FabsRecno& = ind
                    ok% = CheckListArt%
                    If (ok%) Then
                        CheckDS% = True
                        ParaModus = 1
                        h$ = HoleArtikelZeile$
                        If (h$ <> "") Then
                            ParentForm.flxarbeit(0).AddItem vbTab + vbTab + h$
                        End If
                    End If
                    KunBezugAdoRec.MoveNext
                Loop
            Else
                Set KunBezugRec = KunBezugDB.OpenRecordset(SqlStr$)
                Do
                    If (KunBezugRec.EOF) Then
                        Exit Do
                    End If
                    
                    ParaModus = 0
                    FabsRecno& = ind
                    ok% = CheckListArt%
                    If (ok%) Then
                        CheckDS% = True
                        ParaModus = 1
                        h$ = HoleArtikelZeile$
                        If (h$ <> "") Then
                            ParentForm.flxarbeit(0).AddItem vbTab + vbTab + h$
                        End If
                    End If
                    KunBezugRec.MoveNext
                Loop
            End If
        End If
        Call DefErrPop: Exit Function
    End If
Else
    AktKuNr = ind
    
    kund.GetRecord (ind + 1)
    kundzus.GetRecord (ind + 1)
    
    ok% = Not (kund.IstFrei((ind)))
End If

If (ok%) Then
    ParaModus = 0
    FabsRecno& = ind
    ok% = CheckListArt%
End If

If (ok%) Then
    ParaModus = 1
    h$ = HoleArtikelZeile$
    If (h$ <> "") Then
        ParentForm.flxarbeit(0).AddItem vbTab + vbTab + h$
    End If
End If

CheckDS% = ok%

Call DefErrPop
End Function

Function HoleArtikelZeileAdo$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleArtikelZeileAdo$")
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
Dim i%, j%, l%, drucken%, erg%, ind%, AusgabeTyp%
Dim Termin&, jahr&
Dim fWert!, fMenge!, GesMenge!
Dim NettoVk#, RohAufschlag#, dVal#(0)
Dim h$, h2$, h3$, key$, AltKey$, s$, vbm$, ret$
Dim vWert As Variant

If (para.Newline) Then
    h$ = Format(AktKuNr, "0")
    
    h2$ = Trim(CheckNullStr(KundenAdoRec!Anrede))
    h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenAdoRec!Titel)))
    h$ = h$ + vbTab + h2$
        
    h2$ = Trim(CheckNullStr(KundenAdoRec!Name))
    h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenAdoRec!Vorname)))
    h$ = h$ + vbTab + h2$ + vbTab
    ret = h
            
'    ret = ast.pzn + vbTab + ast.KurzNeu + vbTab + ast.MengNeu + vbTab + ast.meh + vbTab
    
    For i = 0 To (AnzAusgabePara - 1)
        vWert = MachBerechnung(AusgabeParaInd(i, 0), AusgabeParaInd(i, 1))
'        h2 = CStr(vWert)
        
        If (AuswertungsModus = TYP_CHAR) Or (AuswertungsModus = TYP_DATUM) Then 'Or (AusgabeTyp = 4) Then
            h2 = vWert
        Else
            If (vWert = 0) Then
                h2 = ""
            ElseIf (AuswertungsModus = TYP_GANZ) Then
                h2 = CStr(vWert)
            Else
                h2 = Format(vWert, "0.00")
            End If
        End If
        ret = ret + h2 + vbTab
    Next i
    
'    For i = 0 To 19
'        If (AusgabeParaId(i) = "") Then
'            Exit For
'        End If
'
'        ind = 0
'        h = AusgabeParaId(i)
'        ind = InStr(h, "+")
'        If (ind = 0) Then
'            ind = InStr(h, "-")
'        End If
'        If (ind = 0) Then
'            ind = InStr(h, "*")
'        End If
'        If (ind = 0) Then
'            ind = InStr(h, "/")
'        End If
'        If (ind = 0) Then
'            h = AuswahlFeld$(Val(AusgabeParaId(i)))
'            AusgabeTyp = Val(Left(h, 1))
'            h2 = DecodParaIndex$(Val(AusgabeParaId(i)))
'        Else
'            dVal(0) = Val(Left(AuswahlFeld$(Val(Left(h, ind - 1))), 1))
'            dVal(1) = Val(Left(AuswahlFeld$(Val(Mid(h, ind + 1))), 1))
'            AusgabeTyp = 2
'            If (dVal(0) = 1) Or (dVal(1) = 1) Then
'                AusgabeTyp = 1
'            End If
'
'            dVal(0) = xVal(DecodParaIndex$(Val(Left(h, ind - 1))))
'            dVal(1) = xVal(DecodParaIndex$(Val(Mid(h, ind + 1))))
'            h2 = Mid(h, ind, 1)
'            If (h2 = "+") Then
'                dVal(0) = dVal(0) + dVal(1)
'            ElseIf (h2 = "-") Then
'                dVal(0) = dVal(0) - dVal(1)
'            ElseIf (h2 = "*") Then
'                dVal(0) = dVal(0) * dVal(1)
'            ElseIf (h2 = "/") Then
'                dVal(0) = dVal(0) / dVal(1)
'            End If
'            If (AusgabeTyp = 2) Then
'                h3$ = "0 "
'            Else
'                h2$ = "0.00 "
'            End If
'            h2 = Format(dVal(0), h3)
'        End If
'
'        If (AusgabeTyp = 0) Or (AusgabeTyp = 4) Then
'        Else
'            If (Val(h2) = 0) Then
'                h2 = ""
'            End If
'        End If
'        ret = ret + h2 + vbTab
'    Next i
    ret = ret + vbTab
Else
    ret$ = ""
    
'    If (AktKuNr = 1554) Then
'        Beep
'    End If
    
    h$ = Format(AktKuNr, "0")
    
    If (KundenDbOk) Then
        h2$ = Trim(CheckNullStr(KundenAdoRec!Anrede))
        h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenAdoRec!Titel)))
        h$ = h$ + vbTab + h2$
            
        h2$ = Trim(CheckNullStr(KundenAdoRec!Name))
        h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenAdoRec!Vorname)))
        h$ = h$ + vbTab + h2$
            
        h2$ = Trim(CheckNullStr(KundenAdoRec!Strasse))
        h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenAdoRec!HausNr)))
        h$ = h$ + vbTab + h2$
            
        h2$ = Trim(CheckNullStr(KundenAdoRec!PLZ))
        h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenAdoRec!Ort)))
        h$ = h$ + vbTab + h2$
        
        h$ = h$ + vbTab
        
        h$ = h$ + Trim(CheckNullStr(KundenAdoRec!FonPrivat))
        h$ = h$ + vbTab + CheckNullStr(KundenAdoRec!kurz)
        
        h$ = h$ + vbTab
        If (IsNull(KundenAdoRec!Geburtsdatum) = False) Then
            h$ = h$ + Format(KundenAdoRec!Geburtsdatum, "DDMMYY")
        End If
        
        'h$ = h$ + vbTab + kundzus.HausArzt + vbTab + kundzus.KK + vbTab + kundzus.Vnr + vbTab
        
        h$ = h$ + vbTab
        h$ = h$ + Trim(CheckNullStr(KundenAdoRec!HausArzt))
        
        h$ = h$ + vbTab
        h$ = h$ + Trim(CheckNullStr(KundenAdoRec!KkName))
        
        h$ = h$ + vbTab
        h$ = h$ + Trim(CheckNullStr(KundenAdoRec!VersichertenNummer))
        
        h$ = h$ + vbTab
        If (IsNull(KundenAdoRec!BefreiungBis) = False) Then
            h$ = h$ + Format(KundenAdoRec!BefreiungBis, "DDMMYY")
        End If
        
        h$ = h$ + vbTab
        If (CheckNullLong(KundenAdoRec!SammelKundenNr) > 0) Then
            h$ = h$ + Format(CheckNullLong(KundenAdoRec!SammelKundenNr), "0")
        End If
        
        h$ = h$ + vbTab
        If (CheckNullLong(KundenAdoRec!Preisgrundlage) >= 0) Then
            h$ = h$ + PreisgrundlageStr$(CheckNullLong(KundenAdoRec!Preisgrundlage) + 1)
        End If
                
        h$ = h$ + vbTab
        If (CheckNullDouble(KundenAdoRec!FakturenRabatt) > 0) Then
            h$ = h$ + Format(CheckNullDouble(KundenAdoRec!FakturenRabatt), "0.0")
        End If
        
        h$ = h$ + vbTab
        If (CheckNullDouble(KundenAdoRec!JahresUmsatz) > 0) Then
            h$ = h$ + Format(CheckNullDouble(KundenAdoRec!JahresUmsatz), "0.00")
        End If
        
        h$ = h$ + vbTab
        If (CheckNullDouble(KundenAdoRec!OffenePosten) > 0) Then
            h$ = h$ + Format(CheckNullDouble(KundenAdoRec!OffenePosten), "0.00")
        End If
        
        h$ = h$ + vbTab
        If (IsNull(KundenAdoRec!LeReDatum) = False) Then
            h$ = h$ + Format(KundenAdoRec!LeReDatum, "DDMMYY")
        End If
        
        h$ = h$ + vbTab
        If (CheckNullDouble(KundenAdoRec!LeReEndbetrag) <> 0) Then
            h$ = h$ + Format(CheckNullDouble(KundenAdoRec!LeReEndbetrag), "0.00")
        End If
        
        h$ = h$ + vbTab
        h$ = h$ + Trim(CheckNullStr(KundenAdoRec!AuswahlKz))
        
        h$ = h$ + vbTab
        h$ = h$ + Trim(CheckNullStr(KundenAdoRec!KundenEAN))
        
        h$ = h$ + vbTab
        If (CheckNullLong(KundenAdoRec!LieferProfil) > 0) Then
            h$ = h$ + Format(CheckNullLong(KundenAdoRec!LieferProfil), "0")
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
End If

HoleArtikelZeileAdo$ = ret$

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
Dim i%, j%, l%, drucken%, erg%, ind%, AusgabeTyp%
Dim Termin&, jahr&
Dim fWert!, fMenge!, GesMenge!
Dim NettoVk#, RohAufschlag#, dVal#(0)
Dim h$, h2$, h3$, key$, AltKey$, s$, vbm$, ret$
Dim vWert As Variant

If (KundenSQL) Then
    HoleArtikelZeile = HoleArtikelZeileAdo
    Call DefErrPop: Exit Function
End If

If (para.Newline) Then
    h$ = Format(AktKuNr, "0")
    
    h2$ = Trim(CheckNullStr(KundenRec!Anrede))
    h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenRec!Titel)))
    h$ = h$ + vbTab + h2$
        
    h2$ = Trim(CheckNullStr(KundenRec!Name))
    h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenRec!Vorname)))
    h$ = h$ + vbTab + h2$ + vbTab
    ret = h
            
'    ret = ast.pzn + vbTab + ast.KurzNeu + vbTab + ast.MengNeu + vbTab + ast.meh + vbTab
    
    For i = 0 To (AnzAusgabePara - 1)
        vWert = MachBerechnung(AusgabeParaInd(i, 0), AusgabeParaInd(i, 1))
'        h2 = CStr(vWert)
        
        If (AuswertungsModus = TYP_CHAR) Or (AuswertungsModus = TYP_DATUM) Then 'Or (AusgabeTyp = 4) Then
            h2 = vWert
        Else
            If (vWert = 0) Then
                h2 = ""
            ElseIf (AuswertungsModus = TYP_GANZ) Then
                h2 = CStr(vWert)
            Else
                h2 = Format(vWert, "0.00")
            End If
        End If
        ret = ret + h2 + vbTab
    Next i
    
'    For i = 0 To 19
'        If (AusgabeParaId(i) = "") Then
'            Exit For
'        End If
'
'        ind = 0
'        h = AusgabeParaId(i)
'        ind = InStr(h, "+")
'        If (ind = 0) Then
'            ind = InStr(h, "-")
'        End If
'        If (ind = 0) Then
'            ind = InStr(h, "*")
'        End If
'        If (ind = 0) Then
'            ind = InStr(h, "/")
'        End If
'        If (ind = 0) Then
'            h = AuswahlFeld$(Val(AusgabeParaId(i)))
'            AusgabeTyp = Val(Left(h, 1))
'            h2 = DecodParaIndex$(Val(AusgabeParaId(i)))
'        Else
'            dVal(0) = Val(Left(AuswahlFeld$(Val(Left(h, ind - 1))), 1))
'            dVal(1) = Val(Left(AuswahlFeld$(Val(Mid(h, ind + 1))), 1))
'            AusgabeTyp = 2
'            If (dVal(0) = 1) Or (dVal(1) = 1) Then
'                AusgabeTyp = 1
'            End If
'
'            dVal(0) = xVal(DecodParaIndex$(Val(Left(h, ind - 1))))
'            dVal(1) = xVal(DecodParaIndex$(Val(Mid(h, ind + 1))))
'            h2 = Mid(h, ind, 1)
'            If (h2 = "+") Then
'                dVal(0) = dVal(0) + dVal(1)
'            ElseIf (h2 = "-") Then
'                dVal(0) = dVal(0) - dVal(1)
'            ElseIf (h2 = "*") Then
'                dVal(0) = dVal(0) * dVal(1)
'            ElseIf (h2 = "/") Then
'                dVal(0) = dVal(0) / dVal(1)
'            End If
'            If (AusgabeTyp = 2) Then
'                h3$ = "0 "
'            Else
'                h2$ = "0.00 "
'            End If
'            h2 = Format(dVal(0), h3)
'        End If
'
'        If (AusgabeTyp = 0) Or (AusgabeTyp = 4) Then
'        Else
'            If (Val(h2) = 0) Then
'                h2 = ""
'            End If
'        End If
'        ret = ret + h2 + vbTab
'    Next i
    ret = ret + vbTab
Else
    ret$ = ""
    
'    If (AktKuNr = 1554) Then
'        Beep
'    End If
    
    h$ = Format(AktKuNr, "0")
    
    If (KundenDbOk) Then
        h2$ = Trim(CheckNullStr(KundenRec!Anrede))
        h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenRec!Titel)))
        h$ = h$ + vbTab + h2$
            
        h2$ = Trim(CheckNullStr(KundenRec!Name))
        h2$ = Trim(h2$ + " " + Trim(CheckNullStr(KundenRec!Vorname)))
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
        If (IsNull(KundenRec!Geburtsdatum) = False) Then
            h$ = h$ + Format(KundenRec!Geburtsdatum, "DDMMYY")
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
        If (CheckNullLong(KundenRec!Preisgrundlage) >= 0) Then
            h$ = h$ + PreisgrundlageStr$(CheckNullLong(KundenRec!Preisgrundlage) + 1)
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
End If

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
Dim i%, j%, AbRow%
Dim h$

With ParentForm.flxSummen
    If (para.Newline) Then
        AbRow% = 0
        If (AlleZeilen% = 0) Then
            AbRow% = 1
        End If
        For i% = AbRow% To (.Rows - 1)
            h$ = vbTab
            For j% = 1 To 2
                h$ = h$ + .TextMatrix(i%, j% - 1) + vbTab
            Next j%
            For j% = 3 To 3
                h$ = h$ + vbTab
            Next j%
            
            For j% = 4 To (AnzDruckSpalten% - 1)
                h$ = h$ + .TextMatrix(i%, j% - 2) + vbTab
            Next j%
            
            Call DruckZeile(h$)
        Next i%
    Else
        h$ = vbTab + vbTab
        If (AlleZeilen%) Then
            h$ = h$ + .TextMatrix(0, 0) + "     " + .TextMatrix(0, 1) + vbTab
        End If
        h$ = h$ + .TextMatrix(0, 2) + "     " + .TextMatrix(0, 3) + vbTab
        For i% = 1 To AnzDruckSpalten%
            h$ = h$ + vbTab
        Next i%
        
        Call DruckZeile(h$)
    End If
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
Dim kBezRec As Recordset
Dim kBezAdoRec As New adodb.Recordset

ret$ = ""

If (KundenDbOk) Then
    SqlStr$ = "SELECT * FROM Bezug WHERE KundenNr =" + Str$(AktKuNr)
    SqlStr$ = SqlStr$ + " ORDER BY Datum DESC"
    If (KunBezugSQL) Then
        kBezAdoRec.Open SqlStr, KunBezugConn    ', adOpenDynamic, adLockOptimistic
        If (kBezAdoRec.EOF = False) Then
            iDatum = iDate(Format(kBezAdoRec!DATUM, "DDMMYY"))
            If (iDatum > 0) Then
                ret$ = sDate(iDatum%)
            End If
        End If
    Else
        Set kBezRec = KunBezugDB.OpenRecordset(SqlStr$)
        If (kBezRec.EOF = False) Then
            iDatum = iDate(Format(kBezRec!DATUM, "DDMMYY"))
            If (iDatum > 0) Then
                ret$ = sDate(iDatum%)
            End If
        End If
    End If
Else
    key$ = Right$(Space$(5) + Str$(AktKuNr + 1), 5) + String(8, "0")
    FabsErrf% = kundBezug.IndexGeneric(0, key$, FabsRecno&)
    
    AltKey$ = GetLastKey(26)
    FabsErrf% = kundBezug.IndexSearch(0, AltKey$, FabsRecno&)
    If (FabsErrf% = 0) Then
        kunde$ = Right$(Space$(5) + Str$(AktKuNr), 5)
        
        kundBezug.GetRecord (FabsRecno& + 1)
        If (kundBezug.KnrIdx = kunde$) Then
            iDatum% = kundBezug.DATUM
            ret$ = sDate(iDatum%)
        End If
    End If
End If

LetzterBezugAm$ = ret$

Call DefErrPop
End Function

Function KeinBezug%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KeinBezug%")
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
Dim iDatum%, ret%
Dim key$, AltKey$, kunde$
Dim kBezRec As Recordset
Dim kBezAdoRec As New adodb.Recordset

ret% = 1

If (KundenDbOk) Then
    SqlStr$ = "SELECT * FROM Bezug WHERE KundenNr =" + Str$(AktKuNr)
    SqlStr$ = SqlStr$ + " ORDER BY Datum DESC"
    If (KunBezugSQL) Then
        kBezAdoRec.Open SqlStr, KunBezugConn    ', adOpenDynamic, adLockOptimistic
        ret = Abs(kBezAdoRec.EOF)
    Else
        Set kBezRec = KunBezugDB.OpenRecordset(SqlStr$)
        ret = Abs(kBezRec.EOF)
    End If
Else
'    key$ = Right$(Space$(5) + Str$(AktKuNr + 1), 5) + String(8, "0")
'    FabsErrf% = kundBezug.IndexGeneric(0, key$, FabsRecno&)
'
'    AltKey$ = GetLastKey(26)
'    FabsErrf% = kundBezug.IndexSearch(0, AltKey$, FabsRecno&)
'    If (FabsErrf% = 0) Then
'        kunde$ = Right$(Space$(5) + Str$(AktKuNr), 5)
'
'        kundBezug.GetRecord (FabsRecno& + 1)
'        If (kundBezug.KnrIdx = kunde$) Then
'            iDatum% = kundBezug.DATUM
'            ret$ = sDate(iDatum%)
'        End If
'    End If
End If

KeinBezug = ret%

Call DefErrPop
End Function

Function PreisGrundlageName$(ind%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PreisGrundlageName$")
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

PreisGrundlageName = PreisgrundlageStr(ind)

Call DefErrPop
End Function

