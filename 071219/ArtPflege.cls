VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsArtikelPflege"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Const INI_SECTION = "ArtikelPflege"
Const INFO_SECTION = "Infobereich ArtikelPflege"

Const PROG_KENNUNG_1 = "Datenpflege ARTIKEL"
Const PROG_KENNUNG_2 = "Poolpflege"

Dim ParentForm As Form
Dim ParentToolbar As clsToolbar
Dim ParentInfo As clsInfoBereich
Dim ParentBereich As clsOpBereiche

Dim ArtikelStatistik%
Dim InfoBereich%
Dim Summen%

Dim ListArtRec As ListArtStruct

Dim AnzeigeTyp%
Dim AnzeigeTypStr$(4)

Dim SortTypen$

Dim AuswahlFeld$(71)

Private Const DefErrModul = "ARTPFLEGE.CLS"

Property Get Kennung$()
If (ProgrammTyp% = 0) Then
    Kennung$ = PROG_KENNUNG_1
Else
    Kennung$ = PROG_KENNUNG_2
End If
End Property

Property Get ListenDatei$()
ListenDatei$ = "ArtPfleg"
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
ass.GetFirstRecord
MaxDS& = ass.erstmax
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

Call ParentToolbar.InitToolbar(ParentForm, INI_DATEI, INI_SECTION, "1717")

With ParentForm
    .mnuBearbeitenInd(MENU_SF5).Caption = "s&tatistik"

    If (ProgrammTyp = 2) Then
        .cmdToolbar(MENU_SF6).Picture = .imgToolbar(0).ListImages(30).ExtractIcon
    End If
    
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
    
    Call ParentInfo.InitInfoBereich(.flxInfo(0), INI_DATEI, INFO_SECTION)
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
    .mnuZusatzInfo.Enabled = True
    
    .mnuInfoBereich.Checked = InfoBereich%
    .mnuSummen.Checked = Summen%
    
    
    AnzeigeTypStr$(0) = "Standard"
    AnzeigeTypStr$(1) = "Preise"
    AnzeigeTypStr$(2) = "Statistik"
    AnzeigeTypStr$(3) = "Lagerwert"
    AnzeigeTypStr$(4) = "Umsatzliste Ek+Vk"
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
        .Cols = 7
        .Rows = 2
        .FixedCols = 0
        .FixedRows = 0
    End With
    
    .mnuBearbeitenInd(MENU_F5).Enabled = (ProgrammTyp% = 2)
    .mnuBearbeitenInd(MENU_F7).Enabled = False
    .mnuBearbeitenInd(MENU_SF2).Enabled = True
    .mnuBearbeitenInd(MENU_SF3).Enabled = True
    .mnuBearbeitenInd(MENU_SF4).Enabled = True
    .mnuBearbeitenInd(MENU_SF5).Enabled = True
    .mnuBearbeitenInd(MENU_SF7).Enabled = False
    For i% = 0 To 7
        .cmdToolbar(i% + 1).Enabled = .mnuBearbeitenInd(i%).Enabled
    Next i%
    For i% = 8 To 15
        .cmdToolbar(i% + 1).Enabled = .mnuBearbeitenInd(i% + 1).Enabled
    Next i%

'''''''''''''
'    With .flxarbeit(0)
'        .GridLines = flexGridFlat
'        .Cols = 4
'        .Rows = 2
'        .FixedRows = 1
'        .FixedCols = 0
'        .FormatString = "^Datum|^Richtung|<Sendedaten / Rückmeldungen (Fehler)|"
'    End With
'
'    With .flxInfo(0)
'        .GridLines = flexGridInset
'        .SelectionMode = flexSelectionFree
'        .Rows = 1
'        .FixedRows = 0
'        .Cols = 6
'    End With
'
'
'    .mnuBearbeitenInd(MENU_SF8).Enabled = False
'    .cmdToolbar(MENU_SF8).Enabled = .mnuBearbeitenInd(MENU_SF8).Enabled
'
'    .mnuBearbeitenZusatz(0).Enabled = False
'
''    .mnuBearbeitenZusatzInd(0).Caption = "Artikel zu W&Ü dazu"
''    .mnuBearbeitenZusatzInd(0).Enabled = True
''
''    Load .mnuBearbeitenZusatzInd(1)
''    .mnuBearbeitenZusatzInd(1).Caption = "&Blind-Bestellung"
''    .mnuBearbeitenZusatzInd(1).Enabled = True
'''''''''''''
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
AnzeigeTypStr$(1) = "Preise"
AnzeigeTypStr$(2) = "Statistik"
AnzeigeTypStr$(3) = "Lagerwert"
AnzeigeTypStr$(4) = "Umsatzliste Ek+Vk"

h$ = "N"
l& = GetPrivateProfileString(INI_SECTION, "ArtikelStatistik", "N", h$, 2, INI_DATEI)
h$ = Left$(h$, l&)
If (h$ = "J") Then
    ArtikelStatistik% = True
Else
    ArtikelStatistik% = False
End If
    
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
    
'    FormStr$ = "|^" + Chr$(214) + "|<PZN|<Artikel|>|<|^Wg|"
    FormStr$ = "^" + Chr(214) + "|^|<PZN|<Artikel|>|<|^Wg|"
    
    'AnzeigeTyp=0
    FormStr$ = FormStr$ + "^S|^Rez|>vBM|>BM|>MM|>l.Ldat|>l.Lmenge|^Kas|>Lief|>POS|^iS|"

    'AnzeigeTyp=1
    If (para.Land = "D") Then
        FormStr$ = FormStr$ + ">Aep|>Festbetr.|>Avp|>SonderPr|"
    Else
        FormStr$ = FormStr$ + ">Aep|>Kp|>Avp|>SonderPr|"
    End If
        
    'AnzeigeTyp=2
    FormStr$ = FormStr$ + StatistikHeader$ + ">POS|"
        
    'AnzeigeTyp=3
    FormStr$ = FormStr$ + ">Aep|>POS|>Lagerwert|"
        
    'AnzeigeTyp=4
    FormStr$ = FormStr$ + ">Aep|>Avp|>" + Format(Year(Now) - 1, "0000") + "|>AepWert|>AvpWert|>" + Format(Year(Now), "0000") + "|>AepWert|>AvpWert|>Gesamt|>AepWert|>AvpWert|"
    
    'POS + Lagerwert
    FormStr$ = FormStr$ + ">POS|>Lagerwert||"
    
    .FormatString = FormStr$
    
    SortTypen$ = Left$("330000100111210110" + String(.Cols, "1"), .Cols)
'    KeyCol% = .Cols - 2
    
    For i% = 0 To (.Cols - 1)
        .ColWidth(i%) = 0
    Next i%
    
    If (ProgrammTyp = 0) Then
        .ColWidth(0) = ParentForm.TextWidth(String(2, "X"))
    End If
    
    .ColWidth(2) = ParentForm.TextWidth(String(7, "9"))
    .ColWidth(3) = 0
    .ColWidth(4) = ParentForm.TextWidth(String(6, "9"))
    .ColWidth(5) = ParentForm.TextWidth(String(2, "X"))
    
    Select Case AnzeigeTyp%
        Case 0
            .ColWidth(6) = ParentForm.TextWidth(String(3, "9"))
            .ColWidth(7) = ParentForm.TextWidth(String(2, "X"))
            .ColWidth(8) = ParentForm.TextWidth(String(3, "X"))
            .ColWidth(9) = ParentForm.TextWidth(String(4, "9"))
            .ColWidth(10) = ParentForm.TextWidth(String(4, "9"))
            .ColWidth(11) = ParentForm.TextWidth(String(4, "9"))
            .ColWidth(12) = ParentForm.TextWidth("99.99.99")
            .ColWidth(13) = ParentForm.TextWidth(String(7, "9"))
            .ColWidth(14) = ParentForm.TextWidth(String(3, "X"))
            .ColWidth(15) = ParentForm.TextWidth(String(4, "9"))
'            .ColWidth(16) = TextWidth(String(4, "9"))
            .ColWidth(17) = ParentForm.TextWidth(String(2, "X"))

        Case 1
            .ColWidth(18) = ParentForm.TextWidth(String(8, "9"))
            .ColWidth(19) = ParentForm.TextWidth(String(8, "9"))
            .ColWidth(20) = ParentForm.TextWidth(String(8, "9"))
            .ColWidth(21) = ParentForm.TextWidth(String(8, "9"))

        Case 2
            For i% = 22 To 29
                .ColWidth(i%) = ParentForm.TextWidth(String(5, "9"))
            Next i%

        Case 3
            .ColWidth(31) = ParentForm.TextWidth(String(8, "9"))

        Case 4
            For i% = 34 To 35
                .ColWidth(i%) = ParentForm.TextWidth(String(7, "9"))
            Next i%
            For i% = 36 To 44
                .ColWidth(i%) = ParentForm.TextWidth(String(8, "9"))
            Next i%
            .ColWidth(36) = ParentForm.TextWidth(String(6, "9"))
            .ColWidth(39) = ParentForm.TextWidth(String(6, "9"))
            .ColWidth(42) = ParentForm.TextWidth(String(6, "9"))
    End Select
            
    If (AnzeigeTyp% < 4) Then
        .ColWidth(.Cols - 4) = ParentForm.TextWidth(String(5, "9"))
        .ColWidth(.Cols - 3) = ParentForm.TextWidth(String(10, "9"))
    End If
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
    
    For i% = 1 To (.Cols - 1)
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
    If (AnzeigeTyp% = 2) Then
        .Cols = 13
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
        For i% = 3 To 5
            wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(1) = wi%
        
        For i% = 0 To 7
            .ColWidth(2 + i%) = ParentForm.flxarbeit(0).ColWidth(22 + i%)
        Next i%
        
        .ColWidth(10) = ParentForm.flxarbeit(0).ColWidth(ParentForm.flxarbeit(0).Cols - 4)
        .ColWidth(11) = ParentForm.flxarbeit(0).ColWidth(ParentForm.flxarbeit(0).Cols - 3)
        .ColWidth(12) = ParentForm.flxarbeit(0).ColWidth(ParentForm.flxarbeit(0).Cols - 1)
    ElseIf (AnzeigeTyp% = 4) Then
        .Cols = 13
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
        For i% = 3 To 5
            wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(1) = wi%
        
        wi% = 0
        For i% = 34 To 35
            wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(2) = wi%
        
        For i% = 0 To 8
            .ColWidth(3 + i%) = ParentForm.flxarbeit(0).ColWidth(36 + i%)
        Next i%
        
        .ColWidth(12) = ParentForm.flxarbeit(0).ColWidth(ParentForm.flxarbeit(0).Cols - 1)
    Else
        .Cols = 6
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
        For i% = 3 To 5
            wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(1) = wi%
        
        wi% = 0
        For i% = 6 To (ParentForm.flxarbeit(0).Cols - 5)
            wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(2) = wi%
        
        .ColWidth(3) = ParentForm.flxarbeit(0).ColWidth(ParentForm.flxarbeit(0).Cols - 4)
        .ColWidth(4) = ParentForm.flxarbeit(0).ColWidth(ParentForm.flxarbeit(0).Cols - 3)
        .ColWidth(5) = ParentForm.flxarbeit(0).ColWidth(ParentForm.flxarbeit(0).Cols - 1)
        
        .FillStyle = flexFillRepeat
'        .col = 0
'        .row = .FixedRows
'        .ColSel = .Cols - 1
'        .RowSel = .Rows - 1
'        .CellBackColor = vbWhite
        
        .col = 1
        .row = .FixedRows
        .ColSel = .col + 1
        .RowSel = .Rows - 1
        .CellBackColor = .BackColor
    End If
    
        
    .FillStyle = flexFillRepeat
    .row = 1
    .col = 0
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

Function StatistikHeader$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StatistikHeader$")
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
Dim i%, monat%
Dim xAnfang&, Termin&, jahr&
Dim ret$

xAnfang& = Year(Now) * 12 + Month(Now) + 1
For i% = 8 To 1 Step -1
    Termin& = xAnfang& - i%
    jahr& = (Termin& - 1) \ 12
    monat% = Termin& - (jahr& * 12)
    ret$ = ret$ + ">"
    ret$ = ret$ + Right$("00" + Format(jahr&, "0"), 2)
    ret$ = ret$ + "/"
    ret$ = ret$ + Right$("00" + Format(monat%, "0"), 2)
    ret$ = ret$ + "|"
Next i%

StatistikHeader$ = ret$

Call DefErrPop
End Function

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
    .row = 1
    .col = 0
    .RowSel = .row
    .ColSel = .Cols - 1
    .CellBackColor = vbCyan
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

    If (AnzeigeTyp% = 4) Then
        ind% = 3
        For j% = 0 To 8
            dWerte#(0) = 0
            dWerte#(1) = 0
            For i% = 1 To (.Rows - 1)
                dWert# = xVal(.TextMatrix(i%, j% + 35))
                dWerte#(0) = dWerte#(0) + dWert#
                If (.TextMatrix(i%, 0) <> "") Then
                    dWerte#(1) = dWerte#(1) + dWert#
                End If
            Next i%
            With ParentForm.flxSummen
                If (j% Mod 3 = 0) Then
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
            ind% = ind% + 1
        Next j%
    Else
        If (AnzeigeTyp% = 2) Then
            ind% = 10
        Else
            ind% = 3
        End If
        For j% = 0 To 1
            dWerte#(0) = 0
            dWerte#(1) = 0
            For i% = 1 To (.Rows - 1)
                dWert# = xVal(.TextMatrix(i%, j% + (.Cols - 4)))
                dWerte#(0) = dWerte#(0) + dWert#
                If (.TextMatrix(i%, 0) <> "") Then
                    dWerte#(1) = dWerte#(1) + dWert#
                End If
            Next i%
            With ParentForm.flxSummen
                If (j% = 0) Then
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
            ind% = ind% + 1
        Next j%
    
        If (AnzeigeTyp% = 2) Then
            ind% = 2
            For j% = 0 To 7
                dWerte#(0) = 0
                dWerte#(1) = 0
                For i% = 1 To (.Rows - 1)
                    dWert# = xVal(.TextMatrix(i%, j% + 21))
                    dWerte#(0) = dWerte#(0) + dWert#
                    If (.TextMatrix(i%, 0) <> "") Then
                        dWerte#(1) = dWerte#(1) + dWert#
                    End If
                Next i%
                With ParentForm.flxSummen
                    h$ = "0 "
                    For i% = 0 To 1
                        If (dWerte#(i%) = 0) Then
                            .TextMatrix(i%, ind%) = ""
                        Else
                            .TextMatrix(i%, ind%) = Format(dWerte#(i%), h$)
                        End If
                    Next i%
                End With
                ind% = ind% + 1
            Next j%
        End If
    End If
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

AuswahlFeld$(0) = "0" + " "

AuswahlFeld$(1) = "0" + "PharmaZentralNummer"
AuswahlFeld$(2) = "0" + "Kurz-Bezeichnung"
AuswahlFeld$(3) = "0" + "Menge"
AuswahlFeld$(4) = "0" + "Einheit"
AuswahlFeld$(5) = "1" + "AEP"
AuswahlFeld$(6) = "1" + "FestBetrag"
AuswahlFeld$(7) = "1" + "AVP"
AuswahlFeld$(8) = "2" + "Mehrwertsteuer-Code"     '0
AuswahlFeld$(9) = "2" + "Kennzeichen Aufschlag"   '0
AuswahlFeld$(10) = "2" + "Warengruppe"
AuswahlFeld$(11) = "2" + "Warengruppe 1"
AuswahlFeld$(12) = "2" + "Warengruppe 2"
AuswahlFeld$(13) = "0" + "Hersteller" '4
AuswahlFeld$(14) = "0" + "Liefercode"
AuswahlFeld$(15) = "0" + "Veränderungscode"
AuswahlFeld$(16) = "0" + "Gültigkeit"
AuswahlFeld$(17) = "4" + "Lagercode"
AuswahlFeld$(18) = "0" + "Rezeptzeichen"
AuswahlFeld$(19) = "0" + "Kassenzeichen"
AuswahlFeld$(20) = "0" + "Kassenzeichen-Zusatz"

If (para.Land = "D") Then
    AuswahlFeld$(21) = "0" + "Freitext"           '2
Else
    AuswahlFeld$(21) = "0" + "Verlagsnummer"
End If

AuswahlFeld$(22) = "0" + "Kennzeichen (M, N, *)"
AuswahlFeld$(23) = "0" + "Ablaufcode"
AuswahlFeld$(24) = "2" + "Artikel-Gruppe"
AuswahlFeld$(25) = "2" + "üblicher Lieferant"
AuswahlFeld$(26) = "0" + "2 abgebbar/Int.Streichung"
AuswahlFeld$(27) = "3" + "Letztes Lieferdatum"
AuswahlFeld$(28) = "5" + "Letzte Liefermenge" '2
AuswahlFeld$(29) = "3" + "Ablaufdatum 1"
AuswahlFeld$(30) = "3" + "Ablaufdatum 2"
AuswahlFeld$(31) = "5" + "Vorgeschriebene Bestellmenge"   '2
AuswahlFeld$(32) = "5" + "Vorgeschriebene Mindestmenge"   '2
AuswahlFeld$(33) = "5" + "Bestellmenge"   '2
AuswahlFeld$(34) = "5" + "Mindestmenge"   '2
AuswahlFeld$(35) = "5" + "Optimale Bestellmenge"  '1
AuswahlFeld$(36) = "0" + "Etikettenart"
AuswahlFeld$(37) = "5" + "Lagerstand POS" '2
AuswahlFeld$(38) = "0" + "EAN-Code"
AuswahlFeld$(39) = "2" + "PreisKalk-Schema"
AuswahlFeld$(40) = "5" + "HV Gesamt: Max. Lagerstand" '2
AuswahlFeld$(41) = "5" + "HV Gesamt: Akt. Lagerstand" '2
AuswahlFeld$(42) = "5" + "HV Gesamt: Min. Lagerstand" '2
AuswahlFeld$(43) = "2" + "Jüngste Lieferung: Lieferant"
AuswahlFeld$(44) = "3" + "Jüngste Lieferung: Datum"
AuswahlFeld$(45) = "5" + "Jüngste Lieferung: RM"  '2
AuswahlFeld$(46) = "5" + "Jüngste Lieferung: NR"  '2
AuswahlFeld$(47) = "5" + "Filiale:   Max. Lagerstand" '2
AuswahlFeld$(48) = "5" + "Filiale:   Akt. Lagerstand" '2
AuswahlFeld$(49) = "5" + "Filiale:   Min. Lagerstand" '2
AuswahlFeld$(50) = "5" + "Lager A:   Max. Lagerstand" '2
AuswahlFeld$(51) = "5" + "Lager A:   Akt. Lagerstand" '2
AuswahlFeld$(52) = "5" + "Lager A:   Min. Lagerstand" '2
AuswahlFeld$(53) = "5" + "Lager B:   Max. Lagerstand" '2
AuswahlFeld$(54) = "5" + "Lager B:   Akt. Lagerstand" '2
AuswahlFeld$(55) = "5" + "Lager B:   Min. Lagerstand" '2
AuswahlFeld$(56) = "5" + "Lager C:   Max. Lagerstand" '2
AuswahlFeld$(57) = "5" + "Lager C:   Akt. Lagerstand" '2
AuswahlFeld$(58) = "5" + "Lager C:   Min. Lagerstand" '2
AuswahlFeld$(59) = "5" + "Lager D:   Max. Lagerstand" '2
AuswahlFeld$(60) = "5" + "Lager D:   Akt. Lagerstand" '2
AuswahlFeld$(61) = "5" + "Lager D:   Min. Lagerstand" '2
AuswahlFeld$(62) = "3" + "Jüngster Verkauf: Datum"
AuswahlFeld$(63) = "5" + "Jüngster Verkauf: Menge"    '2
AuswahlFeld$(64) = "3" + "Datum der Anlage"
AuswahlFeld$(65) = "0" + "Lagercode 2"
AuswahlFeld$(66) = "1" + "Rohaufschlag"
AuswahlFeld$(67) = "1" + "Lagerwert"
AuswahlFeld$(68) = "3" + "Heute"

AuswahlFeld$(69) = "0" + "ATC-Code"
AuswahlFeld$(70) = "2" + "Sonderpreis aktiv"
AuswahlFeld$(71) = "2" + "Hinweistext vorhanden"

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
Dim iWg%
Dim NettoVk#, RohAufschlag#
Dim ret$
    
ret$ = ""

If (ParaIndex% = 1) Then
    ret$ = ast.pzn
ElseIf (ParaIndex% = 2) Then
    ret$ = ast.kurz
ElseIf (ParaIndex% = 3) Then
    ret$ = ast.meng
ElseIf (ParaIndex% = 4) Then
    ret$ = ast.meh
ElseIf (ParaIndex% = 5) Then
    ret$ = Format(ast.Aep, "0.00")
ElseIf (ParaIndex% = 6) Then
    ret$ = Format(ast.kp, "0.00")
ElseIf (ParaIndex% = 7) Then
    ret$ = Format(ast.avp, "0.00")
ElseIf (ParaIndex% = 8) Then
    ret$ = Format(ast.mw, "0")
ElseIf (ParaIndex% = 9) Then
    ret$ = ast.ka
ElseIf (ParaIndex% = 10) Then
    iWg% = Val(ast.wg)
    If (iWg% < 10) Then
        iWg% = iWg% * 10
    End If
    ret$ = Format(iWg%, "0")
ElseIf (ParaIndex% = 11) Then
    ret$ = ast.wg1
ElseIf (ParaIndex% = 12) Then
    ret$ = ast.wg2
ElseIf (ParaIndex% = 13) Then
    ret$ = ast.herst
ElseIf (ParaIndex% = 14) Then
    ret$ = ast.lic
ElseIf (ParaIndex% = 15) Then
    ret$ = ast.vc
ElseIf (ParaIndex% = 16) Then
    ret$ = ast.gc
ElseIf (ParaIndex% = 17) Then
    ret$ = ast.Lac
ElseIf (ParaIndex% = 18) Then
    ret$ = ast.rez
ElseIf (ParaIndex% = 19) Then
    ret$ = ast.kas
ElseIf (ParaIndex% = 20) Then
    ret$ = ast.kasz
ElseIf (ParaIndex% = 21) Then
    ret$ = ast.Vnr
ElseIf (ParaIndex% = 22) Then
    ret$ = ast.kz
ElseIf (ParaIndex% = 23) Then
    ret$ = ast.abl
ElseIf (ParaIndex% = 24) Then
    ret$ = Format(ast.ArtGruppe, "0")
ElseIf (ParaIndex% = 25) Then
    ret$ = Format(ass.Lief, "0")
ElseIf (ParaIndex% = 26) Then
    ret$ = ass.halt
ElseIf (ParaIndex% = 27) Then
    ret$ = DecodOpDatum(sDate(ass.lld))
ElseIf (ParaIndex% = 28) Then
    ret$ = Format(ass.llm, "0")
ElseIf (ParaIndex% = 29) Then
    ret$ = DecodOpDatum(sDate(ass.abl1))
ElseIf (ParaIndex% = 30) Then
    ret$ = DecodOpDatum(sDate(ass.abl2))
ElseIf (ParaIndex% = 31) Then
    ret$ = Format(ass.vbm, "0")
ElseIf (ParaIndex% = 32) Then
    ret$ = Format(ass.vmm, "0")
ElseIf (ParaIndex% = 33) Then
    ret$ = Format(ass.bm, "0")
ElseIf (ParaIndex% = 34) Then
    ret$ = Format(ass.mm, "0")
ElseIf (ParaIndex% = 35) Then
    ret$ = Format(ass.opt, "0.00")
ElseIf (ParaIndex% = 36) Then
    ret$ = ass.pp
ElseIf (ParaIndex% = 37) Then
    ret$ = Format(ass.poslag, "0")
ElseIf (ParaIndex% = 38) Then
    ret$ = ass.ean
ElseIf (ParaIndex% = 39) Then
    ret$ = Format(ass.pk, "0")
ElseIf (ParaIndex% = 40) Then
    ret$ = Format(ass.tplatz, "0")
ElseIf (ParaIndex% = 41) Then
    ret$ = Format(ass.tlager, "0")
ElseIf (ParaIndex% = 42) Then
    ret$ = Format(ass.tmm, "0")
ElseIf (ParaIndex% = 43) Then
    ret$ = Format(ass.llief(0), "0")
ElseIf (ParaIndex% = 44) Then
    ret$ = DecodOpDatum(sDate(ass.lldat(0)))
ElseIf (ParaIndex% = 45) Then
    ret$ = Format(ass.llrm(0), "0")
ElseIf (ParaIndex% = 46) Then
    ret$ = Format(ass.llnm(0), "0")
ElseIf (ParaIndex% = 47) Then
    ret$ = Format(ass.fplatz, "0")
ElseIf (ParaIndex% = 48) Then
    ret$ = Format(ass.flager, "0")
ElseIf (ParaIndex% = 49) Then
    ret$ = Format(ass.fmm, "0")
ElseIf (ParaIndex% = 50) Then
    ret$ = Format(ass.Max(0), "0")
ElseIf (ParaIndex% = 51) Then
    ret$ = Format(ass.akt(0), "0")
ElseIf (ParaIndex% = 52) Then
    ret$ = Format(ass.min(0), "0")
ElseIf (ParaIndex% = 53) Then
    ret$ = Format(ass.Max(1), "0")
ElseIf (ParaIndex% = 54) Then
    ret$ = Format(ass.akt(1), "0")
ElseIf (ParaIndex% = 55) Then
    ret$ = Format(ass.min(1), "0")
ElseIf (ParaIndex% = 56) Then
    ret$ = Format(ass.Max(2), "0")
ElseIf (ParaIndex% = 57) Then
    ret$ = Format(ass.akt(2), "0")
ElseIf (ParaIndex% = 58) Then
    ret$ = Format(ass.min(2), "0")
ElseIf (ParaIndex% = 59) Then
    ret$ = Format(ass.Max(3), "0")
ElseIf (ParaIndex% = 60) Then
    ret$ = Format(ass.akt(3), "0")
ElseIf (ParaIndex% = 61) Then
    ret$ = Format(ass.min(3), "0")
ElseIf (ParaIndex% = 62) Then
    ret$ = DecodOpDatum(sDate(ass.vkdat(9)))
ElseIf (ParaIndex% = 63) Then
    ret$ = Format(ass.vkmng(9), "0")
ElseIf (ParaIndex% = 64) Then
    ret$ = DecodOpDatum(sDate(ass.anlage))
ElseIf (ParaIndex% = 65) Then
    ret$ = ass.Lac2
ElseIf (ParaIndex% = 66) Then
    RohAufschlag# = 0#
    If (ast.Aep > 0) Then
        NettoVk# = ast.avp / (100# + para.Mwst(Val(ast.mw))) * 100#
        RohAufschlag# = (NettoVk# - ast.Aep) * 100# / ast.Aep
    End If
    ret$ = Format(RohAufschlag#, "0.00")
ElseIf (ParaIndex% = 67) Then
    ret$ = Format(ast.Aep * ass.poslag, "0.00")
ElseIf (ParaIndex% = 68) Then
    ret$ = DecodOpDatum(Format(Now, "DDMMYY"))
ElseIf (ParaIndex% = 69) Then
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + ast.pzn
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    If (TaxeRec.EOF = False) Then
        ret$ = Trim(TaxeRec!ATCcode)
    End If
ElseIf (ParaIndex% = 70) Then
    ret$ = Format(Abs(CheckSonderPreis(ast.pzn) > 0))
ElseIf (ParaIndex% = 71) Then
    ret$ = Format(Abs(arttext.IndexSearch(0, ast.pzn, FabsRecno&) = 0))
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
Dim ok%
Dim pzn$, h$
    
If (ProgrammTyp% = 0) Then
    ass.GetRecord (ind% + 1)
    
    pzn$ = ass.pzn
    
    FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        ast.GetRecord (FabsRecno& + 1)
    End If
    
    ok% = (FabsErrf% = 0)
    
    If (ok%) Then
        ok% = CheckListArt%
    End If
Else
    pzn$ = PoolRec!pzn
    
    FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        ass.GetRecord (FabsRecno& + 1)
        FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
    End If
    If (FabsErrf% = 0) Then
        ast.GetRecord (FabsRecno& + 1)
    End If
    ok% = (FabsErrf% = 0)
End If

If (ok%) Then
    h$ = HoleArtikelZeile$(pzn$)
    If (h$ <> "") Then
        ParentForm.flxarbeit(0).AddItem vbTab + vbTab + h$
    End If
End If

CheckDS% = ok%

Call DefErrPop
End Function

Function HoleArtikelZeile$(pzn$)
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
Dim NettoVk#, RohAufschlag#, SonderPreisVk#
Dim h$, h2$, key$, AltKey$, s$, vbm$, ret$, ATCcode$
Dim ArtStat1 As clsArtStatistik

ret$ = ""

ATCcode$ = ""
SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + ast.pzn
Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
If (TaxeRec.EOF = False) Then
    ATCcode$ = Trim(TaxeRec!ATCcode)
End If

SonderPreisVk = CheckSonderPreis(ast.pzn)

RohAufschlag# = 0#
If (ast.Aep > 0) Then
    NettoVk# = ast.avp / (100# + para.Mwst(Val(ast.mw))) * 100#
    RohAufschlag# = (NettoVk# - ast.Aep) * 100# / ast.Aep
End If

h$ = ast.pzn
h$ = h$ + vbTab + ast.kurz + vbTab + ast.meng + vbTab + ast.meh + vbTab + Format(Val(ast.wg), "0")

h$ = h$ + vbTab
If (ast.vc = "S") Then
    h$ = h$ + "S"
End If
h$ = h$ + vbTab + ast.rez
h$ = h$ + vbTab
If (ass.vbm > 0) Then
    h$ = h$ + Format(ass.vbm, "0")
End If
h$ = h$ + vbTab + Format(ass.bm, "0") + vbTab + Format(ass.mm, "0") + vbTab + sDate(ass.lld)
'h$ = h$ + vbTab + Format(ass.llm, "0") + vbTab + Left$(ast.kas, 1) + vbTab + Format(ass.Lief, "0")
h$ = h$ + vbTab + Format(ass.llm, "0") + vbTab + Trim(ast.kas) + vbTab + Format(ass.Lief, "0")
h$ = h$ + vbTab + Format(ass.poslag, "0")

h2$ = ass.halt
If (h2$ = Chr$(0)) Then
    h2$ = " "
End If
h$ = h$ + vbTab + h2$

'    h$ = h$ + vbTab + sDate(ass.lld) + vbTab + Format(ass.llm, "0")
'    h$ = h$ + vbTab + ast.herst + vbTab + ast.rez + ast.kas + ast.kasz

'Kompl. Preise
h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ast.kp, "0.00") + vbTab + Format(ast.avp, "0.00") + vbTab
If (SonderPreisVk > 0) Then
    h$ = h$ + Format(SonderPreisVk, "0.00")
End If

'Statistik
Set ArtStat1 = New clsArtStatistik
erg% = ArtStat1.StatistikRechnen(pzn$)

For i% = 7 To 0 Step -1
    fWert! = 0
    If (erg%) Then
        fWert! = ArtStat1.MonatsWert(i% + 1)
    End If
    
    h$ = h$ + vbTab
    If (fWert! > 0) Then
        h$ = h$ + Str$(fWert!)
    End If
Next i%

h$ = h$ + vbTab + Format(ass.poslag, "0")

'Lagerwert
h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ass.poslag, "0") + vbTab + Format(ast.Aep * ass.poslag, "0.00")

'Rohaufschlag
'    h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ast.avp, "0.00")

'Umsatzliste
h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ast.avp, "0.00")
Termin& = ArtStat1.Anfang - 1
jahr& = (Termin& - 1) \ 12
GesMenge! = 0
For i% = 0 To 2
    h$ = h$ + vbTab
    If (i% < 2) Then
        fMenge! = ArtStat1.JahresWert(jahr& - 1 + i%)
    Else
        fMenge! = GesMenge!
    End If
    If (fMenge! <> 0!) Then
        h$ = h$ + Str$(fMenge!)
    End If
    
    h$ = h$ + vbTab
    fWert! = fMenge! * ast.Aep
    If (fWert! <> 0!) Then
        h$ = h$ + Format(fWert!, "0.00")
    End If
    
    h$ = h$ + vbTab
    fWert! = fMenge! * ast.avp
    If (fWert! <> 0!) Then
        h$ = h$ + Format(fWert!, "0.00")
    End If
    
    GesMenge! = GesMenge! + fMenge!
Next i%

Set ArtStat1 = Nothing

'Lagerwert
h$ = h$ + vbTab + Format(ass.poslag, "0") + vbTab + Format(ast.Aep * ass.poslag, "0.00")

ret = h$

HoleArtikelZeile$ = ret$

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

FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
With ParentForm
    If (FabsErrf% = 0) Then
        .mnuBearbeitenInd(MENU_SF5).Enabled = True
    Else
        .mnuBearbeitenInd(MENU_SF5).Enabled = False
    End If
    .cmdToolbar(12).Enabled = .mnuBearbeitenInd(MENU_SF5).Enabled
End With

'mnuBearbeitenInd(MENU_F2).Enabled = Not (mnuBearbeitenInd(MENU_SF5).Enabled)
'cmdToolbar(1).Enabled = mnuBearbeitenInd(MENU_F2).Enabled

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
    AbRow% = 0
    If (AlleZeilen% = 0) Then
        AbRow% = 1
    End If
    For i% = AbRow% To (.Rows - 1)
        h$ = vbTab
        For j% = 1 To 2
            h$ = h$ + .TextMatrix(i%, j% - 1) + vbTab
        Next j%
        For j% = 3 To 4
            h$ = h$ + vbTab
        Next j%
        
        If (AnzeigeTyp% = 2) Then
            For j% = 5 To (AnzDruckSpalten% - 1)
                h$ = h$ + .TextMatrix(i%, j% - 3) + vbTab
            Next j%
        ElseIf (AnzeigeTyp% = 4) Then
            For j% = 5 To 6
                h$ = h$ + vbTab
            Next j%
            For j% = 7 To (AnzDruckSpalten% - 1)
                h$ = h$ + .TextMatrix(i%, j% - 4) + vbTab
            Next j%
        Else
            For j% = 5 To (AnzDruckSpalten% - 3)
                h$ = h$ + vbTab
            Next j%
            h$ = h$ + .TextMatrix(i%, .Cols - 3) + vbTab
            h$ = h$ + .TextMatrix(i%, .Cols - 2) + vbTab
        End If
        
        Call DruckZeile(h$)
    Next i%
End With

Call DefErrPop
End Function


