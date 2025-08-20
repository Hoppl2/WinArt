VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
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

Dim AuswahlFeld$(91)
Dim AusgabeFeldLen%(91)
Dim AusgabeFeldTitel$(91)

Dim NewlineFeld$(89)

Dim iNameCol%, iFixCol%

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

Property Get BasisDateien$()
BasisDateien$ = ",ART.,NNAEP.,ASSLIF.,ASSVK.,"
End Property

'Property Get AusgabeDatei$()
'AusgabeDatei$ = "OutPfleg"
'End Property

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

Property Get NameCol%()
NameCol% = iNameCol
End Property
Property Get FixCol%()
FixCol% = iFixCol
End Property

Property Get MaxDS&()
If (ArtikelDbOk) Then
    Dim sRec As New ADODB.Recordset
    
    MaxDS = 0
    SqlStr = "SELECT COUNT(*) AS Anz FROM Artikel"
    If (SecurPharmAktiv) Then
        SqlStr = SqlStr + " LEFT JOIN QR_SecurPharm AS QR ON Artikel.Pzn=QR.Pzn"
    End If
    If Not (LagerKzAktiv) Then
        SqlStr = SqlStr + "  WHERE LagerKz<>0"
    End If
    
    sRec.Open SqlStr, Artikel.ActiveConn
    If (sRec.RecordCount <> 0) Then
        MaxDS& = sRec!anz
    End If
    sRec.Close
    
    If (SecurPharmAktiv) Then
        SqlStr$ = "SELECT Artikel.*, QR.SerienNr AS QR_SerienNr, QR.Charge AS QR_Charge, QR.Verfall AS QR_Verfall FROM Artikel"
        SqlStr = SqlStr + " LEFT JOIN QR_SecurPharm AS QR ON Artikel.Pzn=QR.Pzn"
    Else
        SqlStr$ = "SELECT Artikel.* FROM Artikel"
    End If
    If Not (LagerKzAktiv) Then
        SqlStr = SqlStr + "  WHERE LagerKz<>0"
    End If
    SqlStr = SqlStr + " ORDER BY SortierName"
    FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SqlStr, 0)
Else
    ass.GetFirstRecord
    MaxDS& = ass.erstmax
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

h = "1717"
If (para.Newline) Then
    Call ParentToolbar.InitToolbar(ParentForm, App.EXEName, INI_SECTION, h)
Else
    Call ParentToolbar.InitToolbar(ParentForm, INI_DATEI, INI_SECTION, h)
End If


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
    
    
    If (para.Newline = 0) Then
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
        
    With .flxSummen
        .Cols = 7
        .Rows = 2
        .FixedCols = 0
        .FixedRows = 0
    End With
    
    .mnuBearbeitenInd(MENU_F5).Enabled = True   ' False  '(ProgrammTyp% = 2)
    .mnuBearbeitenInd(MENU_F7).Enabled = para.Newline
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
Dim i%, j%, iColWidth%, iColWidth2%, wi%, row%, AusgabeTyp%, ind%, ab%, bis%, FeldInd%
Dim sp&, lWert&(2), spBreite&
Dim FormStr$, h$, h2$, AusgabeTitel$
            
If (para.Newline) Then
    With ParentForm.flxarbeit(0)
        .Redraw = False
        
        ParentForm.Font.Name = wpara.FontName(0)
        ParentForm.Font.Size = wpara.FontSize(0)
        .Font.Size = ParentForm.Font.Size
    
        row% = .row
        
        ParentForm.Font.Bold = True
        
        iNameCol = 3
        iFixCol = 5
        
        FormStr$ = "^" + Chr(214) + "|^|<PZN|<Artikel|>|<|"
        SortTypen = "331010"
    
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
'        FormStr$ = FormStr$ + "|"
        .Cols = 6 + AnzAusgabePara
        .FormatString = FormStr$
    
        For i% = 0 To (.Cols - 1)
            .ColWidth(i%) = 0
        Next i%
        
        .ColWidth(0) = ParentForm.TextWidth(String(2, "X"))
        .ColWidth(2) = ParentForm.TextWidth(String(8, "9"))
        .ColWidth(3) = 0
        .ColWidth(4) = ParentForm.TextWidth(String(6, "9"))
        .ColWidth(5) = ParentForm.TextWidth(String(3, "X"))
        For i = 6 To (.Cols - 2)
'            .ColWidth(i) = ParentForm.TextWidth(String(AusgabeFeldLen(Val(AusgabeParaId(i - 6))), "X"))
            
            iColWidth = ParentForm.TextWidth(String(10, "X"))
            iColWidth2 = 0
            If (AusgabeParaHeader(i - 6) <> "") Then
                iColWidth2 = ParentForm.TextWidth(AusgabeParaHeader(i - 6))
            End If
            
            ab = AusgabeParaInd(i - 6, 0)
            bis = AusgabeParaInd(i - 6, 1)
                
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
                        
                        If (AusgabeParaHeader(i - 6) = "") Then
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
        .Cols = ParentForm.flxarbeit(0).Cols - 4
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
        
        For i% = 0 To (.Cols - 3)
            .ColWidth(2 + i%) = ParentForm.flxarbeit(0).ColWidth(6 + i%)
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
        FormStr$ = FormStr$ + ">Aep|^Herkunft|^Lac|>Lagerwert|"
    
        'AnzeigeTyp=4
        FormStr$ = FormStr$ + ">Aep|>Avp|>" + Format(Year(Now) - 1, "0000") + "|>AepWert|>AvpWert|>" + Format(Year(Now), "0000") + "|>AepWert|>AvpWert|>Gesamt|>AepWert|>AvpWert|"
    
        'POS + Lagerwert
        FormStr$ = FormStr$ + ">POS|>Lagerwert||"
    
        .FormatString = FormStr$
    
        SortTypen$ = Left$("330000100111210110" + String(.Cols, "1"), .Cols)
        Mid$(SortTypen, 34, 1) = "0"
    '    KeyCol% = .Cols - 2
    
        For i% = 0 To (.Cols - 1)
            .ColWidth(i%) = 0
        Next i%
    
    '    If (ProgrammTyp = 0) Then
            .ColWidth(0) = ParentForm.TextWidth(String(2, "X"))
    '    End If
    
        .ColWidth(2) = ParentForm.TextWidth(String(8, "9"))
        .ColWidth(3) = 0
        .ColWidth(4) = ParentForm.TextWidth(String(6, "9"))
        .ColWidth(5) = ParentForm.TextWidth(String(3, "X"))
    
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
                    .ColWidth(i%) = ParentForm.TextWidth(String(6, "9"))
                Next i%
    
            Case 3
                .ColWidth(31) = ParentForm.TextWidth(String(8, "9"))
                .ColWidth(32) = ParentForm.TextWidth(String(15, "X"))
                .ColWidth(33) = ParentForm.TextWidth(String(5, "X"))
    
            Case 4
                For i% = 35 To 36
                    .ColWidth(i%) = ParentForm.TextWidth(String(7, "9"))
                Next i%
                For i% = 37 To 45
                    .ColWidth(i%) = ParentForm.TextWidth(String(10, "9"))
                Next i%
                .ColWidth(37) = ParentForm.TextWidth(String(8, "9"))
                .ColWidth(40) = ParentForm.TextWidth(String(8, "9"))
                .ColWidth(43) = ParentForm.TextWidth(String(8, "9"))
        End Select
    
        If (AnzeigeTyp% < 4) Then
            .ColWidth(.Cols - 4) = ParentForm.TextWidth(String(8, "9"))
            .ColWidth(.Cols - 3) = ParentForm.TextWidth(String(11, "9"))
        End If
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
            For i% = 35 To 36
                wi% = wi% + ParentForm.flxarbeit(0).ColWidth(i%)
            Next i%
            .ColWidth(2) = wi%
    
            For i% = 0 To 8
                .ColWidth(3 + i%) = ParentForm.flxarbeit(0).ColWidth(37 + i%)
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
End If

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
        For j = 6 To (.Cols - 2)
            If (AusgabeParaAggregate(j - 6) = SUM) Or (AusgabeParaAggregate(j - 6) = AVG) Then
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
                If (AusgabeParaAggregate(j - 6) = AVG) Then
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
    End With
Else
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
        
'        ind = 2
'        For j = 6 To (.Cols - 2)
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

        If (AnzeigeTyp% = 4) Then
            ind% = 3
            For j% = 0 To 8
                dWerte#(0) = 0
                dWerte#(1) = 0
                For i% = 1 To (.Rows - 1)
                    dWert# = xVal(.TextMatrix(i%, j% + 37))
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
                ind% = 1    '2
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
End If

ParentForm.mnuBearbeitenInd(MENU_SF6).Enabled = (AnzSelek% > 0)
ParentForm.cmdToolbar(13).Enabled = ParentForm.mnuBearbeitenInd(MENU_SF6).Enabled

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
AuswahlFeld$(17) = "0" + "Lagercode"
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
AuswahlFeld$(72) = "0" + "Normgrösse"
AuswahlFeld$(73) = "0" + "Artikelgruppe WV3+ES"

AuswahlFeld$(74) = "1" + "Sonderpreis"
AuswahlFeld$(75) = "2" + "Abgaben: akt.Monat"
AuswahlFeld$(76) = "2" + "Abgaben: akt.Monat-1"
AuswahlFeld$(77) = "2" + "Abgaben: akt.Monat-2"
AuswahlFeld$(78) = "2" + "Abgaben: akt.Monat-3"
AuswahlFeld$(79) = "2" + "Abgaben: akt.Monat-4"
AuswahlFeld$(80) = "2" + "Abgaben: akt.Monat-5"
AuswahlFeld$(81) = "2" + "Abgaben: akt.Monat-6"
AuswahlFeld$(82) = "2" + "Abgaben: akt.Monat-7"
AuswahlFeld$(83) = "2" + "Abgaben: akt.Monat-8"
AuswahlFeld$(84) = "2" + "Abgaben: akt.Monat-9"
AuswahlFeld$(85) = "2" + "Abgaben: akt.Monat-10"
AuswahlFeld$(86) = "2" + "Abgaben: akt.Monat-11"
AuswahlFeld$(87) = "2" + "Abgaben: akt.Monat-12"
AuswahlFeld$(88) = "2" + "Abgaben: akt.Jahr"
AuswahlFeld$(89) = "2" + "Abgaben: akt.Jahr-1"
AuswahlFeld$(90) = "2" + "Abgaben: akt.Jahr-2"
AuswahlFeld$(91) = "0" + "Herkunft"

For i% = 1 To 91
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

Dim monat%
Dim xAnfang&, Termin&, jahr&

xAnfang& = Year(Now) * 12 + Month(Now) + 1
For i% = 1 To 12
    Termin& = xAnfang& - i%
    jahr& = (Termin& - 1) \ 12
    monat% = Termin& - (jahr& * 12)
    AusgabeFeldTitel(75 + i - 1) = Right$("00" + Format(jahr&, "0"), 2) + "/" + Right$("00" + Format(monat%, "0"), 2)
Next i%

AusgabeFeldTitel(88) = Format(Year(Now), "0000")
AusgabeFeldTitel(89) = Format(Year(Now) - 1, "0000")
AusgabeFeldTitel(90) = Format(Year(Now) - 2, "0000")

'............................
NewlineFeld$(1) = "ART.PZN"
NewlineFeld$(2) = "ART.Name"
NewlineFeld$(3) = "ART.Menge"
NewlineFeld$(4) = "ART.Einheit"
NewlineFeld$(5) = "ART.EK"
NewlineFeld$(6) = "ART.KP"
NewlineFeld$(7) = "ART.VK"
NewlineFeld$(8) = "ART.MWST"
NewlineFeld$(9) = "ART.KzAufschlag"
NewlineFeld$(10) = "ART.WG"
NewlineFeld$(11) = "ART.WG1"
NewlineFeld$(12) = "ART.WG2"
NewlineFeld$(13) = "ART.HerstellerKB"
NewlineFeld$(14) = "ART.Lic"
NewlineFeld$(15) = "ART.VC"
NewlineFeld$(16) = "ART.GC"
NewlineFeld$(17) = "ART.Lac"
NewlineFeld$(18) = "ART.Rez"
NewlineFeld$(19) = "ART.Kas"
NewlineFeld$(20) = "ART.Kasz"

If (para.Land = "D") Then
    NewlineFeld$(21) = "ART.VNr"
Else
    NewlineFeld$(21) = "ART.VNr"
End If

NewlineFeld$(22) = "ART.Kz"
NewlineFeld$(23) = "ART.Abl"
NewlineFeld$(24) = "ART.WG"
NewlineFeld$(25) = "ART.Lief"
NewlineFeld$(26) = "ART.halt"
NewlineFeld$(27) = "ART.LetztLieferDatum"
NewlineFeld$(28) = "ART.LetztLieferMenge"
NewlineFeld$(29) = "ART.AblaufDatum1"
NewlineFeld$(30) = "ART.AblaufDatum2"
NewlineFeld$(31) = "ART.vBM"
NewlineFeld$(32) = "ART.vMM"
NewlineFeld$(33) = "ART.BM"
NewlineFeld$(34) = "ART.MM"
NewlineFeld$(35) = "ART.OptBM"
NewlineFeld$(36) = "ART.pp"
NewlineFeld$(37) = "ART.Poslag"
NewlineFeld$(38) = "ART.Ean"
NewlineFeld$(39) = "ART.Pk"
NewlineFeld$(40) = "ART.TaraPlatz"
NewlineFeld$(41) = "ART.TaraLager"
NewlineFeld$(42) = "ART.TaraMM"
NewlineFeld$(43) = "ASSLIF.LLief5"
NewlineFeld$(44) = "ASSLIF.LLDat5"
NewlineFeld$(45) = "ASSLIF.LLRM5"
NewlineFeld$(46) = "ASSLIF.LLNM5"
NewlineFeld$(47) = "ART.FilialePlatz"
NewlineFeld$(48) = "ART.FilialeLager"
NewlineFeld$(49) = "ART.FilialeMM"
NewlineFeld$(50) = "ART.TaraEinzelPlatz1"
NewlineFeld$(51) = "ART.TaraEinzelLager1"
NewlineFeld$(52) = "ART.TaraEinzelMM1"
NewlineFeld$(53) = "ART.TaraEinzelPlatz2"
NewlineFeld$(54) = "ART.TaraEinzelLager2"
NewlineFeld$(55) = "ART.TaraEinzelMM2"
NewlineFeld$(56) = "ART.TaraEinzelPlatz3"
NewlineFeld$(57) = "ART.TaraEinzelLager3"
NewlineFeld$(58) = "ART.TaraEinzelMM3"
NewlineFeld$(59) = "ART.TaraEinzelPlatz4"
NewlineFeld$(60) = "ART.TaraEinzelLager4"
NewlineFeld$(61) = "ART.TaraEinzelMM4"
NewlineFeld$(62) = "ASSVK.VKDat1"
NewlineFeld$(63) = "ASSVK.VKMng1"
NewlineFeld$(64) = "ART.AnlageDatum"
NewlineFeld$(65) = "ART.Lac2"

NewlineFeld$(66) = "MAKRO21"
NewlineFeld$(67) = "MAKRO40"
NewlineFeld$(68) = "MAKRO01"

NewlineFeld$(69) = "TAXE.ATCcode"
NewlineFeld$(70) = "MAKRO41"
NewlineFeld$(71) = "MAKRO42"
NewlineFeld$(72) = "ART.NGrösse"
NewlineFeld$(73) = "ART.ArtGruppe"

NewlineFeld$(74) = "MAKRO43"
NewlineFeld$(75) = "MAKRO02"
NewlineFeld$(76) = "MAKRO03"
NewlineFeld$(77) = "MAKRO04"
NewlineFeld$(78) = "MAKRO05"
NewlineFeld$(79) = "MAKRO06"
NewlineFeld$(80) = "MAKRO07"
NewlineFeld$(81) = "MAKRO08"
NewlineFeld$(82) = "MAKRO09"
NewlineFeld$(83) = "MAKRO10"
NewlineFeld$(84) = "MAKRO11"
NewlineFeld$(85) = "MAKRO12"
NewlineFeld$(86) = "MAKRO13"
NewlineFeld$(87) = "MAKRO14"
NewlineFeld$(88) = "MAKRO19"
NewlineFeld$(89) = "MAKRO20"
'NewlineFeld$(90) = "Abgaben: akt.Jahr-2"
'NewlineFeld$(91) = "Herkunft"
'............................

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
Dim iWg%, erg%
Dim Termin&, jahr&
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
    ret$ = Format(ast.aep, "0.00")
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
'    If (ast.pzn = "3360928") Then
'        Beep
'    End If
    ret$ = ast.Lac
ElseIf (ParaIndex% = 18) Then
    ret$ = ast.Rez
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
ElseIf (ParaIndex% >= 43) And (ParaIndex% <= 46) Then
    If (ArtikelJoinOk = 0) Then
        Dim aRec As New ADODB.Recordset
        
        SqlStr = "SELECT TOP (1) Abgaben.Datum AS ABG_Datum,Abgaben.AbgabeMenge AS ABG_Menge FROM Abgaben "
        SqlStr = SqlStr + " WHERE pzn = " + SqlPzn(ass.pzn)
        SqlStr = SqlStr + " ORDER BY Abgaben.Datum DESC"
        aRec.Open SqlStr, Artikel.ActiveConn
        If (aRec.EOF = False) Then
            ass.vkdat(9) = Date2OpDatum(aRec!ABG_Datum)
            ass.vkmng(9) = CheckNullLong(aRec!ABG_Menge)
        End If
        aRec.Close
        
        SqlStr = "SELECT TOP (1) Lieferungen.BelegDatum AS LIEF_Datum,Lieferungen.LiefNr AS LIEF_LiefNr,Lieferungen.RM AS LIEF_RM,Lieferungen.NR AS LIEF_NR FROM Lieferungen "
        SqlStr = SqlStr + " WHERE pzn = " + SqlPzn(ass.pzn)
        SqlStr = SqlStr + " ORDER BY Lieferungen.BelegDatum DESC"
        aRec.Open SqlStr, Artikel.ActiveConn
        If (aRec.EOF = False) Then
            ass.llief(4) = CheckNullLong(aRec!LIEF_LiefNr)
            ass.lldat(4) = Date2OpDatum(aRec!LIEF_Datum)
            ass.llrm(4) = CheckNullLong(aRec!LIEF_RM)
            ass.llnm(4) = CheckNullLong(aRec!LIEF_NR)
        End If
        aRec.Close
        
        ArtikelJoinOk = True
    End If
    
    If (ParaIndex% = 43) Then
        ret$ = Format(ass.llief(4), "0")
    ElseIf (ParaIndex% = 44) Then
        ret$ = DecodOpDatum(sDate(ass.lldat(4)))
    ElseIf (ParaIndex% = 45) Then
        ret$ = Format(ass.llrm(4), "0")
    ElseIf (ParaIndex% = 46) Then
        ret$ = Format(ass.llnm(4), "0")
    End If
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
ElseIf (ParaIndex% = 62) Or (ParaIndex% = 63) Then
    If (ArtikelJoinOk = 0) Then
        Dim aRec2 As New ADODB.Recordset
        
        SqlStr = "SELECT TOP (1) Abgaben.Datum AS ABG_Datum,Abgaben.AbgabeMenge AS ABG_Menge FROM Abgaben "
        SqlStr = SqlStr + " WHERE pzn = " + SqlPzn(ass.pzn)
        SqlStr = SqlStr + " ORDER BY Abgaben.Datum DESC"
        aRec2.Open SqlStr, Artikel.ActiveConn
        If (aRec2.EOF = False) Then
            ass.vkdat(9) = Date2OpDatum(aRec2!ABG_Datum)
            ass.vkmng(9) = CheckNullLong(aRec2!ABG_Menge)
        End If
        aRec2.Close
        
        SqlStr = "SELECT TOP (1) Lieferungen.BelegDatum AS LIEF_Datum,Lieferungen.LiefNr AS LIEF_LiefNr,Lieferungen.RM AS LIEF_RM,Lieferungen.NR AS LIEF_NR FROM Lieferungen "
        SqlStr = SqlStr + " WHERE pzn = " + SqlPzn(ass.pzn)
        SqlStr = SqlStr + " ORDER BY Lieferungen.BelegDatum DESC"
        aRec2.Open SqlStr, Artikel.ActiveConn
        If (aRec2.EOF = False) Then
            ass.llief(4) = CheckNullLong(aRec2!LIEF_LiefNr)
            ass.lldat(4) = Date2OpDatum(aRec2!LIEF_Datum)
            ass.llrm(4) = CheckNullLong(aRec2!LIEF_RM)
            ass.llnm(4) = CheckNullLong(aRec2!LIEF_NR)
        End If
        aRec2.Close
        
        ArtikelJoinOk = True
    End If
    If (ParaIndex% = 62) Then
        ret$ = DecodOpDatum(sDate(ass.vkdat(9)))
    ElseIf (ParaIndex% = 63) Then
        ret$ = Format(ass.vkmng(9), "0")
    End If
ElseIf (ParaIndex% = 64) Then
    ret$ = DecodOpDatum(sDate(ass.anlage))
ElseIf (ParaIndex% = 65) Then
    ret$ = ass.Lac2
ElseIf (ParaIndex% = 66) Then
    RohAufschlag# = 0#
    If (ast.aep > 0) Then
        NettoVk# = ast.avp / (100# + para.mwst(Val(ast.mw))) * 100#
        RohAufschlag# = (NettoVk# - ast.aep) * 100# / ast.aep
    End If
    ret$ = Format(RohAufschlag#, "0.00")
ElseIf (ParaIndex% = 67) Then
    ret$ = Format(ast.aep * ass.poslag, "0.00")
ElseIf (ParaIndex% = 68) Then
    ret$ = DecodOpDatum(Format(Now, "DDMMYY"))
ElseIf (ParaIndex% = 69) Then
    SqlStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(ast.pzn)
    'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    On Error Resume Next
    TaxeRec.Close
    Err.Clear
    On Error GoTo DefErr
    TaxeRec.Open SqlStr, taxeAdoDB.ActiveConn
    If (TaxeRec.EOF = False) Then
        ret$ = Trim(TaxeRec!ATCCode)
    End If
ElseIf (ParaIndex% = 70) Then
    ret$ = Format(Abs(CheckSonderPreis(ast.pzn) > 0))
ElseIf (ParaIndex% = 71) Then
    If (ArtikelDbOk) Then
        SqlStr$ = "SELECT * FROM ArtikelInfo WHERE PZN = " + ast.pzn
        ret$ = Format(Abs(Artikel.OpenRecordset(ArtikelInfoRec, SqlStr, 0) = 0))
    Else
        ret$ = Format(Abs(arttext.IndexSearch(0, ast.pzn, FabsRecno&) = 0))
    End If
ElseIf (ParaIndex% = 72) Then
    SqlStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(ast.pzn)
    'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    On Error Resume Next
    TaxeRec.Close
    Err.Clear
    On Error GoTo DefErr
    TaxeRec.Open SqlStr, taxeAdoDB.ActiveConn
    If (TaxeRec.EOF = False) Then
        ret$ = Trim(TaxeRec!NGrösse)
    End If
ElseIf (ParaIndex% = 73) Then
    If (para.Land = "A") Then
        SqlStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(ast.pzn)
        'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
        On Error Resume Next
        TaxeRec.Close
        Err.Clear
        On Error GoTo DefErr
        TaxeRec.Open SqlStr, taxeAdoDB.ActiveConn
        If (TaxeRec.EOF = False) Then
            ret$ = Trim(CheckNullStr(TaxeRec!ArtikelgruppeWV3))
        End If
    End If
ElseIf (ParaIndex% = 74) Then
    ret$ = Format(CheckSonderPreis(ast.pzn), "0.00")
ElseIf (ParaIndex% >= 75) And (ParaIndex% <= 90) Then
    If (AbgabenStatistikOk = 0) Then
        erg% = artstat.StatistikRechnen(ast.pzn)

        AbgabenStatistikOk = True
    End If
    
    Termin& = artstat.Anfang - 1
    jahr& = (Termin& - 1) \ 12
    If (ParaIndex% >= 88) Then
        ret = Format(artstat.JahresWert(jahr& - (ParaIndex - 88)), "0")
    Else
        ret = Format(artstat.MonatsWert(ParaIndex - 75 + 1), "0")
    End If
ElseIf (ParaIndex% = 91) Then
    If (ProgrammTyp% = 2) Then
        ret = CStr(CheckNullStr(PoolRec!ListenName))
    Else
        ret = AktListenName
    End If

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
Dim i%, ok%
Dim pzn$, h$
    
If (para.Newline) Then
    If (AktAnalyseNr(0) = 9998) Then
        pzn$ = PznString(PoolRec!pzn)
        
        If (ArtikelDbOk) Then
            SqlStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
            If Not (LagerKzAktiv) Then
                SqlStr = SqlStr + " AND LagerKz<>0"
            End If
            FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SqlStr)
        Else
            FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ass.GetRecord (FabsRecno& + 1)
                FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            End If
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
            End If
        End If
        ok% = (FabsErrf% = 0)
        
        If (ok) Then
            For i = 0 To 11
                AktKey(i) = ""
                DSok(i) = 0
            Next i
            AktKey(IND_Art) = ast.pzn
            DSok(IND_Art) = True
        End If
    Else
        If (ArtikelDbOk) Then
            If (ind = 1) Then
                ArtikelAdoRec.MoveFirst
            Else
                ArtikelAdoRec.MoveNext
            End If
            Call Artikel.DB2DOS(ArtikelAdoRec)
            pzn$ = ass.pzn
            ok = True
        Else
            ass.GetRecord (ind + 1)
            pzn$ = ass.pzn
        'If (pzn$ = "4897820") Then
        '    Beep
        'End If
        
            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
            End If
            
            ok% = (FabsErrf% = 0)
        End If
        
        If (ok%) Then
            ParaModus = 0
            ok% = CheckListArt%
        End If
    End If
Else
    If (ProgrammTyp% = 0) Then
        If (ArtikelDbOk) Then
            If (ind = 1) Then
                ArtikelAdoRec.MoveFirst
            Else
                ArtikelAdoRec.MoveNext
            End If
            Call Artikel.DB2DOS(ArtikelAdoRec)
            pzn$ = ass.pzn
            ok = True
        Else
            ass.GetRecord (ind + 1)
            pzn$ = ass.pzn
        'If (pzn$ = "4897820") Then
        '    Beep
        'End If
        
            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
            End If
            
            ok% = (FabsErrf% = 0)
        End If
        
        If (ok%) Then
            ParaModus = 0
            ok% = CheckListArt%
        End If
    Else
        pzn$ = PznString(PoolRec!pzn)
        
        If (ArtikelDbOk) Then
            SqlStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
            SqlStr = SqlStr + " AND LagerKz<>0"
            FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SqlStr)
        Else
            FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ass.GetRecord (FabsRecno& + 1)
                FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            End If
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
            End If
        End If
        ok% = (FabsErrf% = 0)
    End If
End If

If (ok%) Then
    ParaModus = 1
    h$ = HoleArtikelZeile$(pzn$)
    If (h$ <> "") Then
        ParentForm.flxarbeit(0).AddItem vbTab + vbTab + h$
    End If
End If

CheckDS% = ok%

Call DefErrPop
End Function

'Function CheckDS%(ind%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("CheckDS%")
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
'Dim ok%
'Dim pzn$, h$
'
'If (ProgrammTyp% = 0) Then
'    If (ArtikelDbOk) Then
'        If (ind = 1) Then
'            ArtikelAdoRec.MoveFirst
'        Else
'            ArtikelAdoRec.MoveNext
'        End If
'        Call Artikel.DB2DOS(ArtikelAdoRec)
'        pzn$ = ass.pzn
'        ok = True
'    Else
'        ass.GetRecord (ind% + 1)
'        pzn$ = ass.pzn
'    'If (pzn$ = "4897820") Then
'    '    Beep
'    'End If
'
'        FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            ast.GetRecord (FabsRecno& + 1)
'        End If
'
'        ok% = (FabsErrf% = 0)
'    End If
'
'    If (ok%) Then
'        ParaModus = 0
'        ok% = CheckListArt%
'    End If
'Else
'    pzn$ = PznString(PoolRec!pzn)
'
'    If (ArtikelDbOk) Then
'        SQLStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
'        SQLStr = SQLStr + " AND LagerKz<>0"
'        FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr)
'    Else
'        FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            ass.GetRecord (FabsRecno& + 1)
'            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
'        End If
'        If (FabsErrf% = 0) Then
'            ast.GetRecord (FabsRecno& + 1)
'        End If
'    End If
'    ok% = (FabsErrf% = 0)
'End If
'
'If (ok%) Then
'    ParaModus = 1
'    h$ = HoleArtikelZeile$(pzn$)
'    If (h$ <> "") Then
'        ParentForm.flxarbeit(0).AddItem vbTab + vbTab + h$
'    End If
'End If
'
'CheckDS% = ok%
'
'Call DefErrPop
'End Function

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
Dim i%, j%, l%, drucken%, erg%, AusgabeTyp%, ind%
Dim Termin&, jahr&
Dim fWert!, fMenge!, GesMenge!
Dim NettoVk#, RohAufschlag#, SonderPreisVk#, dVal#(1)
Dim h$, h2$, h3$, key$, AltKey$, s$, vbm$, ret$, ATCCode$
Dim ArtStat1 As clsArtStatistik
Dim vWert As Variant

If (para.Newline) Then
    ret = ast.pzn + vbTab + ast.KurzNeu + vbTab + ast.MengNeu + vbTab + ast.meh + vbTab
    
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
    HoleArtikelZeile$ = ret$
Else
    ret$ = ""
    
    ATCCode$ = ""
    SqlStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(ast.pzn)
    'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    On Error Resume Next
    TaxeRec.Close
    Err.Clear
    On Error GoTo DefErr
    TaxeRec.Open SqlStr, taxeAdoDB.ActiveConn
    If (TaxeRec.EOF = False) Then
        ATCCode$ = Trim(TaxeRec!ATCCode)
    End If
    
    SonderPreisVk = CheckSonderPreis(ast.pzn)
    
    RohAufschlag# = 0#
    If (ast.aep > 0) Then
        NettoVk# = ast.avp / (100# + para.mwst(Val(ast.mw))) * 100#
        RohAufschlag# = (NettoVk# - ast.aep) * 100# / ast.aep
    End If
    
    h$ = ast.pzn
    h$ = h$ + vbTab + ast.KurzNeu + vbTab + ast.MengNeu + vbTab + ast.meh + vbTab + Format(Val(ast.wg), "0")
    
    h$ = h$ + vbTab
    If (ast.vc = "S") Then
        h$ = h$ + "S"
    End If
    h$ = h$ + vbTab + ast.Rez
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
    h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + Format(ast.kp, "0.00") + vbTab + Format(ast.avp, "0.00") + vbTab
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
    If (ProgrammTyp% = 2) Then
        h2$ = CStr(CheckNullStr(PoolRec!ListenName))
    Else
        h2$ = AktListenName
    End If
    'h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + h2$ + vbTab + Format(ass.poslag, "0") + vbTab + Format(ast.Aep * ass.poslag, "0.00")
    h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + h2$
    
    h2$ = ast.Lac + ass.Lac2
    h$ = h$ + vbTab + h2$ + vbTab + Format(ast.aep * ass.poslag, "0.00")
    
    'Rohaufschlag
    '    h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ast.avp, "0.00")
    
    'Umsatzliste
    h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + Format(ast.avp, "0.00")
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
        fWert! = fMenge! * ast.aep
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
    h$ = h$ + vbTab + Format(ass.poslag, "0") + vbTab + Format(ast.aep * ass.poslag, "0.00")
    
    ret = h$
    
    HoleArtikelZeile$ = ret$
End If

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

If (ArtikelDbOk) Then
'    SQLStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
'    SQLStr = SQLStr + " AND LagerKz<>0"
'    FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr, 0)
    FabsErrf = 0
Else
    FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
End If
With ParentForm
    If (FabsErrf% = 0) Then
        .mnuBearbeitenInd(MENU_SF5).Enabled = True
    Else
        .mnuBearbeitenInd(MENU_SF5).Enabled = False
    End If
    .cmdToolbar(12).Enabled = .mnuBearbeitenInd(MENU_SF5).Enabled
End With
Call ParentForm.ShowToolbar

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
        
        If (para.Newline) Then
            For j% = 5 To (AnzDruckSpalten% - 1)
                h$ = h$ + .TextMatrix(i%, j% - 3) + vbTab
            Next j%
        Else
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
        End If
        
        Call DruckZeile(h$)
    Next i%
End With

Call DefErrPop
End Function


