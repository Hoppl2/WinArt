VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlbutton.ocx"
Begin VB.Form frmArtPflegeRetouren 
   AutoRedraw      =   -1  'True
   Caption         =   "Datenpflege - Überleitung in Retouren"
   ClientHeight    =   4860
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   6675
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4860
   ScaleWidth      =   6675
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   5520
      Picture         =   "ArtPflegeRetouren.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   5760
      Picture         =   "ArtPflegeRetouren.frx":00A9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   6000
      Picture         =   "ArtPflegeRetouren.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1560
      TabIndex        =   1
      Top             =   3480
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxRetouren 
      Height          =   2175
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   3836
      _Version        =   393216
      FixedCols       =   0
      BackColor       =   -2147483633
      FocusRect       =   0
      HighLight       =   2
      ScrollBars      =   2
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3240
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   3480
      Width           =   1200
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   3120
      TabIndex        =   6
      Top             =   4080
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   1920
      TabIndex        =   7
      Top             =   4080
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
End
Attribute VB_Name = "frmArtPflegeRetouren"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
        
Private Const DefErrModul = "ARTPFLEGERETOUREN.FRM"

Private Sub cmdEsc_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdEsc_Click")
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

Unload Me

Call DefErrPop
End Sub

Private Sub cmdOk_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdOk_Click")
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
Dim i%, j%

If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    With flxRetouren
        For i% = .FixedRows To (.Rows - 1)
            .row = i%
            For j% = 4 To 7
                If (Trim(.TextMatrix(i%, j%)) = "") Then
                    .row = i%
                    .col = j%
                    Beep
                    .SetFocus
                    Call clsError.DefErrPop: Exit Sub
                End If
            Next j%
        Next i%
    End With
    Call SpeicherRetouren
    Unload Me
ElseIf (ActiveControl.Name = flxRetouren.Name) Then
    Call EditSatz
End If

Call DefErrPop
End Sub

Private Sub flxRetouren_DblClick()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxRetouren_DblClick")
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

cmdOk.Value = True

Call DefErrPop
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_KeyDown")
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
Dim c As Control

If (para.Newline) Then
    If (Shift And vbAltMask) And (KeyCode <> 18) Then
        On Error Resume Next
        For Each c In Controls
            If (TypeOf c Is nlCommand) Then
                If (c.Accelerator <> "") And (c.Enabled) Then
                    If (Asc(c.Accelerator) = KeyCode) Then
                        c.SetFocus
                        c.Value = 1
'                        Exit For
                        Call DefErrPop: Exit Sub
                    End If
                End If
            End If
        Next
        On Error GoTo DefErr
    End If
End If

Call DefErrPop
End Sub

Private Sub Form_Load()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_Load")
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
Dim i%, spBreite%, ind%, iLief%, iRufzeit%
Dim iAdd%, iAdd2%
Dim h$, h2$
Dim c As Control

Call wpara.InitFont(Me)

With flxRetouren
    .Cols = 12
    .Rows = 2
    .FixedRows = 1
    .FormatString = "<PZN|<Name|>Menge|^Meh|^Lieferant|^Beleg|^BelegDat|>RetM|^Verfall|>AEP||"
    .Rows = 1
        
    Font.Bold = True
    .ColWidth(0) = TextWidth("99999999")
    .ColWidth(1) = TextWidth("Xxxxxx Xxxxxx Xxxxxx Xxxxxx Xxxxx")
    .ColWidth(2) = TextWidth("XXXXXX")
    .ColWidth(3) = TextWidth("XXX")
    .ColWidth(4) = TextWidth("XXXXXXXX (99)")
    .ColWidth(5) = TextWidth("XXXXXXXXXX")
    .ColWidth(6) = TextWidth("99.99.99")
    .ColWidth(7) = TextWidth("9999")
    .ColWidth(8) = TextWidth("999.99")
    .ColWidth(9) = TextWidth("99999.99")
    .ColWidth(10) = 0
    .ColWidth(.Cols - 1) = wpara.FrmScrollHeight '+ 2 * wPara1.FrmBorderHeight
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (i% < .Cols - 1) And (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite%
    If (para.Newline = 0) Then
        .Width = .Width + 90
    End If
    
    Call FlxRetourenBefuellen

    .Top = wpara.TitelY
    .Left = wpara.LinksX
    .Height = 11 * .RowHeight(0)
    If (para.Newline = 0) Then
        .Height = .Height + 90
    End If

    .SelectionMode = flexSelectionFree
End With
    

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)

Me.Width = flxRetouren.Left + flxRetouren.Width + 2 * wpara.LinksX

With cmdEsc
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = flxRetouren.Top + flxRetouren.Height + 150 * wpara.BildFaktor
    .Left = flxRetouren.Left + flxRetouren.Width - .Width
End With
With cmdOk
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = cmdEsc.Top
    .Left = cmdEsc.Left - .Width - 150
End With

Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY% + 90 + wpara.FrmCaptionHeight

If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    With flxRetouren
'        .ScrollBars = flexScrollBarNone
        .BorderStyle = 0
'        .Width = .Width - 90
'        .Height = .Height - 90
        .GridLines = flexGridFlat
        .GridLinesFixed = flexGridFlat
        .GridColorFixed = .GridColor
        .BackColor = wpara.nlFlexBackColor    'vbWhite
        .BackColorBkg = wpara.nlFlexBackColor    'vbWhite
        .BackColorFixed = wpara.nlFlexBackColorFixed   ' RGB(199, 176, 123)
        .BackColorSel = wpara.nlFlexBackColorSel  ' RGB(232, 217, 172)
        .ForeColorSel = vbBlack
        
        .Left = .Left + iAdd
        .Left = 2 * iAdd
        .Top = .Top + iAdd
    End With
    
    cmdOk.Top = cmdOk.Top + 2 * iAdd
    cmdEsc.Top = cmdEsc.Top + 2 * iAdd
    
    Width = Width + 2 * iAdd
    Height = Height + 2 * iAdd

    On Error Resume Next
    For Each c In Controls
        If (c.Container Is Me) Then
            c.Top = c.Top + iAdd2
        End If
    Next
    On Error GoTo DefErr
    
    Height = Height + iAdd2
    Width = Width + iAdd2 '+ 600
    
    With nlcmdOk
        .Init
'        .Left = (Me.ScaleWidth - (.Width * 2 + 300)) / 2
        .Top = flxRetouren.Top + flxRetouren.Height + 600 * wpara.FaktorY
        .Top = .Top + iAdd
        .Caption = cmdOk.Caption
        .TabIndex = cmdOk.TabIndex
        .Enabled = cmdOk.Enabled
        .Default = cmdOk.Default
        .Cancel = cmdOk.Cancel
        .Visible = True
    End With
    cmdOk.Visible = False

    With nlcmdEsc
        .Init
'        .Left = nlcmdOk.Left + .Width + 300
        .Top = nlcmdOk.Top
        .Caption = cmdEsc.Caption
        .TabIndex = cmdEsc.TabIndex
        .Enabled = cmdEsc.Enabled
        .Default = cmdEsc.Default
        .Cancel = cmdEsc.Cancel
        .Visible = True
    End With
    cmdEsc.Visible = False

    Me.Width = flxRetouren.Left + flxRetouren.Width + 600 * wpara.FaktorX
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + iAdd2

    nlcmdOk.Left = (Me.Width - (nlcmdOk.Width * 2 + 300)) / 2
    nlcmdEsc.Left = nlcmdOk.Left + nlcmdEsc.Width + 300

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
    With flxRetouren
        RoundRect hdc, (.Left - iAdd) / Screen.TwipsPerPixelX, (.Top - iAdd) / Screen.TwipsPerPixelY, (.Left + .Width + iAdd) / Screen.TwipsPerPixelX, (.Top + .Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
    End With
    
    On Error Resume Next
    For Each c In Controls
'        If (c.Container Is Me) Then
            If (c.Tag <> "0") Then
                If (TypeOf c Is Label) Then
                    c.BackStyle = 0 'duchsichtig
                ElseIf (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
                    If (TypeOf c Is ComboBox) Then
                        Call wpara.ControlBorderless(c)
                    ElseIf (c.Appearance = 1) Then
                        Call wpara.ControlBorderless(c, 2, 2)
                    Else
                        Call wpara.ControlBorderless(c, 1, 1)
                    End If
    
                    If (c.Enabled) Then
                        c.BackColor = vbWhite
                    Else
                        c.BackColor = Me.BackColor
                    End If
    
    '                If (c.Visible) Then
                        With c.Container
                            .ForeColor = RGB(180, 180, 180) ' vbWhite
                            .FillStyle = vbSolid
                            .FillColor = c.BackColor
    
                            RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
                        End With
    '                End If
                End If
'            End If
        End If
    Next
    On Error GoTo DefErr
    
Else
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
End If

Me.Left = frmAction.Left + (frmAction.Width - Me.Width) / 2
Me.Top = frmAction.Top + (frmAction.Height - Me.Height) / 2

Call DefErrPop
End Sub
    
Private Sub flxRetouren_RowColChange()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxRetouren_RowColChange")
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

With flxRetouren
    If (.Visible) Then
        If (.col < 4) Then
            .col = 4
        ElseIf (.col > 9) Then
            .col = 9
        End If
    End If
End With

Call DefErrPop
End Sub

Private Sub FlxRetourenBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FlxRetourenBefuellen")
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
Dim i%, j%, k%, abl%, BelegeDa%, iLiefNr%, iMenge%
Dim h$, h2$, pzn$

With frmAction.flxarbeit(0)
    For i% = 1 To (.Rows - 1)
        If (Trim(.TextMatrix(i%, 0) <> "")) Then
            pzn$ = .TextMatrix(i%, 2)
            
            h$ = ""
            For j% = 2 To 5
                h$ = h$ + .TextMatrix(i%, j%) + vbTab
            Next j%
            
            If (ArtikelDbOk) Then
                SQLStr$ = "SELECT * FROM LIEFERUNGEN WHERE PZN = " + pzn
                SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
                FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr, 0)
                If (FabsErrf% = 0) Then
                    For k% = 0 To 0
                        If (ArtikelAdoRec.EOF) Then
                            Exit For
                        End If
                        
                        iLiefNr = CheckNullLong(ArtikelAdoRec!LiefNr)
                        If (LieferantenDbOk) Then
                            h2 = ""
                            On Error Resume Next
                            LieferantenRec.Close
                            Err.Clear
                            On Error GoTo DefErr
                            
                            SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(iLiefNr)
                            LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
                            If (LieferantenRec.RecordCount <> 0) Then
                                h2$ = Trim(CheckNullStr(LieferantenRec!kurz))
                            End If
                            LieferantenRec.Close
                        Else
                            Call lif.GetRecord(iLiefNr + 1)
                            h$ = lif.kurz
                            h$ = Trim$(h$)
                        End If
                        If (h2$ <> "") Then
                            If (Asc(Left$(h2$, 1)) >= 32) Then
                                h2$ = h2$ + " (" + Format(iLiefNr, "0") + ")"
                            End If
                        End If
                        h$ = h + h2$ + vbTab + CheckNullStr(ArtikelAdoRec!Beleg) + vbTab + Format(ArtikelAdoRec!BelegDatum, "DDMMYY") + vbTab
                        If (ArtikelAdoRec!RetMenge > 0) Then
                            iMenge = ArtikelAdoRec!lm - ArtikelAdoRec!RetMenge
                            If (iMenge < 0) Then
                                iMenge = 0
                            End If
                            h$ = h$ + Str$(iMenge) '+ " (urspr.LM: " + Str$(ArtikelAdoRec!lm) + ")" + vbTab
                        Else
                           h$ = h$ + Str$(ArtikelAdoRec!lm)
                        End If
                        
                        ArtikelAdoRec.MoveNext
                    Next k%
                End If
            Else
                FabsErrf% = nnek.IndexSearch(0, pzn$, FabsRecno&)
                If (FabsErrf% = 0) Then
                    nnek.GetRecord (FabsRecno& + 1)
                
                    k% = 0
                    
                    If (LieferantenDbOk) Then
                        h2 = ""
                        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(nnek.LiefNr(k%))
                        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
                        If (LieferantenRec.RecordCount <> 0) Then
                            h2$ = Trim(CheckNullStr(LieferantenRec!kurz))
                        End If
                        LieferantenRec.Close
                    Else
                        Call lif.GetRecord(nnek.LiefNr(k%) + 1)
                        h2$ = Trim$(lif.kurz)
                    End If
                    If (h2$ <> "") Then
                        If (Asc(Left$(h2$, 1)) >= 32) Then
                            h2$ = h2$ + " (" + Format(nnek.LiefNr(k%), "0") + ")"
                        End If
                    End If
                    h$ = h$ + h2$ + vbTab + nnek.Beleg(k%) + vbTab + sDate(nnek.BelegDat(k%)) + vbTab + Str$(nnek.lm(k%))
                Else
                    h$ = h$ + vbTab + vbTab + vbTab
                End If
            End If
            BelegeDa% = (FabsErrf% = 0)
            
            h2$ = ""
            If (ArtikelDbOk) Then
                SQLStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
                SQLStr = SQLStr + " AND LagerKz<>0"
                FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr)
            Else
                FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
                If (FabsErrf% = 0) Then
                    ass.GetRecord (FabsRecno& + 1)
                End If
            End If
            If (FabsErrf% = 0) Then
                If (ass.poslag > 0) Then
                    abl% = ass.abl2
                    If (ass.abl1 > abl%) Then abl% = ass.abl1
                    If (abl% > 0) Then
                        h2$ = Right$(sDate(abl%), 4)
                    End If
                End If
            End If
            h$ = h$ + vbTab + h2$
    
            h2$ = ""
            If (ArtikelDbOk) Then
'                SQLStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
'                SQLStr = SQLStr + " AND LagerKz<>0"
'                FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr)
            Else
                FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
                If (FabsErrf% = 0) Then
                    ast.GetRecord (FabsRecno& + 1)
                End If
            End If
            If (FabsErrf% = 0) Then
                h2$ = Format(ast.aep, "0.00")
            End If
            h$ = h$ + vbTab + h2$
            
            h2$ = ""
            If (BelegeDa%) Then
                h2$ = "*"
            End If
            h$ = h$ + vbTab + h2$
            
            flxRetouren.AddItem h$
        End If
    Next i%
End With

With flxRetouren
    .FillStyle = flexFillRepeat
    .row = .FixedRows
    .col = 4
    .RowSel = .Rows - 1
    .ColSel = 9
    .CellBackColor = vbWhite
    .FillStyle = flexFillSingle
    
    .row = .FixedRows
    .col = 1
    .RowSel = .Rows - 1 ' AnzBestellArtikel%
    .ColSel = 3
    .Sort = 5
    
    .row = .FixedRows
    .col = 4
    .ColSel = .col
End With

Call DefErrPop
End Sub

Sub EditSatz()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditSatz")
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
Dim i%, k%, ind%, lInd%, rInd%, EditCol%, aRow%, m%, aMeng%, iKalk%, mw%, aufschl%, aCol%, iKalkModus%
Dim PkInd%, BelegeDa%, iLiefNr%, iMenge%
Dim KalkAvp#, aep#, avp#, WERT#
Dim KalkText$, Col1$, errtxt$
Dim h$, h2$, pzn$
            
EditCol% = flxRetouren.col

With flxRetouren
'    If (EditCol% <> 8) And (.TextMatrix(.row, 5) = "") Then
'        Call DefErrPop: Exit Sub
'    End If
    pzn$ = .TextMatrix(.row, 0)
    BelegeDa% = (.TextMatrix(.row, 10) <> "")
End With
    
With flxRetouren
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            
Load frmEdit
    
If (EditCol% <= 6) And (BelegeDa%) Then
    With frmEdit
        .Left = flxRetouren.Left + flxRetouren.ColPos(4)
        .Left = .Left + Left + wpara.FrmBorderHeight
        If (para.Newline = 0) Then
            .Left = .Left + 45
        End If
        .Top = flxRetouren.Top + (flxRetouren.row - flxRetouren.TopRow + 1) * flxRetouren.RowHeight(0)
        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxRetouren.ColPos(8) - flxRetouren.ColPos(4)
        .Height = flxRetouren.RowHeight(0) * 5
        If (para.Newline = 0) Then
            .Height = .Height + 90
        End If
    End With
    With frmEdit.flxEdit
        .Height = frmEdit.ScaleHeight
        frmEdit.Height = .Height
        .Width = frmEdit.ScaleWidth
        .ScrollBars = flexScrollBarNone
        .Left = 0
        .Top = 0
        
        .Rows = 0
        .Cols = 4
        
        For i% = 0 To 3
            .ColWidth(i%) = flxRetouren.ColWidth(4 + i%)
            .ColAlignment(i%) = flexAlignLeftCenter
        Next i%
        
        
        If (ArtikelDbOk) Then
            SQLStr$ = "SELECT * FROM LIEFERUNGEN WHERE PZN = " + pzn
            SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
            FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr, 0)
            If (FabsErrf% = 0) Then
                For k% = 0 To 4
                    If (ArtikelAdoRec.EOF) Then
                        Exit For
                    End If
                    
                    iLiefNr = CheckNullLong(ArtikelAdoRec!LiefNr)
                    If (LieferantenDbOk) Then
                        h2 = ""
                        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(iLiefNr)
                        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
                        If (LieferantenRec.RecordCount <> 0) Then
                            h2$ = Trim(CheckNullStr(LieferantenRec!kurz))
                        End If
                        LieferantenRec.Close
                    Else
                        Call lif.GetRecord(iLiefNr + 1)
                        h$ = lif.kurz
                        h$ = Trim$(h$)
                    End If
                    If (h2$ <> "") Then
                        If (Asc(Left$(h2$, 1)) >= 32) Then
                            h2$ = h2$ + " (" + Format(iLiefNr, "0") + ")"
                        End If
                    End If
                    h$ = h2$ + vbTab + CheckNullStr(ArtikelAdoRec!Beleg) + vbTab + Format(ArtikelAdoRec!BelegDatum, "DDMMYY") + vbTab
                    If (ArtikelAdoRec!RetMenge > 0) Then
                        iMenge = ArtikelAdoRec!lm - ArtikelAdoRec!RetMenge
                        If (iMenge < 0) Then
                            iMenge = 0
                        End If
                        h$ = h$ + Str$(iMenge) + vbTab + " (urspr.LM: " + Str$(ArtikelAdoRec!lm) + ")" + vbTab
                    Else
                        h$ = h$ + Str$(ArtikelAdoRec!lm) + vbTab + vbTab
                    End If
                    h$ = h$ + Format(ArtikelAdoRec!NNAEP, "0.00")
                    .AddItem h$
                    
                    ArtikelAdoRec.MoveNext
                Next k%
            End If
        Else
            FabsErrf% = nnek.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                nnek.GetRecord (FabsRecno& + 1)
                
                For k% = 0 To 4
                    If (LieferantenDbOk) Then
                        h2 = ""
                        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(nnek.LiefNr(k%))
                        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
                        If (LieferantenRec.RecordCount <> 0) Then
                            h2$ = Trim(CheckNullStr(LieferantenRec!kurz))
                        End If
                        LieferantenRec.Close
                    Else
                        Call lif.GetRecord(nnek.LiefNr(k%) + 1)
                        h2$ = Trim$(lif.kurz)
                    End If
                    If (h2$ <> "") Then
                        If (Asc(Left$(h2$, 1)) >= 32) Then
                            h2$ = h2$ + " (" + Format(nnek.LiefNr(k%), "0") + ")"
                        End If
                    End If
                    h$ = h2$ + vbTab + nnek.Beleg(k%) + vbTab + sDate(nnek.BelegDat(k%)) + vbTab + Str$(nnek.lm(k%))
                    .AddItem h$
                Next k%
            End If
        End If
        
        .row = 0
        .col = 0
        .ColSel = .Cols - 1
        .Visible = True
    End With
ElseIf (EditCol% = 4) Then
    lInd% = -1
    With frmEdit
        .Left = flxRetouren.Left + flxRetouren.ColPos(EditCol%) + 45
        .Left = .Left + Left + wpara.FrmBorderHeight
        .Top = flxRetouren.Top + flxRetouren.RowHeight(0)
        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxRetouren.ColWidth(EditCol%)
        .Height = flxRetouren.RowHeight(0) * 11
        If (para.Newline = 0) Then
            .Height = .Height + 90
        End If
    End With
    With frmEdit.lstEdit
        .Height = frmEdit.ScaleHeight
        frmEdit.Height = .Height
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        
        .Clear
        For i% = 1 To AnzLiefNamen
            h$ = LiefNamen$(i% - 1)
            .AddItem h$
        Next i%
        .Visible = True
        EditModus% = 1
    End With
Else
    With frmEdit
        .Left = flxRetouren.Left + flxRetouren.ColPos(EditCol%) + 45
        .Left = .Left + Left + wpara.FrmBorderHeight
        .Top = flxRetouren.Top + (flxRetouren.row - flxRetouren.TopRow + 1) * flxRetouren.RowHeight(0)
        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxRetouren.ColWidth(EditCol%)
        .Height = .txtEdit.Height
    End With
    With frmEdit.txtEdit
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        h2$ = flxRetouren.TextMatrix(flxRetouren.row, EditCol%)
        .Text = h2$
        .BackColor = vbWhite
        .Visible = True
    End With
    
    EditModus% = 0
    If (EditCol% = 5) Then
        EditModus% = 1
    ElseIf (EditCol% = 6) Then
        EditModus% = 10
    ElseIf (EditCol% = 8) Then  'verfall
        EditModus% = 5
    ElseIf (EditCol% = 9) Then
        EditModus% = 4
    End If
End If
    
frmEdit.Show 1
            
With flxRetouren
    aRow% = .row
    .row = 0
    .CellFontBold = False
    .row = aRow%

    If (EditErg%) Then
        If (EditCol% <= 6) And (BelegeDa%) Then
            For i% = 0 To 3
                .TextMatrix(.row, 4 + i%) = ""
                ind% = InStr(EditTxt$, vbTab)
                If (ind% > 0) Then
                    .TextMatrix(.row, 4 + i%) = Trim(Left$(EditTxt$, ind% - 1))
                    EditTxt$ = Mid$(EditTxt$, ind% + 1)
                End If
            Next i%
        Else
            .TextMatrix(.row, EditCol%) = EditTxt$
        End If
        If (EditCol% < 9) Then
            .col = .col + 1
        End If
    End If
End With

Call DefErrPop
End Sub

Sub SpeicherRetouren()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherRetouren")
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
Dim h$, Jetzt$, iLifDat$, RetourenZusatz$, pzn$
    
'''''''''''''''''
'If (OpenCreateWawiDB% = 0) Then
'    Call DefErrPop: Exit Sub
'End If
''''''''''''''''

With flxRetouren
    Jetzt$ = Format(Now, "DDMMYY") + Format(Val(Left$(Time$, 2)) * 100 + Val(Mid$(Time$, 4, 2)), "0000")
    For i% = .FixedRows To (.Rows - 1)
        pzn$ = .TextMatrix(i%, 0)
        
        RetourenZusatz$ = ""
        For j% = 0 To 4
            If (j% > 0) Then
                RetourenZusatz$ = RetourenZusatz$ + "@"
            End If
            RetourenZusatz$ = RetourenZusatz$ + .TextMatrix(i%, 5 + j%)
        Next j%
                
        h$ = .TextMatrix(i%, 4)
        ind% = InStr(h$, "(")
        If (ind% > 0) Then
            h$ = Mid$(h$, ind% + 1)
            iLifDat$ = Chr$(Val(Left$(h$, Len(h$) - 1))) + Jetzt$
            Call NeuerRetourenDS(pzn$, iLifDat$, RetourenZusatz$)
        End If
    Next i%
End With
'WawiDB.Close

Call DefErrPop
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_MouseDown")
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
    
If (Y <= wpara.NlCaptionY) Then
    ReleaseCapture
    SendMessage hWnd, WM_NCLBUTTONDOWN, HTCAPTION, 0&
End If

Call DefErrPop
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_MouseMove")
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
Dim c As Object

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is nlCommand) Then
        If (c.MouseOver) Then
            c.MouseOver = 0
        End If
    End If
Next
On Error GoTo DefErr

Call DefErrPop
End Sub

Private Sub Form_Resize()
If (para.Newline) And (Me.Visible) Then
    CurrentX = wpara.NlFlexBackY
    CurrentY = (wpara.NlCaptionY - TextHeight(Caption)) / 2
    ForeColor = vbBlack
    Me.Print Caption
End If
End Sub

Private Sub nlcmdOk_Click()
Call cmdOk_Click
End Sub

Private Sub nlcmdEsc_Click()
Call cmdEsc_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If (para.Newline) Then
    If (KeyAscii = 13) Then
        Call nlcmdOk_Click
    ElseIf (KeyAscii = 27) Then
        Call nlcmdEsc_Click
    End If
End If

End Sub

Private Sub picControlBox_Click(index As Integer)

If (index = 0) Then
    Me.WindowState = vbMinimized
ElseIf (index = 1) Then
    Me.WindowState = vbNormal
Else
    Unload Me
End If

End Sub




