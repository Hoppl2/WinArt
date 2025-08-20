VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmnlArtPflegeParaEdit 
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
   Begin VB.CommandButton cmdF3 
      Caption         =   "&Anzeige (F3)"
      Height          =   450
      Left            =   120
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   3720
      Width           =   1200
   End
   Begin VB.CommandButton cmdF5 
      Caption         =   "&Zurück (F5)"
      Height          =   450
      Left            =   1680
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   3720
      Width           =   1200
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   5520
      Picture         =   "nlArtPflegeParaEdit.frx":0000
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
      Picture         =   "nlArtPflegeParaEdit.frx":00A9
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
      Picture         =   "nlArtPflegeParaEdit.frx":015D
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
      Left            =   3120
      TabIndex        =   1
      Top             =   3600
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxWinPflegeParaEdit 
      Height          =   1575
      Left            =   1680
      TabIndex        =   0
      Top             =   1440
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   2778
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
      Left            =   4800
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   3600
      Width           =   1200
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   4680
      TabIndex        =   6
      Top             =   4200
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   3480
      TabIndex        =   7
      Top             =   4200
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF5 
      Height          =   495
      Left            =   1920
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   4320
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   873
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF3 
      Height          =   375
      Left            =   360
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   4320
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lblWinPflegeParaEdit 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1200
      TabIndex        =   8
      Top             =   600
      Width           =   3360
   End
End
Attribute VB_Name = "frmnlArtPflegeParaEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim ParaEditStatus%
Dim ParaEditStartStatus%
Dim ParaEditAnzeigeModus%
        
'Dim MenuEbene%()
'Dim MenuName$()
'Dim MenuFeld$()
'Dim MenuLink$()
'Dim AnzMenu%


Private Const DefErrModul = "NLARTPFLEGEPARAEDIT.FRM"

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
Dim i%, j%, ParaId%, ind%
Dim h$, h2$

'If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
'    Unload Me
'ElseIf (ActiveControl.Name = flxWinPflegeParaEdit.Name) Then
    With flxWinPflegeParaEdit
        ParaId = Val(.TextMatrix(.row, 1))
        h = .TextMatrix(.row, 0)
        h2 = .TextMatrix(.row, 2)
    End With
    If (ParaEditStatus = 5) Then
        If (InStr(h, " >>") > 0) Then
            If (h2 <> "") Then
                h = AnalyseParaKey(ParaModus, AnzAnalysePara(ParaModus))
                If (h <> "") Then
                    h = h + ";"
                End If
                AnalyseParaKey(ParaModus, AnzAnalysePara(ParaModus)) = h + h2
            End If
        Else
            AnalyseParaId(ParaModus, AnzAnalysePara(ParaModus)) = FELD
            AnalyseParaName(ParaModus, AnzAnalysePara(ParaModus)) = h2
            AnzAnalysePara(ParaModus) = AnzAnalysePara(ParaModus) + 1
            
            Call NextParaEditStatus
            Call ZeigeAnalysePara
        End If
    ElseIf (ParaId = 99) Then
        Call KonvertAnalysePara(1)
        Unload Me
        Call DefErrPop: Exit Sub
    ElseIf (ParaId = 98) Then
        ParaEditStatus = 3
    ElseIf (ParaId = FELD) Then
        ParaEditStatus = 5
        ParaEditAnzeigeModus = 0
        AnalyseParaKey(ParaModus, AnzAnalysePara(ParaModus)) = ""
        ParaId = -1
    ElseIf (ParaId = WERT) Or (ParaId = VARWERT) Then
        If (UCase(h) = "HEUTE") Then
            ParaId = FELD
            h2 = "MAKRO01"
        Else
            h2 = EingabeWert(ParaId)
        End If
        If (h2 <> "") Then
            AnalyseParaId(ParaModus, AnzAnalysePara(ParaModus)) = ParaId
            AnalyseParaName(ParaModus, AnzAnalysePara(ParaModus)) = h2
            AnalyseParaKey(ParaModus, AnzAnalysePara(ParaModus)) = ""
            AnzAnalysePara(ParaModus) = AnzAnalysePara(ParaModus) + 1
            
            Call NextParaEditStatus
            Call ZeigeAnalysePara
        End If
    Else
        AnalyseParaId(ParaModus, AnzAnalysePara(ParaModus)) = ParaId
        
        ind = InStr(h, " ")
        If (ind > 0) Then
            h = Left(h, ind - 1)
        End If
        AnalyseParaName(ParaModus, AnzAnalysePara(ParaModus)) = h
        
        AnalyseParaKey(ParaModus, AnzAnalysePara(ParaModus)) = ""
        
        AnzAnalysePara(ParaModus) = AnzAnalysePara(ParaModus) + 1
        
        Call NextParaEditStatus
        Call ZeigeAnalysePara
    End If
    Call FlxWinParaEditBefuellen(ParaId)
'End If

Call DefErrPop
End Sub

Private Sub cmdF3_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF3_Click")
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
Dim ParaId%
        
ParaEditAnzeigeModus = (ParaEditAnzeigeModus + 1) Mod 2
AnalyseParaKey(ParaModus, AnzAnalysePara(ParaModus)) = ""
ParaId = -1
Call FlxWinParaEditBefuellen(ParaId)

Call DefErrPop
End Sub

Private Sub cmdF5_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF5_Click")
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
        
If (AnzAnalysePara(ParaModus) > 0) Then
'    If (ParaEditStatus = 5) Then
'        AnalyseParaKey(ParaModus, AnzAnalysePara(ParaModus)) = ""
'        Call FlxWinParaEditBefuellen
'    Else
        AnzAnalysePara(ParaModus) = AnzAnalysePara(ParaModus) - 1
        Call ZeigeAnalysePara
        Call GetParaEditStatus
        Call NextParaEditStatus
        Call FlxWinParaEditBefuellen
'    End If
End If

Call DefErrPop
End Sub

Private Sub flxWinPflegeParaEdit_DblClick()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxWinPflegeParaEdit_DblClick")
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

Private Sub flxWinPflegeParaEdit_KeyPress(KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxWinPflegeParaEdit_KeyPress")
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
Dim i%, gef%, erg%
Dim ch$, SearchLetter$
        
SearchLetter = UCase(Chr(KeyAscii))

gef% = -1
With flxWinPflegeParaEdit
    For i% = (.row + 1) To (.Rows - 1)
        ch$ = UCase(Left$(.TextMatrix(i%, 0), 1))
        If (ch$ = SearchLetter$) Then
            gef% = i%
            Exit For
        End If
    Next i%

    If (gef% < 0) Then
        For i% = 0 To (.row - 1)
            ch$ = UCase(Left$(.TextMatrix(i%, 0), 1))
            If (ch$ = SearchLetter$) Then
                gef% = i%
                Exit For
            End If
        Next i%
    End If

    If (gef% >= 0) Then
        .row = gef%
        .col = 0
        .ColSel = .Cols - 1

        If (.row < .TopRow) Then
            .TopRow = .row
        Else
            If (.row >= (.TopRow + 11 - 1)) Then
                .TopRow = .row
            End If
        End If
    End If
End With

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
    ElseIf (KeyCode = vbKeyBack) Then
        nlcmdF5.Value = 1
    End If
End If

If (para.Newline) Then
    If (KeyCode = vbKeyF3) Then
        nlcmdF3.Value = True
    ElseIf (KeyCode = vbKeyF5) Then
        nlcmdF5.Value = True
    End If
Else
    If (KeyCode = vbKeyF3) Then
        nlcmdF3.Value = True
    ElseIf (KeyCode = vbKeyF5) Then
        cmdF5.Value = True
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

With frmAction
    Me.Caption = Mid(.lblAuswahl(ParaModus).Caption, 2) + "  " + Left(.cboAuswahl(ParaModus).Text, 30)
End With

With lblWinPflegeParaEdit
    .Caption = String(90, "X")
End With
Call wpara.InitFont(Me)

With lblWinPflegeParaEdit
    .Top = wpara.TitelY
    .Left = wpara.LinksX
    .Height = 3 * .Height
End With
With flxWinPflegeParaEdit
    .Cols = 3
    .Rows = 1
    .FixedRows = 0
    .FormatString = ""
    .Rows = 1
        
    Font.Bold = True
    .ColWidth(0) = TextWidth(String(30, "X"))
    .ColWidth(1) = 0
    .ColWidth(2) = 0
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
    
'    Call FlxWinParaBefuellen

    .Top = lblWinPflegeParaEdit.Top + lblWinPflegeParaEdit.Height + 900
    .Left = lblWinPflegeParaEdit.Left + (lblWinPflegeParaEdit.Width - .Width) / 2
    .Height = 11 * .RowHeight(0)
    If (para.Newline = 0) Then
        .Height = .Height + 90
    End If

    .SelectionMode = flexSelectionByRow
End With
    

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)

Me.Width = lblWinPflegeParaEdit.Left + lblWinPflegeParaEdit.Width + 2 * wpara.LinksX

With cmdEsc
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = flxWinPflegeParaEdit.Top + flxWinPflegeParaEdit.Height + 150 * wpara.BildFaktor
    .Left = lblWinPflegeParaEdit.Left + lblWinPflegeParaEdit.Width - .Width
End With
With cmdOk
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = cmdEsc.Top
    .Left = cmdEsc.Left - .Width - 150
End With

With cmdF3
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = lblWinPflegeParaEdit.Left
    .Visible = False
End With
With cmdF5
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = cmdF3.Left + cmdF3.Width + 150
    .Visible = True
End With

Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY% + 90 + wpara.FrmCaptionHeight

If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    With lblWinPflegeParaEdit
        .Left = .Left + iAdd
        .Top = .Top + iAdd
    End With
    With flxWinPflegeParaEdit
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
'        .Left = 2 * iAdd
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
        .Top = flxWinPflegeParaEdit.Top + flxWinPflegeParaEdit.Height + 600 * wpara.FaktorY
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

    With nlcmdF3
        .Init
        .Left = lblWinPflegeParaEdit.Left
        .Top = nlcmdOk.Top
        .Caption = cmdF3.Caption
        .TabIndex = cmdF3.TabIndex
        .Enabled = cmdF3.Enabled
        .Visible = False
        .AutoSize = True
    End With
    cmdF3.Visible = False

    With nlcmdF5
        .Init
        .Left = nlcmdF3.Left + nlcmdF3.Width + 150
        .Top = nlcmdOk.Top
        .Caption = cmdF5.Caption
        .TabIndex = cmdF5.TabIndex
        .Enabled = cmdF5.Enabled
        .Visible = True
        .AutoSize = True
    End With
    cmdF5.Visible = False

    Me.Width = lblWinPflegeParaEdit.Left + lblWinPflegeParaEdit.Width + 600 * wpara.FaktorX
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + iAdd2

'    nlcmdOk.Left = (Me.Width - (nlcmdOk.Width * 2 + 300)) / 2
'    nlcmdEsc.Left = nlcmdOk.Left + nlcmdEsc.Width + 300
    nlcmdEsc.Left = lblWinPflegeParaEdit.Left + lblWinPflegeParaEdit.Width - nlcmdEsc.Width
    nlcmdOk.Left = nlcmdEsc.Left - nlcmdOk.Width - 150

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
    With lblWinPflegeParaEdit
        RoundRect hdc, (.Left - iAdd) / Screen.TwipsPerPixelX, (.Top - iAdd) / Screen.TwipsPerPixelY, (.Left + .Width + iAdd) / Screen.TwipsPerPixelX, (.Top + .Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
    End With
    With flxWinPflegeParaEdit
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

'Call FelderMenü("Artikel")

Call KonvertAnalysePara
Call ZeigeAnalysePara
Call GetParaEditStatus
Call NextParaEditStatus
Call FlxWinParaEditBefuellen

Call DefErrPop
End Sub
    
Private Sub flxWinPflegeParaEdit_RowColChange()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxWinPflegeParaEdit_RowColChange")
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

With flxWinPflegeParaEdit
'    If (.Visible) Then
'        If (.col < 4) Then
'            .col = 4
'        ElseIf (.col > 9) Then
'            .col = 9
'        End If
'    End If
End With

Call DefErrPop
End Sub

Private Sub FlxWinParaEditBefuellen(Optional ParaId% = -1)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FlxWinParaEditBefuellen")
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
Dim i%, j%, k%, abl%, BelegeDa%, iLiefNr%, iMenge%, ind%, AnzKlammer%, VOP%, ParaId2%, SollEbene%, ok%
Dim ch$, h$, h2$, pzn$, sBool$, sVergleich$, sAuswahlPara$, SollMenuName$

AnzKlammer% = 0
VOP% = 0
For i = 0 To (AnzAnalysePara(ParaModus) - 1)
    ParaId2 = AnalyseParaId(ParaModus, i)
    If (ParaId2 = KLAMMERAUF) Then
        AnzKlammer% = AnzKlammer% + 1
    ElseIf (ParaId2 = KLAMMERZU) Then
        AnzKlammer% = AnzKlammer% - 1
    ElseIf (ParaId2 >= GLEICH) And (ParaId2 <= ENTSPRICHT) Then
        VOP = True
    End If
Next i%
If (ParaModus = 1) Then
    VOP = True
End If

With flxWinPflegeParaEdit
    .Redraw = False
    .Rows = 0

    If (ParaEditStatus = 0) Then
        If (ParaModus = 0) Then
            .AddItem "UND" + vbTab + CStr(UND)
            .AddItem "ODER" + vbTab + CStr(ODER)
        Else
            .AddItem "   " + vbTab + CStr(STD)
            .AddItem "SUM" + vbTab + CStr(SUM)
            .AddItem "AVG" + vbTab + CStr(AVG)
        End If
    ElseIf (ParaEditStatus = 1) Then
        .AddItem "Dateifeld" + vbTab + CStr(FELD)
        .AddItem "Eingabe (Zahl, Text)" + vbTab + CStr(WERT)
        .AddItem "Variabler Wert" + vbTab + CStr(VARWERT)
        If (AuswertungsModus = TYP_DATUM) Then
            .AddItem "Heute" + vbTab + CStr(VARWERT)
        End If
        .AddItem "( ... Klammer auf" + vbTab + CStr(KLAMMERAUF)
    ElseIf (ParaEditStatus = 2) Then
        If (AnzKlammer% > 0) Then
            .AddItem ") ... Klammer zu" + vbTab + CStr(KLAMMERZU)
        ElseIf (VOP) Then
            .AddItem "Erfassung beenden" + vbTab + CStr(99)
        Else
            .AddItem "Weiter" + vbTab + CStr(98)
        End If
        If (AuswertungsModus = TYP_DATUM) Then
            .AddItem "+(Tage)" + vbTab + Str$(PARA_PlusTage)
            .AddItem "+(Monate)" + vbTab + Str$(PARA_PlusMonate)
            .AddItem "+(Jahre)" + vbTab + Str$(PARA_PlusJahre)
            .AddItem "-(Tage)" + vbTab + Str$(PARA_MinusTage)
            .AddItem "-(Monate)" + vbTab + Str$(PARA_MinusMonate)
            .AddItem "-(Jahre)" + vbTab + Str$(PARA_MinusJahre)
        Else
            .AddItem "+ Plus" + vbTab + CStr(PLUS)
            .AddItem "- Minus" + vbTab + CStr(MINUS)
            .AddItem "x Mal" + vbTab + CStr(MAL)
            .AddItem "% Dividiert" + vbTab + CStr(DIV)
        End If
    ElseIf (ParaEditStatus = 3) Then
        .AddItem "= Gleich" + vbTab + CStr(GLEICH)
        .AddItem "> Größer als" + vbTab + CStr(GROESSER)
        .AddItem "< Kleiner als" + vbTab + CStr(KLEINER)
        .AddItem "<> Ungleich" + vbTab + CStr(UNGLEICH)
        .AddItem "<= Kleiner oder gleich" + vbTab + CStr(KLEINERGLEICH)
        .AddItem ">= Größer oder gleich" + vbTab + CStr(GROESSERGLEICH)
        If (AuswertungsModus = TYP_CHAR) Then
            .AddItem "Enthält" + vbTab + CStr(ENTHAELT)
            .AddItem "Enthält nicht" + vbTab + CStr(ENTHAELTNICHT)
            .AddItem "Entspricht" + vbTab + CStr(ENTSPRICHT)
        End If
    ElseIf (ParaEditStatus = 5) Then
        If (ParaId < 0) Then
            ok = 0
            If (ProgrammTyp = 1) Then
                SollMenuName = "KUNDEN"
            ElseIf (ProgrammTyp = 3) Then
                SollMenuName = "VERKAUF"
            Else
                SollMenuName = "ARTIKEL"
            End If
            If (ParaEditAnzeigeModus = 0) Then
                For i = 0 To (AnzMenu - 1)
                    If (ok) Then
                        If (MenuEbene(i) = 1) Then
                            h = MenuName(i)
                            If (MenuFeld(i) = "") Or (MenuLink(i) <> "") Then
                                h = h + "   >>"
                            End If
                            .AddItem h + vbTab + CStr(i) + vbTab + MenuFeld(i)
                        ElseIf (MenuEbene(i) = 0) And (flxWinPflegeParaEdit.Rows > 0) Then
                            Exit For
                        End If
                    Else
                        If (MenuEbene(i) = 0) And (UCase(MenuName(i)) = SollMenuName) Then
                            ok = True
                        End If
                    End If
                Next i
            Else
                For j = 0 To (AnzFelder - 1)
                    h = FeldName(j)
                    If (h <> "") Then
                        ind = InStr(h, ".")
                        If (ind > 0) Then
                            h = Left(h, ind - 1)
                        End If
                        .AddItem FeldAuswahl(j) + " (" + h + ")" + vbTab + CStr(j) + vbTab + FeldName(j)
                    End If
                Next j
                .row = 0
                .col = 0
                .RowSel = .Rows - 1
                .ColSel = .col
                .Sort = 5
            End If
        Else
            If (MenuLink(ParaId) <> "") Then
                ok = 0
                SollEbene = 1
                For i = 0 To (AnzMenu - 1)
                    If (ok) Then
                        If (MenuEbene(i) = 0) Then
                            Exit For
                        ElseIf (MenuEbene(i) = SollEbene) Then
                            h = MenuName(i)
                            If (MenuFeld(i) = "") Or (MenuLink(i) <> "") Then
                                h = h + "   >>"
                            End If
                            .AddItem h + vbTab + CStr(i) + vbTab + MenuFeld(i)
                        End If
                    ElseIf (MenuEbene(i) = 0) And (UCase(MenuLink(ParaId)) = UCase(MenuLink(i))) Then
                        ok = True
                    End If
                Next i
            Else
                SollEbene = MenuEbene(ParaId) + 1
                For i = (ParaId + 1) To (AnzMenu - 1)
                    If (MenuEbene(i) < SollEbene) Then
                        Exit For
                    ElseIf (MenuEbene(i) = SollEbene) Then
                        h = MenuName(i)
                        If (MenuFeld(i) = "") Or (MenuLink(i) <> "") Then
                            h = h + "   >>"
                        End If
                        .AddItem h + vbTab + CStr(i) + vbTab + MenuFeld(i)
                    End If
                Next i
            End If
        End If
    End If
    .Redraw = True
    
    .ColAlignment(0) = flexAlignLeftCenter
    .row = 0
    If (.Visible) Then
        .SetFocus
    End If
End With

nlcmdF3.Visible = (ParaEditStatus = 5)

Call DefErrPop
End Sub

'Sub EditSatz()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("EditSatz")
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
'Dim i%, k%, ind%, lInd%, rInd%, EditCol%, aRow%, m%, aMeng%, iKalk%, mw%, aufschl%, aCol%, iKalkModus%
'Dim PkInd%, BelegeDa%, iLiefNr%, iMenge%
'Dim KalkAvp#, Aep#, avp#, WERT#
'Dim KalkText$, Col1$, errtxt$
'Dim h$, h2$, pzn$
'
'EditCol% = flxRetouren.col
'
'With flxRetouren
''    If (EditCol% <> 8) And (.TextMatrix(.row, 5) = "") Then
''        Call DefErrPop: Exit Sub
''    End If
'    pzn$ = .TextMatrix(.row, 0)
'    BelegeDa% = (.TextMatrix(.row, 10) <> "")
'End With
'
'With flxRetouren
'    aRow% = .row
'    .row = 0
'    .CellFontBold = True
'    .row = aRow%
'End With
'
'Load frmEdit
'
'If (EditCol% <= 6) And (BelegeDa%) Then
'    With frmEdit
'        .Left = flxRetouren.Left + flxRetouren.ColPos(4)
'        .Left = .Left + Left + wpara.FrmBorderHeight
'        If (para.Newline = 0) Then
'            .Left = .Left + 45
'        End If
'        .Top = flxRetouren.Top + (flxRetouren.row - flxRetouren.TopRow + 1) * flxRetouren.RowHeight(0)
'        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
'        .Width = flxRetouren.ColPos(8) - flxRetouren.ColPos(4)
'        .Height = flxRetouren.RowHeight(0) * 5
'        If (para.Newline = 0) Then
'            .Height = .Height + 90
'        End If
'    End With
'    With frmEdit.flxEdit
'        .Height = frmEdit.ScaleHeight
'        frmEdit.Height = .Height
'        .Width = frmEdit.ScaleWidth
'        .ScrollBars = flexScrollBarNone
'        .Left = 0
'        .Top = 0
'
'        .Rows = 0
'        .Cols = 4
'
'        For i% = 0 To 3
'            .ColWidth(i%) = flxRetouren.ColWidth(4 + i%)
'            .ColAlignment(i%) = flexAlignLeftCenter
'        Next i%
'
'
'        If (ArtikelDbOk) Then
'            SQLStr$ = "SELECT * FROM LIEFERUNGEN WHERE PZN = " + pzn
'            SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
'            FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr, 0)
'            If (FabsErrf% = 0) Then
'                For k% = 0 To 4
'                    If (ArtikelAdoRec.EOF) Then
'                        Exit For
'                    End If
'
'                    iLiefNr = CheckNullLong(ArtikelAdoRec!LiefNr)
'                    If (LieferantenDbOk) Then
'                        h2 = ""
'                        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(iLiefNr)
'                        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'                        If (LieferantenRec.RecordCount <> 0) Then
'                            h2$ = Trim(CheckNullStr(LieferantenRec!kurz))
'                        End If
'                        LieferantenRec.Close
'                    Else
'                        Call lif.GetRecord(iLiefNr + 1)
'                        h$ = lif.kurz
'                        h$ = Trim$(h$)
'                    End If
'                    If (h2$ <> "") Then
'                        If (Asc(Left$(h2$, 1)) >= 32) Then
'                            h2$ = h2$ + " (" + Format(iLiefNr, "0") + ")"
'                        End If
'                    End If
'                    h$ = h2$ + vbTab + CheckNullStr(ArtikelAdoRec!Beleg) + vbTab + Format(ArtikelAdoRec!BelegDatum, "DDMMYY") + vbTab
'                    If (ArtikelAdoRec!RetMenge > 0) Then
'                        iMenge = ArtikelAdoRec!lm - ArtikelAdoRec!RetMenge
'                        If (iMenge < 0) Then
'                            iMenge = 0
'                        End If
'                        h$ = h$ + Str$(iMenge) + vbTab + " (urspr.LM: " + Str$(ArtikelAdoRec!lm) + ")" + vbTab
'                    Else
'                        h$ = h$ + Str$(ArtikelAdoRec!lm) + vbTab + vbTab
'                    End If
'                    h$ = h$ + Format(ArtikelAdoRec!NNAEP, "0.00")
'                    .AddItem h$
'
'                    ArtikelAdoRec.MoveNext
'                Next k%
'            End If
'        Else
'            FabsErrf% = nnek.IndexSearch(0, pzn$, FabsRecno&)
'            If (FabsErrf% = 0) Then
'                nnek.GetRecord (FabsRecno& + 1)
'
'                For k% = 0 To 4
'                    If (LieferantenDbOk) Then
'                        h2 = ""
'                        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(nnek.LiefNr(k%))
'                        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'                        If (LieferantenRec.RecordCount <> 0) Then
'                            h2$ = Trim(CheckNullStr(LieferantenRec!kurz))
'                        End If
'                        LieferantenRec.Close
'                    Else
'                        Call lif.GetRecord(nnek.LiefNr(k%) + 1)
'                        h2$ = Trim$(lif.kurz)
'                    End If
'                    If (h2$ <> "") Then
'                        If (Asc(Left$(h2$, 1)) >= 32) Then
'                            h2$ = h2$ + " (" + Format(nnek.LiefNr(k%), "0") + ")"
'                        End If
'                    End If
'                    h$ = h2$ + vbTab + nnek.Beleg(k%) + vbTab + sDate(nnek.BelegDat(k%)) + vbTab + Str$(nnek.lm(k%))
'                    .AddItem h$
'                Next k%
'            End If
'        End If
'
'        .row = 0
'        .col = 0
'        .ColSel = .Cols - 1
'        .Visible = True
'    End With
'ElseIf (EditCol% = 4) Then
'    lInd% = -1
'    With frmEdit
'        .Left = flxRetouren.Left + flxRetouren.ColPos(EditCol%) + 45
'        .Left = .Left + Left + wpara.FrmBorderHeight
'        .Top = flxRetouren.Top + flxRetouren.RowHeight(0)
'        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
'        .Width = flxRetouren.ColWidth(EditCol%)
'        .Height = flxRetouren.RowHeight(0) * 11
'        If (para.Newline = 0) Then
'            .Height = .Height + 90
'        End If
'    End With
'    With frmEdit.lstEdit
'        .Height = frmEdit.ScaleHeight
'        frmEdit.Height = .Height
'        .Width = frmEdit.ScaleWidth
'        .Left = 0
'        .Top = 0
'
'        .Clear
'        For i% = 1 To AnzLiefNamen
'            h$ = LiefNamen$(i% - 1)
'            .AddItem h$
'        Next i%
'        .Visible = True
'        EditModus% = 1
'    End With
'Else
'    With frmEdit
'        .Left = flxRetouren.Left + flxRetouren.ColPos(EditCol%) + 45
'        .Left = .Left + Left + wpara.FrmBorderHeight
'        .Top = flxRetouren.Top + (flxRetouren.row - flxRetouren.TopRow + 1) * flxRetouren.RowHeight(0)
'        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
'        .Width = flxRetouren.ColWidth(EditCol%)
'        .Height = .txtEdit.Height
'    End With
'    With frmEdit.txtEdit
'        .Width = frmEdit.ScaleWidth
'        .Left = 0
'        .Top = 0
'        h2$ = flxRetouren.TextMatrix(flxRetouren.row, EditCol%)
'        .text = h2$
'        .BackColor = vbWhite
'        .Visible = True
'    End With
'
'    EditModus% = 0
'    If (EditCol% = 5) Then
'        EditModus% = 1
'    ElseIf (EditCol% = 6) Then
'        EditModus% = 10
'    ElseIf (EditCol% = 8) Then  'verfall
'        EditModus% = 5
'    ElseIf (EditCol% = 9) Then
'        EditModus% = 4
'    End If
'End If
'
'frmEdit.Show 1
'
'With flxRetouren
'    aRow% = .row
'    .row = 0
'    .CellFontBold = False
'    .row = aRow%
'
'    If (EditErg%) Then
'        If (EditCol% <= 6) And (BelegeDa%) Then
'            For i% = 0 To 3
'                .TextMatrix(.row, 4 + i%) = ""
'                ind% = InStr(EditTxt$, vbTab)
'                If (ind% > 0) Then
'                    .TextMatrix(.row, 4 + i%) = Trim(Left$(EditTxt$, ind% - 1))
'                    EditTxt$ = Mid$(EditTxt$, ind% + 1)
'                End If
'            Next i%
'        Else
'            .TextMatrix(.row, EditCol%) = EditTxt$
'        End If
'        If (EditCol% < 9) Then
'            .col = .col + 1
'        End If
'    End If
'End With
'
'Call DefErrPop
'End Sub
'
'Sub SpeicherRetouren()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SpeicherRetouren")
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
'Dim i%, j%, ind%
'Dim h$, Jetzt$, iLifDat$, RetourenZusatz$, pzn$
'
''''''''''''''''''
''If (OpenCreateWawiDB% = 0) Then
''    Call DefErrPop: Exit Sub
''End If
'''''''''''''''''
'
'With flxRetouren
'    Jetzt$ = Format(Now, "DDMMYY") + Format(Val(Left$(Time$, 2)) * 100 + Val(Mid$(Time$, 4, 2)), "0000")
'    For i% = .FixedRows To (.Rows - 1)
'        pzn$ = .TextMatrix(i%, 0)
'
'        RetourenZusatz$ = ""
'        For j% = 0 To 4
'            If (j% > 0) Then
'                RetourenZusatz$ = RetourenZusatz$ + "@"
'            End If
'            RetourenZusatz$ = RetourenZusatz$ + .TextMatrix(i%, 5 + j%)
'        Next j%
'
'        h$ = .TextMatrix(i%, 4)
'        ind% = InStr(h$, "(")
'        If (ind% > 0) Then
'            h$ = Mid$(h$, ind% + 1)
'            iLifDat$ = Chr$(Val(Left$(h$, Len(h$) - 1))) + Jetzt$
'            Call NeuerRetourenDS(pzn$, iLifDat$, RetourenZusatz$)
'        End If
'    Next i%
'End With
''WawiDB.Close
'
'Call DefErrPop
'End Sub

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

Private Sub nlcmdF3_Click()
Call cmdF3_Click
End Sub

Private Sub nlcmdF5_Click()
Call cmdF5_Click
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


'Sub HoleListenDefinition(ListenNr%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("HoleListenDefinition")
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
'Dim i%, j%, ind%, iVal%, iListenNr%
'Dim l&
'Dim h$, h2$, sKey$, sSection$, IniName$
'
'iListenNr% = ListenNr%
'If (ListenNr% <= 100) Then
'    IniName$ = WINPFLEG_OP
'Else
'    IniName$ = WINPFLEG_APO
'    iListenNr% = iListenNr% - 300
'End If
'
'sSection$ = Format(iListenNr%, "000")
'
'h$ = Space$(100)
'l& = GetPrivateProfileString(sSection$, "Name", h$, h$, 101, IniName$)
'h$ = Trim$(Left$(h$, l&))
'AktListenName$ = h$
'
'AnzAuswahlPara = 0
''For i% = 1 To 7
'For i% = 1 To 50
'    h$ = Space$(100)
'    sKey$ = "Feld" + Format(i%, "00")
'    l& = GetPrivateProfileString(sSection$, sKey$, h$, h$, 101, IniName$)
'    If (Trim(h$) = "") Then
'        Exit For
'    End If
'
'    ind% = InStr(h$, ";")
'    If (ind% = 0) Then
'        Exit For
'    End If
'
''    If (Right$(h$, 1) <> ",") Then
''        h$ = h$ + ";"
''    End If
''
''    For j% = 0 To 5
''        ind% = InStr(h$, ";")
''        If (ind% = 0) Then
''            Exit For
''        End If
''
''        AuswahlPara$((i% - 1) * 6 + j%) = Left$(h$, ind% - 1)
''        h$ = Mid$(h$, ind% + 1)
''    Next j%
'    AuswahlParaInd(i) = Val(Left(h, ind - 1))
'    h = Trim(Mid(h, ind + 1))
'    If (Right(h, 1) = Chr(0)) Then
'        h = Left(h, Len(h) - 1)
'    End If
'    AuswahlParaName(i) = h
'
'    AnzAuswahlPara = i + 1
'Next i%
'
'Call DefErrPop
'End Sub


Sub KonvertAnalysePara(Optional iModus% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KonvertAnalysePara")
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
Dim i%, j%, ind%, ind2%, iVal%, iListenNr%
Dim l&
Dim h$, h2$, sKey$, sSection$, IniName$
    
If (iModus = 0) Then
    ParaEditStartStatus = 0
    If (ParaModus = 0) And (Left(sArtPflegeParaEdit, 1) = "1") Then
        ParaEditStartStatus = 1
    End If
    ParaEditStatus = ParaEditStartStatus
    
    h = Mid(sArtPflegeParaEdit, 2)
    AnzAnalysePara(ParaModus) = 0
    For i% = 1 To 50
        ind = InStr(h, "°")
        If (ind > 0) Then
            h2 = Left(h, ind - 1)
        
            ind2% = InStr(h2$, ";")
            If (ind2% = 0) Then
                Exit For
            End If
            
            AnalyseParaId(ParaModus, i - 1) = Val(Left(h2, ind2 - 1))
            AnalyseParaKey(ParaModus, i - 1) = ""
            h2 = Trim(Mid(h2, ind2 + 1))
            If (Right(h2, 1) = Chr(0)) Then
                h2 = Left(h2, Len(h2) - 1)
            End If
            ind2% = InStr(h2$, ";")
            If (ind2% = 0) Then
                AnalyseParaName(ParaModus, i - 1) = h2
            Else
                AnalyseParaName(ParaModus, i - 1) = Trim(Left(h2, ind2 - 1))
                AnalyseParaKey(ParaModus, i - 1) = Trim(Mid(h2, ind2 + 1))
            End If
            
            AnzAnalysePara(ParaModus) = i
            
            h = Mid(h, ind + 1)
        Else
            Exit For
        End If
    Next i
    sArtPflegeParaEdit = ""
Else
    h = ""
'    sAuswahlPara = CStr(ODER) + ";ODER°"
    For i = 0 To (AnzAnalysePara(ParaModus) - 1)
'        If (AuswahlParaInd(i) = UND) Or (AuswahlParaInd(i) = ODER) Then
'            sAuswahlPara = ""
'        End If
        h = h + Str(AnalyseParaId(ParaModus, i)) + ";" + AnalyseParaName(ParaModus, i)
        If (AnalyseParaKey(ParaModus, i) <> "") Then
            h = h + ";" + AnalyseParaKey(ParaModus, i)
        End If
        h = h + "°"
    Next i
    sArtPflegeParaEdit = h
End If

Call DefErrPop
End Sub

Sub ZeigeAnalysePara()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeAnalysePara")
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
Dim i%, j%, ParaId%
Dim ret$, h$

ret = ""
AuswertungsModus = TYP_GANZ
For i = 0 To (AnzAnalysePara(ParaModus) - 1)
    ParaId = AnalyseParaId(ParaModus, i)
    If (ParaId = FELD) Then
        h = AnalyseParaName(ParaModus, i)
        For j = 0 To (AnzFelder - 1)
            If (FeldName(j) = h) Then
                AuswertungsModus = FeldTyp(j)
                Exit For
            End If
        Next j
    End If
    
    h = AnzeigeParaName(AnalyseParaName(ParaModus, i))
    If (AnalyseParaKey(ParaModus, i) <> "") Then
        h = AnzeigeParaName(AnalyseParaKey(ParaModus, i)) + "/" + h
    End If
    ret = ret + " " + h
Next i
lblWinPflegeParaEdit.Caption = ret

Call DefErrPop
End Sub

Sub GetParaEditStatus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetParaEditStatus")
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
Dim i%, ParaId%
Dim ret$

ParaEditStatus = ParaEditStartStatus
If (AnzAnalysePara(ParaModus) > 0) Then
    ParaId = AnalyseParaId(ParaModus, AnzAnalysePara(ParaModus) - 1)
    If (ParaId = FELD) Or (ParaId = WERT) Or (ParaId = VARWERT) Or (ParaId = KLAMMERAUF) Then
        ParaEditStatus = 1
    ElseIf (ParaId >= GLEICH) And (ParaId <= ENTSPRICHT) Then
        ParaEditStatus = 3
    ElseIf (ParaId >= MAL) And (ParaId <= MINUS) Then
        ParaEditStatus = 2
    ElseIf (ParaId = KLAMMERZU) Then
        ParaEditStatus = 2
    End If
End If

Call DefErrPop
End Sub

Sub NextParaEditStatus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NextParaEditStatus")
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
Dim i%, ParaInd%
Dim ret$

ParaEditStatus = 1
If (AnzAnalysePara(ParaModus) > 0) Then
    ParaInd = AnalyseParaId(ParaModus, AnzAnalysePara(ParaModus) - 1)
    If (ParaInd = FELD) Or (ParaInd = WERT) Or (ParaInd = VARWERT) Then
        ParaEditStatus = 2
'    ElseIf (ParaInd >= GLEICH) And (ParaInd <= ENTSPRICHT) Then
'        ParaEditStatus = 0
'    ElseIf (ParaInd >= MAL) And (ParaInd <= MINUS) Then
'        ParaEditStatus = 0
    ElseIf (ParaInd = KLAMMERZU) Then
        ParaEditStatus = 2
    End If
Else
    ParaEditStatus = ParaEditStartStatus
End If

Call DefErrPop
End Sub

Function EingabeWert$(ParaId%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EingabeWert$")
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
Dim s$

If (ParaId = WERT) Then
    s$ = Trim(MyInputBox("Eingabe (Text,Zahl,Datum TTMMYYYY)", "Eingabe eines Fix-Wertes", ""))
Else
    s$ = Trim(MyInputBox("Bezeichnung des variablen Wertes:", "Definition eines Variablen Wertes", ""))
End If
EingabeWert = s$

Call DefErrPop
End Function

