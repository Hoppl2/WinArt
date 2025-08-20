VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmPoolTexte 
   AutoRedraw      =   -1  'True
   Caption         =   "Eingabe der neuen Hinweis-Texte"
   ClientHeight    =   3885
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5325
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3885
   ScaleWidth      =   5325
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   4080
      Picture         =   "PoolTexte.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   4320
      Picture         =   "PoolTexte.frx":00A9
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
      Index           =   2
      Left            =   4560
      Picture         =   "PoolTexte.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.CommandButton cmdEsc 
      Caption         =   "ESC"
      Height          =   450
      Left            =   2520
      TabIndex        =   3
      Top             =   2400
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.TextBox txtZusatz 
      BorderStyle     =   0  'Kein
      Height          =   255
      Index           =   0
      Left            =   0
      MaxLength       =   37
      TabIndex        =   0
      Tag             =   "0"
      Top             =   2400
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   495
      Left            =   1320
      TabIndex        =   2
      Top             =   2400
      Visible         =   0   'False
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid flxZusatz 
      Height          =   2280
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   4022
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLines       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   1320
      TabIndex        =   7
      Top             =   3000
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   2520
      TabIndex        =   8
      Top             =   3000
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
End
Attribute VB_Name = "frmPoolTexte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim ZusatzAnzTxt%

Private Const DefErrModul = "POOLTEXTE.FRM"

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
Dim i%, ind%
Dim h$, txt$

If (ActiveControl.Name = txtZusatz(0).Name) Then
    ind% = flxZusatz.row - 1
            
    With flxZusatz
        .TextMatrix(.row, 0) = txtZusatz(0).text
    
        If (Trim(ActiveControl.text) = "") Or (ind% >= (ZusatzAnzTxt% - 1)) Then
            If (para.Newline) Then
                nlcmdOk.SetFocus
            Else
                cmdOk.SetFocus
            End If
        ElseIf (.row < (.Rows - 1)) Then
            .row = .row + 1
            txtZusatz(0).Top = .Top + (.row - .TopRow + 1) * .RowHeight(1)
            If (para.Newline = 0) Then
                txtZusatz(0).Top = txtZusatz(0).Top + 45
            End If
            txtZusatz(0).text = .TextMatrix(.row, 0)
        End If
    End With
    With txtZusatz(0)
        .SelStart = 0
        .SelLength = Len(.text)
    End With
Else
    With flxZusatz
        For i% = 0 To (ZusatzAnzTxt% - 1)
            txt$ = Trim$(.TextMatrix(i% + 1, 0))
            Call CharToOem(txt$, txt$)
            arttext.zusatz(i%) = txt$
            PoolText = PoolText + txt$
        Next i%
    End With
    
    Unload Me
End If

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
Dim ind%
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

If (KeyCode = vbKeyDown) Then
    If (ActiveControl.Name = txtZusatz(0).Name) Then
        With flxZusatz
            .TextMatrix(.row, 0) = txtZusatz(0).text
            If (.row < (.Rows - 1)) Then
                .row = .row + 1
                txtZusatz(0).Top = .Top + (.row - .TopRow + 1) * .RowHeight(1)
                If (para.Newline = 0) Then
                    txtZusatz(0).Top = txtZusatz(0).Top + 45
                End If
                txtZusatz(0).text = .TextMatrix(.row, 0)
            End If
        End With
        With txtZusatz(0)
            .SelStart = 0
            .SelLength = Len(.text)
        End With
        KeyCode = 0
    End If
ElseIf (KeyCode = vbKeyUp) Then
    If (ActiveControl.Name = txtZusatz(0).Name) Then
        With flxZusatz
            .TextMatrix(.row, 0) = txtZusatz(0).text
            If (.row > .FixedRows) Then
                .row = .row - 1
                txtZusatz(0).Top = .Top + (.row - .TopRow + 1) * .RowHeight(1)
                If (para.Newline = 0) Then
                    txtZusatz(0).Top = txtZusatz(0).Top + 45
                End If
                txtZusatz(0).text = .TextMatrix(.row, 0)
            End If
        End With
        With txtZusatz(0)
            .SelStart = 0
            .SelLength = Len(.text)
        End With
        KeyCode = 0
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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim iAdd%, iAdd2%
Dim h$, h2$, FormStr$
Dim c As Control

PoolText$ = ""

Call wpara.InitFont(Me)

Font.Bold = False   ' True

With flxZusatz
    .Cols = 2
    .Rows = 2
    .FixedRows = 1
    .FixedCols = 0
    
    .Top = wpara.TitelY
    .Left = wpara.LinksX
    
    .FormatString = "<Zusatztext"
    .Rows = 1
    .SelectionMode = flexSelectionByRow
    
    .ColWidth(1) = 0
    .ColWidth(0) = TextWidth(String(26, "W"))
    ZusatzAnzTxt% = 5
    
    .Rows = ZusatzAnzTxt% + 1
    .Height = .RowHeight(0) * .Rows
    .Width = .ColWidth(0) + .ColWidth(1)
    If (para.Newline = 0) Then
        .Height = .Height + 90
        .Width = .Width + 90
    End If
    
End With

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = flxZusatz.Left + flxZusatz.Width + 2 * wpara.LinksX

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.ScaleWidth - .Width) / 2
    .Top = flxZusatz.Top + flxZusatz.Height + 150
End With

With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = cmdOk.Top
End With

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

flxZusatz.Visible = True

cmdOk.Default = True
cmdOk.Cancel = True
cmdOk.Visible = True

With txtZusatz(0)
    .Top = flxZusatz.Top + flxZusatz.RowHeight(1) + 45
    .Left = flxZusatz.Left + 45
    .Height = flxZusatz.RowHeight(1)
    .Width = flxZusatz.ColWidth(0)  ' flxZusatz.Width - 90
    .Visible = True
    .ZOrder 0
End With

With flxZusatz
'        .BackColor = vbWhite
'        .BackColorBkg = vbWhite
    .HighLight = flexHighlightNever
    .TopRow = .FixedRows
    .row = .FixedRows
    .col = 0
    .ColSel = .Cols - 1
    txtZusatz(0).text = .TextMatrix(1, 0)
End With
With txtZusatz(0)
    .SelStart = 0
    .SelLength = Len(.text)
    .MaxLength = 37
End With

cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

cmdOk.Cancel = False

cmdEsc.Cancel = True
cmdEsc.Visible = True

If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    With flxZusatz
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
    
    With txtZusatz(0)
        .Top = flxZusatz.Top + flxZusatz.RowHeight(1)
        .Left = flxZusatz.Left
        .Height = flxZusatz.RowHeight(1)
        .Width = flxZusatz.ColWidth(0)  ' flxZusatz.Width - 90
        .Visible = True
        .ZOrder 0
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
        .Top = flxZusatz.Top + flxZusatz.Height + 600 * wpara.FaktorY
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

    Me.Width = flxZusatz.Left + flxZusatz.Width + 600 * wpara.FaktorX
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + iAdd2

    nlcmdOk.Left = (Me.Width - (nlcmdOk.Width * 2 + 300)) / 2
    nlcmdEsc.Left = nlcmdOk.Left + nlcmdEsc.Width + 300

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
    With flxZusatz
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





