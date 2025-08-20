VERSION 5.00
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmArtPflegeSuche 
   AutoRedraw      =   -1  'True
   Caption         =   "Suche in der Liste nach"
   ClientHeight    =   3450
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5790
   Icon            =   "ArtPflegeSuche.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3450
   ScaleWidth      =   5790
   StartUpPosition =   3  'Windows-Standard
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   5280
      Picture         =   "ArtPflegeSuche.frx":030A
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   5040
      Picture         =   "ArtPflegeSuche.frx":03C3
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   4800
      Picture         =   "ArtPflegeSuche.frx":0477
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.ComboBox cboSuche 
      Height          =   315
      Index           =   0
      Left            =   3840
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   3
      Top             =   960
      Width           =   1335
   End
   Begin VB.TextBox txtSuche 
      Height          =   375
      Index           =   0
      Left            =   3600
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3240
      TabIndex        =   5
      Top             =   2160
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&Suche starten"
      Default         =   -1  'True
      Height          =   450
      Left            =   1560
      TabIndex        =   4
      Top             =   2160
      Width           =   1200
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   3240
      TabIndex        =   9
      Top             =   2760
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   2040
      TabIndex        =   10
      Top             =   2760
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lblSuche 
      Caption         =   "Suche &innerhalb"
      Height          =   375
      Index           =   1
      Left            =   480
      TabIndex        =   2
      Top             =   840
      Width           =   2655
   End
   Begin VB.Label lblSuche 
      Caption         =   "&Suchbegriff"
      Height          =   375
      Index           =   0
      Left            =   720
      TabIndex        =   0
      Top             =   120
      Width           =   2655
   End
End
Attribute VB_Name = "frmArtPflegeSuche"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Private Const DefErrModul = "ARTPFLEGESUCHE.FRM"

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
Dim i%, SuchModus%
Dim h$

If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    h$ = cboSuche(0).text
    SuchModus% = Val(Right$(h$, 1))
    
    h$ = Trim(Left$(h$, Len(h$) - 5))
    SuchSpalte% = Val(Right$(h$, 3))
    
    h$ = UCase(Trim(txtSuche(0).text))
    If (SuchModus% = 2) Then
        If (iDate(h$) = 0) Then
            Call MessageBox("Bitte ein gültiges Datum eingeben!", vbCritical)
            txtSuche(0).SetFocus
            Call DefErrPop: Exit Sub
        End If
    End If
    SuchBegriff$ = h$
    
    Unload Me
Else
    MySendKeys "{TAB}", True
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
Dim i%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, X%, iJahr%, lInd%
Dim wi%, MaxWi%, yDiff%
Dim iAdd%, iAdd2%
Dim sp&
Dim h$, h2$, ch$
Dim c As Control

Call wpara.InitFont(Me)

Call InitTextControls

Font.Bold = False   ' True

yDiff% = (txtSuche(0).Height - lblSuche(0).Height) / 2

MaxWi% = 0
For i% = 0 To 1
    lblSuche(i%).Left = wpara.LinksX
    wi% = lblSuche(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%

lblSuche(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblSuche(i%).Top = lblSuche(i% - 1).Top + lblSuche(i% - 1).Height + 210
Next i%

With txtSuche(0)
    .Left = lblSuche(0).Left + MaxWi%
    .Top = lblSuche(0).Top - yDiff%
End With
    
With cboSuche(0)
    .Left = txtSuche(0).Left
    .Top = lblSuche(1).Top - yDiff%
    .Width = txtSuche(0).Width
End With
    
With cmdOk
    If (SuchBegriff$ = "") Then
        .Caption = "&Suche starten"
    Else
        .Caption = " Weiter&suchen"
    End If
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
End With
With cmdEsc
    .Width = cmdOk.Width
    .Height = wpara.ButtonY
    .Top = cboSuche(0).Top + cboSuche(0).Height + 300
End With
With cmdOk
    .Left = cmdEsc.Left
    .Top = cmdEsc.Top
End With

Me.Width = cboSuche(0).Left + cboSuche(0).Width + 2 * wpara.LinksX + 450
Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

lblSuche(0).Enabled = (SuchBegriff$ = "")
txtSuche(0).Enabled = (SuchBegriff$ = "")
cboSuche(0).Enabled = (SuchBegriff$ = "")

If (SuchBegriff$ = "") Then
    cmdOk.Enabled = False
Else
    txtSuche(0).text = SuchBegriff$
End If

'Call frmAction.ArtPflegeSucheBefüllen
'
SuchBegriff$ = ""

If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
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
        .Width = .Width + 450
'        .AutoSize = True
'        .Left = (Me.ScaleWidth - (.Width * 2 + 300)) / 2
        .Top = cboSuche(0).Top + cboSuche(0).Height + 600 * wpara.FaktorY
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

    Me.Width = cboSuche(0).Left + cboSuche(0).Width + 1500 * wpara.FaktorX
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + iAdd2

    nlcmdOk.Left = (Me.Width - (nlcmdOk.Width + nlcmdEsc.Width + 300)) / 2
    nlcmdEsc.Left = nlcmdOk.Left + nlcmdOk.Width + 300
    
    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
    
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

Private Sub InitTextControls()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitTextControls")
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
Dim c As Object

txtSuche(0).text = String(20, "X")

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is TextBox) Then
        c.MaxLength = Len(c.text)
        c.Width = TextWidth(c.text) + 150
        c.text = ""
    End If
Next
On Error GoTo DefErr

Call DefErrPop
End Sub

'Private Sub Form_KeyPress(KeyAscii As Integer)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("Form_KeyPress")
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
'If (TypeOf ActiveControl Is TextBox) Then
'    If (iEditModus% <> 1) Then
'        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
'        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> 4) Or (Chr$(KeyAscii) <> ".")) Then
'            Beep
'            KeyAscii = 0
'        End If
'    End If
'End If
'
'Call DefErrPop
'End Sub

Private Sub txtSuche_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtSuche_GotFocus")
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

With txtSuche(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ALLES

Call DefErrPop
End Sub

Private Sub txtSuche_Change(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtSuche_Change")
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

cmdOk.Enabled = (Trim(txtSuche(index).text) <> "")
nlcmdOk.Enabled = (Trim(txtSuche(index).text) <> "")

Call DefErrPop
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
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
    
If (y <= wpara.NlCaptionY) Then
    ReleaseCapture
    SendMessage hWnd, WM_NCLBUTTONDOWN, HTCAPTION, 0&
End If

Call DefErrPop
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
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
        Exit Sub
    ElseIf (KeyAscii = 27) Then
        Call nlcmdEsc_Click
        Exit Sub
    End If
End If

If (TypeOf ActiveControl Is TextBox) Then
    If (iEditModus% <> 1) Then
        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> 4) Or (Chr$(KeyAscii) <> ".")) Then
            Beep
            KeyAscii = 0
        End If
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





