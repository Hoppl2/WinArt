VERSION 5.00
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmArtPflegeAbschluss 
   AutoRedraw      =   -1  'True
   Caption         =   "Aktion für selektierte Artikel"
   ClientHeight    =   7560
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8325
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7560
   ScaleWidth      =   8325
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Rück&kauf-Anfragen erstellen"
      Height          =   615
      Index           =   5
      Left            =   240
      TabIndex        =   5
      Top             =   4920
      Width           =   3735
   End
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Überleiten in die &Bestellung"
      Height          =   615
      Index           =   4
      Left            =   240
      TabIndex        =   4
      Top             =   4080
      Width           =   3735
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   3840
      Picture         =   "ArtPflegeAbschluss.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   3600
      Picture         =   "ArtPflegeAbschluss.frx":00B9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   3360
      Picture         =   "ArtPflegeAbschluss.frx":016D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Auslagerungsliste für &Automaten erstellen"
      Height          =   615
      Index           =   3
      Left            =   240
      TabIndex        =   3
      Top             =   3240
      Width           =   3735
   End
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Überleiten in die &Retouren"
      Height          =   615
      Index           =   2
      Left            =   360
      TabIndex        =   2
      Top             =   2400
      Width           =   3735
   End
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Artikel aus Stamm+Statistik &entfernen"
      Height          =   615
      Index           =   1
      Left            =   240
      TabIndex        =   1
      Top             =   1560
      Width           =   3735
   End
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Interne &Streichung setzen"
      Height          =   615
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   3735
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   2160
      TabIndex        =   6
      Top             =   6360
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3600
      TabIndex        =   7
      Top             =   6360
      Width           =   1200
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   2520
      TabIndex        =   11
      Top             =   6960
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   3720
      TabIndex        =   12
      Top             =   6960
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lblOptAbschlussFrage 
      Caption         =   "Label1"
      Height          =   375
      Index           =   0
      Left            =   1320
      TabIndex        =   13
      Top             =   5880
      Visible         =   0   'False
      Width           =   1575
   End
End
Attribute VB_Name = "frmArtPflegeAbschluss"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DefErrModul = "ARTPFLEGEABSCHLUSS.FRM"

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
Dim ind%
Dim h$

If (PoolAktiv = 0) And ((ProgrammTyp% = 1) Or (OptAbschlussFrage(1).Value)) Then
    ind% = 1
    If (ProgrammTyp% = 0) Then
        h$ = "Haben Sie die Artikeldaten archiviert und wollen Sie jetzt wirklich diese Artikel aus Stamm+Statistik löschen"
    Else
        If (OptAbschlussFrage(0).Value) Then
            h$ = "Haben Sie die Kundendaten archiviert und wollen Sie jetzt wirklich diese Kunden und deren Bezüge löschen ?"
            ind% = 0
        Else
            h$ = "Haben Sie die Kundendaten archiviert und wollen Sie jetzt wirklich die Bezüge dieser Kunden löschen ?"
        End If
    End If
    
    If (MessageBox(h$, vbYesNo Or vbDefaultButton2, "Datenpflege") <> vbYes) Then
        OptAbschlussFrage(ind%).Value = True
        OptAbschlussFrage(ind%).SetFocus
        Call DefErrPop: Exit Sub
    End If
    
'    h$ = "Vor dem Löschen von Daten ist eine Archivierung unbedingt empfehlenswert !"
'    h$ = h$ + vbCrLf + vbCrLf + "Löschvorgang starten ?"
'    If (MessageBox(h$, vbYesNo Or vbDefaultButton2, "Datenpflege") <> vbYes) Then
'        OptAbschlussFrage(0).Value = True
'        OptAbschlussFrage(0).SetFocus
'        Call DefErrPop: Exit Sub
'    End If
End If

If (OptAbschlussFrage(0).Value) Then
    DatenPflegeErg% = 1
ElseIf (OptAbschlussFrage(1).Value) Then
    DatenPflegeErg% = 2
ElseIf (OptAbschlussFrage(2).Value) Then
    DatenPflegeErg% = 3
ElseIf (OptAbschlussFrage(3).Value) Then
    DatenPflegeErg% = 4
ElseIf (OptAbschlussFrage(4).Value) Then
    DatenPflegeErg% = 5
Else
    DatenPflegeErg% = 6
End If

Unload Me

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

DatenPflegeErg% = 0

h$ = "Aktion mit den selektierten "
If (ProgrammTyp% = 0) Then
    h$ = h$ + "Artikeln"
Else
    h$ = h$ + "Kunden"
End If
Me.Caption = h$

Call wpara.InitFont(Me)

For i% = 0 To 5
    OptAbschlussFrage(i%).Left = wpara.LinksX
    If (i% = 0) Then
        OptAbschlussFrage(i%).Top = wpara.TitelY
    Else
        OptAbschlussFrage(i%).Top = OptAbschlussFrage(i% - 1).Top + OptAbschlussFrage(i% - 1).Height + 180
    End If
Next i%
OptAbschlussFrage(0).Value = True

With cmdOk
    .Top = OptAbschlussFrage(5).Top + OptAbschlussFrage(5).Height + 450 * wpara.BildFaktor
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
End With
With cmdEsc
    .Top = cmdOk.Top
    .Width = cmdOk.Width
    .Height = cmdOk.Height
End With

If (ProgrammTyp% = 1) Then
    OptAbschlussFrage(0).Caption = "&Kunden inkl. &Bezüge löschen"
    OptAbschlussFrage(1).Caption = "Nur &Bezüge löschen"
    OptAbschlussFrage(2).Visible = False
    OptAbschlussFrage(3).Visible = False
    OptAbschlussFrage(4).Visible = False
    OptAbschlussFrage(5).Visible = False
    OptAbschlussFrage(2).Tag = "0"
    OptAbschlussFrage(3).Tag = "0"
    OptAbschlussFrage(4).Tag = "0"
    OptAbschlussFrage(5).Tag = "0"
ElseIf (ProgrammTyp% = 0) Then
    If (PoolAktiv) Then
        OptAbschlussFrage(0).Caption = "Artikel in den Artikel-&Pool einfügen"
        OptAbschlussFrage(1).Caption = "Liste '" + AktListenName + "' im Artikel-Pool &aktualisieren"
        OptAbschlussFrage(2).Caption = "Artikel mit &Hinweis-Texten versehen"
        For i% = 0 To 2
            OptAbschlussFrage(i%).Width = TextWidth(OptAbschlussFrage(i%).Caption) + 450
        Next i%
'    OptAbschlussFrage(2).Visible = False
        OptAbschlussFrage(4).Visible = False
        OptAbschlussFrage(4).Tag = "0"
        OptAbschlussFrage(5).Visible = False
        OptAbschlussFrage(5).Tag = "0"
    End If
    OptAbschlussFrage(3).Enabled = Rowa%
End If

spBreite = 2 * cmdEsc.Width + 1800
For i = 0 To 5
    With OptAbschlussFrage(i)
        If (.Left + .Width > spBreite) Then
            spBreite = .Left + .Width
        End If
    End With
Next i
Me.Width = spBreite ' 2 * cmdEsc.Width + 1800

cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY% + 90 + wpara.FrmCaptionHeight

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
'        .Left = (Me.ScaleWidth - (.Width * 2 + 300)) / 2
        .Top = OptAbschlussFrage(5).Top + OptAbschlussFrage(5).Height + 600 * wpara.FaktorY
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

'    Me.Width = 2 * nlcmdOk.Width + 900
    Me.Width = spBreite + 2 * (nlcmdOk.Width - cmdOk.Width)
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + iAdd2

    nlcmdOk.Left = (Me.Width - (nlcmdOk.Width * 2 + 300)) / 2
    nlcmdEsc.Left = nlcmdOk.Left + nlcmdEsc.Width + 300

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
'    With flxLagerAktiv
'        RoundRect hdc, (.Left - iAdd) / Screen.TwipsPerPixelX, (.Top - iAdd) / Screen.TwipsPerPixelY, (.Left + .Width + iAdd) / Screen.TwipsPerPixelX, (.Top + .Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
'    End With
    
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
                ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
                    With c
                        .BackColor = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, .Top / Screen.TwipsPerPixelY)
                        .Height = 0
                        .Width = .Height * 3 / 4 '- 30
                    End With
                    If (c.Name = "OptAbschlussFrage") Then
                        If (c.index > 0) Then
                            Load lblOptAbschlussFrage(c.index)
                        End If
                        With lblOptAbschlussFrage(c.index)
                            .BackStyle = 0 'duchsichtig
                            .Caption = c.Caption
                            .Left = c.Left + c.Width + 60
                            .Top = c.Top
                            .Width = TextWidth(.Caption) + 1500 ' + 90
                            .TabIndex = c.TabIndex
                            .Visible = True
                        End With
                    End If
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

Private Sub lblOptAbschlussFrage_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblOptAbschlussFrage_Click")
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

With OptAbschlussFrage(index)
    If (.Enabled) Then
'        If (.Value) Then
'            .Value = 0
'        Else
'            .Value = 1
'        End If
        .SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub OptAbschlussFrage_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OptAbschlussFrage_GotFocus")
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

Call nlCheckBox(OptAbschlussFrage(index).Name, index)

Call DefErrPop
End Sub

Private Sub OptAbschlussFrage_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OptAbschlussFrage_LostFocus")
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

Call nlCheckBox(OptAbschlussFrage(index).Name, index, 0)

Call DefErrPop
End Sub

Sub nlCheckBox(sCheckBox$, index As Integer, Optional GotFocus% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("nlCheckBox")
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
Dim such$
Dim c As Object

such = "lbl" + sCheckBox

On Error Resume Next
For Each c In Controls
    If (c.Name = such) Then
        ok = True
        If (index >= 0) Then
            ok = (c.index = index)
        End If
        If (ok) Then
            If (GotFocus) Then
'                c.Font.underline = True
'                c.ForeColor = vbHighlight
                c.BackStyle = 1
                c.BackColor = vbHighlight
                c.ForeColor = vbWhite
            Else
'                c.Font.underline = 0
'                c.ForeColor = vbBlack
                c.BackStyle = 0
                c.BackColor = vbHighlight
                c.ForeColor = vbBlack
            End If
        End If
    End If
Next
On Error GoTo DefErr

Call DefErrPop
End Sub


