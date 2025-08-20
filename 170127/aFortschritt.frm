VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmFortschritt 
   AutoRedraw      =   -1  'True
   Caption         =   "Fortschritts-Anzeige"
   ClientHeight    =   7305
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   9855
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   7305
   ScaleWidth      =   9855
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   5760
      Picture         =   "fortschritt.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   240
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   6000
      Picture         =   "fortschritt.frx":00A9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   240
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   6240
      Picture         =   "fortschritt.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   240
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Timer tmrBestVors 
      Interval        =   500
      Left            =   3720
      Top             =   4440
   End
   Begin VB.PictureBox picBestVorsProgress 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      DrawMode        =   10  'Stift maskieren
      FillColor       =   &H8000000D&
      FillStyle       =   0  'Ausgefüllt
      ForeColor       =   &H8000000D&
      Height          =   615
      Left            =   4920
      ScaleHeight     =   555
      ScaleWidth      =   1275
      TabIndex        =   13
      Top             =   4320
      Width           =   1335
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "Abbruch"
      Height          =   500
      Left            =   1560
      TabIndex        =   10
      Top             =   5280
      Width           =   1200
   End
   Begin VB.Frame fmeBestVorsDauer 
      Caption         =   "Einspieldauer"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   0
      TabIndex        =   5
      Top             =   2280
      Width           =   8400
      Begin VB.Label lblBestVorsDauer 
         Alignment       =   2  'Zentriert
         Caption         =   "Bisher"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   720
         TabIndex        =   9
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lblBestVorsDauerWert 
         Alignment       =   2  'Zentriert
         BorderStyle     =   1  'Fest Einfach
         Caption         =   "99999999"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   0
         Left            =   1920
         TabIndex        =   8
         Top             =   480
         Width           =   1935
      End
      Begin VB.Label lblBestVorsDauer 
         Alignment       =   2  'Zentriert
         Caption         =   "Rest"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   4920
         TabIndex        =   7
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lblBestVorsDauerWert 
         Alignment       =   2  'Zentriert
         BorderStyle     =   1  'Fest Einfach
         Caption         =   "99999999"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   1
         Left            =   6120
         TabIndex        =   6
         Top             =   480
         Width           =   1935
      End
   End
   Begin VB.Frame fmeBestVorsStatus 
      Caption         =   "Einspielstatus"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5400
      Begin VB.Label lblBestVorsStatusWert 
         Alignment       =   2  'Zentriert
         BorderStyle     =   1  'Fest Einfach
         Caption         =   "99999999"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Index           =   1
         Left            =   3120
         TabIndex        =   4
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label lblBestVorsStatus 
         Alignment       =   2  'Zentriert
         Caption         =   "Anzahl Gefunden"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   360
         TabIndex        =   3
         Top             =   1320
         Width           =   2415
      End
      Begin VB.Label lblBestVorsStatusWert 
         Alignment       =   2  'Zentriert
         BorderStyle     =   1  'Fest Einfach
         Caption         =   "99999999"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   510
         Index           =   0
         Left            =   3120
         TabIndex        =   2
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label lblBestVorsStatus 
         Alignment       =   2  'Zentriert
         Caption         =   "Anzahl Datensätze"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   360
         TabIndex        =   1
         Top             =   600
         Width           =   2415
      End
   End
   Begin ComctlLib.ProgressBar prgBestVors 
      Height          =   255
      Left            =   -120
      TabIndex        =   11
      Top             =   4080
      Visible         =   0   'False
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   450
      _Version        =   327682
      Appearance      =   1
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   1680
      TabIndex        =   17
      Top             =   5880
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lblBestVorsProzent 
      Alignment       =   2  'Zentriert
      Caption         =   "999%"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1920
      TabIndex        =   12
      Top             =   4560
      Visible         =   0   'False
      Width           =   975
   End
End
Attribute VB_Name = "frmFortschritt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Private Const DefErrModul = "FORTSCHRITT.FRM"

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

FortschrittAbbruch% = True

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
Dim i%, j%, l%, k%, lInd%, MaxWi%, spBreite%, ind%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim iAdd%, iAdd2%, wi%
Dim h$, h2$, FormStr$
Dim c As Control

FortschrittAbbruch% = False

Call wpara.InitFont(Me)

For i% = 0 To 1
    lblBestVorsStatusWert(i%).Caption = ""
    lblBestVorsDauerWert(i%).Caption = ""
Next i%
lblBestVorsProzent.Caption = ""

fmeBestVorsStatus.Left = wpara.LinksX
fmeBestVorsStatus.Top = wpara.TitelY

lblBestVorsStatus(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblBestVorsStatus(i%).Top = lblBestVorsStatus(i% - 1).Top + lblBestVorsStatus(i% - 1).Height + 90
Next i%
For i% = 0 To 1
    lblBestVorsStatusWert(i%).Top = lblBestVorsStatus(i%).Top
Next i%

lblBestVorsStatus(0).Left = wpara.LinksX
For i% = 1 To 1
    lblBestVorsStatus(i%).Left = lblBestVorsStatus(i% - 1).Left
Next i%

MaxWi% = 0
For i% = 0 To 1
    wi% = lblBestVorsStatus(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%

lblBestVorsStatusWert(0).Left = lblBestVorsStatus(0).Left + MaxWi% + 300
For i% = 1 To 1
    lblBestVorsStatusWert(i%).Left = lblBestVorsStatusWert(i% - 1).Left
Next i%

fmeBestVorsStatus.Width = lblBestVorsStatusWert(0).Left + lblBestVorsStatusWert(0).Width + 2 * wpara.LinksX
fmeBestVorsStatus.Height = lblBestVorsStatus(1).Top + lblBestVorsStatus(1).Height + wpara.TitelY



fmeBestVorsDauer.Left = wpara.LinksX
fmeBestVorsDauer.Top = fmeBestVorsStatus.Top + fmeBestVorsStatus.Height + 300

lblBestVorsDauer(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblBestVorsDauer(i%).Top = lblBestVorsDauer(i% - 1).Top + lblBestVorsDauer(i% - 1).Height + 90
Next i%
For i% = 0 To 1
    lblBestVorsDauerWert(i%).Top = lblBestVorsDauer(i%).Top
Next i%

lblBestVorsDauer(0).Left = wpara.LinksX
For i% = 1 To 1
    lblBestVorsDauer(i%).Left = lblBestVorsDauer(i% - 1).Left
Next i%

lblBestVorsDauerWert(0).Left = lblBestVorsStatusWert(0).Left
For i% = 1 To 1
    lblBestVorsDauerWert(i%).Left = lblBestVorsDauerWert(i% - 1).Left
Next i%

fmeBestVorsDauer.Width = lblBestVorsDauerWert(0).Left + lblBestVorsDauerWert(0).Width + 2 * wpara.LinksX
fmeBestVorsDauer.Height = lblBestVorsDauer(1).Top + lblBestVorsDauer(1).Height + wpara.TitelY


prgBestVors.Left = wpara.LinksX
prgBestVors.Top = fmeBestVorsDauer.Top + fmeBestVorsDauer.Height + 300
prgBestVors.Width = fmeBestVorsDauer.Width

lblBestVorsProzent.Left = prgBestVors.Left + (prgBestVors.Width - lblBestVorsProzent.Width) / 2
lblBestVorsProzent.Top = prgBestVors.Top + prgBestVors.Height + 150

picBestVorsProgress.Left = wpara.LinksX
picBestVorsProgress.Top = fmeBestVorsDauer.Top + fmeBestVorsDauer.Height + 300
picBestVorsProgress.Width = fmeBestVorsDauer.Width
picBestVorsProgress.Height = picBestVorsProgress.TextHeight("99 %") + 120


'cmdEsc.Top = lblBestVorsProzent.Top + lblBestVorsProzent.Height + 150
cmdEsc.Top = picBestVorsProgress.Top + picBestVorsProgress.Height + 210

Me.Width = fmeBestVorsDauer.Width + 2 * wpara.LinksX + 120

cmdEsc.Width = wpara.ButtonX
cmdEsc.Height = wpara.ButtonY
cmdEsc.Left = (Me.ScaleWidth - cmdEsc.Width) / 2

Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

''''''''''
If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    fmeBestVorsStatus.Top = fmeBestVorsStatus.Top + iAdd2
    fmeBestVorsDauer.Top = fmeBestVorsDauer.Top + iAdd2
    picBestVorsProgress.Top = picBestVorsProgress.Top + iAdd2
    cmdEsc.Top = cmdEsc.Top + iAdd2
    
    Height = Height + iAdd2
'    Width = Width + iAdd2
    
    With nlcmdEsc
        .Init
'        .Left = Me.ScaleWidth - .Width - 150
        .Top = picBestVorsProgress.Top + picBestVorsProgress.Height + iAdd + 600
        .Caption = cmdEsc.Caption
        .TabIndex = cmdEsc.TabIndex
        .Enabled = cmdEsc.Enabled
        .Default = cmdEsc.Default
        .Cancel = cmdEsc.Cancel
        .Visible = True
    End With
    cmdEsc.Visible = False

    nlcmdEsc.Left = (Me.Width - (nlcmdEsc.Width)) / 2

    Me.Height = nlcmdEsc.Top + nlcmdEsc.Height + wpara.FrmCaptionHeight + 450

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)

    On Error Resume Next
    For Each c In Controls
        If (c.tag <> "0") Then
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
        End If
    Next
    On Error GoTo DefErr
    
Else
    nlcmdEsc.Visible = False
End If
'''''''''

Me.Left = frmAction.Left + (frmAction.Width - Me.Width) / 2
Me.Top = frmAction.Top + (frmAction.Height - Me.Height) / 2

Call DefErrPop
End Sub

Private Sub tmrBestVors_Timer()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tmrBestVors_Timer")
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

tmrBestVors.Enabled = False
If (FortschrittModus% = 0) Then
    frmVerfall.SpeicherArtikelListe
ElseIf (FortschrittModus% = 1) Then
    frmVerfall.SpeicherVerfallListe
ElseIf (FortschrittModus% = 2) Then
    frmIntegritaet.CheckIntegritaet
Else
    frmMerkzettel.LoescheMerkzettelOhneFragen
End If
Unload Me

Call DefErrPop
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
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

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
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
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_Resize")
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

If (para.Newline) And (Me.Visible) Then
    CurrentX = wpara.NlFlexBackY
    CurrentY = (wpara.NlCaptionY - TextHeight(Caption)) / 2
    ForeColor = vbBlack
    Me.Print Caption
End If

Call DefErrPop
End Sub

'Private Sub nlcmdOk_Click()
'Call cmdOk_Click
'End Sub

Private Sub nlcmdEsc_Click()
Call cmdEsc_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If (para.Newline) Then
    If (KeyAscii = 13) Then
'        Call nlcmdOk_Click
'        Exit Sub
    ElseIf (KeyAscii = 27) And (nlcmdEsc.Visible) Then
        Call nlcmdEsc_Click
        Exit Sub
    End If
End If
        
If (iEditModus% <> 1) Then
    If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
    If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And (((iEditModus% <> 2) And (iEditModus% <> 4)) Or (Chr$(KeyAscii) <> ".")) Then
        Beep
        KeyAscii = 0
    End If
End If

End Sub

Private Sub picControlBox_Click(Index As Integer)

If (Index = 0) Then
    Me.WindowState = vbMinimized
ElseIf (Index = 1) Then
    Me.WindowState = vbNormal
Else
    Unload Me
End If

End Sub


