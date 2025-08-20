VERSION 5.00
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmDruckParam 
   AutoRedraw      =   -1  'True
   Caption         =   "Parameter für den Ausdruck"
   ClientHeight    =   9300
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8310
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9300
   ScaleWidth      =   8310
   StartUpPosition =   3  'Windows-Standard
   Begin VB.ListBox lstSortierung 
      Height          =   255
      Left            =   6720
      Sorted          =   -1  'True
      TabIndex        =   24
      Top             =   2640
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.PictureBox picfmeHistorie 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   2775
      Left            =   240
      ScaleHeight     =   2775
      ScaleWidth      =   6135
      TabIndex        =   5
      Tag             =   "Einschränkungen"
      Top             =   1680
      Width           =   6135
      Begin VB.ComboBox cboHistorie 
         Height          =   315
         Index           =   0
         Left            =   3720
         Style           =   2  'Dropdown-Liste
         TabIndex        =   8
         Top             =   120
         Width           =   1575
      End
      Begin VB.TextBox txtHistorie 
         Height          =   375
         Index           =   0
         Left            =   2760
         TabIndex        =   7
         Text            =   "Text1"
         Top             =   120
         Width           =   615
      End
      Begin VB.TextBox txtHistorie 
         Height          =   375
         Index           =   1
         Left            =   2760
         TabIndex        =   10
         Text            =   "Text1"
         Top             =   720
         Width           =   615
      End
      Begin VB.CheckBox chkHistorie 
         Caption         =   "Nur &Merkzettel-Einträge mit Stammkunden-Nummern drucken"
         Height          =   495
         Index           =   0
         Left            =   600
         TabIndex        =   11
         Top             =   1680
         Width           =   4000
      End
      Begin VB.Label lblchkHistorie 
         Caption         =   "aaaa"
         Height          =   375
         Index           =   0
         Left            =   720
         TabIndex        =   23
         Top             =   2280
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.Label lblHistorie 
         Caption         =   "&Nur Artikel mit"
         Height          =   375
         Index           =   0
         Left            =   720
         TabIndex        =   6
         Top             =   120
         Width           =   1935
      End
      Begin VB.Label lblHistorie 
         Caption         =   "in den letzten x Monaten"
         Height          =   375
         Index           =   1
         Left            =   720
         TabIndex        =   9
         Top             =   720
         Width           =   1935
      End
   End
   Begin VB.PictureBox picfmeKurz 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   1095
      Left            =   480
      ScaleHeight     =   1095
      ScaleWidth      =   6135
      TabIndex        =   0
      Tag             =   "&Artikelbezeichnung"
      Top             =   360
      Width           =   6135
      Begin VB.TextBox txtKurz 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   0
         Left            =   2640
         TabIndex        =   2
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   360
         Width           =   375
      End
      Begin VB.TextBox txtKurz 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   1
         Left            =   5280
         TabIndex        =   4
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   360
         Width           =   375
      End
      Begin VB.Label lblKurz 
         Caption         =   "&von"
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
         Index           =   0
         Left            =   720
         TabIndex        =   1
         Top             =   360
         Width           =   1800
      End
      Begin VB.Label lblKurz 
         Caption         =   "&bis"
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
         Index           =   1
         Left            =   3240
         TabIndex        =   3
         Top             =   360
         Width           =   1800
      End
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   6840
      Picture         =   "DruckParam.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   7080
      Picture         =   "DruckParam.frx":00A9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   7320
      Picture         =   "DruckParam.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2400
      Left            =   600
      ScaleHeight     =   2370
      ScaleWidth      =   4905
      TabIndex        =   14
      Top             =   5880
      Visible         =   0   'False
      Width           =   4935
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   15
         Top             =   840
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1931
         _Version        =   327681
         Center          =   -1  'True
         BackColor       =   -2147483624
         FullWidth       =   73
         FullHeight      =   73
      End
      Begin VB.Label lblAnimation 
         Alignment       =   2  'Zentriert
         BackColor       =   &H80000018&
         Caption         =   "Aufgabe wird bearbeitet ..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         TabIndex        =   16
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.ListBox lstRecno 
      Height          =   255
      Left            =   6720
      TabIndex        =   17
      Top             =   1800
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3480
      TabIndex        =   13
      Top             =   4800
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1440
      TabIndex        =   12
      Top             =   4800
      Width           =   1200
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   3120
      TabIndex        =   21
      Top             =   5400
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   1680
      TabIndex        =   22
      Top             =   5400
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
End
Attribute VB_Name = "frmDruckParam"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim MerkzettelDruckVonBis$(1)
Dim MerkzettelDruckAnzRec%
Dim MerkzettelDruckTyp%
Dim MerkzettelDruckAnzMonate%
Dim MerkzettelDruckNurKunden%

Dim iEditModus%

Private Const DefErrModul = "DRUCKPARAM.FRM"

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

MerkzettelDruckVonBis$(0) = ""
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
Dim i%, tt%, mm%, jj%
Dim h$, h2$, sDat$(1)

If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    For i% = 0 To 1
        MerkzettelDruckVonBis$(i%) = UCase(Trim(txtKurz(i%).text))
    Next i%
    If (MerkzettelDruckVonBis$(0) <> "") And (MerkzettelDruckVonBis$(1) <> "") Then
        If (MerkzettelDruckVonBis$(0) > MerkzettelDruckVonBis$(1)) Then
            Call MessageBox("Problem: AbBezeichnung > BisBezeichnung !", vbCritical)
            txtKurz(0).SetFocus
            Call DefErrPop: Exit Sub
        End If
    End If
    
    MerkzettelDruckAnzRec% = Val(Trim(txtHistorie(0).text))
    If (MerkzettelDruckAnzRec% = 0) Then
        MerkzettelDruckAnzRec% = 1
    End If
    
    MerkzettelDruckTyp = cboHistorie(0).ListIndex
    
    MerkzettelDruckAnzMonate% = Val(Trim(txtHistorie(1).text))
    
    MerkzettelDruckNurKunden = chkHistorie(0).Value
    
    Call DruckeMerkzettel
    
    Unload Me
Else
    MySendKeys "{TAB}", True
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
Dim i%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, X%, y%
Dim MaxWi%, yDiff%
Dim iAdd%, iAdd2%, wi%
Dim sp&, lColor&(1)
Dim h$, h2$
Dim c As Control

MerkzettelDruckVonBis$(0) = ""

Caption = "Parameter für Merkzettel-Ausdruck"

Call wpara.InitFont(Me)

Call InitAnimation

Call InitTextControls

Font.Bold = False   ' True

yDiff% = (txtKurz(0).Height - lblKurz(0).Height) / 2


'Artikelbezeichnung
MaxWi% = 0
For i% = 0 To 1
    lblKurz(i%).Left = wpara.LinksX
    wi% = lblKurz(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtKurz(0).Left = lblKurz(0).Left + MaxWi% + 150

lblKurz(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblKurz(i%).Top = lblKurz(i% - 1).Top + lblKurz(i% - 1).Height + 210
    txtKurz(i%).Left = txtKurz(i% - 1).Left
Next i%

For i% = 0 To 1
    txtKurz(i%).Top = lblKurz(i%).Top - yDiff%
Next i%

With picfmeKurz
    .Left = wpara.LinksX
    .Top = wpara.TitelY
    .Width = txtKurz(1).Left + txtKurz(1).Width + 1500
    .Height = txtKurz(1).Top + txtKurz(1).Height + wpara.TitelY
End With


'Historie
MaxWi% = 0
For i% = 0 To 1
    lblHistorie(i%).Left = wpara.LinksX
    wi% = lblHistorie(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtHistorie(0).Left = lblHistorie(0).Left + MaxWi% + 150

lblHistorie(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblHistorie(i%).Top = lblHistorie(i% - 1).Top + lblHistorie(i% - 1).Height + 210
    txtHistorie(i%).Left = txtHistorie(i% - 1).Left
Next i%

For i% = 0 To 1
    txtHistorie(i%).Top = lblHistorie(i%).Top - yDiff%
Next i%

With cboHistorie(0)
    .Clear
    .AddItem "NUR Besorgungen"
    .AddItem "NUR Anfragen"
    .AddItem "Besorgungen UND Anfragen"
    .ListIndex = 2
    
    .Left = txtHistorie(0).Left + txtHistorie(0).Width + 150
    .Top = txtHistorie(0).Top
    .Width = TextWidth(.List(2)) + wpara.FrmScrollHeight + 750 * wpara.FaktorX
End With

With chkHistorie(0)
    .Left = wpara.LinksX
    .Top = txtHistorie(1).Top + txtHistorie(1).Height + 300
End With

With picfmeHistorie
    .Left = wpara.LinksX
    .Top = picfmeKurz.Top + picfmeKurz.Height + 300
    .Width = cboHistorie(0).Left + cboHistorie(0).Width + 600
'    .Height = txtHistorie(1).Top + txtHistorie(1).Height + wpara.TitelY
    .Height = chkHistorie(0).Top + chkHistorie(0).Height + wpara.TitelY
    
    picfmeKurz.Width = .Width
End With
''''''''''''''''''''''''''''''''''

Me.Width = picfmeKurz.Left + picfmeKurz.Width + 2 * wpara.LinksX

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Top = picfmeHistorie.Top + picfmeHistorie.Height + 450
End With
With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = cmdOk.Left + .Width + 300
    .Top = cmdOk.Top
End With

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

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
    
'    fmeHistorie.Top = fmeHistorie.Top + iAdd2
'    fmeKurz.Top = fmeKurz.Top + iAdd2
'    cmdOk.Top = cmdOk.Top + iAdd2
'    cmdEsc.Top = cmdEsc.Top + iAdd2
    
    Height = Height + iAdd2
    Width = Width + iAdd2
    
    With nlcmdOk
        .Init
'        .Left = (Me.ScaleWidth - 2 * .Width - 300)
        .Top = picfmeHistorie.Top + picfmeHistorie.Height + iAdd + 600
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
'        .Left = Me.ScaleWidth - .Width - 150
        .Top = nlcmdOk.Top
        .Caption = cmdEsc.Caption
        .TabIndex = cmdEsc.TabIndex
        .Enabled = cmdEsc.Enabled
        .Default = cmdEsc.Default
        .Cancel = cmdEsc.Cancel
        .Visible = True
    End With
    cmdEsc.Visible = False

    nlcmdOk.Left = (Me.Width - (nlcmdOk.Width * 2 + 300)) / 2
    nlcmdEsc.Left = nlcmdOk.Left + nlcmdEsc.Width + 300

    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + 450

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
            ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
                With c
                    .BackColor = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, .Top / Screen.TwipsPerPixelY)
                    .Height = 0
                    .Width = .Height * 3 / 4 '- 30
                End With
                If (c.Name = "chkHistorie") Then
                    If (c.index > 0) Then
                        Load lblchkHistorie(c.index)
                    End If
                    With lblchkHistorie(c.index)
                        .BackStyle = 0 'duchsichtig
                        .Caption = c.Caption
                        .Left = c.Left + c.Width + 60
                        .Top = c.Top
                        .Width = TextWidth(.Caption) + 90
                        .TabIndex = c.TabIndex
                        .Visible = True
                    End With
                End If
            End If
        End If
    Next
    On Error GoTo DefErr
    
Else
    Call wpara.NewLineFrame(Me)
    
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
End If
'''''''''

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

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

For i% = 0 To 1
    txtKurz(i%).text = String(12, "X")
    txtHistorie(i%).text = String(4, "9")
Next i%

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

Private Sub List1_Click()

End Sub

'Private Sub Form_KeyPress(KeyAscii As Integer)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("Form_KeyPress")
'Call DefErrMod(DefErrModul)
'On Error GoTo DefErr4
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

Private Sub txtKurz_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtKurz_GotFocus")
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

With txtKurz(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = 1

Call DefErrPop
End Sub

Private Sub txtHistorie_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtHistorie_GotFocus")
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

With txtHistorie(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = 0

Call DefErrPop
End Sub

Sub InitAnimation()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitAnimation")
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

With lblAnimation
    .Left = wpara.LinksX
    .Top = wpara.TitelY
    .Width = TextWidth("Parameter werden eingelesen ...") + 300
    .Height = TextHeight("Äg") + 150
End With

With aniAnimation
    .Left = lblAnimation.Left + (lblAnimation.Width - .Width) / 2
    .Top = lblAnimation.Top + lblAnimation.Height + 90
End With

With picAnimationBack
    .Width = lblAnimation.Width + 2 * wpara.LinksX
    .Height = aniAnimation.Top + aniAnimation.Height + 90
End With

Call DefErrPop
End Sub

'Function DruckeMerkzettel%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DruckeMerkzettel%")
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
'Dim i%, j%, k%, l%, ret%, rInd%, y%, sp%(5), anz%, ind%, AktLief%, Erst%, AnzRetourArtikel%, Handle%
'Dim ZentrierX%, DruckerWechsel%, ErstZeile%, gleiche%, ok%, MerkzettelDAORecEOF%
'Dim OrgRecno&, lRecno&
'Dim tx$, h$, h2$, AktDruckerName$, pzn$, kurz$, OrgKey$
'Dim abDat As Date, bDat As Date
'
'Dim AktLaufnr%, drucken%, Multi%, ze%, geb%, ListenTyp%, TuEs%, AnzVerfall%
'Dim iBound%
'Dim Ungleich&, AltRecno&
'Dim Preis#
'Dim AktBeleg$, Key$, AltKey$, h3$, s$, jjmm$, Altjjmm$
'Dim LKUngleich$
'Dim OrgBookmark As Variant
'
'Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelDAORec.index = "Txt"
'
'If (MerkzettelDAORec.RecordCount = 0) Then
'    Call DefErrPop: Exit Function
'End If
'
'Call StartAnimation(Me, "Ausdruck wird erstellt ...")
'
'h$ = MerkzettelDruckVonBis$(0)
'If (Len(h$) > 0) Then
'    BezugTitel$ = "Artikel von " + h$
'Else
'    BezugTitel$ = "Alle Artikel"
'End If
'
'h$ = MerkzettelDruckVonBis$(1)
'If (Len(h$) > 0) Then
'    BezugTitel$ = BezugTitel$ + " bis " + h$
'End If
'
'BezugTitel$ = BezugTitel$ + ","
'
'If (MerkzettelDruckTyp% = 0) Then
'    BezugTitel$ = BezugTitel$ + " nur Besorgungen,"
'ElseIf (MerkzettelDruckTyp% = 1) Then
'    BezugTitel$ = BezugTitel$ + " nur Anfragen,"
'End If
'
'
'
'BezugKopfTxt$ = ""
'anz% = MerkzettelDruckAnzRec%
'If (anz% > 0) Then
'    BezugKopfTxt$ = " mindestens" + Str$(anz%) + " mal"
'End If
'anz% = MerkzettelDruckAnzMonate%
'If (anz% > 0) Then
'    BezugKopfTxt$ = BezugKopfTxt$ + " in den letzten" + Str$(anz%) + " Monaten"
'End If
'
'If (MerkzettelDruckNurKunden) Then
'    If (BezugKopfTxt$ <> "") Then
'        BezugKopfTxt$ = BezugKopfTxt$ + ", "
'    End If
'    BezugKopfTxt$ = BezugKopfTxt$ + "nur Stammkunden-Einträge"
'End If
'
'
'AnzDruckSpalten% = 12
'ReDim DruckSpalte(AnzDruckSpalten% - 1)
'
'With DruckSpalte(0)
'    .Titel = "PZN"
'    .TypStr = String$(7, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(1)
'    .Titel = "A R T I K E L"
'    .TypStr = String$(25, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(2)
'    'Menge
'    .Titel = ""
'    .TypStr = String$(6, "X")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(3)
'    'Meh
'    .Titel = ""
'    .TypStr = String$(5, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(4)
'    .Titel = "BestDat"
'    .TypStr = String$(10, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(5)
'    .Titel = "LieferDat"
'    .TypStr = String$(10, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(6)
'    .Titel = "LM"
'    .TypStr = String$(5, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(7)
'    .Titel = "Lieferant"
'    .TypStr = String$(7, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(8)
'    .Titel = "Zusatz"
'    .TypStr = String$(7, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(9)
'    .Titel = "Aep"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(10)
'    .Titel = "KNr"
'    .TypStr = String$(5, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(11)
'    .Titel = "Kurz"
'    .TypStr = String$(7, "X")
'    .Ausrichtung = "L"
'End With
'
'Call InitDruckZeile(True)
'
'DruckSeite% = 0
'ze% = 0
'
'Erst% = True
'ErstZeile% = True
'Altjjmm$ = ""
'
'If (MerkzettelDruckAnzMonate% > 0) Then
'    abDat = DateAdd("m", -MerkzettelDruckAnzMonate%, Now)
'End If
'
'MerkzettelDAORec.MoveFirst
'Do
'    gleiche% = -1
'
'    If (MerkzettelDAORec.EOF) Then
'        Exit Do
'    End If
'
'    Do
'        If (gleiche% < 0) Then
'            ReDim MerkzettelDruckBookmarks(0)
'            gleiche% = 0
'            pzn$ = MerkzettelDAORec!pzn
'            kurz$ = MerkzettelDAORec!txt
'        End If
'
'        If (MerkzettelDAORec!pzn <> pzn$) Or ((pzn$ = "9999999") And (MerkzettelDAORec!txt <> kurz$)) Then
'            Exit Do
'        End If
'
'        drucken% = True
'        If (MerkzettelDAORec!loesch) Then
'            drucken% = 0
'        End If
'        If (drucken%) Then
'            h$ = MerkzettelDruckVonBis$(0)
'            l% = Len(h$)
'            If (l% > 0) And (h$ > Left$(MerkzettelDAORec!txt, l%)) Then
'                drucken% = 0
'            End If
'        End If
'        If (drucken%) Then
'            h$ = MerkzettelDruckVonBis$(1)
'            l% = Len(h$)
'            If (l% > 0) And (h$ < Left$(MerkzettelDAORec!txt, l%)) Then
'                drucken% = 0
'            End If
'        End If
'
'        If (drucken%) Then
'            drucken% = Not (IsNull(MerkzettelDAORec!BestellDatum))
'        End If
'        If (drucken%) Then
''            drucken% = (BESORGT.dat > 0)
'            drucken% = (DateDiff("d", "01.01.1980", MerkzettelDAORec!BestellDatum) > 0)
'        End If
'        If (drucken%) Then
'            If (MerkzettelDruckAnzMonate% > 0) Then
''                bDat = MakeDateStr$
''                drucken% = (DateDiff("d", AbDat, bDat) > 0)
'                drucken% = (DateDiff("d", abDat, MerkzettelDAORec!BestellDatum) > 0)
'            End If
'        End If
'
'        If (drucken%) Then
'            If (MerkzettelDruckTyp% = 0) And (MerkzettelDAORec!lm = 0) Then
'                drucken% = 0
'            End If
'            If (MerkzettelDruckTyp% = 1) And (MerkzettelDAORec!lm <> 0) Then
'                drucken% = 0
'            End If
'        End If
'        If (drucken%) Then
'            If (MerkzettelDruckNurKunden) Then
'                drucken = (CheckNullLong(MerkzettelDAORec!KuNr) > 0)
'            End If
'        End If
'
'        If (drucken%) Then
'            gleiche% = gleiche% + 1
'            iBound% = UBound(MerkzettelDruckBookmarks()) + 1
'            ReDim Preserve MerkzettelDruckBookmarks(iBound%)
'            MerkzettelDruckBookmarks(iBound%) = MerkzettelDAORec.Bookmark
'        End If
'
'        MerkzettelDAORec.MoveNext
'        If (MerkzettelDAORec.EOF) Then
'            Exit Do
'        End If
'    Loop
'
'    drucken% = (gleiche% >= MerkzettelDruckAnzRec%)
'    If (drucken%) Then
'        MerkzettelDAORecEOF = MerkzettelDAORec.EOF
'        If (MerkzettelDAORecEOF = False) Then
'            OrgBookmark = MerkzettelDAORec.Bookmark
'        End If
'
'        If (ErstZeile%) Then
'            Call DruckBezugKopf
'            ErstZeile% = 0
'            ze% = 0
'        End If
'
'        For i% = 1 To UBound(MerkzettelDruckBookmarks)
'            MerkzettelDAORec.Bookmark = MerkzettelDruckBookmarks(i%)
'
'            h$ = frmMerkzettel.MachMerkzettelDruckZeile$
'            Call DruckZeile(h$)
'
''            ze% = ze% + 1
''            If (ze% Mod 3 = 0) Then
''                Printer.CurrentY = Printer.CurrentY + 60
''            End If
'
'            If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
'                Call DruckFuss
'                Call DruckBezugKopf
'                ze% = 0
'            End If
'        Next i%
'        Printer.CurrentY = Printer.CurrentY + 60
'
'        If (MerkzettelDAORecEOF = False) Then
'            MerkzettelDAORec.Bookmark = OrgBookmark
'        Else
'            Exit Do
'        End If
'    End If
'Loop
'
'If (ErstZeile% = 0) Then
'    Call DruckFuss(False)
'    Printer.EndDoc
'End If
'
'Call StopAnimation(Me)
'
'DruckeMerkzettel% = Not (ErstZeile%)
'
'Call DefErrPop
'End Function
'Function MachMerkzettelDruckZeile$()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("MachMerkzettelDruckZeile$")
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
'Dim j%, l%, bLm%, bLief%, xAktiv%, bGeloescht%
'Dim ret$, h$, h2$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, LiefName$
'Dim ArtName$, ArtMenge$, ArtMeh$, zusatz$, sAep$
'
'bPzn$ = MerkzettelDAORec!pzn
'bText$ = MerkzettelDAORec!txt
'bGeloescht% = MerkzettelDAORec!loesch
'bLm% = MerkzettelDAORec!lm
'bLief% = MerkzettelDAORec!Lief
'
'bBestDatum$ = Format(MerkzettelDAORec!BestellDatum, "dd.mm.yy")
'bLieferDatum$ = Format(MerkzettelDAORec!LieferDatum, "dd.mm.yy")
'
'LiefName$ = ""
'If (LieferantenDbOk) Then
'    h2 = ""
'    SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(bLief)
'    LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'    If (LieferantenRec.RecordCount <> 0) Then
'        h2$ = CheckNullStr(LieferantenRec!kurz)
'    End If
'    LieferantenRec.Close
'    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
'        h2$ = Format(bLief%, "0")
'    End If
'    LiefName$ = h2$
'ElseIf (bLief% > 0) And (bLief% <= lif.AnzRec) Then
'    lif.GetRecord (bLief% + 1)
'    h2$ = lif.kurz
'    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
'        h2$ = Format(bLief%, "0")
'    End If
'    LiefName$ = h2$
'End If
'
'If (bPzn$ = "9999999") Then
'    h$ = RTrim$(bText$)
'    Call OemToChar(h$, h$)
'    ArtName$ = h$
'    ArtMenge$ = ""
'    ArtMeh$ = ""
'Else
'    h$ = RTrim(Left$(bText$, 34))
'    Call OemToChar(h$, h$)
'    l% = Len(h$)
'    xAktiv% = False
'    For j% = l% To 2 Step -1
'        h2$ = Mid$(h$, j%, 1)
'        If (h2$ = " ") Then Exit For
'        If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
'        If (InStr("xX", h2$) > 0) Then xAktiv% = True
'    Next j%
'    If (j% > 2) Then
'        ArtName$ = Left$(h$, j%)
'        ArtMenge$ = Mid$(h$, j% + 1)
'    Else
'        ArtName$ = h$
'        ArtMenge$ = ""
'    End If
'    ArtMeh$ = Mid$(bText$, 35)
'End If
'
'zusatz$ = ""
'If (bLm% = 0) Then
'    zusatz$ = zusatz$ + "Anfrage "
'End If
'If (bGeloescht%) Then
'    zusatz$ = "Gelöscht"
'End If
'
'sAep$ = ""
'If (bPzn$ <> "9999999") Then
'    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(bPzn$)
'    'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'    On Error Resume Next
'    TaxeRec.Close
'    Err.Clear
'    On Error GoTo DefErr
'    TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'    If (TaxeRec.EOF = False) Then
'        sAep$ = Format(TaxeRec!Ek / 100, "0.00")
'    End If
'End If
'
'ret$ = ""
'ret$ = ret$ + bPzn$ + vbTab
'ret$ = ret$ + ArtName$ + vbTab
'ret$ = ret$ + ArtMenge$ + vbTab
'ret$ = ret$ + ArtMeh$ + vbTab
'ret$ = ret$ + bBestDatum$ + vbTab
'ret$ = ret$ + bLieferDatum$ + vbTab
'ret$ = ret$ + Format(bLm%, "0") + vbTab
'ret$ = ret$ + LiefName$ + vbTab
'ret$ = ret$ + zusatz$ + vbTab
'ret$ = ret$ + sAep$ + vbTab
'
'MachMerkzettelDruckZeile$ = ret$
'
'Call DefErrPop
'End Function

'Function DruckeMerkzettel%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DruckeMerkzettel%")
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
'Dim i%, j%, k%, l%, ret%, rInd%, y%, sp%(5), anz%, ind%, AktLief%, Erst%, AnzRetourArtikel%, Handle%
'Dim ZentrierX%, DruckerWechsel%, ErstZeile%, gleiche%, ok%, MerkzettelRecEOF%
'Dim OrgRecno&, lRecno&
'Dim tx$, h$, h2$, AktDruckerName$, pzn$, kurz$, OrgKey$
'Dim abDat As Date, bDat As Date
'
'Dim AktLaufnr%, drucken%, Multi%, ze%, geb%, ListenTyp%, TuEs%, AnzVerfall%
'Dim iBound%
'Dim Ungleich&, AltRecno&
'Dim Preis#
'Dim AktBeleg$, Key$, AltKey$, h3$, s$, jjmm$, Altjjmm$
'Dim LKUngleich$
'Dim OrgBookmark As Variant
'
''If (MerkzettelDAORec.RecordCount = 0) Then
''    Call DefErrPop: Exit Function
''End If
'
'Call StartAnimation(Me, "Ausdruck wird erstellt ...")
'
'h$ = MerkzettelDruckVonBis$(0)
'If (Len(h$) > 0) Then
'    BezugTitel$ = "Artikel von " + h$
'Else
'    BezugTitel$ = "Alle Artikel"
'End If
'
'h$ = MerkzettelDruckVonBis$(1)
'If (Len(h$) > 0) Then
'    BezugTitel$ = BezugTitel$ + " bis " + h$
'End If
'
'BezugTitel$ = BezugTitel$ + ","
'
'If (MerkzettelDruckTyp% = 0) Then
'    BezugTitel$ = BezugTitel$ + " nur Besorgungen,"
'ElseIf (MerkzettelDruckTyp% = 1) Then
'    BezugTitel$ = BezugTitel$ + " nur Anfragen,"
'End If
'
'
'
'BezugKopfTxt$ = ""
'anz% = MerkzettelDruckAnzRec%
'If (anz% > 0) Then
'    BezugKopfTxt$ = " mindestens" + Str$(anz%) + " mal"
'End If
'anz% = MerkzettelDruckAnzMonate%
'If (anz% > 0) Then
'    BezugKopfTxt$ = BezugKopfTxt$ + " in den letzten" + Str$(anz%) + " Monaten"
'End If
'
'If (MerkzettelDruckNurKunden) Then
'    If (BezugKopfTxt$ <> "") Then
'        BezugKopfTxt$ = BezugKopfTxt$ + ", "
'    End If
'    BezugKopfTxt$ = BezugKopfTxt$ + "nur Stammkunden-Einträge"
'End If
'
'
'AnzDruckSpalten% = 11
'ReDim DruckSpalte(AnzDruckSpalten% - 1)
'
'With DruckSpalte(0)
'    .Titel = "PZN"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(1)
'    .Titel = "A R T I K E L"
'    .TypStr = String$(35, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(2)
'    'Menge
'    .Titel = ""
'    .TypStr = String$(6, "X")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(3)
'    'Meh
'    .Titel = ""
'    .TypStr = String$(5, "X")
'    .Ausrichtung = "L"
'End With
''With DruckSpalte(4)
''    .Titel = "BestDat"
''    .TypStr = String$(10, "9")
''    .Ausrichtung = "L"
''End With
''With DruckSpalte(5)
''    .Titel = "LieferDat"
''    .TypStr = String$(10, "9")
''    .Ausrichtung = "L"
''End With
'With DruckSpalte(4)
'    .Titel = "Datum"
'    .TypStr = String$(10, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(5)
'    .Titel = "LM"
'    .TypStr = String$(5, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(6)
'    .Titel = "Lieferant"
'    .TypStr = String$(7, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(7)
'    .Titel = "Zusatz"
'    .TypStr = String$(7, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(8)
'    .Titel = "Aep"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(9)
'    .Titel = "KNr"
'    .TypStr = String$(5, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(10)
'    .Titel = "Kurz"
'    .TypStr = String$(7, "X")
'    .Ausrichtung = "L"
'End With
'
'Call InitDruckZeile(True)
'
'DruckSeite% = 0
'ze% = 0
'
'Erst% = True
'ErstZeile% = True
'Altjjmm$ = ""
'
'If (MerkzettelDruckAnzMonate% > 0) Then
'    abDat = DateAdd("m", -MerkzettelDruckAnzMonate%, Now)
'End If
'
'On Error Resume Next
'MerkzettelRec.Close
'Err.Clear
'On Error GoTo DefErr
'SQLStr$ = "SELECT *,Artikel.Pzn AS Pzn2 FROM"
'SQLStr = SQLStr + " (Artikel JOIN Abgaben ON Artikel.Pzn=Abgaben.Pzn)"
'SQLStr = SQLStr + " JOIN Lieferungen ON Abgaben.Pzn=Lieferungen.Pzn AND Abgaben.Datum=Lieferungen.BelegDatum AND Abgaben.Link=Lieferungen.LiefNr AND Abgaben.AbgabeMenge=Lieferungen.LM"
'SQLStr = SQLStr + " WHERE LagerKz=0"
'SQLStr = SQLStr + " ORDER BY SortierName, Datum DESC"
'MerkzettelRec.Open SQLStr$, Artikel.ActiveConn   'TaxeAdoDB1.ActiveConn
'
''SQLStr = "SELECT *,Artikel.Pzn AS Pzn2 FROM Artikel LEFT JOIN Abgaben ON Artikel.Pzn=Abgaben.Pzn"
''SQLStr = SQLStr + " WHERE LagerKz=0"
''SQLStr = SQLStr + " ORDER BY SortierName, Datum DESC"
''MerkzettelRec.Open SQLStr$, Artikel.ActiveConn   'TaxeAdoDB1.ActiveConn
'
'Do
'    gleiche% = -1
'
'    If (MerkzettelRec.EOF) Then
'        Exit Do
'    End If
'
'    Do
'        If (IsNull(MerkzettelRec!lm)) Then
'            Exit Do
'        End If
'
'        If (gleiche% < 0) Then
'            ReDim MerkzettelDruckBookmarks(0)
'            gleiche% = 0
'            pzn = MerkzettelRec!pzn2
'            kurz$ = MerkzettelRec!Name
'        End If
'
'        If (MerkzettelRec!pzn2 <> pzn) Or ((pzn = 9999999) And (MerkzettelRec!Name <> kurz$)) Then
'            Exit Do
'        End If
'
'        drucken% = True
''        If (MerkzettelDAORec!loesch) Then
''            drucken% = 0
''        End If
'        If (drucken%) Then
'            h$ = MerkzettelDruckVonBis$(0)
'            l% = Len(h$)
'            If (l% > 0) And (h$ > Left$(MerkzettelRec!Name, l%)) Then
'                drucken% = 0
'            End If
'        End If
'        If (drucken%) Then
'            h$ = MerkzettelDruckVonBis$(1)
'            l% = Len(h$)
'            If (l% > 0) And (h$ < Left$(MerkzettelRec!Name, l%)) Then
'                drucken% = 0
'            End If
'        End If
'
'        If (drucken%) Then
'            drucken% = Not (IsNull(MerkzettelRec!datum))
'        End If
'        If (drucken%) Then
''            drucken% = (BESORGT.dat > 0)
'            drucken% = (DateDiff("d", "01.01.1900", MerkzettelRec!datum) > 0)
'        End If
'        If (drucken%) Then
'            If (MerkzettelDruckAnzMonate% > 0) Then
''                bDat = MakeDateStr$
''                drucken% = (DateDiff("d", AbDat, bDat) > 0)
'                drucken% = (DateDiff("d", abDat, MerkzettelRec!datum) > 0)
'            End If
'        End If
'
'        If (drucken%) Then
'            If (MerkzettelDruckTyp% = 0) And (MerkzettelRec!AbgabeMenge = 0) Then
'                drucken% = 0
'            End If
'            If (MerkzettelDruckTyp% = 1) And (MerkzettelRec!AbgabeMenge <> 0) Then
'                drucken% = 0
'            End If
'        End If
'        If (drucken%) Then
'            If (MerkzettelDruckNurKunden) Then
'                drucken = (CheckNullLong(MerkzettelRec!KuNr) > 0)
'            End If
'        End If
'
'        If (drucken%) Then
'            gleiche% = gleiche% + 1
'            iBound% = UBound(MerkzettelDruckBookmarks()) + 1
'            ReDim Preserve MerkzettelDruckBookmarks(iBound%)
'            MerkzettelDruckBookmarks(iBound%) = MerkzettelRec.Bookmark
'        End If
'
'        MerkzettelRec.MoveNext
'        If (MerkzettelRec.EOF) Then
'            Exit Do
'        End If
'    Loop
'
'    drucken% = (gleiche% >= MerkzettelDruckAnzRec%)
'    If (drucken%) Then
'        MerkzettelRecEOF = MerkzettelRec.EOF
'        If (MerkzettelRecEOF = False) Then
'            OrgBookmark = MerkzettelRec.Bookmark
'        End If
'
'        If (ErstZeile%) Then
'            Call DruckBezugKopf
'            ErstZeile% = 0
'            ze% = 0
'        End If
'
'        For i% = 1 To UBound(MerkzettelDruckBookmarks)
'            MerkzettelRec.Bookmark = MerkzettelDruckBookmarks(i%)
'
'            h$ = frmMerkzettel.MachMerkzettelZeile$
'            ind = InStr(h, vbTab)
'            If (ind > 0) Then
'                h = Mid$(h, ind + 1)
'            End If
'            Call DruckZeile(h$)
'
''            ze% = ze% + 1
''            If (ze% Mod 3 = 0) Then
''                Printer.CurrentY = Printer.CurrentY + 60
''            End If
'
'            If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
'                Call DruckFuss
'                Call DruckBezugKopf
'                ze% = 0
'            End If
'        Next i%
'        Printer.CurrentY = Printer.CurrentY + 60
'
'        If (MerkzettelRecEOF = False) Then
'            MerkzettelRec.Bookmark = OrgBookmark
'        Else
'            Exit Do
'        End If
'    End If
'Loop
'
'If (ErstZeile% = 0) Then
'    Call DruckFuss(False)
'    Printer.EndDoc
'End If
'
'Call StopAnimation(Me)
'
'DruckeMerkzettel% = Not (ErstZeile%)
'
'Call DefErrPop
'End Function

Function DruckeMerkzettel%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeMerkzettel%")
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
Dim i%, j%, k%, l%, ret%, rInd%, y%, sp%(5), anz%, ind%, AktLief%, Erst%, AnzRetourArtikel%, Handle%
Dim ZentrierX%, DruckerWechsel%, ErstZeile%, gleiche%, ok%, MerkzettelRecEOF%
Dim OrgRecno&, lRecno&
Dim tx$, h$, h2$, AktDruckerName$, pzn$, kurz$, OrgKey$
Dim abDat As Date, bDat As Date

Dim AktLaufnr%, drucken%, Multi%, ze%, geb%, ListenTyp%, TuEs%, AnzVerfall%
Dim iBound%
Dim Ungleich&, AltRecno&
Dim Preis#
Dim AktBeleg$, Key$, AltKey$, h3$, s$, jjmm$, Altjjmm$
Dim LKUngleich$

'If (MerkzettelDAORec.RecordCount = 0) Then
'    Call DefErrPop: Exit Function
'End If

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

h$ = MerkzettelDruckVonBis$(0)
If (Len(h$) > 0) Then
    BezugTitel$ = "Artikel von " + h$
Else
    BezugTitel$ = "Alle Artikel"
End If

h$ = MerkzettelDruckVonBis$(1)
If (Len(h$) > 0) Then
    BezugTitel$ = BezugTitel$ + " bis " + h$
End If

BezugTitel$ = BezugTitel$ + ","

If (MerkzettelDruckTyp% = 0) Then
    BezugTitel$ = BezugTitel$ + " nur Besorgungen,"
ElseIf (MerkzettelDruckTyp% = 1) Then
    BezugTitel$ = BezugTitel$ + " nur Anfragen,"
End If



BezugKopfTxt$ = ""
anz% = MerkzettelDruckAnzRec%
If (anz% > 0) Then
    BezugKopfTxt$ = " mindestens" + Str$(anz%) + " mal"
End If
anz% = MerkzettelDruckAnzMonate%
If (anz% > 0) Then
    BezugKopfTxt$ = BezugKopfTxt$ + " in den letzten" + Str$(anz%) + " Monaten"
End If

If (MerkzettelDruckNurKunden) Then
    If (BezugKopfTxt$ <> "") Then
        BezugKopfTxt$ = BezugKopfTxt$ + ", "
    End If
    BezugKopfTxt$ = BezugKopfTxt$ + "nur Stammkunden-Einträge"
End If


AnzDruckSpalten% = 11
ReDim DruckSpalte(AnzDruckSpalten% - 1)

With DruckSpalte(0)
    .Titel = "PZN"
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "A R T I K E L"
    .TypStr = String$(35, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    'Menge
    .Titel = ""
    .TypStr = String$(6, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(3)
    'Meh
    .Titel = ""
    .TypStr = String$(5, "X")
    .Ausrichtung = "L"
End With
'With DruckSpalte(4)
'    .Titel = "BestDat"
'    .TypStr = String$(10, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(5)
'    .Titel = "LieferDat"
'    .TypStr = String$(10, "9")
'    .Ausrichtung = "L"
'End With
With DruckSpalte(4)
    .Titel = "Datum"
    .TypStr = String$(10, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(5)
    .Titel = "LM"
    .TypStr = String$(5, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(6)
    .Titel = "Lieferant"
    .TypStr = String$(7, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(7)
    .Titel = "Zusatz"
    .TypStr = String$(7, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(8)
    .Titel = "Aep"
    .TypStr = String$(8, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(9)
    .Titel = "KNr"
    .TypStr = String$(5, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(10)
    .Titel = "Kurz"
    .TypStr = String$(7, "X")
    .Ausrichtung = "L"
End With
                
Call InitDruckZeile(True)

DruckSeite% = 0
ze% = 0
            
Erst% = True
ErstZeile% = True
Altjjmm$ = ""

If (MerkzettelDruckAnzMonate% > 0) Then
    abDat = DateAdd("m", -MerkzettelDruckAnzMonate%, Now)
End If

On Error Resume Next
MerkzettelRec.Close
Err.Clear
On Error GoTo DefErr

SQLStr$ = "SELECT * FROM Artikel"
SQLStr = SQLStr + " WHERE LagerKz=0"
SQLStr = SQLStr + " ORDER BY SortierName"
MerkzettelRec.Open SQLStr$, Artikel.ActiveConn   'TaxeAdoDB1.ActiveConn

Do
    If (MerkzettelRec.EOF) Then
        Exit Do
    End If
    
'    gleiche% = -1
    lstSortierung.Clear
    
    drucken% = True
    If (drucken%) Then
        h$ = MerkzettelDruckVonBis$(0)
        l% = Len(h$)
        If (l% > 0) And (h$ > Left$(MerkzettelRec!Name, l%)) Then
            drucken% = 0
        End If
    End If
    If (drucken%) Then
        h$ = MerkzettelDruckVonBis$(1)
        l% = Len(h$)
        If (l% > 0) And (h$ < Left$(MerkzettelRec!Name, l%)) Then
            drucken% = 0
        End If
    End If
    
    If (drucken) Then
        If (MerkzettelDruckTyp% <> 1) Then
            SQLStr = " SELECT * FROM Lieferungen WHERE Pzn=" + CStr(MerkzettelRec!pzn)
            SQLStr = SQLStr + " AND LM>=0"
            SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
            MerkzettelRec2.Open SQLStr$, Artikel.ActiveConn   'TaxeAdoDB1.ActiveConn
            Do
                If (MerkzettelRec2.EOF) Then
                    Exit Do
                End If
        
                drucken = True
                If (MerkzettelDruckAnzMonate% > 0) Then
                    drucken% = (DateDiff("d", abDat, MerkzettelRec2!BelegDatum) > 0)
                End If
                
                If (drucken%) Then
                    If (MerkzettelDruckNurKunden) Then
                        drucken = (CheckNullLong(MerkzettelRec2!KuNr) > 0)
                    End If
                End If
                If (drucken%) Then
                    h = frmMerkzettel.MachMerkzettelDruckZeile(0)
                    h = Format(MerkzettelRec2!BelegDatum, "YYMMDD") + vbTab + h
                    lstSortierung.AddItem h
'                    gleiche% = gleiche% + 1
                End If
                
                MerkzettelRec2.MoveNext
            Loop
            MerkzettelRec2.Close
        End If
        If (MerkzettelDruckTyp% <> 0) Then
            SQLStr = " SELECT * FROM Abgaben WHERE Pzn=" + CStr(MerkzettelRec!pzn)
            SQLStr = SQLStr + " AND AbgabeMenge=0"
            SQLStr = SQLStr + " ORDER BY Datum DESC"
            MerkzettelRec2.Open SQLStr$, Artikel.ActiveConn   'TaxeAdoDB1.ActiveConn
            Do
                If (MerkzettelRec2.EOF) Then
                    Exit Do
                End If
        
                drucken = True
                If (MerkzettelDruckAnzMonate% > 0) Then
                    drucken% = (DateDiff("d", abDat, MerkzettelRec2!datum) > 0)
                End If
                
                If (drucken%) Then
                    h = frmMerkzettel.MachMerkzettelDruckZeile(1)
                    h = Format(MerkzettelRec2!datum, "YYMMDD") + vbTab + h
                    lstSortierung.AddItem h
'                    gleiche% = gleiche% + 1
                End If
                
                MerkzettelRec2.MoveNext
            Loop
            MerkzettelRec2.Close
        End If
    End If
        
    gleiche = lstSortierung.ListCount
    drucken% = (gleiche >= MerkzettelDruckAnzRec%)
    If (drucken%) Then
        If (ErstZeile%) Then
            Call DruckBezugKopf
            ErstZeile% = 0
            ze% = 0
        End If
        
        For i% = gleiche To 1 Step -1
            h$ = lstSortierung.List(i - 1)
            For j = 1 To 2
                ind = InStr(h, vbTab)
                If (ind > 0) Then
                    h = Mid$(h, ind + 1)
                End If
            Next j
            Call DruckZeile(h$)
            
'            ze% = ze% + 1
'            If (ze% Mod 3 = 0) Then
'                Printer.CurrentY = Printer.CurrentY + 60
'            End If
                    
            If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
                Call DruckFuss
                Call DruckBezugKopf
                ze% = 0
            End If
        Next i%
        Printer.CurrentY = Printer.CurrentY + 60
    End If
    
    MerkzettelRec.MoveNext
Loop
   
If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If

Call StopAnimation(Me)

DruckeMerkzettel% = Not (ErstZeile%)

Call DefErrPop
End Function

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
    ElseIf (KeyAscii = 27) And (nlcmdEsc.Visible) Then
        Call nlcmdEsc_Click
        Exit Sub
    End If
End If
    
If (TypeOf ActiveControl Is TextBox) Then
    If (iEditModus% <> 1) Then
        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And (((iEditModus% <> 2) And (iEditModus% <> 4)) Or (Chr$(KeyAscii) <> ".")) Then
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

Private Sub lblchkHistorie_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblchkHistorie_Click")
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

With chkHistorie(index)
    If (.Enabled) Then
        If (.Value) Then
            .Value = 0
        Else
            .Value = 1
        End If
        .SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub chkHistorie_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkHistorie_GotFocus")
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

Call nlCheckBox(chkHistorie(index).Name, index)

Call DefErrPop
End Sub

Private Sub chkHistorie_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkHistorie_LostFocus")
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

Call nlCheckBox(chkHistorie(index).Name, index, 0)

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
Dim Such$
Dim c As Object

Such = "lbl" + sCheckBox

On Error Resume Next
For Each c In Controls
    If (c.Name = Such) Then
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





