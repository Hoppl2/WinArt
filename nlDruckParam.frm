VERSION 5.00
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmnlDruckParam 
   AutoRedraw      =   -1  'True
   Caption         =   "Parameter für den Ausdruck"
   ClientHeight    =   6180
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11205
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6180
   ScaleWidth      =   11205
   StartUpPosition =   3  'Windows-Standard
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2400
      Left            =   6720
      ScaleHeight     =   2370
      ScaleWidth      =   4905
      TabIndex        =   14
      Top             =   1200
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
   Begin VB.ComboBox cboHistorie 
      Height          =   315
      Index           =   0
      Left            =   3360
      Style           =   2  'Dropdown-Liste
      TabIndex        =   8
      Top             =   2160
      Width           =   1575
   End
   Begin VB.TextBox txtHistorie 
      Height          =   375
      Index           =   0
      Left            =   2400
      TabIndex        =   7
      Text            =   "Text1"
      Top             =   2160
      Width           =   615
   End
   Begin VB.TextBox txtHistorie 
      Height          =   375
      Index           =   1
      Left            =   2400
      TabIndex        =   10
      Text            =   "Text1"
      Top             =   2760
      Width           =   615
   End
   Begin VB.CheckBox chkHistorie 
      Caption         =   "Nur &Merkzettel-Einträge mit Stammkunden-Nummern drucken"
      Height          =   495
      Index           =   0
      Left            =   240
      TabIndex        =   11
      Top             =   3720
      Width           =   4000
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
      Index           =   0
      Left            =   2040
      TabIndex        =   2
      Text            =   "999"
      ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
      Top             =   720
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
      Left            =   4680
      TabIndex        =   4
      Text            =   "999"
      ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
      Top             =   720
      Width           =   375
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   6840
      Picture         =   "nlDruckParam.frx":0000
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
      Picture         =   "nlDruckParam.frx":00A9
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
      Picture         =   "nlDruckParam.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.ListBox lstRecno 
      Height          =   255
      Left            =   7800
      TabIndex        =   17
      Top             =   480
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
   Begin VB.Label lblHistorie 
      Caption         =   "&Nur Artikel mit"
      Height          =   375
      Index           =   0
      Left            =   360
      TabIndex        =   6
      Top             =   2160
      Width           =   1935
   End
   Begin VB.Label lblHistorie 
      Caption         =   "in den letzten x Monaten"
      Height          =   375
      Index           =   1
      Left            =   360
      TabIndex        =   9
      Top             =   2760
      Width           =   1935
   End
   Begin VB.Label lblDruckParam 
      Caption         =   "Einschränkungen"
      Height          =   375
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   1680
      Width           =   3135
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
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   2520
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
      Left            =   2880
      TabIndex        =   3
      Top             =   720
      Width           =   2520
   End
   Begin VB.Label lblDruckParam 
      Caption         =   "&Artikelbezeichnung"
      Height          =   375
      Index           =   0
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   3135
   End
   Begin VB.Label lblchkHistorie 
      Caption         =   "aaa"
      Height          =   255
      Index           =   0
      Left            =   5160
      TabIndex        =   23
      Top             =   3840
      Width           =   1335
   End
End
Attribute VB_Name = "frmnlDruckParam"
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

Dim MerkzettelDruckBookmarks() As Variant

Private Const DefErrModul = "NLDRUCKPARAM.FRM"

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
Dim i%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, x%
Dim MaxWi%, yDiff%
Dim iAdd%, iAdd2%, wi%
Dim sp&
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
With lblDruckParam(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
End With

With lblKurz(0)
    .Left = wpara.LinksX + 300
    .Top = lblDruckParam(0).Top + lblDruckParam(0).Height + 150
    txtKurz(0).Left = .Left + .Width + 60
End With
With lblKurz(1)
    .Left = txtKurz(0).Left + txtKurz(0).Width + 150
    .Top = lblKurz(0).Top
    txtKurz(1).Left = .Left + .Width + 60
End With
For i% = 0 To 1
    txtKurz(i%).Top = lblKurz(i%).Top - yDiff%
Next i%


'Historie
'Artikelbezeichnung
With lblDruckParam(1)
    .Left = wpara.LinksX
    .Top = lblKurz(1).Top + lblKurz(1).Height + 600
End With


MaxWi% = 0
For i% = 0 To 1
    lblHistorie(i%).Left = wpara.LinksX + 300
    wi% = lblHistorie(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtHistorie(0).Left = lblHistorie(0).Left + MaxWi% + 150

lblHistorie(0).Top = lblDruckParam(1).Top + lblDruckParam(1).Height + 150
For i% = 1 To 1
    lblHistorie(i%).Top = lblHistorie(i% - 1).Top + lblHistorie(i% - 1).Height + 150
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
    .Width = TextWidth(.List(2)) + wpara.FrmScrollHeight + 600
End With

With chkHistorie(0)
    .Left = lblHistorie(0).Left
    .Top = txtHistorie(1).Top + txtHistorie(1).Height + 300
End With

Me.Width = cboHistorie(0).Left + cboHistorie(0).Width + 600

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Top = chkHistorie(0).Top + chkHistorie(0).Height + 450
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
    
    For i = 0 To 1
        lblDruckParam(i).Top = lblDruckParam(i).Top + iAdd2
        lblKurz(i).Top = lblKurz(i).Top + iAdd2
        txtKurz(i).Top = txtKurz(i).Top + iAdd2
        lblHistorie(i).Top = lblHistorie(i).Top + iAdd2
        txtHistorie(i).Top = txtHistorie(i).Top + iAdd2
    Next i
    cboHistorie(0).Top = cboHistorie(0).Top + iAdd2
    chkHistorie(0).Top = chkHistorie(0).Top + iAdd2
    cmdOk.Top = cmdOk.Top + iAdd2
    cmdEsc.Top = cmdEsc.Top + iAdd2
    
    Height = Height + iAdd2
    Width = Width + iAdd2
    
    With nlcmdOk
        .Init
'        .Left = (Me.ScaleWidth - 2 * .Width - 300)
        .Top = chkHistorie(0).Top + chkHistorie(0).Height + iAdd + 600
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
                    If (c.Index > 0) Then
                        Load lblchkHistorie(c.Index)
                    End If
                    With lblchkHistorie(c.Index)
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
    txtKurz(i%).text = String(20, "X")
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

Private Sub txtKurz_GotFocus(Index As Integer)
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

With txtKurz(Index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = 1

Call DefErrPop
End Sub

Private Sub txtHistorie_GotFocus(Index As Integer)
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

With txtHistorie(Index)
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
Dim ZentrierX%, DruckerWechsel%, ErstZeile%, gleiche%, ok%
Dim OrgRecno&, lRecno&
Dim tx$, h$, h2$, AktDruckerName$, pzn$, kurz$, OrgKey$
Dim abDat As Date, bDat As Date

Dim AktLaufnr%, drucken%, Multi%, ze%, geb%, ListenTyp%, TuEs%, AnzVerfall%
Dim iBound%
Dim Ungleich&, AltRecno&
Dim Preis#
Dim AktBeleg$, Key$, AltKey$, h3$, s$, jjmm$, Altjjmm$
Dim LKUngleich$
Dim OrgBookmark As Variant

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.Index = "Txt"

If (MerkzettelRec.RecordCount = 0) Then
    Call DefErrPop: Exit Function
End If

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
    BezugTitel$ = BezugTitel$ + " nur Anfragen,"
ElseIf (MerkzettelDruckTyp% = 1) Then
    BezugTitel$ = BezugTitel$ + " nur Besorgungen,"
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


AnzDruckSpalten% = 12
ReDim DruckSpalte(AnzDruckSpalten% - 1)

With DruckSpalte(0)
    .Titel = "PZN"
    .TypStr = String$(7, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "A R T I K E L"
    .TypStr = String$(25, "X")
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
With DruckSpalte(4)
    .Titel = "BestDat"
    .TypStr = String$(10, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(5)
    .Titel = "LieferDat"
    .TypStr = String$(10, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(6)
    .Titel = "LM"
    .TypStr = String$(5, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(7)
    .Titel = "Lieferant"
    .TypStr = String$(7, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(8)
    .Titel = "Zusatz"
    .TypStr = String$(7, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(9)
    .Titel = "Aep"
    .TypStr = String$(8, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(10)
    .Titel = "KNr"
    .TypStr = String$(5, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(11)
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

MerkzettelRec.MoveFirst
Do
    gleiche% = -1
        
    If (MerkzettelRec.EOF) Then
        Exit Do
    End If
            
    Do
        If (gleiche% < 0) Then
            ReDim MerkzettelDruckBookmarks(0)
            gleiche% = 0
            pzn$ = MerkzettelRec!pzn
            kurz$ = MerkzettelRec!txt
        End If
        
        If (MerkzettelRec!pzn <> pzn$) Or ((pzn$ = "9999999") And (MerkzettelRec!txt <> kurz$)) Then
            Exit Do
        End If
        
        drucken% = True
        If (MerkzettelRec!loesch) Then
            drucken% = 0
        End If
        If (drucken%) Then
            h$ = MerkzettelDruckVonBis$(0)
            l% = Len(h$)
            If (l% > 0) And (h$ > Left$(MerkzettelRec!txt, l%)) Then
                drucken% = 0
            End If
        End If
        If (drucken%) Then
            h$ = MerkzettelDruckVonBis$(1)
            l% = Len(h$)
            If (l% > 0) And (h$ < Left$(MerkzettelRec!txt, l%)) Then
                drucken% = 0
            End If
        End If
        
        If (drucken%) Then
            drucken% = Not (IsNull(MerkzettelRec!BestellDatum))
        End If
        If (drucken%) Then
'            drucken% = (BESORGT.dat > 0)
            drucken% = (DateDiff("d", "01.01.1980", MerkzettelRec!BestellDatum) > 0)
        End If
        If (drucken%) Then
            If (MerkzettelDruckAnzMonate% > 0) Then
'                bDat = MakeDateStr$
'                drucken% = (DateDiff("d", AbDat, bDat) > 0)
                drucken% = (DateDiff("d", abDat, MerkzettelRec!BestellDatum) > 0)
            End If
        End If
        
        If (drucken%) Then
            If (MerkzettelDruckTyp% = 0) And (MerkzettelRec!lm = 0) Then
                drucken% = 0
            End If
            If (MerkzettelDruckTyp% = 1) And (MerkzettelRec!lm <> 0) Then
                drucken% = 0
            End If
        End If
        If (drucken%) Then
            If (MerkzettelDruckNurKunden) Then
                drucken = (CheckNullLong(MerkzettelRec!KuNr) > 0)
            End If
        End If
        
        If (drucken%) Then
            gleiche% = gleiche% + 1
            iBound% = UBound(MerkzettelDruckBookmarks()) + 1
            ReDim Preserve MerkzettelDruckBookmarks(iBound%)
            MerkzettelDruckBookmarks(iBound%) = MerkzettelRec.Bookmark
        End If
    
        MerkzettelRec.MoveNext
        If (MerkzettelRec.EOF) Then
            Exit Do
        End If
    Loop
    
    drucken% = (gleiche% >= MerkzettelDruckAnzRec%)
    If (drucken%) Then
        If (MerkzettelRec.EOF = False) Then
            OrgBookmark = MerkzettelRec.Bookmark
        End If
        
        If (ErstZeile%) Then
            Call DruckBezugKopf
            ErstZeile% = 0
            ze% = 0
        End If
        
        For i% = 1 To UBound(MerkzettelDruckBookmarks)
            MerkzettelRec.Bookmark = MerkzettelDruckBookmarks(i%)
            
            h$ = frmMerkzettel.MachMerkzettelDruckZeile$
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
        
        If (MerkzettelRec.EOF = False) Then
            MerkzettelRec.Bookmark = OrgBookmark
        End If
    End If
Loop
   
If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If

Call StopAnimation(Me)

DruckeMerkzettel% = Not (ErstZeile%)

Call DefErrPop
End Function

Function MachMerkzettelDruckZeile$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachMerkzettelDruckZeile$")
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
Dim j%, l%, bLm%, bLief%, xAktiv%, bGeloescht%
Dim ret$, h$, h2$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, LiefName$
Dim ArtName$, ArtMenge$, ArtMeh$, zusatz$, sAep$

bPzn$ = MerkzettelRec!pzn
bText$ = MerkzettelRec!txt
bGeloescht% = MerkzettelRec!loesch
bLm% = MerkzettelRec!lm
bLief% = MerkzettelRec!Lief

bBestDatum$ = Format(MerkzettelRec!BestellDatum, "dd.mm.yy")
bLieferDatum$ = Format(MerkzettelRec!LieferDatum, "dd.mm.yy")

LiefName$ = ""
If (bLief% > 0) And (bLief% <= lif.AnzRec) Then
    lif.GetRecord (bLief% + 1)
    h2$ = lif.kurz
'    If (Trim(h2$) = "") Then h2$ = "???"
    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
        h2$ = Format(bLief%, "0")
    End If
    LiefName$ = h2$
End If

If (bPzn$ = "9999999") Then
    h$ = RTrim$(bText$)
    Call OemToChar(h$, h$)
    ArtName$ = h$
    ArtMenge$ = ""
    ArtMeh$ = ""
Else
    h$ = RTrim(Left$(bText$, 34))
    Call OemToChar(h$, h$)
    l% = Len(h$)
    xAktiv% = False
    For j% = l% To 2 Step -1
        h2$ = Mid$(h$, j%, 1)
        If (h2$ = " ") Then Exit For
        If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
        If (InStr("xX", h2$) > 0) Then xAktiv% = True
    Next j%
    If (j% > 2) Then
        ArtName$ = Left$(h$, j%)
        ArtMenge$ = Mid$(h$, j% + 1)
    Else
        ArtName$ = h$
        ArtMenge$ = ""
    End If
    ArtMeh$ = Mid$(bText$, 35)
End If

zusatz$ = ""
If (bLm% = 0) Then
    zusatz$ = zusatz$ + "Anfrage "
End If
If (bGeloescht%) Then
    zusatz$ = "Gelöscht"
End If

sAep$ = ""
If (bPzn$ <> "9999999") Then
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(bPzn$)
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    If (TaxeRec.EOF = False) Then
        sAep$ = Format(TaxeRec!Ek / 100, "0.00")
    End If
End If

ret$ = ""
ret$ = ret$ + bPzn$ + vbTab
ret$ = ret$ + ArtName$ + vbTab
ret$ = ret$ + ArtMenge$ + vbTab
ret$ = ret$ + ArtMeh$ + vbTab
ret$ = ret$ + bBestDatum$ + vbTab
ret$ = ret$ + bLieferDatum$ + vbTab
ret$ = ret$ + Format(bLm%, "0") + vbTab
ret$ = ret$ + LiefName$ + vbTab
ret$ = ret$ + zusatz$ + vbTab
ret$ = ret$ + sAep$ + vbTab

MachMerkzettelDruckZeile$ = ret$

Call DefErrPop
End Function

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

Private Sub picControlBox_Click(Index As Integer)

If (Index = 0) Then
    Me.WindowState = vbMinimized
ElseIf (Index = 1) Then
    Me.WindowState = vbNormal
Else
    Unload Me
End If

End Sub

Private Sub lblchkHistorie_Click(Index As Integer)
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

With chkHistorie(Index)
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

Private Sub chkHistorie_GotFocus(Index As Integer)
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

Call nlCheckBox(chkHistorie(Index).Name, Index)

Call DefErrPop
End Sub

Private Sub chkHistorie_LostFocus(Index As Integer)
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

Call nlCheckBox(chkHistorie(Index).Name, Index, 0)

Call DefErrPop
End Sub

Sub nlCheckBox(sCheckBox$, Index As Integer, Optional GotFocus% = True)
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
        If (Index >= 0) Then
            ok = (c.Index = Index)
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





