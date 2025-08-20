VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlbutton.ocx"
Begin VB.Form frmDrucken 
   AutoRedraw      =   -1  'True
   Caption         =   "Auswahl Drucker"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9210
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   9210
   Begin VB.PictureBox picDruckFormat 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   2295
      Left            =   3480
      ScaleHeight     =   2295
      ScaleWidth      =   3975
      TabIndex        =   3
      Top             =   960
      Width           =   3975
      Begin VB.OptionButton optDruckFormat 
         Caption         =   "&Ganzseitiger Ausdruck"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   4
         Top             =   0
         Width           =   2655
      End
      Begin VB.OptionButton optDruckFormat 
         Caption         =   "&Hochformat"
         Height          =   255
         Index           =   1
         Left            =   0
         TabIndex        =   5
         Top             =   360
         Width           =   2775
      End
      Begin VB.OptionButton optDruckFormat 
         Caption         =   "&Querformat"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   2655
      End
      Begin VB.CheckBox chkDruckFormat 
         Caption         =   "&Name und Adresse zweizeilig"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   7
         Top             =   1440
         Width           =   2535
      End
      Begin VB.Label lbloptDruckFormat 
         Caption         =   "AAAA"
         Height          =   375
         Index           =   0
         Left            =   3000
         TabIndex        =   27
         Top             =   120
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label lblchkDruckFormat 
         Caption         =   "Label1"
         Height          =   375
         Index           =   0
         Left            =   3120
         TabIndex        =   26
         Top             =   1560
         Visible         =   0   'False
         Width           =   1455
      End
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   7800
      Picture         =   "Drucken.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   8040
      Picture         =   "Drucken.frx":00A9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   8280
      Picture         =   "Drucken.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Frame fmeDruckFormat 
      BorderStyle     =   0  'Kein
      Height          =   615
      Left            =   720
      TabIndex        =   8
      Top             =   1560
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdDrucker 
      Height          =   375
      Index           =   3
      Left            =   120
      Style           =   1  'Grafisch
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   5280
      Width           =   855
   End
   Begin VB.CommandButton cmdDrucker 
      Height          =   375
      Index           =   2
      Left            =   120
      Style           =   1  'Grafisch
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   4440
      Width           =   855
   End
   Begin VB.CommandButton cmdDrucker 
      Height          =   375
      Index           =   1
      Left            =   120
      Style           =   1  'Grafisch
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   3720
      Width           =   855
   End
   Begin VB.CommandButton cmdDrucker 
      Height          =   375
      Index           =   0
      Left            =   240
      Style           =   1  'Grafisch
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   600
      Width           =   855
   End
   Begin VB.OptionButton optDrucker 
      Caption         =   "&Serienbrief-Steuerdatei"
      Height          =   375
      Index           =   3
      Left            =   1200
      TabIndex        =   16
      Top             =   5280
      Width           =   2055
   End
   Begin VB.TextBox txtSerienbrief 
      Height          =   375
      Left            =   3480
      TabIndex        =   17
      Top             =   5280
      Width           =   3375
   End
   Begin VB.TextBox txtExcel 
      Height          =   375
      Left            =   3480
      TabIndex        =   14
      Top             =   4440
      Width           =   3375
   End
   Begin VB.TextBox txtTextsystem 
      Height          =   375
      Left            =   3600
      TabIndex        =   11
      Top             =   3600
      Width           =   3375
   End
   Begin VB.ComboBox cboDrucker 
      Height          =   315
      Left            =   3600
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   2
      Top             =   480
      Width           =   3495
   End
   Begin VB.OptionButton optDrucker 
      Caption         =   "Exportieren in E&xcel   (.csv)"
      Height          =   375
      Index           =   2
      Left            =   1320
      TabIndex        =   13
      Top             =   4440
      Width           =   2055
   End
   Begin VB.OptionButton optDrucker 
      Caption         =   "Überleiten in &Textsystem   (.txt)"
      Height          =   375
      Index           =   1
      Left            =   1080
      TabIndex        =   10
      Top             =   3600
      Width           =   2415
   End
   Begin VB.OptionButton optDrucker 
      Caption         =   "Ausgabe auf &Drucker"
      Height          =   375
      Index           =   0
      Left            =   1440
      TabIndex        =   1
      Top             =   480
      Value           =   -1  'True
      Width           =   2055
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   2040
      TabIndex        =   18
      Top             =   6480
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3720
      TabIndex        =   19
      Top             =   6480
      Width           =   1200
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   3600
      TabIndex        =   23
      Top             =   7080
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   2400
      TabIndex        =   24
      Top             =   7080
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lbloptDrucker 
      Caption         =   "AAAA"
      Height          =   375
      Index           =   0
      Left            =   1440
      TabIndex        =   25
      Top             =   5760
      Visible         =   0   'False
      Width           =   1695
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   0
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   4
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Drucken.frx":0216
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Drucken.frx":0530
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Drucken.frx":084A
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Drucken.frx":0B64
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmDrucken"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Private Const DefErrModul = "DRUCKEN.FRM"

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
Dim i%, iErg%
Dim h$, h2$, AktDrucker$
Dim hPrinter As Printer

If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    For i% = 0 To 3
        If (optDrucker(i%).Value) Then
            iErg% = i%
            Exit For
        End If
    Next i%
    
    If (iErg% = 0) Then
        h$ = Trim(cboDrucker.text)
        If (h$ = "") Then
            cboDrucker.SetFocus
        Else
            DruckAuswahlErg% = 0
            DruckAuswahlTxt$ = h$
    
            AktDrucker$ = cboDrucker.text
'            For i% = 0 To (Printers.Count - 1)
'                h$ = wpara.PrinterNameOP(Printers(i%).DeviceName)
'                If (UCase(h$) = UCase(AktDrucker$)) Then
'                    Set Printer = Printers(i%)
'                End If
'            Next i%
            For i = 0 To (wpara.PrinterCount - 1)
                h2 = wpara.PrinterName(i + 1)
                h2 = wpara.PrinterNameOP(h2)
                If (UCase(h2$) = UCase(AktDrucker$)) Then
                    For Each hPrinter In Printers
                        If (UCase(wpara.PrinterName(i + 1)) = UCase(hPrinter.DeviceName)) Then
                            Set Printer = hPrinter
                            Exit For
                        End If
                    Next
                End If
            Next i%
    
        
            DruckFormat% = 1
            For i% = 0 To 2
                If (optDruckFormat(i%).Value) Then
                    DruckFormat% = i%
                    Exit For
                End If
            Next i%
            
            DruckCheckBox% = Abs(chkDruckFormat(0).Value)
        End If
    ElseIf (iErg% = 1) Then
        h$ = CheckDateiName$(Trim(txtTextsystem.text), "txt")
        If (h$ = "") Then
            Call MessageBox("Problem: kein Dateiname angegeben!", vbCritical)
            txtTextsystem.SetFocus
        Else
            DruckAuswahlErg% = 1
            DruckAuswahlTxt$ = h$
        End If
    ElseIf (iErg% = 2) Then
        h$ = CheckDateiName$(Trim(txtExcel.text), "csv")
        h$ = Trim(h$)
        If (h$ = "") Then
            Call MessageBox("Problem: kein Dateiname angegeben!", vbCritical)
            txtExcel.SetFocus
        Else
            DruckAuswahlErg% = 2
            DruckAuswahlTxt$ = h$
        End If
    Else
        h$ = Trim(txtSerienbrief.text)
        If (h$ = "") Then
            Call MessageBox("Problem: kein Dateiname angegeben!", vbCritical)
            txtExcel.SetFocus
        Else
            DruckAuswahlErg% = 3
            DruckAuswahlTxt$ = h$
        End If
    End If
    
    If (DruckAuswahlErg% >= 0) Then
        Unload Me
    End If
    
Else
    MySendKeys "{TAB}", True
End If

Call DefErrPop
End Sub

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
Dim i%, j%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%
Dim TxtHe%, yDiff%, MaxWi%, wi%
Dim iAdd%, iAdd2%
Dim sp&, lColor&(1)
Dim h$, h2$, StdDrucker$
Dim c As Control

DruckAuswahlErg% = -1

Call wpara.InitFont(Me)

TxtHe% = txtExcel.Height
yDiff% = (TxtHe% - optDrucker(0).Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY

picDruckFormat.Width = 10000
picDruckFormat.Height = 10000
For i% = 0 To 2
    With optDruckFormat(i%)
        .Left = wpara.LinksX
        If (i% = 0) Then
            .Top = wpara.NlFlexBackY ' wpara.TitelY
        Else
            .Top = optDruckFormat(i% - 1).Top + optDruckFormat(i% - 1).Height + 60
        End If
    End With
Next i%
With chkDruckFormat(0)
    .Left = optDruckFormat(0).Left
    .Top = optDruckFormat(2).Top + optDruckFormat(2).Height + 120
End With
With picDruckFormat
'    .Width = chkDruckFormat(0).Left + chkDruckFormat(0).Width + 300
    .Height = chkDruckFormat(0).Top + chkDruckFormat(0).Height + 150
End With

For i% = 0 To 3
    With cmdDrucker(i%)
        .Width = 600
        .Height = 600
'        .Picture = frmKundenListe.imgToolbar(1).ListImages(i% + 21).ExtractIcon
        .Picture = imgToolbar(0).ListImages(i% + 1).ExtractIcon
    
        .Left = wpara.LinksX
        If (i% = 0) Then
            .Top = 2 * wpara.TitelY
        Else
            .Top = cmdDrucker(i% - 1).Top + cmdDrucker(i% - 1).Height + 90
            If (i% = 1) Then
                .Top = .Top + picDruckFormat.Height
            End If
        End If
    End With
Next i%
    
For i% = 0 To 3
    With optDrucker(i%)
        .Left = cmdDrucker(0).Left + cmdDrucker(0).Width + 150
        .Top = cmdDrucker(i%).Top + (cmdDrucker(i%).Height - .Height) / 2
    End With
Next i%

'For i% = 0 To 3
'    With cmdDrucker(i%)
'        .Width = 600
'        .Height = 600
'        .Picture = imgToolbar(0).ListImages(i% + 1).ExtractIcon
'
'        .Left = wpara.LinksX
'        If (i% = 0) Then
'            .Top = 2 * wpara.TitelY
'        Else
'            .Top = cmdDrucker(i% - 1).Top + cmdDrucker(i% - 1).Height + 90
'            If (i% = 1) Then
'                For j% = 0 To 2
'                    With optDruckFormat(j%)
'                        If (j% = 0) Then
'                            .Top = cmdDrucker(0).Top + (cmdDrucker(0).Height - .Height) / 2 + cboDrucker.Height + 150
'                        Else
'                            .Top = optDruckFormat(j% - 1).Top + optDruckFormat(j% - 1).Height
'                        End If
'                    End With
'                Next j%
'                With chkDruckFormat(0)
'                    .Top = optDruckFormat(2).Top + optDruckFormat(2).Height + 90
'                End With
'
'                .Top = chkDruckFormat(0).Top + chkDruckFormat(0).Height + 150
'            End If
'        End If
'    End With
'Next i%
'
'For i% = 0 To 3
'    With optDrucker(i%)
'        .Left = cmdDrucker(0).Left + cmdDrucker(0).Width + 150
'        .Top = cmdDrucker(i%).Top + (cmdDrucker(i%).Height - .Height) / 2
'    End With
'Next i%


MaxWi% = 0
For i% = 0 To 3
    wi% = optDrucker(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%

With cboDrucker
    .Left = optDrucker(0).Left + MaxWi% + 105
    .Top = optDrucker(0).Top - yDiff%
    .Width = TextWidth(String(40, "X"))
    
'    For i% = 0 To (Printers.Count - 1)
'        h$ = Printers(i%).DeviceName
'        .AddItem h$
'    Next i%
'    Call InstallierteDrucker
    Call wpara.InstalledPrinters
    For i% = 0 To (wpara.PrinterCount - 1)
        h$ = wpara.PrinterName(i% + 1)
        h = wpara.PrinterNameOP(h)
        .AddItem h$
    Next i%
    
    StdDrucker$ = wpara.PrinterNameOP(Printer.DeviceName)
    For i% = 0 To (.ListCount - 1)
        If (.List(i%) = StdDrucker$) Then
            .ListIndex = i%
            Exit For
        End If
    Next i%
End With

'For j% = 0 To 2
'    With optDruckFormat(j%)
'        .Left = cboDrucker.Left
''        If (j% = 0) Then
''            .Top = cboDrucker.Top + cboDrucker.Height + 90
''        Else
''            .Top = optDruckFormat(j% - 1).Top + optDruckFormat(j% - 1).Height
''        End If
'    End With
'Next j%
'With chkDruckFormat(0)
'    .Left = optDruckFormat(0).Left
'    .Top = optDruckFormat(2).Top + optDruckFormat(2).Height + 90
'End With

With picDruckFormat
    .Left = cboDrucker.Left
    .Top = cboDrucker.Top + cboDrucker.Height + 90
    .Width = cboDrucker.Width
End With

With txtTextsystem
    .Left = cboDrucker.Left
    .Top = optDrucker(1).Top - yDiff%
    .Width = cboDrucker.Width
    .text = "DatenPfl.txt"
End With
With txtExcel
    .Left = cboDrucker.Left
    .Top = optDrucker(2).Top - yDiff%
    .Width = cboDrucker.Width
    .text = "DatenPfl.csv"
End With
With txtSerienbrief
    .Left = cboDrucker.Left
    .Top = optDrucker(3).Top - yDiff%
    .Width = cboDrucker.Width
'    .text = SteuerDatei$
End With

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = cboDrucker.Left + cboDrucker.Width + 2 * wpara.LinksX

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = optDrucker(3).Top + optDrucker(3).Height + 600 * wpara.BildFaktor
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
End With
With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = cmdOk.Top
    .Left = cmdOk.Left + cmdEsc.Width + 300
End With

Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

optDrucker(1).Enabled = True   ' (DruckTyp% = DRUCK_GEBURTSTAGSLISTE) Or (DruckTyp% = DRUCK_BEFREIUNGSABLAUF) Or (DruckTyp% = DRUCK_KEINEBEZÜGESEIT) Or (DruckTyp% = DRUCK_RABATTLISTE)
cmdDrucker(1).Enabled = optDrucker(1).Enabled
optDruckFormat(0).Enabled = False
optDruckFormat(1).Value = True
chkDruckFormat(0).Enabled = False

optDrucker(1).Value = True
optDrucker(0).Value = True


With picDruckFormat
    .BackColor = Me.BackColor
End With
            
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
        .Top = optDrucker(3).Top + optDrucker(3).Height + 600 * wpara.FaktorY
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

    Me.Width = cboDrucker.Left + cboDrucker.Width + 600
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + iAdd2

    nlcmdOk.Left = (Me.Width - (nlcmdOk.Width * 2 + 300)) / 2
    nlcmdEsc.Left = nlcmdOk.Left + nlcmdEsc.Width + 300

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
'    With flxLagerAktiv
'        RoundRect hdc, (.Left - iAdd) / Screen.TwipsPerPixelX, (.Top - iAdd) / Screen.TwipsPerPixelY, (.Left + .Width + iAdd) / Screen.TwipsPerPixelX, (.Top + .Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
'    End With
    
    With picDruckFormat
        lColor(0) = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, .Top / Screen.TwipsPerPixelY)
        lColor(1) = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, (.Top + .Height) / Screen.TwipsPerPixelY)
        Call wpara.FillGradient(picDruckFormat, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, lColor(0), lColor(1))
    End With
            
    On Error Resume Next
    For Each c In Controls
'        If (c.Container Is Me) Then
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
                    If (c.Name = "chkDruckFormat") Then
                        If (c.index > 0) Then
                            Load lblchkDruckFormat(c.index)
                        End If
                        With lblchkDruckFormat(c.index)
                            .BackStyle = 0 'duchsichtig
                            .Caption = c.Caption
                            .Left = c.Left + c.Width + 60
                            .Top = c.Top
                            .Width = TextWidth(.Caption) + 90
                            .TabIndex = c.TabIndex
                            .Visible = True
                        End With
                    ElseIf (c.Name = "optDrucker") Then
                        If (c.index > 0) Then
                            Load lbloptDrucker(c.index)
                        End If
                        With lbloptDrucker(c.index)
                            .BackStyle = 0 'duchsichtig
                            .Caption = c.Caption
                            .Left = c.Left + c.Width + 60
                            .Top = c.Top
                            .Width = TextWidth(.Caption) + 90
                            .TabIndex = c.TabIndex
                            .Visible = True
                        End With
                    ElseIf (c.Name = "optDruckFormat") Then
                        If (c.index > 0) Then
                            Load lbloptDruckFormat(c.index)
                        End If
                        With lbloptDruckFormat(c.index)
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
'            End If
        End If
    Next
    On Error GoTo DefErr
    
    For i% = 0 To 2
        If (optDruckFormat(i%).Enabled) Then
            lbloptDruckFormat(i).ForeColor = optDrucker(0).ForeColor
        Else
            lbloptDruckFormat(i).ForeColor = RGB(120, 120, 120)
        End If
    Next i%
    If (chkDruckFormat(0).Enabled) Then
        lblchkDruckFormat(0).ForeColor = optDrucker(0).ForeColor
    Else
        lblchkDruckFormat(0).ForeColor = RGB(120, 120, 120)
    End If

Else
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
End If

With picDruckFormat
    If (para.Newline) Then
        lColor(0) = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, .Top / Screen.TwipsPerPixelY)
        lColor(1) = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, (.Top + .Height) / Screen.TwipsPerPixelY)
        Call wpara.FillGradient(picDruckFormat, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, lColor(0), lColor(1))
    Else
        .BackColor = Me.BackColor
    End If
End With
            
Me.Left = frmAction.Left + (frmAction.Width - Me.Width) / 2
Me.Top = frmAction.Top + (frmAction.Height - Me.Height) / 2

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
'    If (iEditModus% <> EDIT_ALLES) Then
'        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
'        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> EDIT_KOMMA) Or (Chr$(KeyAscii) <> ".")) Then
'            Beep
'            KeyAscii = 0
'        End If
'    End If
'End If
'
'Call DefErrPop
'End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_QueryUnload")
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

'kundBezug.CloseDatei

Call DefErrPop
End Sub

Private Sub cmdDrucker_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdDrucker_Click")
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

optDrucker(index).Value = True

Call DefErrPop
End Sub

Private Sub optDrucker_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optDrucker_Click")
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

On Error Resume Next

cboDrucker.Enabled = False
txtTextsystem.Enabled = False
txtExcel.Enabled = False
txtSerienbrief.Enabled = False

For i% = 0 To 2
    optDruckFormat(i%).Enabled = False
    lbloptDruckFormat(i).ForeColor = RGB(120, 120, 120)
Next i%
chkDruckFormat(0).Enabled = False
chkDruckFormat(0).ForeColor = RGB(120, 120, 120)

If (index = 0) Then
    With cboDrucker
        .Enabled = True
        If (.Visible) Then
            .SetFocus
        End If
    End With

'    For i% = 0 To 2
'        If (i% > 0) Or ((DruckTyp% = DRUCK_SCHULDENHEFT) Or (DruckTyp% = DRUCK_BEZÜGE) Or (DruckTyp% = DRUCK_JAHRESZUZAHLUNGEN)) Then
'            optDruckFormat(i%).Enabled = True
'            lbloptDruckFormat(i).ForeColor = optDrucker(0).ForeColor
'        End If
'    Next i%
'    If (optDruckFormat(1).Value) Then
'        chkDruckFormat(0).Enabled = True
'        lblchkDruckFormat(0).ForeColor = optDrucker(0).ForeColor
'    End If
    For i% = 1 To 2
        optDruckFormat(i%).Enabled = True
    Next i%
ElseIf (index = 1) Then
    With txtTextsystem
        .Enabled = True
        If (.Visible) Then
            .SetFocus
        End If
    End With
ElseIf (index = 2) Then
    With txtExcel
        .Enabled = True
        If (.Visible) Then
            .SetFocus
        End If
    End With
Else
    With txtSerienbrief
        .Enabled = True
        If (.Visible) Then
            .SetFocus
        End If
    End With
End If

If (para.Newline) Then
    Call wpara.NewLineRefresh(Me, nlcmdEsc.Top, Me)
End If

Call DefErrPop
End Sub

Private Sub optDruckFormat_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optDruckFormat_Click")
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

With chkDruckFormat(0)
    .Enabled = (index = 1)
    If (.Enabled) Then
        lblchkDruckFormat(0).ForeColor = optDrucker(0).ForeColor
    Else
        lblchkDruckFormat(0).ForeColor = RGB(120, 120, 120)
    End If
End With

Call DefErrPop
End Sub

Private Sub txtTextsystem_GotFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtTextsystem_GotFocus")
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

With txtTextsystem
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ALLES

Call DefErrPop
End Sub

Private Sub txtExcel_GotFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtExcel_GotFocus")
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

With txtExcel
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ALLES

Call DefErrPop
End Sub

Private Sub txtSerienbrief_GotFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtSerienbrief_GotFocus")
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

With txtSerienbrief
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ALLES

Call DefErrPop
End Sub

Function CheckDateiName$(dName$, ext$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckDateiName$")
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

ind% = InStr(dName$, ".")
If (ind% > 0) Then
    dName$ = Left$(dName$, ind% - 1)
End If
If (dName$ <> "") Then
    dName$ = dName$ + "." + ext$
End If

CheckDateiName$ = dName$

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
    If (iEditModus% <> EDIT_ALLES) Then
        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> EDIT_KOMMA) Or (Chr$(KeyAscii) <> ".")) Then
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

Private Sub lblchkDruckFormat_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblchkDruckFormat_Click")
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

With chkDruckFormat(index)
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

Private Sub chkDruckFormat_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkDruckFormat_GotFocus")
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

Call nlCheckBox(chkDruckFormat(index).Name, index)

Call DefErrPop
End Sub

Private Sub chkDruckFormat_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkDruckFormat_LostFocus")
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

Call nlCheckBox(chkDruckFormat(index).Name, index, 0)

Call DefErrPop
End Sub

Private Sub lbloptDrucker_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lbloptDrucker_Click")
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

With optDrucker(index)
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

Private Sub optDrucker_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optDrucker_GotFocus")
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

Call nlCheckBox(optDrucker(index).Name, index)

Call DefErrPop
End Sub

Private Sub optDrucker_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optDrucker_LostFocus")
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

Call nlCheckBox(optDrucker(index).Name, index, 0)

Call DefErrPop
End Sub

Private Sub lbloptDruckFormat_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lbloptDruckFormat_Click")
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

With optDruckFormat(index)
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

Private Sub optDruckFormat_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optDruckFormat_GotFocus")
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

Call nlCheckBox(optDruckFormat(index).Name, index)

Call DefErrPop
End Sub

Private Sub optDruckFormat_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optDruckFormat_LostFocus")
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

Call nlCheckBox(optDruckFormat(index).Name, index, 0)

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



