VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmnlOptionen 
   AutoRedraw      =   -1  'True
   Caption         =   "Optionen"
   ClientHeight    =   6060
   ClientLeft      =   -15
   ClientTop       =   585
   ClientWidth     =   11865
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6060
   ScaleWidth      =   11865
   Begin VB.PictureBox picTab 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   735
      Index           =   0
      Left            =   6000
      ScaleHeight     =   735
      ScaleWidth      =   2055
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   3240
      Width           =   2055
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   3720
      Picture         =   "nlArtOptionen.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   3960
      Picture         =   "nlArtOptionen.frx":00A9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   4200
      Picture         =   "nlArtOptionen.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picStammdatenBack 
      AutoRedraw      =   -1  'True
      Height          =   1335
      Index           =   1
      Left            =   6000
      ScaleHeight     =   1275
      ScaleWidth      =   5235
      TabIndex        =   6
      Top             =   1680
      Width           =   5295
      Begin MSFlexGridLib.MSFlexGrid flxOptionen 
         Height          =   720
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   120
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   1270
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
   End
   Begin VB.PictureBox picStammdatenBack 
      AutoRedraw      =   -1  'True
      Height          =   2295
      Index           =   0
      Left            =   360
      ScaleHeight     =   2235
      ScaleWidth      =   5235
      TabIndex        =   0
      Top             =   1800
      Width           =   5295
      Begin VB.ComboBox cboOptionen 
         Height          =   315
         Index           =   0
         Left            =   3480
         Sorted          =   -1  'True
         Style           =   2  'Dropdown-Liste
         TabIndex        =   2
         Top             =   240
         Width           =   1095
      End
      Begin VB.TextBox txtOptionen 
         Height          =   375
         Index           =   0
         Left            =   3480
         TabIndex        =   4
         Text            =   "Text1"
         Top             =   720
         Width           =   1095
      End
      Begin MSFlexGridLib.MSFlexGrid flxOptionen 
         Height          =   720
         Index           =   0
         Left            =   1080
         TabIndex        =   5
         Top             =   1200
         Visible         =   0   'False
         Width           =   3375
         _ExtentX        =   5953
         _ExtentY        =   1270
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
      Begin VB.Label lblOptionen 
         Caption         =   "Aktiver &Karteireiter bei Artikelanzeige"
         Height          =   255
         Index           =   0
         Left            =   0
         TabIndex        =   1
         Top             =   240
         Width           =   3375
      End
      Begin VB.Label lblOptionen 
         Caption         =   "&Max. Anzahl Artikel bei Artikel-Listen"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   3
         Top             =   840
         Width           =   3375
      End
   End
   Begin VB.CommandButton cmdF5 
      Caption         =   "Entfernen (F5)"
      Height          =   450
      Left            =   6000
      TabIndex        =   9
      Top             =   4440
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdF2 
      Caption         =   "Einfügen (F2)"
      Height          =   450
      Left            =   4560
      TabIndex        =   8
      Top             =   4440
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2280
      TabIndex        =   11
      Top             =   4440
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   840
      TabIndex        =   10
      Top             =   4440
      Width           =   1200
   End
   Begin TabDlg.SSTab tabOptionen 
      Height          =   765
      Left            =   480
      TabIndex        =   12
      Top             =   480
      Visible         =   0   'False
      Width           =   10380
      _ExtentX        =   18309
      _ExtentY        =   1349
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      Tab             =   1
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&1 - Allgemein"
      TabPicture(0)   =   "nlArtOptionen.frx":0216
      Tab(0).ControlEnabled=   0   'False
      Tab(0).ControlCount=   0
      TabCaption(1)   =   "&2 - Lagercodes"
      TabPicture(1)   =   "nlArtOptionen.frx":0232
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).ControlCount=   0
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   2280
      TabIndex        =   17
      Top             =   5040
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   840
      TabIndex        =   18
      Top             =   5040
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF5 
      Height          =   375
      Left            =   6120
      TabIndex        =   19
      Top             =   5040
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF2 
      Height          =   375
      Left            =   4680
      TabIndex        =   20
      Top             =   5040
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
End
Attribute VB_Name = "frmnlOptionen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim StartEditRow%

Const PI = 3.14159265358979

Dim TabNamen$(2)
Dim TabEnabled%(2)
Dim AktTab%

Dim iEditModus%

Dim yDiff%

Private Const DefErrModul = "NLARTOPTIONEN.FRM"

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

Private Sub cmdF2_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF2_Click")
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
        
With flxOptionen(AktTab)
    .Rows = .Rows + 1
    For j% = (.Rows - 2) To .row Step -1
        For i% = 0 To .Cols - 1
            .TextMatrix(j% + 1, i%) = .TextMatrix(j%, i%)
        Next i%
    Next j%
    For i% = 0 To .Cols - 1
        .TextMatrix(.row, i%) = ""
    Next i%
End With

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
Dim i%, start%, hTab%

hTab% = AktTab
With flxOptionen(hTab%)
    start% = 0
    
    For i% = start% To (.Cols - 1)
        .TextMatrix(.row, i%) = ""
    Next i%
End With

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
Dim i%, j%, l%, hTab%, row%, col%, Anzgefunden%, ind%, gef%(19)
Dim uhr%, st%, min%, MultiAuswahl%, LiefGef%, BmMulti%
Dim h$, h2$, s$, BetrLief$, Lief2$

If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    Call AuslesenFlex
    Call SpeicherIniLagercodes
    Call frmAction.SpeicherIniWerte

    Unload Me
ElseIf (AktTab = 1) Then
    Call EditOptionenTxt
Else
    MySendKeys "{TAB}", True
End If

Call DefErrPop
End Sub

Private Sub flxOptionen_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_KeyDown")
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

If (para.Newline) Then
    If (KeyCode = vbKeyF2) Then
        If (nlcmdF2.Enabled) Then
            nlcmdF2.Value = True
        End If
    ElseIf (KeyCode = vbKeyF5) Then
        If (nlcmdF5.Enabled) Then
            nlcmdF5.Value = True
        End If
    End If
Else
    If (KeyCode = vbKeyF2) Then
        If (cmdF2.Enabled) Then
            cmdF2.Value = True
        End If
    ElseIf (KeyCode = vbKeyF5) Then
        If (cmdF5.Enabled) Then
            cmdF5.Value = True
        End If
    End If
End If

Call DefErrPop
End Sub

Private Sub flxOptionen_KeyPress(index As Integer, KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_KeyPress")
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

'If (KeyAscii = Asc("<")) Then
'    cmdChange(0).Value = True
'ElseIf (KeyAscii = Asc(">")) Then
'    cmdChange(1).Value = True
'End If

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
Dim h$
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


'If (TypeOf ActiveControl Is TextBox) Then
'    If (ActiveControl.Name <> txtAuswahl(0).Name) Then
'        If (KeyCode = vbKeyDelete) Or (KeyCode = vbKeyBack) Then
'            EditAktiv% = True
'        End If
'    End If
'End If

If (Shift And vbAltMask) And (KeyCode >= 49) And (KeyCode <= 57) Then
    Call picTab_Click(KeyCode - 49)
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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%, TxtHe%, yDiff%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim iAdd%, iAdd2%, X%, y%
Dim h$, h2$, FormStr$
Dim c As Control

Call wpara.InitFont(Me)

Call RefreshTabControls

Call HoleIniLagercodes
Call OptionenBefuellen

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

With cmdF2
    .Width = TextWidth(cmdF5.Caption) + 150
    .Height = wpara.ButtonY
'    .Left = picStammdatenBack(0).Left + flxOptionen(1).Left + flxOptionen(1).Width + 150
'    .Top = picStammdatenBack(0).Top + flxOptionen(1).Top
    .Left = picStammdatenBack(0).Left + picStammdatenBack(0).Width + 150
    .Top = picStammdatenBack(0).Top '+ flxOptionen(1).Top
End With

With cmdF5
    .Width = cmdF2.Width
    .Height = cmdF2.Height
    .Left = cmdF2.Left
    .Top = cmdF2.Top + cmdF2.Height + 90
End With

cmdOk.Top = picStammdatenBack(0).Top + picStammdatenBack(0).Height + 300
cmdEsc.Top = cmdOk.Top

Me.Width = cmdF2.Left + cmdF2.Width + 600

cmdOk.Width = wpara.ButtonX
cmdOk.Height = wpara.ButtonY
cmdEsc.Width = wpara.ButtonX
cmdEsc.Height = wpara.ButtonY
cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

''''''''
If (para.Newline) Then
'    If (PixelX = 1680) Then
        iAdd = 210
'    Else
'        iAdd = 90
'    End If
    
    For Each c In Controls
        If (TypeOf c Is MSFlexGrid) Then
            With c
        '        .ScrollBars = flexScrollBarNone
                .BorderStyle = 0
                .Width = .Width - 90
                .Height = .Height - 90
                .GridLines = flexGridFlat
                .GridLinesFixed = flexGridFlat
                .GridColorFixed = .GridColor
                .BackColor = wpara.nlFlexBackColor    'vbWhite
                .BackColorBkg = wpara.nlFlexBackColor    'vbWhite
                .BackColorFixed = wpara.nlFlexBackColorFixed   ' RGB(199, 176, 123)
                .BackColorSel = wpara.nlFlexBackColorSel  ' RGB(232, 217, 172)
                .ForeColorSel = vbBlack
                
    '            .Left = .Left + iAdd
    '            .Top = .Top + iAdd
            End With
        End If
    Next
    
'    cmdOk.Top = cmdOk.Top + 2 * iAdd
'    cmdEsc.Top = cmdEsc.Top + 2 * iAdd
'    cmdF2.Top = cmdF2.Top + 2 * iAdd
'    cmdF5.Top = cmdF5.Top + 2 * iAdd
'    Width = Width + 2 * iAdd
'    Height = Height + 2 * iAdd

    iAdd2 = 450
    For i = 0 To 1
        picTab(i).Top = picTab(i).Top + iAdd2
        picStammdatenBack(i).Top = picStammdatenBack(i).Top + iAdd2
    Next i
    cmdOk.Top = cmdOk.Top + iAdd2
    cmdEsc.Top = cmdEsc.Top + iAdd2
    cmdF2.Top = cmdF2.Top + iAdd2
    cmdF5.Top = cmdF5.Top + iAdd2
    Height = Height + iAdd2
    
    With nlcmdOk
        .Init
        .Left = (Me.ScaleWidth - (2 * .Width + 300)) / 2
        .Top = picStammdatenBack(0).Top + picStammdatenBack(0).Height + iAdd + 600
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
        .Left = nlcmdOk.Left + nlcmdOk.Width + 300
        .Top = nlcmdOk.Top
        .Caption = cmdEsc.Caption
        .TabIndex = cmdEsc.TabIndex
        .Enabled = cmdEsc.Enabled
        .Default = cmdEsc.Default
        .Cancel = cmdEsc.Cancel
        .Visible = True
    End With
    cmdEsc.Visible = False

    With nlcmdF2
        .Init
        .Left = cmdF2.Left
        .Top = cmdF2.Top
        .Caption = cmdF2.Caption
        .TabIndex = cmdF2.TabIndex
        .Enabled = cmdF2.Enabled
        .Default = cmdF2.Default
        .Cancel = cmdF2.Cancel
        .Visible = True
    End With
    cmdF2.Visible = False

    With nlcmdF5
        .Init
        .Left = cmdF2.Left
        .Top = nlcmdF2.Top + nlcmdF2.Height + 90
        .Caption = cmdF5.Caption
        .TabIndex = cmdF5.TabIndex
        .Enabled = cmdF5.Enabled
        .Default = cmdF5.Default
        .Cancel = cmdF5.Cancel
        .Visible = True
    End With
    cmdF5.Visible = False

    Me.Width = nlcmdF2.Left + nlcmdF2.Width + 600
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
            ElseIf (TypeOf c Is CheckBox) Then
                c.Height = 0
                c.Width = c.Height
            End If
        End If
    Next
    On Error GoTo DefErr
    

    
With Me
    .ForeColor = RGB(180, 180, 180) ' vbWhite

    .FillStyle = vbSolid
    .FillColor = RGB(232, 217, 172)
    .FillColor = RGB(200, 200, 200)
    RoundRect .hdc, picTab(0).Left / Screen.TwipsPerPixelX - 1, picTab(0).Top / Screen.TwipsPerPixelY - 1, (picStammdatenBack(0).Left + picStammdatenBack(0).Width) / Screen.TwipsPerPixelX + 1, (picStammdatenBack(0).Top + picStammdatenBack(0).Height) / Screen.TwipsPerPixelY + 1 + 10, 20, 20

    .FillColor = RGB(200, 200, 200)
'    RoundRect .hdc, picTab(0).Left / Screen.TwipsPerPixelX - 1, picTab(0).Top / Screen.TwipsPerPixelY - 1, (picStammdatenBack(0).Left + picStammdatenBack(0).Width) / Screen.TwipsPerPixelX + 1, picTab(0).Top / Screen.TwipsPerPixelY + 20, 10, 10
'    Me.Line (picTab(0).Left + 15, picTab(0).Top + 150)-(picStammdatenBack(0).Left + picStammdatenBack(0).Width - 30, picTab(0).Top + 600), .FillColor, BF

    .FillColor = RGB(232, 217, 172)
    .ForeColor = .FillColor
    RoundRect .hdc, picTab(0).Left / Screen.TwipsPerPixelX, (picStammdatenBack(0).Top + picStammdatenBack(0).Height) / Screen.TwipsPerPixelY + 1 - 11, (picStammdatenBack(0).Left + picStammdatenBack(0).Width) / Screen.TwipsPerPixelX, (picStammdatenBack(0).Top + picStammdatenBack(0).Height) / Screen.TwipsPerPixelY + 1 + 9, 20, 20
End With
    
Else
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
    nlcmdF2.Visible = False
    nlcmdF5.Visible = False
End If


''''''''

Breite1% = frmAction.Left + (frmAction.Width - Me.Width) / 2
If (Breite1% < 0) Then Breite1% = 0
Me.Left = Breite1%
Hoehe1% = frmAction.Top + (frmAction.Height - Me.Height) / 2
If (Hoehe1% < 0) Then Hoehe1% = 0
Me.Top = Hoehe1%

TabEnabled(0) = True
Call picTab_Click(0)

Call DefErrPop
End Sub

Private Sub txtOptionen_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtOptionen_GotFocus")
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

With txtOptionen(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_GANZ

Call DefErrPop
End Sub

'Private Sub tabOptionen_Click(PreviousTab As Integer)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("tabOptionen_Click")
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
'If (tabOptionen.Visible = False) Then Call DefErrPop: Exit Sub
'
'Call TabDisable
'Call TabEnable(tabOptionen.Tab)
'
'Call DefErrPop
'End Sub

Sub OptionenBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OptionenBefuellen")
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
Dim h$

For j% = 1 To 1
    With flxOptionen(j%)
        .Rows = .FixedRows
        If (j% = 1) Then
            For i% = 0 To (AnzFixLagercodes - 1)
                h$ = FixLagercodes(i%).Code
                h$ = h$ + vbTab + Trim(FixLagercodes(i%).Bezeichnung)
                .AddItem h$
            Next i%
            For i% = 0 To (AnzLagercodes - 1)
                h$ = Lagercodes(i%).Code
                h$ = h$ + vbTab + Trim(Lagercodes(i%).Bezeichnung)
                .AddItem h$
            Next i%
            .Rows = MAX_LAGERCODES
        End If
        
        StartEditRow% = .FixedRows + AnzFixLagercodes%
        
        .FillStyle = flexFillRepeat
        .row = .FixedRows
        .col = 0
        .RowSel = StartEditRow% - 1
        .ColSel = .Cols - 1
        .CellBackColor = vbGrayText
        .FillStyle = flexFillSingle
        
        .row = StartEditRow%
        .col = 0
    End With
Next j%

Call DefErrPop
End Sub

Private Sub flxOptionen_DblClick(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_DblClick")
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

Call cmdOk_Click

Call DefErrPop
End Sub

Private Sub flxOptionen_RowColChange(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_RowColChange")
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
Dim row%

If (index = 1) Then
    row% = flxOptionen(index).row
    cmdF2.Enabled = (row% >= StartEditRow%)
    cmdF5.Enabled = cmdF2.Enabled
End If

Call DefErrPop
End Sub

Private Sub AuslesenFlex()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslesenFlex")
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
Dim h$

With flxOptionen(1)
    j% = 0
    For i% = (AnzFixLagercodes% + 1) To (.Rows - 1)
        h$ = Trim$(.TextMatrix(i%, 0))
        If (h$ <> "") Then
            Lagercodes(j%).Code = h$
            Lagercodes(j%).Bezeichnung = Trim$(.TextMatrix(i%, 1))

            j% = j% + 1
        End If
    Next i%
End With
AnzLagercodes = j%

StartKarteiReiter% = cboOptionen(0).ListIndex
MaxArtikelListeSize% = Val(txtOptionen(0).text)

Call DefErrPop
End Sub

Sub TabDisable()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabDisable")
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

AktTab = -1
For i% = 0 To 1
    Call PaintTab(i)
Next i
cmdF2.Visible = False
cmdF5.Visible = False
nlcmdF2.Visible = False
nlcmdF5.Visible = False

Call DefErrPop
End Sub

Sub TabEnable(hTab%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabEnable")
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

AktTab = hTab
Call PaintTab(hTab)

If (hTab% = 0) Then
    If (Me.Visible) Then
        cboOptionen(0).SetFocus
    End If
ElseIf (hTab% = 1) Then
    flxOptionen(hTab%).Visible = True
    If (para.Newline) Then
        nlcmdF2.Visible = True
        nlcmdF5.Visible = True
    Else
        cmdF2.Visible = True
        cmdF5.Visible = True
    End If

    If (Me.Visible) Then
        flxOptionen(hTab%).SetFocus
    End If
End If

Call DefErrPop
End Sub

Sub EditOptionenTxt()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditOptionenTxt")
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
Dim i%, hTab%, row%, col%, aRow%, uhr%, st%, min%, iZeilenTyp%
Dim s$, h$

EditModus% = 4

hTab% = AktTab
row% = flxOptionen(hTab%).row
col% = flxOptionen(hTab%).col

If (row% < StartEditRow%) Then
    Beep
    Call DefErrPop: Exit Sub
End If
                
With flxOptionen(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            
With frmEdit.txtEdit
    If (hTab% = 1) Then
        If (col% = 0) Then
            .MaxLength = 1
        Else
            .MaxLength = 30
        End If
        h$ = flxOptionen(hTab%).TextMatrix(row%, col%)
        .text = h$
        EditModus% = 1
    End If
    
    Load frmEdit
    
    With frmEdit
        .Left = picStammdatenBack(hTab%).Left + flxOptionen(hTab%).Left + flxOptionen(hTab%).ColPos(col%) + 45
        .Left = .Left + Me.Left + wpara.FrmBorderHeight
        .Top = picStammdatenBack(hTab%).Top + flxOptionen(hTab%).Top + (row% - flxOptionen(hTab%).TopRow + 1) * flxOptionen(hTab%).RowHeight(0)
        .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxOptionen(hTab%).ColWidth(col%)
        .Height = frmEdit.txtEdit.Height 'flxarbeit(0).RowHeight(1)
    End With
    With frmEdit.txtEdit
        .Width = frmEdit.ScaleWidth
'            .Height = frmEdit.ScaleHeight
        .Left = 0
        .Top = 0
        .BackColor = vbWhite
        .Visible = True
    End With
    
    
    frmEdit.Show 1
    
    With flxOptionen(hTab%)
        aRow% = .row
        .row = 0
        .CellFontBold = False
        .row = aRow%
    End With
            

    If (EditErg%) Then

        h$ = Trim$(EditTxt$)
        
        With flxOptionen(hTab%)
            flxOptionen(hTab%).TextMatrix(row%, col%) = h$
            If (.col < .Cols - 2) Then
                .col = .col + 1
            ElseIf (.row < .Rows - 1) Then
                .row = .row + 1
                .col = 0
            End If
        End With
    End If

End With

Call DefErrPop
End Sub

Sub RefreshTabControls()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("RefreshTabControls")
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
Dim i%, j%, TxtHe%, LblHe%, wi%, MaxWi%, iAdd%, X%, spBreite%, iRows%, RowsNeeded%, Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim OrgTab%
Dim h$, FormStr$
Dim c As Control

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)

For i% = 1 To 1
    Load picTab(i%)
Next i%

With picTab(0)
    .Left = 450
    .Top = 450
    .Height = .TextHeight("Äg") * 2 - 60
End With
With picStammdatenBack(0)
'    .Top = picTab(0).Top + .TextHeight("Äg") * 2 - 60 '(300 * wpara.BildFaktor)
    .Top = picTab(0).Top + picTab(0).Height ' .TextHeight("Äg") * 2 - 60 '(300 * wpara.BildFaktor)
End With
For i = 0 To 1
    TabNamen(i + 1) = Trim(Mid$(tabOptionen.TabCaption(i), 5))
    TabEnabled(i + 1) = True
    Call PaintTab(i)
Next i
Breite1% = picTab(1).Left + picTab(1).Width + 150

For i% = 0 To 0
    With picStammdatenBack(0)
        .Left = picTab(0).Left
        .Top = picTab(0).Top + .TextHeight("Äg") * 2 - 60 '(300 * wpara.BildFaktor)
        .Width = Breite1%
        .Height = 3000  'tabOptionen.Height - (.Top - tabOptionen.Top) - 210
        .BorderStyle = 0
    End With
Next i
For i% = 1 To 1
    With picStammdatenBack(i)
        .Left = picStammdatenBack(0).Left
        .Top = picStammdatenBack(0).Top
        .Width = picStammdatenBack(0).Width
        .Height = picStammdatenBack(0).Height
        .BorderStyle = picStammdatenBack(0).BorderStyle
    End With
Next i

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is Label) Then
        c.BackStyle = 0 'duchsichtig
    End If
    
    If (c.Name = picStammdatenBack(0).Name) Then
    ElseIf (c.Container.Name = picStammdatenBack(0).Name) Then
        If (Left(c.Name, 10) = "lblSection") Then
            c.Font.Size = c.Font.Size + 4
        End If
        
        If (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
            c.BackColor = vbWhite
        Else
            c.BackColor = RGB(232, 217, 172)
        End If
        
'        If (TypeOf c Is TextBox) Or (TypeOf c Is Label) Or (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Or (TypeOf c Is ComboBox) Then
        If (TypeOf c Is TextBox) Or (TypeOf c Is Label) Or (TypeOf c Is ComboBox) Then
            Font.Name = c.Font.Name
            Font.Size = c.Font.Size
            Font.Bold = c.Font.Bold
            c.Height = TextHeight("Äg") + 60
            If (TypeOf c Is TextBox) Then
            ElseIf (TypeOf c Is Label) Then
                c.Width = TextWidth(c.Caption) + 90
            Else
                c.Width = TextWidth(c.Caption) + 600
            End If
        ElseIf (TypeOf c Is MSFlexGrid) Then
            With c
                .FillStyle = flexFillRepeat
                .row = 0
                .col = 0
                .RowSel = .Rows - 1
                .ColSel = .Cols - 1
                .CellFontSize = i%
                .FillStyle = flexFillSingle
                .row = .FixedRows
                .col = .FixedCols
                
                .BorderStyle = 0
                .GridLines = flexGridFlat
                .GridLinesFixed = .GridLines
                .GridColorFixed = .GridColor
                .BackColor = vbWhite
                .BackColorBkg = vbWhite
                .BackColorFixed = RGB(199, 176, 123)
                If (.SelectionMode = flexSelectionFree) Then
                    .BackColorSel = RGB(135, 61, 52)
                    .ForeColorSel = vbWhite '.ForeColor
                Else
                    .BackColorSel = RGB(232, 217, 172)
                    .ForeColorSel = .ForeColor
                End If
                .Appearance = 0
            End With
        End If
    End If
Next
On Error GoTo DefErr




'txtStammdaten(2).Width = TextWidth(String(7, "X")) + 90
'txtStammdaten2(0).Width = TextWidth(String(8, "9")) + 90
'txtStammdaten7(0).Width = txtStammdaten2(0).Width
'txtStammdaten7(12).Width = TextWidth(String(4, "X")) + 90

LblHe% = lblOptionen(0).Height
TxtHe% = txtOptionen(0).Height
yDiff% = (TxtHe% - LblHe) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY
'yDiff% = TxtHe% - lblStammdaten(0).Height
        
'xadd = 120
'yAdd = yDiff + 30 + 15

Font.Bold = False   ' True

'''''''''''''''''
tabOptionen.Tab = 0
With flxOptionen(0)
    .Visible = False
End With

With lblOptionen(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
End With
For i% = 1 To 1
    With lblOptionen(i%)
        .Left = lblOptionen(0).Left
        .Top = lblOptionen(i% - 1).Top + LblHe + SpaceY(10)
    End With
Next i%

MaxWi% = 0
For i% = 0 To 1
    wi% = lblOptionen(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
With cboOptionen(0)
    .Left = lblOptionen(0).Left + MaxWi% + 105
    .Top = lblOptionen(0).Top - yDiff%
    .Clear
    MaxWi% = 0
    For i% = 1 To frmAction.tabStammdaten.Tabs
        h$ = Trim(frmAction.tabStammdaten.TabCaption(i% - 1))
        If (h$ <> "") Then
            h$ = Mid$(h$, 2)
            .AddItem h$
            wi% = TextWidth(h$)
            If (wi% > MaxWi%) Then
                MaxWi% = wi%
            End If
        End If
    Next i%
    .Width = MaxWi% + wpara.FrmScrollHeight + 300
    .ListIndex = StartKarteiReiter%
End With
With txtOptionen(0)
    .Left = cboOptionen(0).Left
    .Top = lblOptionen(1).Top - yDiff%
    .MaxLength = 4
    .Width = TextWidth("99999") + 150
    .text = Format(MaxArtikelListeSize%, "0")
End With
Hoehe1% = txtOptionen(0).Top + txtOptionen(0).Height + 180
Breite1% = cboOptionen(0).Left + cboOptionen(0).Width + 600

''''''
tabOptionen.Tab = 1
With flxOptionen(1)
    .Rows = 2
    .FixedRows = 1
    
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
    .Height = .RowHeight(0) * 11 '+ 90
    
    FormStr$ = "^LC|<Bezeichnung"
    FormStr$ = FormStr$ + "|^ "
    .FormatString = FormStr$
    
    .Rows = 1
    .SelectionMode = flexSelectionFree
    
    .Width = TextWidth(String(40, "W")) '+ 90
    .ColWidth(0) = TextWidth("99999")
    .ColWidth(1) = TextWidth(String(35, "X"))
    .ColWidth(2) = wpara.FrmScrollHeight

    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% '+ 90
End With
Hoehe2% = flxOptionen(1).Top + flxOptionen(1).Height + 180
Breite2% = flxOptionen(1).Left + flxOptionen(1).Width + 600
''''''''''''''''

'--------------------------
With picStammdatenBack(0)
    If (Hoehe1% > Hoehe2%) Then
        .Height = Hoehe1%
    Else
        .Height = Hoehe2%
    End If
    .Height = .Height + 900
    
    If (Breite1% > Breite2%) Then
        .Width = Breite1%
    Else
        .Width = Breite2%
    End If
            
    .BackColor = RGB(232, 217, 172)
    Call wpara.FillGradient(picStammdatenBack(0), 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, RGB(232, 217, 172), RGB(252, 247, 202))
    picStammdatenBack(0).Line (0, .ScaleHeight - (30 * wpara.BildFaktor) * 15)-(.ScaleWidth, .ScaleHeight), .BackColor, BF
End With

For i% = 1 To 1
    With picStammdatenBack(i)
        .Left = picStammdatenBack(0).Left
        .Top = picStammdatenBack(0).Top
        .Width = picStammdatenBack(0).Width
        .Height = picStammdatenBack(0).Height
        .BorderStyle = picStammdatenBack(0).BorderStyle
        
        BitBlt .hdc, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, picStammdatenBack(0).hdc, 0, 0, SRCCOPY
    End With
Next i

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Call DefErrPop
End Sub

Sub PaintTab(index)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PaintTab")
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
Dim i%, TextHe%
Dim RetVal&, lColor&, bColor&(1)
Dim xStart#, X#, y#
Dim h$
Dim c As Control

'Call DefErrPop: Exit Sub
With picTab(index)
    If (index = 0) Then
'        .Left = picStammdatenBack(0).Left + 15
    Else
        .Left = picTab(index - 1).Left + picTab(index - 1).Width '+ 90
    End If
    
    .Top = picTab(0).Top
    .Width = 3000   ' tabOptionen.Width - 3 * wpara.LinksX
    .Height = picTab(0).Height
    .BorderStyle = 0
    
    .Enabled = False
    If (TabEnabled(0) = 0) Then
        bColor(0) = RGB(150, 150, 150)
        bColor(1) = RGB(165, 165, 165)
    ElseIf (index = AktTab) Then
        bColor(0) = picStammdatenBack(0).BackColor
        bColor(1) = RGB(242, 237, 192)  'bColor(0)
        .Enabled = True
    ElseIf (TabEnabled(index + 1)) Then
        bColor(0) = RGB(199, 176, 123)
        bColor(1) = RGB(214, 191, 138)
        .Enabled = True
    Else
        bColor(0) = RGB(150, 150, 150)
        bColor(1) = RGB(165, 165, 165)
    End If
    
    .BackColor = RGB(200, 200, 200)
    
    .FillStyle = vbSolid
    .FillColor = bColor(0)
    .ForeColor = bColor(0)
    RoundRect .hdc, 0, 0, .Width, .Height, 10, 10
    
    .FillColor = bColor(1)
    .ForeColor = .FillColor
    RoundRect .hdc, 2, 2, .Width, 10, 10, 10
    picTab(index).Line (30, 90)-(.Width, .Height / 2), .FillColor, BF
    
    TextHe = .TextHeight("Äg")
    
    .CurrentX = 90
    .CurrentY = (.Height - TextHe) / 2
    
    If (TabEnabled(0) = 0) Then
        .ForeColor = vbWhite
    ElseIf (index = AktTab) Then
        .ForeColor = RGB(135, 61, 52) ' vbWhite
    Else
        .ForeColor = vbWhite
    End If
    .FillStyle = vbSolid
    .FillColor = .ForeColor
    RoundRect .hdc, .CurrentX / Screen.TwipsPerPixelX, (.CurrentY) / Screen.TwipsPerPixelY, (.CurrentX + TextHe) / Screen.TwipsPerPixelX, (.CurrentY + TextHe) / Screen.TwipsPerPixelY, 5, 5
    
    If (TabEnabled(0) = 0) Then
        .ForeColor = .BackColor
    ElseIf (index = AktTab) Then
        .ForeColor = vbWhite
    Else
        .ForeColor = .BackColor
    End If
    h$ = CStr(index + 1)
    .CurrentX = 90 + (TextHe - .TextWidth(h$)) / 2
    picTab(index).Print h$;
    
    If (TabEnabled(0) = 0) Then
        .ForeColor = vbWhite
    ElseIf (index = AktTab) Then
        .ForeColor = RGB(135, 61, 52) ' vbWhite
    Else
        .ForeColor = vbWhite
    End If
    h = TabNamen(index + 1)
    .CurrentX = 60 + TextHe + 150
    picTab(index).Print h$;
    
    .Width = .CurrentX + 1800

    .ForeColor = RGB(200, 200, 200) ' vbWhite
    
    xStart = .CurrentX + 150
    For i = 0 To 180
        y = -Sin((i + 90) * PI / 180) + 1
        y = y * .ScaleHeight / 2
        X = i * 510# / 180
        picTab(index).Line (xStart + X, 0)-(xStart + X, y), .ForeColor
        SetPixel .hdc, (xStart + X) / Screen.TwipsPerPixelX, y / Screen.TwipsPerPixelY + 1, bColor(0)
    Next i
    .Width = xStart + 480   ' 600
    .Visible = True
    
    .Refresh
End With

picStammdatenBack(index).Visible = (index = AktTab)
If (index = AktTab) Then
    On Error Resume Next
    For Each c In Controls
        If (c.tag <> "0") Then
            If (c.Container.Name = picStammdatenBack(0).Name) Then
                If (c.Container.index = index) Then
                    If (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
        '                If (TypeOf c Is ComboBox) Then
        '                    Call wpara.ControlBorderless(c)
        '                ElseIf (c.Appearance = 1) Then
        '                    Call wpara.ControlBorderless(c, 2, 2)
        '                Else
        '                    Call wpara.ControlBorderless(c, 1, 1)
        '                End If
        
                        If (c.Enabled) And (c.Locked = 0) Then
                            c.BackColor = vbWhite
                        Else
                            c.BackColor = lblOptionen(0).BackColor
                        End If
                        
                        If (c.Visible) Then
                            With c.Container
                                .ForeColor = RGB(180, 180, 180) ' vbWhite
                                .FillStyle = vbSolid
                                .FillColor = c.BackColor
                
                                RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
                            End With
                        End If
                    End If
                End If
            End If
        End If
    Next
    picStammdatenBack(index).Refresh
    On Error GoTo DefErr
End If

'tabOptionen.Visible = False

Call DefErrPop
End Sub

Private Sub picTab_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picTab_Click")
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
'If (tabStammdaten.Visible = False) Then Call DefErrPop: Exit Sub

If (TabEnabled(0)) And (TabEnabled(index + 1)) Then
    Call TabDisable
    Call TabEnable(index)
End If

Call DefErrPop
End Sub

Private Function SpaceY%(Optional AnzPixel% = 5)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpaceY%")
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

SpaceY = (2 * yDiff + 30 + 15 + AnzPixel * Screen.TwipsPerPixelY) * wpara.FaktorY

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

Private Sub nlcmdF2_Click()
Call cmdF2_Click
End Sub

Private Sub nlcmdF5_Click()
Call cmdF5_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If (para.Newline) Then
    If (KeyAscii = 13) Then
        Call nlcmdOk_Click
        Exit Sub
    ElseIf (KeyAscii = 27) And (nlcmdEsc.Visible) Then
        Call nlcmdEsc_Click
        Exit Sub
'    ElseIf (TypeOf ActiveControl Is TextBox) Then
'        If (iEditModus% <> 1) Then
'            If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
'            If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And (((iEditModus% <> 2) And (iEditModus% <> 4)) Or (Chr$(KeyAscii) <> ".")) Then
'                Beep
'                KeyAscii = 0
'            End If
'        End If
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


