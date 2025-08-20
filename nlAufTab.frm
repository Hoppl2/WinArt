VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmnlAufTab 
   AutoRedraw      =   -1  'True
   Caption         =   "Kalkulations-Tabellen"
   ClientHeight    =   9900
   ClientLeft      =   -15
   ClientTop       =   585
   ClientWidth     =   14505
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9900
   ScaleWidth      =   14505
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   4200
      Picture         =   "nlAufTab.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   3960
      Picture         =   "nlAufTab.frx":00B9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   3720
      Picture         =   "nlAufTab.frx":016D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picTab 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   735
      Index           =   0
      Left            =   9240
      ScaleHeight     =   735
      ScaleWidth      =   2055
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   3600
      Width           =   2055
   End
   Begin VB.PictureBox picStammdatenBack 
      AutoRedraw      =   -1  'True
      Height          =   1335
      Index           =   1
      Left            =   6120
      ScaleHeight     =   1275
      ScaleWidth      =   5235
      TabIndex        =   2
      Top             =   1560
      Width           =   5295
      Begin MSFlexGridLib.MSFlexGrid flxOptionen 
         Height          =   720
         Index           =   1
         Left            =   1200
         TabIndex        =   3
         Top             =   240
         Width           =   2775
         _ExtentX        =   4895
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
      Height          =   1335
      Index           =   0
      Left            =   360
      ScaleHeight     =   1275
      ScaleWidth      =   5235
      TabIndex        =   0
      Top             =   1680
      Width           =   5295
      Begin MSFlexGridLib.MSFlexGrid flxOptionen 
         Height          =   720
         Index           =   0
         Left            =   600
         TabIndex        =   1
         Top             =   240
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
   Begin VB.CommandButton cmdAMPV 
      Caption         =   "&AMPV"
      Height          =   450
      Left            =   4680
      TabIndex        =   4
      Top             =   3840
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdF5 
      Caption         =   "Entfernen (F5)"
      Height          =   450
      Left            =   7440
      TabIndex        =   6
      Top             =   3840
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdF2 
      Caption         =   "Einfügen (F2)"
      Height          =   450
      Left            =   6120
      TabIndex        =   5
      Top             =   3840
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2280
      TabIndex        =   8
      Top             =   3960
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   720
      TabIndex        =   7
      Top             =   3960
      Width           =   1200
   End
   Begin TabDlg.SSTab tabOptionen 
      Height          =   885
      Left            =   360
      TabIndex        =   9
      Top             =   360
      Width           =   10380
      _ExtentX        =   18309
      _ExtentY        =   1561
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
      TabCaption(0)   =   "&1 - Aufschlagstab."
      TabPicture(0)   =   "nlAufTab.frx":0216
      Tab(0).ControlEnabled=   0   'False
      Tab(0).ControlCount=   0
      TabCaption(1)   =   "&2 - Preiserstellung"
      TabPicture(1)   =   "nlAufTab.frx":0232
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).ControlCount=   0
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   2280
      TabIndex        =   14
      Top             =   4920
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   840
      TabIndex        =   15
      Top             =   4920
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF5 
      Height          =   375
      Left            =   7560
      TabIndex        =   16
      Top             =   4680
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF2 
      Height          =   375
      Left            =   6120
      TabIndex        =   17
      Top             =   4680
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdAMPV 
      Height          =   375
      Left            =   4800
      TabIndex        =   18
      Top             =   4680
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
End
Attribute VB_Name = "frmnlAufTab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const PI = 3.14159265358979

Dim TabNamen$(2)
Dim TabEnabled%(2)
Dim AktTab%

Dim iEditModus%

Dim yDiff%

Private Const DefErrModul = "NLAUFTAB.FRM"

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
    If (hTab% = 0) Then start% = 1
    For i% = start% To (.Cols - 1)
        .TextMatrix(.row, i%) = ""
    Next i%
End With

Call DefErrPop
End Sub

Private Sub cmdAMPV_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdAMPV_Click")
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
    .TextMatrix(.row, 2) = "AMPV"
    .SetFocus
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
    Call AuslesenFlexKontrollen
    Call SpeicherIniAufschlagsTabelle
    Call SpeicherIniRundungen

    Unload Me
Else
    hTab% = AktTab
    If (hTab% < 5) Then
        row% = flxOptionen(hTab%).row
        col% = flxOptionen(hTab%).col
        If (hTab% = 0) And (row% = MAX_AUFSCHLAEGE) Then
            Call MessageBox("Falls Sie in dieser Zeile Werte eintragen, werden diese zur Kalkulation der Besorger herangezogen !", vbInformation)
        End If
        
        s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, 0))
        
        Select Case flxOptionen(hTab%).col
            Case 0
                If (hTab% = 1) Then
                    Call EditOptionenLst
                End If
            Case 1
                Call EditOptionenLst
            Case 2
                Call EditOptionenTxt
            Case 3
                Call EditOptionenTxt
        End Select
    End If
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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim iAdd%, iAdd2%
Dim h$, h2$, FormStr$
Dim c As Control


Call wpara.InitFont(Me)

Call RefreshTabControls

Call HoleIniAufschlagsTabelle
Call HoleIniRundungen
Call OptionenBefuellen
'
Font.Bold = False   ' True

'''''''''''''''''''''''''''''''''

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

With cmdAMPV
    .Width = cmdF2.Width
    .Height = cmdF2.Height
    .Left = cmdF2.Left
    .Top = cmdF2.Top
End With

cmdOk.Top = picStammdatenBack(0).Top + picStammdatenBack(0).Height + 300
cmdEsc.Top = cmdOk.Top

Me.Width = cmdF2.Left + cmdF2.Width + 600

''''''''''''''''''''''''''''

cmdOk.Width = wpara.ButtonX
cmdOk.Height = wpara.ButtonY
cmdEsc.Width = wpara.ButtonX
cmdEsc.Height = wpara.ButtonY
cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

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
    cmdAMPV.Top = cmdAMPV.Top + iAdd2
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

    With nlcmdAMPV
        .Init
        .Left = cmdF2.Left
        .Top = cmdF2.Top
        .Caption = cmdAMPV.Caption
        .TabIndex = cmdAMPV.TabIndex
        .Enabled = cmdAMPV.Enabled
        .Default = cmdAMPV.Default
        .Cancel = cmdAMPV.Cancel
        .Visible = True
    End With
    cmdAMPV.Visible = False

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
    nlcmdAMPV.Visible = False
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

'cmdAMPV.Visible = True
'cmdF2.Visible = False
'cmdF5.Visible = True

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
''Select Case tabOptionen.Tab
''    Case 0
''        flxOptionen(0).SetFocus
''    Case 1
''        flxOptionen(1).SetFocus
''    Case 2
''        flxOptionen(2).SetFocus
''    Case 3
''        txtOptionenAutomatik(0).SetFocus
''End Select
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
Dim i%, j%, k%, l%, ind%
Dim h$, h2$, h3$

For j% = 0 To 1
    With flxOptionen(j%)
        .Rows = 1
        If (j% = 0) Then
            For i% = 0 To (MAX_AUFSCHLAEGE - 1)
                If (i% = (MAX_AUFSCHLAEGE - 1)) Then
                    h$ = "v"
                Else
                    h$ = Str$(i% + 1)
                End If
                ind% = AufschlagsTabelle(i%).PreisBasis
                If (ind% > 0) Then
                    If (ind% = 1) Then
                        h2$ = "NN-AEP"
                    ElseIf (ind% = 2) Then
                        h2$ = "Stamm-AEP"
                    Else
                        h2$ = "Taxe-AEP"
                    End If
                    h$ = h$ + vbTab + h2$ + vbTab
                    If (AufschlagsTabelle(i%).Aufschlag = 211) Then
                        h2$ = "AMPV"
                    Else
                        h2$ = Str$(AufschlagsTabelle(i%).Aufschlag)
                    End If
                    h$ = h$ + h2$
                End If
                .AddItem h$
            Next i%
            .Rows = MAX_AUFSCHLAEGE + 1
            .FillStyle = flexFillRepeat
            .row = .Rows - 1
            .col = 0
            .RowSel = .row
            .ColSel = .Cols - 1
            .CellBackColor = vbWhite
            .FillStyle = flexFillSingle
        ElseIf (j% = 1) Then
            For i% = 0 To (AnzRundungen% - 1)
                h$ = RTrim$(Rundungen(i%).bedingung.wert1)
                h$ = h$ + vbTab + RTrim$(Rundungen(i%).bedingung.op)
                h$ = h$ + vbTab + RTrim$(Rundungen(i%).bedingung.wert2)
                h$ = h$ + vbTab + RTrim$(Rundungen(i%).Gerundet)
                .AddItem h$
            Next i%
            .Rows = MAX_RUNDUNGEN
        End If
        .row = 1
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

Private Sub AuslesenFlexKontrollen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslesenFlexKontrollen")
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
Dim i%, j%, k%, ind%
Dim h$, Send$, BetrLief$, Lief2$, BetrTage$, tag$, Aktiv$

With flxOptionen(0)
    For i% = 1 To (.Rows - 1)
        h$ = RTrim$(.TextMatrix(i%, 1))
        If (h$ <> "") Then
            If (h$ = "NN-AEP") Then
                ind% = 1
            ElseIf (h$ = "Stamm-AEP") Then
                ind% = 2
            ElseIf (h$ = "Taxe-AEP") Then
                ind% = 3
            End If
        Else
            ind% = 0
        End If
        AufschlagsTabelle(i% - 1).PreisBasis = ind%
        If (ind% > 0) Then
            h$ = RTrim$(.TextMatrix(i%, 2))
            If (h$ = "AMPV") Then
                AufschlagsTabelle(i% - 1).Aufschlag = 211
            Else
                AufschlagsTabelle(i% - 1).Aufschlag = Val(h$)
            End If
        End If
    Next i%
End With

With flxOptionen(1)
    j% = 0
    For i% = 1 To (.Rows - 1)
        h$ = RTrim$(.TextMatrix(i%, 0))
        If (h$ <> "") Then
            Rundungen(j%).bedingung.wert1 = h$
            Rundungen(j%).bedingung.op = RTrim$(.TextMatrix(i%, 1))
            
            h$ = RTrim$(.TextMatrix(i%, 2))
            Rundungen(j%).bedingung.wert2 = h$
            
            h$ = RTrim$(.TextMatrix(i%, 3))
            Rundungen(j%).Gerundet = h$
            
            j% = j% + 1
        End If
    Next i%
End With
AnzRundungen% = j%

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
cmdAMPV.Visible = False
nlcmdF2.Visible = False
nlcmdF5.Visible = False
nlcmdAMPV.Visible = False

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

flxOptionen(hTab%).Visible = True
If (Me.Visible) Then
    flxOptionen(hTab%).SetFocus
End If
If (hTab% = 0) Then
    flxOptionen(hTab%).col = 1
    If (para.Newline) Then
        nlcmdAMPV.Visible = True
        nlcmdF5.Visible = True
    Else
        cmdAMPV.Visible = True
        cmdF5.Visible = True
    End If
Else
    If (para.Newline) Then
        nlcmdF2.Visible = True
        nlcmdF5.Visible = True
    Else
        cmdF2.Visible = True
        cmdF5.Visible = True
    End If
End If

Call DefErrPop
End Sub

Sub EditOptionenLst()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditOptionenLst")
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
Dim i%, hTab%, row%, col%, xBreit%, ind%, aRow%
Dim s$, h$

hTab% = AktTab
row% = flxOptionen(hTab%).row
col% = flxOptionen(hTab%).col
s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, 0))

xBreit% = False
                
With flxOptionen(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            

With frmEdit.lstEdit
    .Clear
    Select Case col%
        Case 0
            If (hTab% = 1) Then
                .AddItem "wenn"
                .AddItem "sonst"
                .AddItem String$(50, "-")
                .AddItem "1.1x"
                .AddItem "1.xx"
                .AddItem String$(50, "-")
                .AddItem "Abbruch:billiger(%)"
                .AddItem "Abbruch:billiger(DM)"
                .AddItem "Abbruch:teurer(%)"
                .AddItem "Abbruch:teurer(DM)"
            End If
            
        Case 1
            If (hTab% = 0) Then
                .AddItem "NN-AEP"
                .AddItem "Stamm-AEP"
                .AddItem "Taxe-AEP"
            ElseIf (hTab% = 1) Then
                .AddItem "<"
                .AddItem "<="
                .AddItem "="
                .AddItem "<>"
                .AddItem ">="
                .AddItem ">"
            End If
            
    
        Case 2
            If (s$ = "Lieferant") Then
                For i% = 1 To AnzLiefNamen%
                    h$ = LiefNamen$(i% - 1)
                    .AddItem h$
                Next i%
            End If
    End Select


    .ListIndex = 0
    s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, col%))
    If (InStr(s$, "*") > 0) Then s$ = "?-fach"
    If (s$ <> "") Then
        If (col% = 5) Or (col% = 6) Then
            s$ = "(" + s$ + ")"
        End If
        For i% = 0 To (.ListCount - 1)
            .ListIndex = i%
            h$ = .text
            If (col% = 4) Or (col% = 5) Then
                If (InStr(h$, s$) > 0) Then
                    Exit For
                End If
            ElseIf (s$ = h$) Then
                Exit For
            End If
        Next i%
    End If
    
    Load frmEdit
    
    With frmEdit
        .Left = picStammdatenBack(hTab%).Left + flxOptionen(hTab%).Left + flxOptionen(hTab%).ColPos(col%) + 45
        .Left = .Left + Me.Left + wpara.FrmBorderHeight
        .Top = picStammdatenBack(hTab%).Top + flxOptionen(hTab%).Top + flxOptionen(hTab%).RowHeight(0)
        .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        If (xBreit%) Then
            .Width = TextWidth("Zeilenwert-Auftrag (ZW)") + wpara.FrmScrollHeight + 90
        Else
            .Width = flxOptionen(hTab%).ColWidth(col%)
        End If
'        .Height = flxOptionen(hTab%).Height - flxOptionen(hTab%).RowPos(1)
        .Height = flxOptionen(hTab%).Height - flxOptionen(hTab%).RowHeight(0)
    End With
    With frmEdit.lstEdit
        .Height = frmEdit.ScaleHeight
        frmEdit.Height = .Height
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        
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
        h$ = EditTxt$
        
        With flxOptionen(hTab%)
            If (Left$(h$, 1) <> "-") Then
                If (col% = 5) Or (col% = 6) Then
                    ind% = InStr(h$, "(")
                    If (ind% > 0) Then
                        h$ = Mid$(h$, ind% + 1, 2)
                    End If
                End If
                .TextMatrix(row%, col%) = h$
                If (.col < .Cols - 2) Then .col = .col + 1
                If (.col < .Cols - 2) And (.ColWidth(.col) = 0) Then .col = .col + 1
            End If
        End With
    End If

End With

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
s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, 0))
iZeilenTyp% = ZeilenTyp%(s$)
                
With flxOptionen(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            
With frmEdit.txtEdit
    Select Case col%
        Case 0, 1
            .MaxLength = 3
            h$ = flxOptionen(hTab%).TextMatrix(row%, col%)
            .text = h$
            EditModus% = 1
        Case 2
            If (hTab% = 0) Then
                .MaxLength = 0
                h$ = flxOptionen(hTab%).TextMatrix(row%, col%)
                .text = h$
            ElseIf (hTab% = 1) Then
                h$ = Trim(flxOptionen(hTab%).TextMatrix(row%, col%))
                If (h$ = "") Then
                    If (iZeilenTyp% = 0) Then
                        .MaxLength = 1
                        h$ = "0"
                    ElseIf (iZeilenTyp% = 1) Then
                        .MaxLength = 2
                        h$ = "00"
                    Else
                        .MaxLength = 3
                        h$ = "000"
                    End If
                Else
                    .MaxLength = 0
                End If
                .text = h$
            End If
        Case 3
            If (iZeilenTyp% > 1) Then Call DefErrPop: Exit Sub

            .MaxLength = 4
            h$ = Trim(flxOptionen(hTab%).TextMatrix(row%, col%))
            If (h$ = "") Then
                If (iZeilenTyp% = 0) Then
                    h$ = "1.10"
                ElseIf (iZeilenTyp% = 1) Then
                    h$ = "1.00"
                End If
            Else
                .MaxLength = 0
            End If
            .text = h$
    End Select


    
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
        h$ = UCase$(Trim$(EditTxt$))
        
        With flxOptionen(hTab%)
            flxOptionen(hTab%).TextMatrix(row%, col%) = h$
            If (.col < .Cols - 2) Then .col = .col + 1
            If (.col < .Cols - 2) And (.ColWidth(.col) = 0) Then .col = .col + 1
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




'LblHe% = lblOptionen(0).Height
'TxtHe% = txtOptionen(0).Height
'yDiff% = (TxtHe% - LblHe) / Screen.TwipsPerPixelY
'yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY
        
'xadd = 120
'yAdd = yDiff + 30 + 15

Font.Bold = False   ' True

'''''''''''''''''
        
For j% = 0 To 1
    With flxOptionen(j%)
        .Rows = 2
        .FixedRows = 1
        
        .Top = 2 * wpara.TitelY
        .Left = wpara.LinksX
        .Height = .RowHeight(0) * 11 + 90
        
        If (j% = 0) Then
            .Cols = 3
            FormStr$ = "^Nr|^Preisbasis|^+ Aufschlag in %"
        ElseIf (j% = 1) Then
            .Cols = 5
            FormStr$ = "^Wert1|^Bedingung|^Wert2|^Rundung"
        End If
        FormStr$ = FormStr$ + "|^ "
       
        .FormatString = FormStr$
        .Rows = 1
        .SelectionMode = flexSelectionFree
    End With
Next j%



tabOptionen.Tab = 0
With flxOptionen(0)
    .Width = TextWidth(String(40, "W")) + 90
    .ColWidth(0) = TextWidth("9999")
    .ColWidth(1) = .Width / 2
    .ColWidth(2) = 0
    .ColWidth(3) = 0

    spBreite% = 0
    For i% = 0 To (.Cols - 2)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(2) = .Width - spBreite% '- 90

    Hoehe1% = .Top + .Height + 180
    Breite1% = .Left + .Width + 600
End With

tabOptionen.Tab = 1
With flxOptionen(1)
    .Width = flxOptionen(0).Width
    
    .ColWidth(0) = 0
    .ColWidth(1) = TextWidth(" Bedingung  ")
    .ColWidth(2) = TextWidth(" Bedingung  ")
    .ColWidth(3) = TextWidth(" Bedingung       ")
    .ColWidth(4) = 0
    
    spBreite% = 0
    For i% = 1 To .Cols - 2
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(0) = .Width - spBreite% '- 90
    
    Hoehe2% = .Top + .Height + 180
    Breite2% = .Left + .Width + 600
End With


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

tabOptionen.Visible = False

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
'If (Index = AktTab) Then
'    On Error Resume Next
'    For Each c In Controls
'        If (c.tag <> "0") Then
'            If (c.Container.Name = picStammdatenBack(0).Name) Then
'                If (c.Container.Index = Index) Then
'                    If (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
'        '                If (TypeOf c Is ComboBox) Then
'        '                    Call wpara.ControlBorderless(c)
'        '                ElseIf (c.Appearance = 1) Then
'        '                    Call wpara.ControlBorderless(c, 2, 2)
'        '                Else
'        '                    Call wpara.ControlBorderless(c, 1, 1)
'        '                End If
'
'                        If (c.Enabled) And (c.Locked = 0) Then
'                            c.BackColor = vbWhite
'                        Else
'                            c.BackColor = lblOptionen(0).BackColor
'                        End If
'
'                        If (c.Visible) Then
'                            With c.Container
'                                .ForeColor = RGB(180, 180, 180) ' vbWhite
'                                .FillStyle = vbSolid
'                                .FillColor = c.BackColor
'
'                                RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
'                            End With
'                        End If
'                    End If
'                End If
'            End If
'        End If
'    Next
'    picStammdatenBack(Index).Refresh
'    On Error GoTo DefErr
'End If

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

Private Sub nlcmdAMPV_Click()
Call cmdAMPV_Click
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
