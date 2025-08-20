VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlbutton.ocx"
Begin VB.Form frmListArt 
   AutoRedraw      =   -1  'True
   Caption         =   "Ausdruck Kundendaten"
   ClientHeight    =   8355
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   17340
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   17340
   Begin VB.CommandButton cmdF5 
      Caption         =   "Entfernen (F5)"
      Height          =   450
      Left            =   600
      TabIndex        =   27
      Top             =   7440
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.PictureBox picfmeEinschränkung 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   2895
      Left            =   480
      ScaleHeight     =   2895
      ScaleWidth      =   8655
      TabIndex        =   3
      Tag             =   "&Einschränkungen"
      Top             =   3960
      Width           =   8655
      Begin VB.ComboBox cboEinschränkung 
         Height          =   315
         Index           =   0
         Left            =   7080
         Style           =   2  'Dropdown-Liste
         TabIndex        =   11
         Top             =   0
         Width           =   975
      End
      Begin VB.ComboBox cboEinschränkung 
         Height          =   315
         Index           =   1
         Left            =   7080
         Style           =   2  'Dropdown-Liste
         TabIndex        =   13
         Top             =   360
         Width           =   855
      End
      Begin VB.CheckBox chkEinschränkung 
         Caption         =   "nur Artikel mit vorgeschriebener &BM"
         Height          =   195
         Index           =   1
         Left            =   0
         TabIndex        =   5
         Top             =   720
         Width           =   3855
      End
      Begin VB.CheckBox chkEinschränkung 
         Caption         =   "nur &selbsterfasste Artikel"
         Height          =   195
         Index           =   2
         Left            =   0
         TabIndex        =   6
         Top             =   1080
         Width           =   3855
      End
      Begin VB.CheckBox chkEinschränkung 
         Caption         =   "nur &Kurzläufer"
         Height          =   195
         Index           =   3
         Left            =   0
         TabIndex        =   7
         Top             =   1440
         Width           =   3855
      End
      Begin VB.CheckBox chkEinschränkung 
         Caption         =   "nur Artikel mit &Festbetrag"
         Height          =   195
         Index           =   4
         Left            =   0
         TabIndex        =   8
         Top             =   1800
         Width           =   3855
      End
      Begin VB.CheckBox chkEinschränkung 
         Caption         =   "nur Artikel &mit 'FB < AVP'"
         Height          =   195
         Index           =   5
         Left            =   0
         TabIndex        =   9
         Top             =   2160
         Width           =   3855
      End
      Begin VB.CheckBox chkEinschränkung 
         Caption         =   "nur freie &Artikel (ohne Lieferant)"
         Height          =   195
         Index           =   0
         Left            =   0
         TabIndex        =   4
         Top             =   360
         Width           =   2775
      End
      Begin VB.Label lblEinschränkung 
         Caption         =   "&VK-Platz-Lager"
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
         Left            =   4440
         TabIndex        =   12
         Top             =   600
         Width           =   2520
      End
      Begin VB.Label lblEinschränkung 
         Caption         =   "&Interne Streichung"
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
         Left            =   4440
         TabIndex        =   10
         Top             =   120
         Width           =   2520
      End
      Begin VB.Label lblchkEinschränkung 
         Caption         =   "aaa"
         Height          =   255
         Index           =   0
         Left            =   3240
         TabIndex        =   26
         Top             =   360
         Visible         =   0   'False
         Width           =   1335
      End
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   7080
      Picture         =   "ListArt.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   240
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   7320
      Picture         =   "ListArt.frx":00A9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   240
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   7560
      Picture         =   "ListArt.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   240
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.Timer tmrStart 
      Interval        =   100
      Left            =   6120
      Top             =   480
   End
   Begin VB.ComboBox cboListArt 
      Height          =   315
      Index           =   0
      Left            =   3360
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   1
      Top             =   120
      Width           =   975
   End
   Begin VB.PictureBox picQuittieren 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000018&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   6840
      ScaleHeight     =   465
      ScaleWidth      =   825
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   2400
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2040
      Left            =   8400
      ScaleHeight     =   2010
      ScaleWidth      =   4065
      TabIndex        =   16
      Top             =   5880
      Visible         =   0   'False
      Width           =   4095
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   17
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
         TabIndex        =   18
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   3000
      TabIndex        =   14
      Top             =   7320
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   4560
      TabIndex        =   15
      Top             =   7320
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxListArt 
      Height          =   2760
      Left            =   1320
      TabIndex        =   2
      Top             =   960
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   4868
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      HighLight       =   2
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid flxSortierung 
      Height          =   480
      Left            =   6240
      TabIndex        =   19
      Top             =   1680
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   847
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   4560
      TabIndex        =   24
      Top             =   7920
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   3120
      TabIndex        =   25
      Top             =   7920
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF5 
      Height          =   375
      Left            =   720
      TabIndex        =   28
      Top             =   8040
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lblListArt 
      Caption         =   "Auswahl Artikel-&Liste"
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
      Left            =   360
      TabIndex        =   0
      Top             =   240
      Width           =   2520
   End
End
Attribute VB_Name = "frmListArt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim LISTART_OP As String
Dim LISTART_APO As String

Dim EditAktiv%

Dim iEditModus%

Dim ListArtFelder$()
Dim ListArtTypen$

Dim AktListenNr%
Dim MaxListenNr%

Private Const DefErrModul = "LISTART.FRM"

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

With cboListArt(0)
    Dim l&
    Dim h$, sSection$
    
    h$ = cboListArt(0).text
    If (MessageBox("Listendefiniton '" + Trim(Left$(.text, 100)) + "' entfernen ?", vbYesNo Or vbDefaultButton2 Or vbQuestion, "Listendefiniton entfernen") = vbYes) Then
        h$ = Space$(100)
        sSection$ = Format(Val(Right$(.text, 5)) - 300, "000")
        l& = WritePrivateProfileString(sSection$, "Name", h, LISTART_APO)
        
        Unload Me
    End If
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
Dim l&
Dim h$

If (ActiveControl.Name = flxListArt.Name) Then
    If (ActiveControl.col < 2) Then
        Call EditListArtLst
    Else
        Call EditListArtTxt
    End If
    EditAktiv% = True
ElseIf (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    AktListenName$ = ""
    AktListenNr% = 0
    If (cboListArt(0).ListIndex = 0) Then
        EditAktiv% = True
    Else
        h$ = cboListArt(0).text
        AktListenName$ = Trim(Left$(h$, 100))
        AktListenNr% = Val(Right$(h$, 5))
    End If
    If (EditAktiv%) Then
        Call SpeicherListenDefinition
    End If
    If (AktListenNr% > 0) Then
        h$ = "ListArt" + Format(AktListenNr%, "000")
        l& = WritePrivateProfileString("LetzteAktionen", h$, Format$(Now, "DD.MM.YYYY HH:MM"), CurDir + "\SysManag.ini")
    End If
    FortschrittModus% = 0
    frmFortschritt.Show 1
'    Call frmVerfall.SpeicherArtikelListe
    VerfallBis% = 1
    Unload Me
'    XtypeModus% = 0
'    frmXtype.Show 1
'    flxListArt.SetFocus
Else
    MySendKeys "{TAB}", True
End If

Call DefErrPop
End Sub

Private Sub cboListArt_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboListArt_Click")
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

ind% = cboListArt(0).ListIndex
With flxListArt
    If (.Visible) Then
        .Redraw = False
        .Rows = .FixedRows
        For i% = 0 To 1
            cboEinschränkung(i%).ListIndex = 0
        Next i%
        For i% = 0 To 5
            chkEinschränkung(i%).Value = 0
        Next i%
        If (ind% = 0) Then
            Call InsertFlex(25)
            Call InsertFlex(2)
            Call InsertFlex(33)
            Call InsertFlex(37)
            Call InsertFlex(27)
            Call InsertFlex(62)
            Call InsertFlex(5)
            Call InsertFlex(66)
            Call InsertFlex(15)
            Call InsertFlex(16)
            Call InsertFlex(17)
            Call InsertFlex(10)
            Call InsertFlex(13)
            Call InsertFlex(39)
            If (para.Land = "A") Then
                Call InsertFlex(24)
            End If
        Else
            With cboListArt(0)
                AktListenNr% = Val(Right$(.text, 5))
            End With
            Call HoleListenDefinition(AktListenNr%)
        End If
        .Rows = 21
        .Redraw = True
        
        EditAktiv% = 0
    End If
End With
cmdF5.Enabled = (ind > 0) And (Val(Right$(cboListArt(0).text, 5)) >= 300)
nlcmdF5.Enabled = cmdF5.Enabled

Call DefErrPop
End Sub

Private Sub chkEinschränkung_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkEinschränkung_Click")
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

EditAktiv% = True

Call DefErrPop
End Sub

Private Sub cboEinschränkung_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboEinschränkung_Click")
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

EditAktiv% = True

Call DefErrPop
End Sub

Private Sub flxListArt_RowColChange()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxListArt_RowColChange")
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

With flxListArt
    picQuittieren.Visible = False
    If (.col = 4) Then
        Call AnzeigeKommentar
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
    End If
End If

If (para.Newline) Then
    If (KeyCode = vbKeyF5) Then
        If (nlcmdF5.Enabled) Then
            nlcmdF5.Value = True
        End If
    End If
Else
    If (KeyCode = vbKeyF5) Then
        If (cmdF5.Enabled) Then
            cmdF5.Value = True
        End If
    End If
End If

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
''ElseIf (KeyAscii = vbKeySpace) Then
''    Call ToggleBlattZeile
''ElseIf (KeyAscii = Asc("<")) Then
''    cmdChange(0).Value = True
''ElseIf (KeyAscii = Asc(">")) Then
''    cmdChange(1).Value = True
'End If
'
'Call DefErrPop
'End Sub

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
Dim i%, j%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, iTop%, yDiff%, MaxWi%, iNr%, ab%
Dim iAdd%, iAdd2%, X%, y%, wi%
Dim sp&, l&, lColor&(1)
Dim h$, h2$, ListenName$, sIniDatei$
Dim c As Control

VerfallBis% = 0

Call wpara.InitFont(Me)

Call InitAnimation

LISTART_OP = CurDir + "\ListArt.op"
LISTART_APO = CurDir + "\ListArt.apo"

iAnzZeilen% = 16
Caption = "Parameter Artikel-Liste"

yDiff% = (cboEinschränkung(0).Height - lblEinschränkung(0).Height) / 2

With lblListArt(0)
    .Top = wpara.TitelY
    .Left = wpara.LinksX
End With

With cboListArt(0)
    .Top = lblListArt(0).Top - yDiff%
    .Left = lblListArt(0).Left + lblListArt(0).Width + 30
    .Width = TextWidth(String(30, "X"))
End With


With flxListArt
    .Top = lblListArt(0).Top + lblListArt(0).Height + 210
    .Left = wpara.LinksX
    
    .Cols = 6
    .Rows = 2
    .FixedRows = 1
    .FormatString = "^|<Name|<Von|<Bis|<SuchText|"
        
    RowHe% = .RowHeight(0)
    .Height = RowHe% * iAnzZeilen% + 90
    If (.Height > Screen.Height * 0.45) Then
        .Height = Screen.Height * 0.45
        iAnzZeilen% = (.Height - 90) \ RowHe%
        .Height = RowHe% * iAnzZeilen% + 90
    End If
    
    Font.Bold = True
    .ColWidth(0) = 0    'TextWidth(String(3, "X"))
    .ColWidth(1) = TextWidth(String(27, "X"))
    For i% = 2 To 4
        .ColWidth(i%) = TextWidth(String(17, "X"))
    Next i%
    .ColWidth(5) = wpara.FrmScrollHeight
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
'        If (.ColWidth(i%) > 0) Then
'            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
'        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% + 90
    
    Call ListArtBefuellen

    
    If (.Rows > 1) Then
'        .row = 1
'        .col = 6
'        .RowSel = .Rows - 1
'        .ColSel = .col
'        .Sort = 5
'
'        .FillStyle = flexFillRepeat
'        .row = 1
'        .col = 0
'        .RowSel = .Rows - 1
'        .ColSel = .col
'        .CellFontName = "Symbol"
'        .FillStyle = flexFillSingle
        
        .row = 1
        .SelectionMode = flexSelectionFree
        .col = 2
        .ColSel = .col
    End If
End With
    
Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

'Einschränkungen
MaxWi% = 0
For i% = 0 To 5
    chkEinschränkung(i%).Left = wpara.LinksX
    wi% = chkEinschränkung(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
chkEinschränkung(0).Top = 2 * wpara.TitelY
For i% = 1 To 5
    chkEinschränkung(i%).Top = chkEinschränkung(i% - 1).Top + chkEinschränkung(i% - 1).Height + 30
Next i%

X% = chkEinschränkung(0).Left + MaxWi% + 900
MaxWi% = 0
For i% = 0 To 1
    lblEinschränkung(i%).Left = X%
    wi% = lblEinschränkung(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
For i% = 0 To 1
    cboEinschränkung(i%).Left = lblEinschränkung(0).Left + lblEinschränkung(0).Width + 30
Next i%

lblEinschränkung(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblEinschränkung(i%).Top = lblEinschränkung(i% - 1).Top + lblEinschränkung(i% - 1).Height + 150
Next i%

yDiff% = (cboEinschränkung(0).Height - lblEinschränkung(0).Height) / 2
For i% = 0 To 1
    cboEinschränkung(i%).Top = lblEinschränkung(i%).Top - yDiff%
Next i%

With cboListArt(0)
    .Clear
    ListenName$ = "  (Neue Liste)"
    MaxWi% = TextWidth(ListenName$)
    ListenName$ = ListenName$ + Space$(100) + Str$(9999)
    .AddItem ListenName$
    

    MaxListenNr% = 300
    For j% = 0 To 1
        If (j% = 0) Then
            sIniDatei$ = LISTART_OP
            ab% = 0
        Else
            sIniDatei$ = LISTART_APO
            ab% = 300
        End If
        For i% = 1 To 256
            h$ = Space$(100)
            l& = GetPrivateProfileString(Format(i%, "000"), "Name", h$, h$, 101, sIniDatei$)
            h$ = Trim$(Left$(h$, l&))
            If (h$ <> "") Then
                iNr% = i% + ab%
                If (j% = 1) Then
                    MaxListenNr% = iNr%
                End If
                
                ListenName$ = h$
                
                wi% = TextWidth(ListenName$)
                If (wi% >= MaxWi%) Then
                    MaxWi% = wi%
                End If
                
                ListenName$ = ListenName$ + Space$(100) + Str$(iNr%)
                .AddItem ListenName$
            End If
        Next i
    Next j%

'    If (AktLabelNr% = 0) Then
'        AktLabelNr% = 7
'    End If
'
'    lInd% = 0
'    For i% = 0 To (.ListCount - 1)
'        If (xVal(Right$(.List(i%), 5)) = AktLabelNr%) Then
'            lInd% = i%
'            Exit For
'        End If
'    Next i%
'    .ListIndex = lInd%
    .ListIndex = 0
    
    .Width = MaxWi% + wpara.FrmScrollHeight + 300   ' 450
End With

With cboEinschränkung(0)
    .Clear
    .AddItem "alle Artikel"
    .AddItem "nur Artikel mit Streichung"
    .AddItem "nur Artikel ohne Streichung"
    .Width = TextWidth(.List(2)) + wpara.FrmScrollHeight + 750 * wpara.FaktorX
    .ListIndex = 2
End With
With cboEinschränkung(1)
    .Clear
    .AddItem "alle Artikel"
    .AddItem "nur Artikel mit VK-Lager"
    .AddItem "nur Artikel ohne VK-Lager"
    .Width = cboEinschränkung(0).Width
    .ListIndex = 0
End With
    
bis% = 5
If (para.Land = "A") Then
    bis% = 3
    chkEinschränkung(4).Visible = False
    chkEinschränkung(5).Visible = False
End If

With picfmeEinschränkung
    .Left = wpara.LinksX
    .Top = flxListArt.Top + flxListArt.Height + 300
    .Width = flxListArt.Width
    .Height = chkEinschränkung(bis%).Top + chkEinschränkung(bis%).Height + wpara.TitelY
End With

iTop% = picfmeEinschränkung.Top + picfmeEinschränkung.Height


With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = iTop% + 300
    .Left = flxListArt.Left + flxListArt.Width - .Width
End With
With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = cmdEsc.Left - .Width - 150
End With

With cmdF5
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = flxListArt.Left
End With


'Me.Width = cmdChange(0).Left + cmdChange(0).Width + 2 * wpara.LinksX
Me.Width = flxListArt.Left + flxListArt.Width + 2 * wpara.LinksX
Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

''''''''''
If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
'    lblListArt(0).Top = lblListArt(0).Top + iAdd
'    cboListArt(0).Top = cboListArt(0).Top + iAdd
    
    With flxListArt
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
        
        .Left = .Left + iAdd
        .Top = .Top + iAdd
    End With
    
    picfmeEinschränkung.Top = picfmeEinschränkung.Top + 2 * iAdd
    cmdOk.Top = cmdOk.Top + 2 * iAdd
    cmdEsc.Top = cmdEsc.Top + 2 * iAdd
    cmdF5.Top = cmdF5.Top + 2 * iAdd
'
    Width = Width + 2 * iAdd
    Height = Height + 2 * iAdd

    
    On Error Resume Next
    For Each c In Controls
        If (c.Container Is Me) Then
            c.Top = c.Top + iAdd2
        End If
    Next
    On Error GoTo DefErr
    
'    lblListArt(0).Top = lblListArt(0).Top + iAdd2
'    cboListArt(0).Top = cboListArt(0).Top + iAdd2
'    flxListArt.Top = flxListArt.Top + iAdd2
'    picfmeEinschränkung.Top = picfmeEinschränkung.Top + iAdd2
'    cmdOk.Top = cmdOk.Top + iAdd2
'    cmdEsc.Top = cmdEsc.Top + iAdd2
    Height = Height + iAdd2
    
    Me.Width = flxListArt.Left + flxListArt.Width + 600
    
    With nlcmdOk
        .Init
        .Top = picfmeEinschränkung.Top + picfmeEinschränkung.Height + iAdd + 600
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

    With nlcmdF5
        .Init
        .Left = cmdF5.Left
        .Top = nlcmdOk.Top
        .Caption = cmdF5.Caption
        .TabIndex = cmdF5.TabIndex
        .Enabled = cmdF5.Enabled
        .Default = cmdF5.Default
        .Cancel = cmdF5.Cancel
        .Visible = True
    End With
    cmdF5.Visible = False

'    Me.Width = nlcmdEsc.Left + nlcmdEsc.Width + 600
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + 450

    Call wpara.NewLineWindow(Me, nlcmdOk.Top)
    RoundRect hdc, (flxListArt.Left - iAdd) / Screen.TwipsPerPixelX, (flxListArt.Top - iAdd) / Screen.TwipsPerPixelY, (flxListArt.Left + flxListArt.Width + iAdd) / Screen.TwipsPerPixelX, (flxListArt.Top + flxListArt.Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
    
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
                
                c.BackColor = vbWhite
                With c.Container
                    .ForeColor = RGB(180, 180, 180) ' vbWhite
                    .FillStyle = vbSolid
                    .FillColor = vbWhite
    
                    RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
                End With
            ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
                With c
                    .BackColor = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, .Top / Screen.TwipsPerPixelY)
                    .Height = 0
                    .Width = .Height * 3 / 4 '- 30
                End With
                If (c.Name = "chkEinschränkung") Then
                    If (c.index > 0) Then
                        Load lblchkEinschränkung(c.index)
                    End If
                    With lblchkEinschränkung(c.index)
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
    nlcmdF5.Visible = False
End If
'''''''''

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

EditAktiv% = 0

Call DefErrPop
End Sub

Private Sub tmrStart_Timer()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tmrStart_Timer")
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
Dim i%, ind%, SollListenNr%, iListenNr%

tmrStart.Enabled = False
If (StammdatenListe$ <> "") Then
    SollListenNr% = Val(StammdatenListe$)
    StammdatenListe$ = ""
    ind% = 0
    With cboListArt(0)
        For i% = 1 To .ListCount
            iListenNr% = Val(Right$(.List(i% - 1), 5))
            If (iListenNr% = SollListenNr%) Then
                ind% = i% - 1
                Exit For
            End If
        Next i%
    End With
    If (ind% > 0) Then
        cboListArt(0).ListIndex = ind%
        If (para.Newline) Then
            nlcmdOk.SetFocus
            nlcmdOk.Value = True
        Else
            cmdOk.SetFocus
            cmdOk.Value = True
        End If
    End If
End If

Call DefErrPop
End Sub

Private Sub ListArtBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ListArtBefuellen")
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

With flxSortierung
    .Visible = False
    .Rows = 2
    .Cols = 3
    .FixedRows = 0
    .FixedCols = 0
    .Rows = 0
    
    .AddItem "0" + vbTab + "00" + vbTab + ""
    
    .AddItem "0" + vbTab + "01" + vbTab + "PharmaZentralNummer"
    .AddItem "0" + vbTab + "02" + vbTab + "Kurz-Bezeichnung"
    .AddItem "0" + vbTab + "03" + vbTab + "Menge"
    .AddItem "0" + vbTab + "04" + vbTab + "Einheit"
    .AddItem "1" + vbTab + "05" + vbTab + "AEP"
    .AddItem "1" + vbTab + "06" + vbTab + "FestBetrag"
    .AddItem "1" + vbTab + "07" + vbTab + "AVP"
    .AddItem "0" + vbTab + "08" + vbTab + "Mehrwertsteuer-Code"
    .AddItem "0" + vbTab + "09" + vbTab + "Kennzeichen Aufschlag"
    .AddItem "2" + vbTab + "10" + vbTab + "Warengruppe"
    .AddItem "2" + vbTab + "11" + vbTab + "Warengruppe 1"
    .AddItem "2" + vbTab + "12" + vbTab + "Warengruppe 2"
    .AddItem "4" + vbTab + "13" + vbTab + "Hersteller"
    .AddItem "0" + vbTab + "14" + vbTab + "Liefercode"
    .AddItem "0" + vbTab + "15" + vbTab + "Veränderungscode"
    .AddItem "0" + vbTab + "16" + vbTab + "Gültigkeit"
    .AddItem "4" + vbTab + "17" + vbTab + "Lagercode"
    .AddItem "0" + vbTab + "18" + vbTab + "Rezeptzeichen"
    .AddItem "0" + vbTab + "19" + vbTab + "Kassenzeichen"
    .AddItem "0" + vbTab + "20" + vbTab + "Kassenzeichen-Zusatz"
    If (para.Land = "D") Then
        .AddItem "2" + vbTab + "21" + vbTab + "Freitext"
    Else
        .AddItem "0" + vbTab + "21" + vbTab + "Verlagsnummer"
    End If
    .AddItem "0" + vbTab + "22" + vbTab + "Kennzeichen (M, N, *)"
    .AddItem "0" + vbTab + "23" + vbTab + "Ablaufcode"
    .AddItem "2" + vbTab + "24" + vbTab + "Artikel-Gruppe"
    .AddItem "2" + vbTab + "25" + vbTab + "üblicher Lieferant"
    .AddItem "0" + vbTab + "26" + vbTab + "2 abgebbar/Interne Streichung"
    .AddItem "3" + vbTab + "27" + vbTab + "Letztes Lieferdatum"
    .AddItem "1" + vbTab + "28" + vbTab + "Letzte Liefermenge"
    .AddItem "3" + vbTab + "29" + vbTab + "Ablaufdatum 1"
    .AddItem "3" + vbTab + "30" + vbTab + "Ablaufdatum 2"
    .AddItem "2" + vbTab + "31" + vbTab + "Vorgeschriebene Bestellmenge"
    .AddItem "2" + vbTab + "32" + vbTab + "Vorgeschriebene Mindestmenge"
    .AddItem "2" + vbTab + "33" + vbTab + "Bestellmenge"
    .AddItem "2" + vbTab + "34" + vbTab + "Mindestmenge"
    .AddItem "1" + vbTab + "35" + vbTab + "Optimale Bestellmenge"
    .AddItem "0" + vbTab + "36" + vbTab + "Etikettenart"
    .AddItem "2" + vbTab + "37" + vbTab + "Lagerstand POS"
    .AddItem "0" + vbTab + "38" + vbTab + "EAN-Code"
    .AddItem "2" + vbTab + "39" + vbTab + "PreisKalk-Schema"
    .AddItem "2" + vbTab + "40" + vbTab + "HV Gesamt: Max. Lagerstand"
    .AddItem "2" + vbTab + "41" + vbTab + "HV Gesamt: Akt. Lagerstand"
    .AddItem "2" + vbTab + "42" + vbTab + "HV Gesamt: Min. Lagerstand"
    .AddItem "2" + vbTab + "43" + vbTab + "Jüngste Lieferung: Lieferant"
    .AddItem "3" + vbTab + "44" + vbTab + "Jüngste Lieferung: Datum"
    .AddItem "2" + vbTab + "45" + vbTab + "Jüngste Lieferung: RM"
    .AddItem "2" + vbTab + "46" + vbTab + "Jüngste Lieferung: NR"
    .AddItem "2" + vbTab + "47" + vbTab + "Filiale:   Max. Lagerstand"
    .AddItem "2" + vbTab + "48" + vbTab + "Filiale:   Akt. Lagerstand"
    .AddItem "2" + vbTab + "49" + vbTab + "Filiale:   Min. Lagerstand"
    .AddItem "2" + vbTab + "50" + vbTab + "Lager A:   Max. Lagerstand"
    .AddItem "2" + vbTab + "51" + vbTab + "Lager A:   Akt. Lagerstand"
    .AddItem "2" + vbTab + "52" + vbTab + "Lager A:   Min. Lagerstand"
    .AddItem "2" + vbTab + "53" + vbTab + "Lager B:   Max. Lagerstand"
    .AddItem "2" + vbTab + "54" + vbTab + "Lager B:   Akt. Lagerstand"
    .AddItem "2" + vbTab + "55" + vbTab + "Lager B:   Min. Lagerstand"
    .AddItem "2" + vbTab + "56" + vbTab + "Lager C:   Max. Lagerstand"
    .AddItem "2" + vbTab + "57" + vbTab + "Lager C:   Akt. Lagerstand"
    .AddItem "2" + vbTab + "58" + vbTab + "Lager C:   Min. Lagerstand"
    .AddItem "2" + vbTab + "59" + vbTab + "Lager D:   Max. Lagerstand"
    .AddItem "2" + vbTab + "60" + vbTab + "Lager D:   Akt. Lagerstand"
    .AddItem "2" + vbTab + "61" + vbTab + "Lager D:   Min. Lagerstand"
    .AddItem "3" + vbTab + "62" + vbTab + "Jüngster Verkauf: Datum"
    .AddItem "2" + vbTab + "63" + vbTab + "Jüngster Verkauf: Menge"
    .AddItem "3" + vbTab + "64" + vbTab + "Datum der Anlage"
    .AddItem "0" + vbTab + "65" + vbTab + "Lagercode 2"
    .AddItem "1" + vbTab + "66" + vbTab + "Rohaufschlag"
    .AddItem "1" + vbTab + "67" + vbTab + "Lagerwert"
    .AddItem "2" + vbTab + "68" + vbTab + "Besorger Vorrat"
    
    .row = 0
    .col = 2
    .RowSel = .Rows - 1
    .ColSel = .col
    .Sort = 5
End With

With flxListArt
    .Rows = .FixedRows
    Call InsertFlex(25)
    Call InsertFlex(2)
    Call InsertFlex(33)
    Call InsertFlex(37)
    Call InsertFlex(27)
    Call InsertFlex(62)
    Call InsertFlex(5)
    Call InsertFlex(66)
    Call InsertFlex(15)
    Call InsertFlex(16)
    Call InsertFlex(17)
    Call InsertFlex(10)
    Call InsertFlex(13)
    Call InsertFlex(39)
    If (para.Land = "A") Then
        Call InsertFlex(24)
    End If
    
    .Rows = 21
End With

Call DefErrPop
End Sub

Private Sub InsertFlex(FldInd%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertFlex")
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
    
With flxSortierung
    For i% = (.FixedRows) To (.Rows - 1)
        If (Val(.TextMatrix(i%, 1)) = FldInd%) Then
            flxListArt.AddItem .TextMatrix(i%, 1) + vbTab + .TextMatrix(i%, 2)
            Exit For
        End If
    Next i%
End With

Call DefErrPop
End Sub

Sub EditListArtLst()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditListArtLst")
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

row% = flxListArt.row
col% = flxListArt.col
s$ = RTrim$(flxListArt.TextMatrix(row%, 0))

xBreit% = False
                
With flxListArt
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            

With frmEdit.lstEdit
    .Clear
    For i% = 1 To flxSortierung.Rows
        .AddItem flxSortierung.TextMatrix(i% - 1, 2)
    Next i%

    .ListIndex = 0
    s$ = RTrim$(flxListArt.TextMatrix(row%, col%))
    If (s$ <> "") Then
        For i% = 0 To (.ListCount - 1)
            If (s$ = .List(i%)) Then
                .ListIndex = i%
                Exit For
            End If
        Next i%
    End If
    
    Load frmEdit
    
    With frmEdit
        .Left = flxListArt.Left + flxListArt.ColPos(col%) + 45
        .Left = .Left + Me.Left + wpara.FrmBorderHeight
        .Top = flxListArt.Top + flxListArt.RowHeight(0)
        .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxListArt.ColWidth(col%)
        .Height = flxListArt.Height - flxListArt.RowHeight(0)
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
    
    With flxListArt
        aRow% = .row
        .row = 0
        .CellFontBold = False
        .row = aRow%
    End With
            

    If (EditErg%) Then

        h$ = EditTxt$
            
        With flxListArt
            .TextMatrix(row%, col%) = h$

            If (h$ = "") Then
                For i% = 2 To 4
                    .TextMatrix(row%, i%) = ""
                Next i%
            Else
                With frmListArt.flxSortierung
                    For i% = (.FixedRows) To (.Rows - 1)
                        If (.TextMatrix(i%, 2) = h$) Then
                            flxListArt.TextMatrix(row%, col% - 1) = Val(.TextMatrix(i%, 1))
                            Exit For
                        End If
                    Next i%
                End With
            End If
            
            If (h$ = "") Then
                If (para.Newline) Then
                    nlcmdOk.SetFocus
                Else
                    cmdOk.SetFocus
                End If
            ElseIf (.col >= .Cols - 2) Then
                If (.row < (.Rows - 1)) Then
                    .row = .row + 1
                    If (.TextMatrix(.row, 1) = "") Then
                        .col = 1
                    Else
                        .col = 2
                    End If
                End If
            Else
                .col = .col + 1
            End If
        End With
        
    End If

End With

Call DefErrPop
End Sub
                         
Sub EditListArtTxt()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditListArtTxt")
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
Dim i%, ind%, lInd%, rInd%, EditCol%, aRow%, m%, aMeng%, iLief%, IstBesorger%, KeyTyp%
Dim aPreis#, nPreis#
Dim h$, h2$
Dim iFlex As MSFlexGrid
            
            
EditCol% = flxListArt.col
If (EditCol% < 1) Or (EditCol% > 4) Then
    Call DefErrPop: Exit Sub
End If

If (flxListArt.TextMatrix(flxListArt.row, 1) = "") Then
    Call DefErrPop: Exit Sub
End If

EditModus% = 1
            
With flxListArt
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            
Load frmEdit
With frmEdit
    .Left = flxListArt.Left + flxListArt.ColPos(EditCol%)
    .Left = .Left + Me.Left + wpara.FrmBorderHeight
    If (para.Newline = 0) Then
        .Left = .Left + 45
    End If
    
    .Top = flxListArt.Top + (flxListArt.row - flxListArt.TopRow + 1) * flxListArt.RowHeight(0)
    .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
    .Width = flxListArt.ColWidth(EditCol%)
    .Height = frmEdit.txtEdit.Height 'flxarbeit(0).RowHeight(1)
End With
With frmEdit.txtEdit
    .Width = frmEdit.ScaleWidth
    .Left = 0
    .Top = 0
    h2$ = flxListArt.TextMatrix(flxListArt.row, EditCol%)
    .text = h2$
    .BackColor = vbWhite
    .MaxLength = 10
    If (EditCol = 4) Then
        .MaxLength = 30
    End If
    .Visible = True
End With
                
frmEdit.Show 1
                
With flxListArt
    aRow% = .row
    .row = 0
    .CellFontBold = False
    .row = aRow%
End With
    
If (EditErg%) Then
    h$ = Trim(EditTxt$)
    
    With flxListArt
        If (h$ <> .TextMatrix(.row, EditCol%)) Then
            h2$ = .TextMatrix(.row, 1)
            If (h2$ = "Warengruppe") Then
                If (EditCol% = 4) Then
                    h$ = ConvertWg$(h$)
                Else
                    m% = Val(h$)
                    If (m% < 10) Then
                        m% = m% * 10
                    End If
                    h$ = Format(m%, "0")
                End If
            ElseIf (EditCol% = 4) Then
                With flxSortierung
                    For i% = (.FixedRows) To (.Rows - 1)
                        If (.TextMatrix(i%, 2) = h2$) Then
                            KeyTyp% = Val(.TextMatrix(i%, 0))
                            If (KeyTyp% = 2) Then
                                h$ = ConvertBereich$(h$)
                            End If
                            Exit For
                        End If
                    Next i%
                End With
            End If
            .TextMatrix(.row, EditCol%) = h$
        End If
        If (.col >= .Cols - 2) Then
            If (.row < (.Rows - 1)) Then
                .row = .row + 1
                If (.TextMatrix(.row, 1) = "") Then
                    .col = 1
                Else
                    .col = 2
                End If
            End If
        Else
            .col = .col + 1
        End If
    End With
End If

Call DefErrPop
End Sub
      
Function ConvertWg$(wagr$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ConvertWg$")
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
Dim ind%, iVon%, iBis%
Dim ret$, x2$, X3$, xVon$

Do
    ind% = InStr(wagr$, " ")
    If (ind% > 0) Then
        wagr$ = Left$(wagr$, ind% - 1) + Mid$(wagr$, ind% + 1)
    Else
        Exit Do
    End If
Loop

If (Right$(wagr$, 1) <> ",") Then
    wagr$ = wagr$ + ","
End If

ret$ = ""
While (Len(wagr$) <> 0)
    X3$ = Left$(wagr$, 1)
    wagr$ = Mid$(wagr$, 2)
    If (InStr("0123456789", X3$) = 0) Then
        If (X3$ = "-") Then
            If (Len(x2$) = 1) Then
                x2$ = x2$ + "0"
            End If
            xVon$ = x2$
            x2$ = ""
        Else
            If (xVon$ <> "") Then
                If (Len(x2$) = 1) Then
                    x2$ = x2$ + "9"
                End If
                iBis% = Val(x2$)
                If (iBis% = 0) Then
                    iBis% = 99
                End If
                For iVon% = Val(xVon$) To iBis%
                    ret$ = ret$ + "," + Right$(Str$(iVon%), 2)
                    If (Len(ret$) > 252) Then
                        iVon% = iBis%
                    End If
                Next iVon%
            Else
                If (Len(x2$) = 1) Then
                    iVon% = Val(x2$) * 10
                    iBis% = iVon% + 9
                    For iVon% = iVon% To iBis%
                        ret$ = ret$ + "," + Right$(Str$(iVon%), 2)
                    Next iVon%
                Else
                    ret$ = ret$ + "," + x2$
                End If
            End If
            xVon$ = "": x2$ = ""
        End If
    Else
        x2$ = x2$ + X3$
    End If
Wend

ConvertWg$ = Mid$(ret$, 2)

Call DefErrPop
End Function

Function ConvertBereich$(bereich$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ConvertBereich$")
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
Dim ind%, iVon%, iBis%
Dim ret$, x2$, X3$, xVon$

Do
    ind% = InStr(bereich$, " ")
    If (ind% > 0) Then
        bereich$ = Left$(bereich$, ind% - 1) + Mid$(bereich$, ind% + 1)
    Else
        Exit Do
    End If
Loop

If (Right$(bereich$, 1) <> ",") Then
    bereich$ = bereich$ + ","
End If

ret$ = ""
While (Len(bereich$) <> 0)
    X3$ = Left$(bereich$, 1)
    bereich$ = Mid$(bereich$, 2)
    If (InStr("0123456789", X3$) = 0) Then
        If (X3$ = "-") Then
'            If (Len(x2$) = 1) Then
'                x2$ = x2$ + "0"
'            End If
            xVon$ = x2$
            x2$ = ""
        Else
            If (xVon$ <> "") Then
'                If (Len(x2$) = 1) Then
'                    x2$ = x2$ + "9"
'                End If
                iBis% = Val(x2$)
                If (iBis% = 0) Then
                    iBis% = 99
                End If
                For iVon% = Val(xVon$) To iBis%
                    ret$ = ret$ + "," + Right$(Str$(iVon%), 2)
                    If (Len(ret$) > 252) Then
                        iVon% = iBis%
                    End If
                Next iVon%
            Else
'                If (Len(x2$) = 1) Then
'                    iVon% = Val(x2$) * 10
'                    iBis% = iVon% + 9
'                    For iVon% = iVon% To iBis%
'                        ret$ = ret$ + "," + Right$(Str$(iVon%), 2)
'                    Next iVon%
'                Else
                    ret$ = ret$ + "," + x2$
'                End If
            End If
            xVon$ = "": x2$ = ""
        End If
    Else
        x2$ = x2$ + X3$
    End If
Wend

ConvertBereich$ = Mid$(ret$, 2)

Call DefErrPop
End Function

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

Sub AnzeigeKommentar()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AnzeigeKommentar")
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
Dim i%, wi%, MaxWi%, ind%, sperren%, spBreite%(3), AnzR%
Dim lNr&
Dim h$, h2$

h$ = ""
With flxListArt
    ind% = Val(.TextMatrix(.row, 0))
    If (ind% = 10) Then
        h$ = "mehrere Warengruppen mit Komma trennen (zB: 1-3,5,6)"
    ElseIf (ind% = 13) Then
        h$ = "mehrere Hersteller mit Komma trennen"
    ElseIf (ind% = 17) Then
        h$ = "mehrere Lagercodes mit Komma trennen"
    ElseIf (ind% = 24) Then
        h$ = "mehrere Artikel-Gruppen mit Komma trennen"
    ElseIf (ind% = 39) Then
        h$ = "mehrere Preiskalk-Schemata mit Komma trennen"
    End If
End With

If (h$ <> "") Then
    With picQuittieren
        .Visible = False
        .Font.Name = wpara.FontName(0)
        .Font.Size = wpara.FontSize(0)
        .Width = flxListArt.Width
        .Height = flxListArt.Height
        .Cls
        .CurrentY = 90
        MaxWi% = 0
            
        .CurrentX = 90
        picQuittieren.Print h$
        
        .Width = TextWidth(h$) + 450
        .Height = .CurrentY + 150
        
        .Left = flxListArt.Left + flxListArt.Width - .Width
        .Top = flxListArt.Top + (flxListArt.row - flxListArt.TopRow + 1 + 1) * flxListArt.RowHeight(0) + 90
        
        .Visible = True
    End With
End If

Call DefErrPop
End Sub

Sub HoleListenDefinition(ListenNr%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleListenDefinition")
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
Dim i%, j%, ind%, iVal%, iListenNr%
Dim l&
Dim h$, h2$, sKey$, sSection$, IniName$
    
iListenNr% = ListenNr%
If (ListenNr% <= 100) Then
    IniName$ = LISTART_OP
Else
    IniName$ = LISTART_APO
    iListenNr% = iListenNr% - 300
End If

sSection$ = Format(iListenNr%, "000")

h$ = Space$(100)
l& = GetPrivateProfileString(sSection$, "Name", h$, h$, 101, IniName$)
h$ = Trim$(Left$(h$, l&))
AktListenName$ = h$

h$ = Space$(100)
l& = GetPrivateProfileString(sSection$, "Einschraenkungen", h$, h$, 101, IniName$)
h$ = Trim(h$)
For i% = 0 To 7
    ind% = InStr(h$, ",")
    If (ind% = 0) Then
        Exit For
    End If
    
    iVal% = Val(Left$(h$, ind% - 1))
    h$ = Mid$(h$, ind% + 1)
    
    If (i% <= 1) Then
        cboEinschränkung(i%).ListIndex = iVal%
    Else
        chkEinschränkung(i% - 2).Value = iVal%
    End If
Next i%

For i% = 1 To 20
    h$ = Space$(100)
    sKey$ = "Feld" + Format(i%, "00")
    l& = GetPrivateProfileString(sSection$, sKey$, h$, h$, 101, IniName$)
    If (Trim(h$) = "") Then
        Exit For
    End If
    
    ind% = InStr(h$, ";")
    If (ind% = 0) Then
        Exit For
    End If
    iVal% = Val(Left$(h$, ind% - 1))
    h$ = Mid$(h$, ind% + 1)
    
    Call InsertFlex(iVal%)
    With flxListArt
        For j% = 1 To 3
            ind% = InStr(h$, ";")
            If (ind% = 0) Then
                Exit For
            End If
            .TextMatrix(.Rows - 1, j% + 1) = Left$(h$, ind% - 1)
            h$ = Mid$(h$, ind% + 1)
        Next j%
    End With
Next i%

Call DefErrPop
End Sub

Sub SpeicherListenDefinition()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherListenDefinition")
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
Dim i%, j%, k%, wi%, MaxWi%, ind%, sperren%, spBreite%(3), AnzR%, ret%
Dim iListenNr%, TuEs%
Dim lNr&, l&
Dim h$, h2$, sSection$, sKey$

Do
    h$ = Trim(MyInputBox("Name der Artikel-Liste:", "Artikel-Liste", AktListenName$))
    If (h$ = "") Then
        Call DefErrPop: Exit Sub
    End If
    
    If (UCase(h$) <> UCase(AktListenName$)) Then
        With cboListArt(0)
            For i% = 1 To .ListCount
                h2$ = UCase(.List(i% - 1))
                h2$ = Trim(Left$(h2$, Len(h2$) - 5))
                If (h2$ = UCase(h$)) Then
                    iListenNr% = Val(Right$(.List(i% - 1), 5))
                    If (iListenNr% <= 100) Then
                        Call MessageBox("Problem: Liste '" + h$ + "' darf NICHT verändert werden!", vbInformation)
                        Call DefErrPop: Exit Sub
                    Else
                        ret% = MessageBox("Liste '" + h$ + "' bereits vorhanden!" + vbCr + "Überschreiben ?", vbYesNo Or vbDefaultButton2 Or vbQuestion)
                        If (ret% = vbYes) Then
                            AktListenNr% = iListenNr%
                            AktListenName$ = h$
                            Exit For
                        Else
                            Call DefErrPop: Exit Sub
                        End If
                    End If
                End If
            Next i%
        End With
    End If
    
    If (AktListenNr% > 0) And (AktListenNr% <= 100) And (UCase(h$) = UCase(AktListenName$)) Then
        Call MessageBox("Problem: Liste '" + h$ + "' darf NICHT verändert werden!", vbInformation)
    Else
        Exit Do
    End If
Loop
If (AktListenNr% = 0) Or (UCase(h$) <> UCase(AktListenName$)) Then
    MaxListenNr% = MaxListenNr% + 1
    AktListenNr% = MaxListenNr%
End If

sSection$ = Format(AktListenNr% - 300, "000")

AktListenName$ = h$
l& = WritePrivateProfileString(sSection$, "Name", AktListenName$, LISTART_APO)

h$ = ""
For i% = 0 To 1
    h$ = h$ + Format(cboEinschränkung(i%).ListIndex, "0") + ","
Next i%
For i% = 0 To 5
    h$ = h$ + Format(chkEinschränkung(i%).Value, "0") + ","
Next i%
l& = WritePrivateProfileString(sSection$, "Einschraenkungen", h$, LISTART_APO)


With flxListArt
    k% = 1
    For i% = 1 To (.Rows - 1)
        TuEs% = 0
        For j% = 2 To 4
            If (Trim(.TextMatrix(i%, j%)) <> "") Then
                TuEs% = True
                Exit For
            End If
        Next j%
        
        If (TuEs%) Then
            h$ = ""
            For j% = 0 To 4
                If (j% <> 1) Then
                    h$ = h$ + .TextMatrix(i%, j%) + ";"
                End If
            Next j%
            sKey$ = "Feld" + Format(k%, "00")
            l& = WritePrivateProfileString(sSection$, sKey$, h$, LISTART_APO)
            k% = k% + 1
        End If
    Next i%
End With

h$ = ""
Do
    If (k% > 20) Then
        Exit Do
    End If
    
    sKey$ = "Feld" + Format(k%, "00")
    l& = WritePrivateProfileString(sSection$, sKey$, h$, LISTART_APO)
    k% = k% + 1
Loop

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

Private Sub nlcmdF5_Click()
Call cmdF5_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If (para.Newline) Then
    If (KeyAscii = 13) Then
        Call nlcmdOk_Click
    ElseIf (KeyAscii = 27) And (nlcmdEsc.Visible) Then
        Call nlcmdEsc_Click
    ElseIf (TypeOf ActiveControl Is TextBox) Then
        If (iEditModus% <> 1) Then
            If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
            If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And (((iEditModus% <> 2) And (iEditModus% <> 4)) Or (Chr$(KeyAscii) <> ".")) Then
                Beep
                KeyAscii = 0
            End If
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

Private Sub lblchkEinschränkung_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblchkEinschränkung_Click")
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

With chkEinschränkung(index)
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

Private Sub chkEinschränkung_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkEinschränkung_GotFocus")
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

Call nlCheckBox(chkEinschränkung(index).Name, index)

Call DefErrPop
End Sub

Private Sub chkEinschränkung_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkEinschränkung_LostFocus")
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

Call nlCheckBox(chkEinschränkung(index).Name, index, 0)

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

If (para.Newline) Then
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
End If

Call DefErrPop
End Sub


