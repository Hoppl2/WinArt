VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmOptionen 
   Caption         =   "Optionen"
   ClientHeight    =   7770
   ClientLeft      =   -15
   ClientTop       =   585
   ClientWidth     =   12015
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7770
   ScaleWidth      =   12015
   Begin VB.CommandButton cmdF5 
      Caption         =   "Entfernen (F5)"
      Height          =   450
      Left            =   7080
      TabIndex        =   9
      Top             =   6000
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdF2 
      Caption         =   "Einfügen (F2)"
      Height          =   450
      Left            =   5760
      TabIndex        =   8
      Top             =   6000
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2400
      TabIndex        =   11
      Top             =   6000
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   960
      TabIndex        =   10
      Top             =   6000
      Width           =   1200
   End
   Begin TabDlg.SSTab tabOptionen 
      Height          =   5085
      Left            =   480
      TabIndex        =   12
      Top             =   480
      Width           =   10380
      _ExtentX        =   18309
      _ExtentY        =   8969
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
      TabPicture(0)   =   "ArtOptionen.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "fmeOptionen(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "&2 - Lagercodes"
      TabPicture(1)   =   "ArtOptionen.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "fmeOptionen(1)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame fmeOptionen 
         Caption         =   "Frame1"
         Height          =   3015
         Index           =   1
         Left            =   360
         TabIndex        =   6
         Top             =   1080
         Width           =   7215
         Begin MSFlexGridLib.MSFlexGrid flxOptionen 
            Height          =   720
            Index           =   1
            Left            =   1800
            TabIndex        =   7
            Top             =   1200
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
      Begin VB.Frame fmeOptionen 
         Caption         =   "Frame1"
         Height          =   3015
         Index           =   0
         Left            =   -74400
         TabIndex        =   0
         Top             =   540
         Width           =   7215
         Begin VB.TextBox txtOptionen 
            Height          =   375
            Index           =   0
            Left            =   3720
            TabIndex        =   4
            Text            =   "Text1"
            Top             =   840
            Width           =   1095
         End
         Begin VB.ComboBox cboOptionen 
            Height          =   315
            Index           =   0
            Left            =   3720
            Sorted          =   -1  'True
            Style           =   2  'Dropdown-Liste
            TabIndex        =   2
            Top             =   360
            Width           =   1095
         End
         Begin MSFlexGridLib.MSFlexGrid flxOptionen 
            Height          =   720
            Index           =   0
            Left            =   3240
            TabIndex        =   5
            Top             =   2040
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
            Caption         =   "&Max. Anzahl Artikel bei Artikel-Listen"
            Height          =   255
            Index           =   1
            Left            =   360
            TabIndex        =   3
            Top             =   960
            Width           =   3375
         End
         Begin VB.Label lblOptionen 
            Caption         =   "Aktiver &Karteireiter bei Artikelanzeige"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   1
            Top             =   360
            Width           =   3375
         End
      End
   End
End
Attribute VB_Name = "frmOptionen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim StartEditRow%

Dim iEditModus%

Private Const DefErrModul = "ARTOPTIONEN.FRM"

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
        
With flxOptionen(tabOptionen.Tab)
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

hTab% = tabOptionen.Tab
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

If (ActiveControl.Name = cmdOk.Name) Then
    Call AuslesenFlex
    Call SpeicherIniLagercodes
    Call frmAction.SpeicherIniWerte

    Unload Me
ElseIf (tabOptionen.Tab = 1) Then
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

If (KeyCode = vbKeyF2) Then
    If (cmdF2.Enabled) Then
        cmdF2.Value = True
    End If
ElseIf (KeyCode = vbKeyF5) Then
    If (cmdF5.Enabled) Then
        cmdF5.Value = True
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

Private Sub Form_KeyPress(KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_KeyPress")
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

If (TypeOf ActiveControl Is TextBox) Then
    If (iEditModus% <> 1) Then
        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> 4) Or (Chr$(KeyAscii) <> ".")) Then
            Beep
            KeyAscii = 0
        End If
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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%, TxtHe%, yDiff%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim h$, h2$, FormStr$


Call wpara.InitFont(Me)

Hoehe2% = 0
Breite2% = 0

tabOptionen.Left = wpara.LinksX
tabOptionen.Top = wpara.TitelY

For j% = 1 To 1
    With flxOptionen(j%)
        .Rows = 2
        .FixedRows = 1
        
        .Top = 3 * wpara.TitelY
        .Left = wpara.LinksX
        .Height = .RowHeight(0) * 11 + 90
        
        FormStr$ = "^LC|<Bezeichnung"
        FormStr$ = FormStr$ + "|^ "
        .FormatString = FormStr$
        
        .Rows = 1
        .SelectionMode = flexSelectionFree
    End With
Next j%
        


Font.Bold = False   ' True

tabOptionen.Tab = 0
With flxOptionen(0)
    .Visible = False
End With

TxtHe% = cboOptionen(0).Height
yDiff% = (TxtHe% - lblOptionen(0).Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY

With lblOptionen(0)
    .Left = wpara.LinksX
    .Top = 3 * wpara.TitelY
End With
For i% = 1 To 1
    With lblOptionen(i%)
        .Left = lblOptionen(0).Left
        .Top = lblOptionen(i% - 1).Top + lblOptionen(i% - 1).Height + 210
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
    .Width = MaxWi% + wpara.FrmScrollHeight + 210
    .ListIndex = StartKarteiReiter%
End With
With txtOptionen(0)
    .Left = cboOptionen(0).Left
    .Top = lblOptionen(1).Top - yDiff%
    .MaxLength = 4
    .Width = TextWidth("99999") + 150
    .text = Format(MaxArtikelListeSize%, "0")
End With


tabOptionen.Tab = 1
With flxOptionen(1)
    .Width = TextWidth(String(40, "W")) + 90
    .ColWidth(0) = TextWidth("99999")
    .ColWidth(1) = TextWidth(String(35, "X"))
    .ColWidth(2) = wpara.FrmScrollHeight

    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% + 90
End With

Call HoleIniLagercodes
   
Call OptionenBefuellen


fmeOptionen(0).Left = wpara.LinksX
fmeOptionen(0).Top = 900


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

With cmdF2
    .Width = TextWidth(cmdF5.Caption) + 150
    .Height = wpara.ButtonY
    .Left = tabOptionen.Left + fmeOptionen(0).Left + flxOptionen(1).Left + flxOptionen(1).Width + 150
    .Top = tabOptionen.Top + fmeOptionen(0).Top + flxOptionen(1).Top
End With

Hoehe1% = flxOptionen(1).Top + flxOptionen(1).Height + 180
Hoehe2% = Hoehe1%

Breite1% = cmdF2.Left + cmdF2.Width + wpara.LinksX - tabOptionen.Left
Breite2% = Breite1%

'------------------------
''''''''''''''''''''''''''''


With fmeOptionen(0)
    .Left = wpara.LinksX
    .Top = 900
    
    If (Hoehe1% > Hoehe2%) Then
        .Height = Hoehe1%
    Else
        .Height = Hoehe2%
    End If
    If (Breite1% > Breite2%) Then
        .Width = Breite1%
    Else
        .Width = Breite2%
    End If
    
    .Caption = ""
End With
For i% = 1 To 1
    With fmeOptionen(i%)
        .Left = fmeOptionen(0).Left
        .Top = fmeOptionen(0).Top
        .Width = fmeOptionen(0).Width
        .Height = fmeOptionen(0).Height
        .Caption = ""
    End With
Next i%

With tabOptionen
    .Width = fmeOptionen(0).Left + fmeOptionen(0).Width + 2 * wpara.LinksX
    .Height = fmeOptionen(0).Top + fmeOptionen(0).Height + wpara.TitelY
End With


With cmdF5
    .Width = cmdF2.Width
    .Height = cmdF2.Height
    .Left = cmdF2.Left
    .Top = cmdF2.Top + cmdF2.Height + 90
End With


Me.Width = tabOptionen.Width + 2 * wpara.LinksX

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Top = tabOptionen.Top + tabOptionen.Height + 150
End With

With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = cmdOk.Left + cmdEsc.Width + 300
    .Top = cmdOk.Top
End With


Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

Breite1% = frmAction.Left + (frmAction.Width - Me.Width) / 2
If (Breite1% < 0) Then Breite1% = 0
Me.Left = Breite1%
Hoehe1% = frmAction.Top + (frmAction.Height - Me.Height) / 2
If (Hoehe1% < 0) Then Hoehe1% = 0
Me.Top = Hoehe1%


tabOptionen.Tab = 0
Call TabDisable
Call TabEnable(tabOptionen.Tab)
'fmeOptionen(0).Visible = True
'cmdF2.Visible = True
'cmdF5.Visible = True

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

Private Sub tabOptionen_Click(PreviousTab As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tabOptionen_Click")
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
If (tabOptionen.Visible = False) Then Call DefErrPop: Exit Sub

Call TabDisable
Call TabEnable(tabOptionen.Tab)

Call DefErrPop
End Sub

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

For i% = 0 To 1
    fmeOptionen(i%).Visible = False
Next i%

cmdF2.Visible = False
cmdF5.Visible = False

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

fmeOptionen(hTab%).Visible = True

If (hTab% = 0) Then
    If (tabOptionen.Visible) Then
        cboOptionen(0).SetFocus
    End If
ElseIf (hTab% = 1) Then
    flxOptionen(hTab%).Visible = True
    cmdF2.Visible = True
    cmdF5.Visible = True

    If (tabOptionen.Visible) Then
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

hTab% = tabOptionen.Tab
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
        .Left = tabOptionen.Left + fmeOptionen(hTab%).Left + flxOptionen(hTab%).Left + flxOptionen(hTab%).ColPos(col%) + 45
        .Left = .Left + Me.Left + wpara.FrmBorderHeight
        .Top = tabOptionen.Top + fmeOptionen(hTab%).Top + flxOptionen(hTab%).Top + (row% - flxOptionen(hTab%).TopRow + 1) * flxOptionen(hTab%).RowHeight(0)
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

