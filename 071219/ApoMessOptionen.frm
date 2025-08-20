VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmOptionen 
   Caption         =   "Parameter"
   ClientHeight    =   7620
   ClientLeft      =   -15
   ClientTop       =   585
   ClientWidth     =   8610
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   8610
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2400
      TabIndex        =   8
      Top             =   6000
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   960
      TabIndex        =   7
      Top             =   6000
      Width           =   1200
   End
   Begin TabDlg.SSTab tabOptionen 
      Height          =   5085
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   10380
      _ExtentX        =   18309
      _ExtentY        =   8969
      _Version        =   393216
      Style           =   1
      Tabs            =   1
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
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "fmeOptionen(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame fmeOptionen 
         Caption         =   "Frame1"
         Height          =   3015
         Index           =   0
         Left            =   600
         TabIndex        =   1
         Top             =   540
         Width           =   7215
         Begin VB.ListBox lstOptionen 
            Height          =   1185
            Index           =   0
            Left            =   3000
            Style           =   1  'Kontrollkästchen
            TabIndex        =   5
            Top             =   1200
            Width           =   3735
         End
         Begin VB.ComboBox cboOptionen 
            Height          =   315
            Index           =   0
            Left            =   3720
            Style           =   2  'Dropdown-Liste
            TabIndex        =   3
            Top             =   360
            Width           =   3135
         End
         Begin VB.TextBox txtOptionen 
            Height          =   375
            Index           =   0
            Left            =   120
            TabIndex        =   6
            Text            =   "Text1"
            Top             =   2280
            Visible         =   0   'False
            Width           =   1095
         End
         Begin VB.Label lblOptionen 
            Caption         =   "&Programm starten bei "
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   4
            Top             =   1320
            Width           =   2655
         End
         Begin VB.Label lblOptionen 
            Caption         =   "&Anforderungs-Computer"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   2
            Top             =   480
            Width           =   2655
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

Dim HochfahrenAktiv%

Dim iEditModus%

'Dim EditObj As MSFlexGrid

Private Const DefErrModul = "APOMESSOPTIONEN.FRM"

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

If (ActiveControl.Name = cmdOk.Name) Then
    Call AuslesenFlex
    Call frmAction.SpeicherProgIniWerte
    Unload Me
Else
    SendKeys "{TAB}", True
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
'    If (iEditModus% <> EDIT_ALLES) Then
'        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
'        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> EDIT_KOMMA) Or (Chr$(KeyAscii) <> ".")) And ((iEditModus% <> EDIT_KOMMA_NEGATIV) Or (Chr$(KeyAscii) <> "-")) And ((iEditModus% <> EDIT_GANZ_NEGATIV) Or (Chr$(KeyAscii) <> "-")) Then
'            Beep
'            KeyAscii = 0
'        End If
'    End If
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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%, TxtHe%, yDiff%, iYear%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim h$, h2$, FormStr$

HochfahrenAktiv% = True

Call InitFont(Me)

Hoehe2% = 0
Breite2% = 0

tabOptionen.Left = LINKSX
tabOptionen.Top = TITELY

Font.Bold = False   ' True

TxtHe% = txtOptionen(0).Height
yDiff% = (TxtHe% - lblOptionen(0).Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY

Call InitTextControls

''''''''''''''''''''''
tabOptionen.Tab = 0

With lblOptionen(0)
    .Left = LINKSX
    .Top = 3 * TITELY
End With
For i% = 1 To 1
    With lblOptionen(i%)
        .Left = lblOptionen(0).Left
        .Top = lblOptionen(i% - 1).Top + lblOptionen(i% - 1).Height + 450
    End With
Next i%

MaxWi% = 0
For i% = 0 To 0
    wi% = lblOptionen(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
With cboOptionen(0)
    .Left = lblOptionen(0).Left + MaxWi% + 105
    .Top = lblOptionen(0).Top - yDiff%
    .Width = TextWidth("Computer 999") + 900
    For i% = 0 To 30
        .AddItem "Computer " + Str$(i%)
    Next i%
End With
With lstOptionen(0)
    .Left = cboOptionen(0).Left
    .Top = lblOptionen(1).Top - yDiff%
    .Width = cboOptionen(0).Width
    .Height = TextHeight("Computer") * 6
    For i% = 0 To 30
        .AddItem "Computer " + Str$(i%)
    Next i%
End With


Call OptionenBefuellen


fmeOptionen(0).Left = LINKSX
fmeOptionen(0).Top = 900


Hoehe1% = lstOptionen(0).Top + lstOptionen(0).Height + 300
Breite1% = lstOptionen(0).Left + lstOptionen(0).Width

'------------------------
''''''''''''''''''''''''''''


With fmeOptionen(0)
    .Left = LINKSX
    .Top = 900
    
    If (Hoehe1% > Hoehe2%) Then
        .Height = Hoehe1%
    Else
        .Height = Hoehe2%
    End If
    .Height = .Height + 450
    
    If (Breite1% > Breite2%) Then
        .Width = Breite1%
    Else
        .Width = Breite2%
    End If
    .Width = .Width + 450
    
    .Caption = ""
End With
'For i% = 1 To 1
'    With fmeOptionen(i%)
'        .Left = fmeOptionen(0).Left
'        .Top = fmeOptionen(0).Top
'        .Width = fmeOptionen(0).Width
'        .Height = fmeOptionen(0).Height
'        .Caption = ""
'    End With
'Next i%

With tabOptionen
    .Width = fmeOptionen(0).Left + fmeOptionen(0).Width + 2 * LINKSX
    .Height = fmeOptionen(0).Top + fmeOptionen(0).Height + TITELY
End With


Me.Width = tabOptionen.Width + 2 * LINKSX

With cmdOk
    .Width = BUTTONX
    .Height = BUTTONY
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Top = tabOptionen.Top + tabOptionen.Height + 150
End With

With cmdEsc
    .Width = BUTTONX
    .Height = BUTTONY
    .Left = cmdOk.Left + cmdEsc.Width + 300
    .Top = cmdOk.Top
End With


Me.Height = cmdOk.Top + cmdOk.Height + TITELY + 90 + 450

Breite1% = frmAction.Left + (frmAction.Width - Me.Width) / 2
If (Breite1% < 0) Then Breite1% = 0
Me.Left = Breite1%
Hoehe1% = frmAction.Top + (frmAction.Height - Me.Height) / 2
If (Hoehe1% < 0) Then Hoehe1% = 0
Me.Top = Hoehe1%

Call SetWindowPos(Me.hWnd, -1, 0, 0, 0, 0, 3)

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
On Error Resume Next

If (HochfahrenAktiv%) And (Me.Visible = False) Then
    Call DefErrPop: Exit Sub
End If

If (Me.WindowState = vbMinimized) Then Call DefErrPop: Exit Sub

If (HochfahrenAktiv%) Then
    HochfahrenAktiv% = 0

    tabOptionen.Tab = 0
    Call TabDisable
    Call TabEnable(tabOptionen.Tab)
    'fmeOptionen(0).Visible = True
    'cmdF2.Visible = True
    'cmdF5.Visible = True
End If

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

'Private Sub txtOptionen_GotFocus(index As Integer)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("txtOptionen_GotFocus")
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
'With txtOptionen(index)
'    .SelStart = 0
'    .SelLength = Len(.text)
'End With
'
'iEditModus% = EDIT_GANZ
'
'Call DefErrPop
'End Sub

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
Dim i%, j%
Dim c As Object

txtOptionen(0).text = String(3, "9")

For i% = 0 To 0
    txtOptionen(i%).MaxLength = Len(txtOptionen(i%).text)
Next i%

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is TextBox) Then
        c.Width = TextWidth(c.text) + 150   ' 90
        c.text = ""
    End If
Next
On Error GoTo DefErr

For i% = 0 To 0
    txtOptionen(i%).Width = TextWidth(String(5, "X")) + 90
Next i%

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
Dim ind%
Dim h$

With cboOptionen(0)
    .ListIndex = AnfordUser%
End With
With lstOptionen(0)
    h$ = ProgAktivUser$
    Do
        ind% = InStr(h$, ",")
        If (ind% > 0) Then
            .Selected(Val(Left$(h$, ind% - 1))) = True
            h$ = Mid$(h$, ind% + 1)
        Else
            Exit Do
        End If
    Loop
End With

'txtOptionen(0).text = Format(AbgeholteLöschenTage%, "0")

Call DefErrPop
End Sub

'Private Sub flxOptionen_DblClick(index As Integer)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("flxOptionen_DblClick")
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
'Call cmdOk_Click
'
'Call DefErrPop
'End Sub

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
Dim i%
Dim h$

With cboOptionen(0)
    AnfordUser% = .ListIndex
End With
With lstOptionen(0)
    h$ = ""
    For i% = 0 To (.ListCount - 1)
        If (.Selected(i%)) Then
            h$ = h$ + Format(i%, "0") + ","
        End If
    Next i%
    ProgAktivUser$ = h$
End With

'AbgeholteLöschenTage% = Val(txtOptionen(0).text)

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

For i% = 0 To 0
    fmeOptionen(i%).Visible = False
Next i%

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
'ElseIf (hTab% = 1) Then
'    If (tabOptionen.Visible) Then
'        With flxMahnSpesen
'            .row = 2
'            .col = 1
'            .SetFocus
'        End With
'    End If
End If

Call DefErrPop
End Sub

'Sub EditSatz()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("EditSatz")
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
'Dim i%, hTab%, row%, col%, aRow%, uhr%, st%, min%, iZeilenTyp%
'Dim s$, h$
'
'hTab% = 0
'row% = EditObj.row
'col% = EditObj.col
'
'If (row% = 1) And (col% = 1) Then
'    Call DefErrPop: Exit Sub
'End If
'
'EditModus% = 0
'If (col% = 1) Then
'    EditModus% = 4
'End If
'
'With EditObj
'    aRow% = .row
'    .row = 0
'    .CellFontBold = True
'    .row = aRow%
'End With
'
'Load frmEdit
'
'With frmEdit
'    .Left = tabOptionen.Left + fmeOptionen(hTab%).Left + EditObj.Left + EditObj.ColPos(col%) + 45
'    .Left = .Left + Me.Left + wpara.FrmBorderHeight
'    .Top = tabOptionen.Top + fmeOptionen(hTab%).Top + EditObj.Top + (row% - EditObj.TopRow + 1) * EditObj.RowHeight(0)
'    .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
'    .Width = EditObj.ColWidth(col%)
'    .Height = frmEdit.txtEdit.Height 'flxarbeit(0).RowHeight(1)
'End With
'
'With frmEdit.txtEdit
'    If (col% = 1) Then
'        .MaxLength = 6
'    Else
'        .MaxLength = 3
'    End If
'    h$ = EditObj.TextMatrix(row%, col%)
'    .Text = h$
'
'    .Width = frmEdit.ScaleWidth
''            .Height = frmEdit.ScaleHeight
'    .Left = 0
'    .Top = 0
'    .BackColor = vbWhite
'    .Visible = True
'End With
'
'
'frmEdit.Show 1
'
'With EditObj
'    aRow% = .row
'    .row = 0
'    .CellFontBold = False
'    .row = aRow%
'End With
'
'
'If (EditErg%) Then
'    h$ = Trim$(EditTxt$)
'
'    With EditObj
'        EditObj.TextMatrix(row%, col%) = h$
'        If (.col < .Cols - 1) Then
'            .col = .col + 1
'        ElseIf (.row < .Rows - 1) Then
'            .row = .row + 1
'            .col = 1
'        End If
'    End With
'End If
'
'Call DefErrPop
'End Sub
'
