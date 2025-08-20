VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmApoMessNachricht 
   Caption         =   "Form1"
   ClientHeight    =   4335
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   4305
   ClipControls    =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4335
   ScaleWidth      =   4305
   Begin VB.ComboBox cboZusatz 
      Height          =   315
      Index           =   1
      Left            =   3000
      Style           =   2  'Dropdown-Liste
      TabIndex        =   2
      Top             =   240
      Width           =   1095
   End
   Begin VB.ComboBox cboZusatz 
      Height          =   315
      Index           =   0
      Left            =   2400
      Style           =   2  'Dropdown-Liste
      TabIndex        =   1
      Top             =   240
      Width           =   495
   End
   Begin VB.TextBox txtZusatz 
      BorderStyle     =   0  'Kein
      Height          =   255
      Index           =   0
      Left            =   0
      MaxLength       =   36
      TabIndex        =   3
      Top             =   2400
      Width           =   615
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   1800
      TabIndex        =   6
      Top             =   3600
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "Senden"
      Default         =   -1  'True
      Height          =   495
      Left            =   840
      TabIndex        =   5
      Top             =   3600
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid flxZusatz 
      Height          =   1200
      Left            =   960
      TabIndex        =   4
      Top             =   1920
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   2117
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
   Begin VB.Label lblZusatz 
      Caption         =   "&Nachricht an Platz"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   2055
   End
End
Attribute VB_Name = "frmApoMessNachricht"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim ZusatzAnzTxt%
Dim AbEditRow%

Private Const DefErrModul = "APOMESSNACHRICHT.FRM"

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
Dim i%
Dim h$

If (ActiveControl.Name = txtZusatz(0).Name) Then
    With flxZusatz
        .TextMatrix(.Row, 0) = txtZusatz(0).Text
    
        If (Trim(ActiveControl.Text) = "") Then
            cmdOk.SetFocus
        Else
            If (.Row < (.Rows - 1)) Then
                .Row = .Row + 1
            End If
            txtZusatz(0).Top = .Top + (.Row - .TopRow + 1) * .RowHeight(1) + 45
            txtZusatz(0).Text = .TextMatrix(.Row, 0)
        End If
    End With
    With txtZusatz(0)
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
ElseIf (ActiveControl.Name = cboZusatz(0).Name) Then
    SendKeys "{TAB}", True
Else
    SendAnPlatz% = Val(cboZusatz(0).Text) * 10 + cboZusatz(1).ListIndex
    With flxZusatz
        .TextMatrix(.Row, 0) = txtZusatz(0).Text
        For i% = .FixedRows To (.Rows - 1)
            h$ = Trim(.TextMatrix(i%, 0))
            If (h$ <> "") Then
                SendMessage$ = SendMessage$ + h$ + vbCrLf
            End If
        Next i%
    End With
    Unload Me
End If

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

If (KeyCode = vbKeyDown) Then
    If (ActiveControl.Name = txtZusatz(0).Name) Then
        With flxZusatz
            .TextMatrix(.Row, 0) = txtZusatz(0).Text
            If (.Row < (.Rows - 1)) Then
                .Row = .Row + 1
            End If
            txtZusatz(0).Top = .Top + (.Row - .TopRow + 1) * .RowHeight(1) + 45
            txtZusatz(0).Text = .TextMatrix(.Row, 0)
        End With
        With txtZusatz(0)
            .SelStart = 0
            .SelLength = Len(.Text)
        End With
        KeyCode = 0
    End If
ElseIf (KeyCode = vbKeyUp) Then
    If (ActiveControl.Name = txtZusatz(0).Name) Then
        With flxZusatz
            .TextMatrix(.Row, 0) = txtZusatz(0).Text
            If (.Row > AbEditRow%) Then
                .Row = .Row - 1
            End If
            If (.Row < .TopRow) Then
                .TopRow = .Row
            End If
            txtZusatz(0).Top = .Top + (.Row - .TopRow + 1) * .RowHeight(1) + 45
            txtZusatz(0).Text = .TextMatrix(.Row, 0)
        End With
        With txtZusatz(0)
            .SelStart = 0
            .SelLength = Len(.Text)
        End With
        KeyCode = 0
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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%, yDiff%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim h$, h2$, FormStr$

Call InitFont(Me)

yDiff% = (cboZusatz(0).Height - lblZusatz.Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY

Font.Bold = False   ' True

With lblZusatz
    .Top = TITELY
    .Left = LINKSX
End With
With cboZusatz(0)
    .Left = lblZusatz.Left + lblZusatz.Width + 105
    .Top = lblZusatz.Top - yDiff%
    .Width = TextWidth("999  ") + 300
    For i% = 0 To 30
        .AddItem Format$(i%)
    Next i%
    .ListIndex = 1
End With
With cboZusatz(1)
    .Left = cboZusatz(0).Left + cboZusatz(0).Width + 105
    .Top = cboZusatz(0).Top
    .Width = TextWidth("Rechts  ") + 300
    .AddItem "Links"
    .AddItem "Rechts"
    .ListIndex = 1
End With

With flxZusatz
    .Cols = 2
    .Rows = 2
    .FixedRows = 1
    .FixedCols = 0
    
    .Top = lblZusatz.Top + lblZusatz.Height + 150
    .Left = LINKSX
    
    .FormatString = "Nachrichtentext"
    .Rows = 1
    .SelectionMode = flexSelectionByRow
    
    .ColWidth(0) = TextWidth(String(40, "W"))
    .ColWidth(1) = 0    'wpara.FrmScrollHeight
    ZusatzAnzTxt% = 5
    
    .Rows = ZusatzAnzTxt% + 1
    .Height = .RowHeight(0) * .Rows + 90
    .Width = .ColWidth(0) + .ColWidth(1) + 90
    
    cboZusatz(0).Enabled = (SendAnPlatz% < 0)
    cboZusatz(1).Enabled = (SendAnPlatz% < 0)
    If (SendAnPlatz% < 0) Then
        SendAnPlatz% = 11
    End If
    
    cboZusatz(0).ListIndex = SendAnPlatz% / 10
    cboZusatz(1).ListIndex = SendAnPlatz% Mod 10
    
    AbEditRow% = 1
    If (SendMessage$ <> "") Then
        .TextMatrix(1, 0) = SendMessage$
        AbEditRow% = 2
    End If
    .Row = AbEditRow%

    .HighLight = flexHighlightNever
    .TopRow = .FixedRows
    .Col = 0
    .ColSel = .Cols - 1
End With
'Call BelegInfoBefuellen

With txtZusatz(0)
    .Top = flxZusatz.Top + AbEditRow% * flxZusatz.RowHeight(1) + 45
    .Left = flxZusatz.Left + 45
    .Height = flxZusatz.RowHeight(1)
    .Width = flxZusatz.ColWidth(0)  ' flxZusatz.Width - 90
    
    .Text = flxZusatz.TextMatrix(flxZusatz.Row, 0)
    .SelStart = 0
    .SelLength = Len(.Text)
    
'    .ZOrder 0
'    .SetFocus
End With

'Font.Name = FontName(1)
'Font.Size = FontSize(1)

Me.Width = flxZusatz.Left + flxZusatz.Width + 2 * LINKSX

With cmdOk
    .Width = BUTTONX
    .Height = BUTTONY
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Top = flxZusatz.Top + flxZusatz.Height + 150
End With

With cmdEsc
    .Width = BUTTONX
    .Height = BUTTONY
    .Left = cmdOk.Left + .Width + 300
    .Top = cmdOk.Top
End With

Me.Height = cmdOk.Top + cmdOk.Height + TITELY + 90 + 300    'FrmCaptionHeight

Caption = "Nachricht erstellen"
Left = (Screen.Width - Width) / 2
Top = (Screen.Height - Height) / 2

SendMessage$ = ""

Call DefErrPop
End Sub

Sub ZeigeTextBoxen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeTextBoxen")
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

Call DefErrPop
End Sub

