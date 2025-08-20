VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPoolTexte 
   Caption         =   "Eingabe der neuen Hinweis-Texte"
   ClientHeight    =   4335
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4305
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4335
   ScaleWidth      =   4305
   Begin VB.CommandButton cmdEsc 
      Caption         =   "ESC"
      Height          =   450
      Left            =   1800
      TabIndex        =   3
      Top             =   3600
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.TextBox txtZusatz 
      BorderStyle     =   0  'Kein
      Height          =   255
      Index           =   0
      Left            =   0
      MaxLength       =   37
      TabIndex        =   0
      Top             =   2400
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   495
      Left            =   1680
      TabIndex        =   2
      Top             =   2520
      Visible         =   0   'False
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid flxZusatz 
      Height          =   2280
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   4022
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
Attribute VB_Name = "frmPoolTexte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim ZusatzAnzTxt%

Private Const DefErrModul = "POOLTEXTE.FRM"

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
Dim i%, ind%
Dim h$, txt$

If (ActiveControl.Name = txtZusatz(0).Name) Then
    ind% = flxZusatz.row - 1
            
    With flxZusatz
        .TextMatrix(.row, 0) = txtZusatz(0).text
    
        If (Trim(ActiveControl.text) = "") Or (ind% >= (ZusatzAnzTxt% - 1)) Then
            cmdOk.SetFocus
        ElseIf (.row < (.Rows - 1)) Then
            .row = .row + 1
            txtZusatz(0).Top = .Top + (.row - .TopRow + 1) * .RowHeight(1) + 45
            txtZusatz(0).text = .TextMatrix(.row, 0)
        End If
    End With
    With txtZusatz(0)
        .SelStart = 0
        .SelLength = Len(.text)
    End With
Else
    With flxZusatz
        For i% = 0 To (ZusatzAnzTxt% - 1)
            txt$ = Trim$(.TextMatrix(i% + 1, 0))
            Call CharToOem(txt$, txt$)
            arttext.zusatz(i%) = txt$
            PoolText = PoolText + txt$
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
Dim ind%

If (KeyCode = vbKeyDown) Then
    If (ActiveControl.Name = txtZusatz(0).Name) Then
        With flxZusatz
            .TextMatrix(.row, 0) = txtZusatz(0).text
            If (.row < (.Rows - 1)) Then
                .row = .row + 1
                txtZusatz(0).Top = .Top + (.row - .TopRow + 1) * .RowHeight(1) + 45
                txtZusatz(0).text = .TextMatrix(.row, 0)
            End If
        End With
        With txtZusatz(0)
            .SelStart = 0
            .SelLength = Len(.text)
        End With
        KeyCode = 0
    End If
ElseIf (KeyCode = vbKeyUp) Then
    If (ActiveControl.Name = txtZusatz(0).Name) Then
        With flxZusatz
            .TextMatrix(.row, 0) = txtZusatz(0).text
            If (.row > .FixedRows) Then
                .row = .row - 1
                txtZusatz(0).Top = .Top + (.row - .TopRow + 1) * .RowHeight(1) + 45
                txtZusatz(0).text = .TextMatrix(.row, 0)
            End If
        End With
        With txtZusatz(0)
            .SelStart = 0
            .SelLength = Len(.text)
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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim h$, h2$, FormStr$

PoolText$ = ""

Call wpara.InitFont(Me)

Font.Bold = False   ' True

With flxZusatz
    .Cols = 2
    .Rows = 2
    .FixedRows = 1
    .FixedCols = 0
    
    .Top = wpara.TitelY
    .Left = wpara.LinksX
    
    .FormatString = "<Zusatztext"
    .Rows = 1
    .SelectionMode = flexSelectionByRow
    
    .ColWidth(1) = 0
    .ColWidth(0) = TextWidth(String(26, "W"))
    ZusatzAnzTxt% = 5
    
    .Rows = ZusatzAnzTxt% + 1
    .Height = .RowHeight(0) * .Rows + 90
    .Width = .ColWidth(0) + .ColWidth(1) + 90
End With

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = flxZusatz.Left + flxZusatz.Width + 2 * wpara.LinksX

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.ScaleWidth - .Width) / 2
    .Top = flxZusatz.Top + flxZusatz.Height + 150
End With

With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = cmdOk.Top
End With

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

flxZusatz.Visible = True

cmdOk.Default = True
cmdOk.Cancel = True
cmdOk.Visible = True

With txtZusatz(0)
    .Top = flxZusatz.Top + flxZusatz.RowHeight(1) + 45
    .Left = flxZusatz.Left + 45
    .Height = flxZusatz.RowHeight(1)
    .Width = flxZusatz.ColWidth(0)  ' flxZusatz.Width - 90
    .Visible = True
    .ZOrder 0
End With

With flxZusatz
'        .BackColor = vbWhite
'        .BackColorBkg = vbWhite
    .HighLight = flexHighlightNever
    .TopRow = .FixedRows
    .row = .FixedRows
    .col = 0
    .ColSel = .Cols - 1
    txtZusatz(0).text = .TextMatrix(1, 0)
End With
With txtZusatz(0)
    .SelStart = 0
    .SelLength = Len(.text)
    .MaxLength = 37
End With

cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

cmdOk.Cancel = False

cmdEsc.Cancel = True
cmdEsc.Visible = True

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

Call DefErrPop
End Sub
