VERSION 5.00
Begin VB.Form frmArtPflegeSuche 
   Caption         =   "Suche in der Liste nach"
   ClientHeight    =   5700
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6855
   Icon            =   "ArtPflegeSuche.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5700
   ScaleWidth      =   6855
   StartUpPosition =   3  'Windows-Standard
   Begin VB.ComboBox cboSuche 
      Height          =   315
      Index           =   0
      Left            =   3840
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   3
      Top             =   960
      Width           =   1335
   End
   Begin VB.TextBox txtSuche 
      Height          =   375
      Index           =   0
      Left            =   3600
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3240
      TabIndex        =   5
      Top             =   4680
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&Suche starten"
      Default         =   -1  'True
      Height          =   450
      Left            =   1320
      TabIndex        =   4
      Top             =   4680
      Width           =   1200
   End
   Begin VB.Label lblSuche 
      Caption         =   "Suche &innerhalb"
      Height          =   375
      Index           =   1
      Left            =   480
      TabIndex        =   2
      Top             =   840
      Width           =   2655
   End
   Begin VB.Label lblSuche 
      Caption         =   "&Suchbegriff"
      Height          =   375
      Index           =   0
      Left            =   720
      TabIndex        =   0
      Top             =   120
      Width           =   2655
   End
End
Attribute VB_Name = "frmArtPflegeSuche"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Private Const DefErrModul = "ARTPFLEGESUCHE.FRM"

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
Dim i%, SuchModus%
Dim h$

If (ActiveControl.Name = cmdOk.Name) Then
    h$ = cboSuche(0).text
    SuchModus% = Val(Right$(h$, 1))
    
    h$ = Trim(Left$(h$, Len(h$) - 5))
    SuchSpalte% = Val(Right$(h$, 3))
    
    h$ = UCase(Trim(txtSuche(0).text))
    If (SuchModus% = 2) Then
        If (iDate(h$) = 0) Then
            Call MsgBox("Bitte ein gültiges Datum eingeben!", vbCritical)
            txtSuche(0).SetFocus
            Call DefErrPop: Exit Sub
        End If
    End If
    SuchBegriff$ = h$
    
    Unload Me
Else
    SendKeys "{TAB}", True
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
Dim i%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, x%, iJahr%, lInd%
Dim wi%, MaxWi%, yDiff%, iKuNr%
Dim sp&
Dim h$, h2$, ch$

Call wpara.InitFont(Me)

Call InitTextControls

Font.Bold = False   ' True

yDiff% = (txtSuche(0).Height - lblSuche(0).Height) / 2

MaxWi% = 0
For i% = 0 To 1
    lblSuche(i%).Left = wpara.LinksX
    wi% = lblSuche(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%

lblSuche(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblSuche(i%).Top = lblSuche(i% - 1).Top + lblSuche(i% - 1).Height + 210
Next i%

With txtSuche(0)
    .Left = lblSuche(0).Left + MaxWi%
    .Top = lblSuche(0).Top - yDiff%
End With
    
With cboSuche(0)
    .Left = txtSuche(0).Left
    .Top = lblSuche(1).Top - yDiff%
    .Width = txtSuche(0).Width
End With
    
With cmdOk
    If (SuchBegriff$ = "") Then
        .Caption = "&Suche starten"
    Else
        .Caption = " Weiter&suchen"
    End If
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
End With
With cmdEsc
    .Width = cmdOk.Width
    .Height = wpara.ButtonY
    .Top = cboSuche(0).Top + cboSuche(0).Height + 300
End With
With cmdOk
    .Left = cmdEsc.Left
    .Top = cmdEsc.Top
End With

Me.Width = cboSuche(0).Left + cboSuche(0).Width + 2 * wpara.LinksX + 450
Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

lblSuche(0).Enabled = (SuchBegriff$ = "")
txtSuche(0).Enabled = (SuchBegriff$ = "")
cboSuche(0).Enabled = (SuchBegriff$ = "")

If (SuchBegriff$ = "") Then
    cmdOk.Enabled = False
Else
    txtSuche(0).text = SuchBegriff$
End If

Call frmAction.ArtPflegeSucheBefüllen

SuchBegriff$ = ""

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

txtSuche(0).text = String(20, "X")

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

Private Sub txtSuche_GotFocus(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtSuche_GotFocus")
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

With txtSuche(Index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ALLES

Call DefErrPop
End Sub

Private Sub txtSuche_Change(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtSuche_Change")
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

cmdOk.Enabled = (Trim(txtSuche(Index).text) <> "")

Call DefErrPop
End Sub
