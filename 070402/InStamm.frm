VERSION 5.00
Begin VB.Form frmInStamm 
   AutoRedraw      =   -1  'True
   Caption         =   "Form1"
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7515
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7125
   ScaleWidth      =   7515
   Begin VB.CheckBox chkInStamm 
      Caption         =   "STATISTIK-Daten aus MERKZETTEL übernehmen"
      Height          =   375
      Index           =   2
      Left            =   960
      TabIndex        =   2
      Top             =   1680
      Width           =   4455
   End
   Begin VB.CheckBox chkInStamm 
      Caption         =   "Artikel in &STATISTIK-Daten aufnehmen"
      Height          =   375
      Index           =   1
      Left            =   480
      TabIndex        =   1
      Top             =   1200
      Width           =   4455
   End
   Begin VB.CheckBox chkInStamm 
      Caption         =   "Artikel in &ARTIKEL-Daten aufnehmen"
      Height          =   375
      Index           =   0
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   4455
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   840
      TabIndex        =   3
      Top             =   2400
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2760
      TabIndex        =   4
      Top             =   2400
      Width           =   1200
   End
End
Attribute VB_Name = "frmInStamm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DefErrModul = "INSTAMM.FRM"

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

Asatz& = Abs(chkInStamm(0).Value)
Ssatz& = Abs(chkInStamm(1).Value)

ArtikelAusMerkzettel% = (chkInStamm(1).Enabled) And (Ssatz& > 0) And (chkInStamm(2).Value)

Unload Me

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

Private Sub chkInStamm_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkInStamm_Click")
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

If (index = 1) Then
    chkInStamm(2).Enabled = chkInStamm(1).Value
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
Dim i%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%
Dim TxtHe%, yDiff%, MaxWi%, wi%
Dim sp&
Dim h$, h2$

Call wpara.InitFont(Me)

If (StammdatenPzn$ = "") Then
    Caption = "Freie Pzn"
Else
    Caption = frmArtStamm.lblHeaderWert(1)
End If

With chkInStamm(0)
    .Left = wpara.LinksX
    .Top = wpara.TitelY
End With
With chkInStamm(1)
    .Left = chkInStamm(0).Left
    .Top = chkInStamm(0).Top + chkInStamm(0).Height + 300
End With
With chkInStamm(2)
    .Left = chkInStamm(0).Left + 300
    .Top = chkInStamm(1).Top + chkInStamm(1).Height + 45
    .Value = 1
    
    FabsErrf% = 99
    If (StammdatenPzn$ <> "") And (StammdatenPzn$ <> "9999999") Then
        Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
        MerkzettelRec.index = "Pzn"
        MerkzettelRec.Seek "=", StammdatenPzn$
        FabsErrf% = Abs(MerkzettelRec.NoMatch)
    End If
    
    .Visible = (FabsErrf% = 0) And (Ssatz& <= 0) And (ArtikelAusMerkzettel%)
    .Enabled = .Visible
End With
ArtikelAusMerkzettel% = 0

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = chkInStamm(2).Width + TextWidth(String(10, "X")) + 2 * wpara.LinksX

With cmdOk
    .Top = chkInStamm(2).Top + chkInStamm(2).Height + 450
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
End With

With cmdEsc
    .Top = cmdOk.Top
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = cmdOk.Left + .Width + 300
End With

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight
Me.Top = (Screen.Height - Height) / 2
Me.Left = (Screen.Width - Width) / 2

For i% = 0 To 1
    chkInStamm(i%).Value = 1
Next i%
If (Asatz& > 0) Then
    chkInStamm(0).Enabled = False
End If
If (Ssatz& > 0) Then
    chkInStamm(1).Enabled = False
End If

Call DefErrPop
End Sub
