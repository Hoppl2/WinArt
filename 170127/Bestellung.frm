VERSION 5.00
Begin VB.Form frmBestellung 
   Caption         =   "Artikel in Bestellung aufnehmen"
   ClientHeight    =   1830
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   4245
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1830
   ScaleWidth      =   4245
   Begin VB.TextBox txtBestellung 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3000
      MaxLength       =   4
      TabIndex        =   1
      Top             =   390
      Width           =   735
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2520
      TabIndex        =   3
      Top             =   1200
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   600
      TabIndex        =   2
      Top             =   1200
      Width           =   1200
   End
   Begin VB.Label lblBestellung 
      Caption         =   "Bestellmenge (1 - 9999)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   2415
   End
End
Attribute VB_Name = "frmBestellung"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

'Dim WawiDB As Database
'Dim WawiRec As Recordset
'Dim WawiParaRec As Recordset

Private Const DefErrModul = "BESTELLUNG.FRM"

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
Dim i%, j%, l%, hTab%, row%, col%, Anzgefunden%, ind%, gef%(19)
Dim uhr%, st%, min%, MultiAuswahl%, LiefGef%, BmMulti%
Dim h$, h2$, s$, BetrLief$, Lief2$

If (ActiveControl.Name = cmdOk.Name) Then
    Call SpeicherBestellung(txtBestellung.text)
    Unload Me
Else
    MySendKeys "{TAB}", True
End If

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
    If (iEditModus% <> EDIT_ALLES) Then
        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> EDIT_KOMMA) Or (Chr$(KeyAscii) <> ".")) Then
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
Dim Breite1%, Hoehe1%, TxtHe%, yDiff%

Call wpara.InitFont(Me)

TxtHe% = txtBestellung.Height
yDiff% = (TxtHe% - lblBestellung.Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY

With lblBestellung
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
End With

With txtBestellung
    .Left = lblBestellung.Left + lblBestellung.Width + 450
    .Width = TextWidth(String(5, "9"))
    .Top = lblBestellung.Top - yDiff%
    .text = "1"
End With


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = txtBestellung.Left + txtBestellung.Width + 2 * wpara.LinksX


With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = txtBestellung.Top + txtBestellung.Height + 450 * wpara.BildFaktor
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    If (.Left < 0) Then
        Me.Width = (.Width * 2 + 600)
        .Left = (Me.Width - (.Width * 2 + 300)) / 2
    End If
End With
With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = cmdOk.Top
    .Left = cmdOk.Left + .Width + 300
End With

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

Breite1% = frmAction.Left + (frmAction.Width - Me.Width) / 2
If (Breite1% < 0) Then Breite1% = 0
Me.Left = Breite1%
Hoehe1% = frmAction.Top + (frmAction.Height - Me.Height) / 2
If (Hoehe1% < 0) Then Hoehe1% = 0
Me.Top = Hoehe1%

Call DefErrPop
End Sub

Private Sub txtBestellung_GotFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtBestellung_GotFocus")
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

With txtBestellung
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_GANZ

Call DefErrPop
End Sub

