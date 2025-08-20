VERSION 5.00
Begin VB.Form frmArtPflegeAbschluss 
   Caption         =   "Aktion für selektierte Artikel"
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
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Überleiten in die &Retouren"
      Height          =   615
      Index           =   2
      Left            =   360
      TabIndex        =   2
      Top             =   2640
      Width           =   3735
   End
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Artikel aus Stamm+Statistik &entfernen"
      Height          =   615
      Index           =   1
      Left            =   240
      TabIndex        =   1
      Top             =   1560
      Width           =   3735
   End
   Begin VB.OptionButton OptAbschlussFrage 
      Caption         =   "Interne &Streichung setzen"
      Height          =   615
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   3735
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   480
      TabIndex        =   3
      Top             =   3600
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2520
      TabIndex        =   4
      Top             =   3600
      Width           =   1200
   End
End
Attribute VB_Name = "frmArtPflegeAbschluss"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DefErrModul = "ARTPFLEGEABSCHLUSS.FRM"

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
Dim ind%
Dim h$

If (PoolAktiv = 0) And ((ProgrammTyp% = 1) Or (OptAbschlussFrage(1).Value)) Then
    ind% = 1
    If (ProgrammTyp% = 0) Then
        h$ = "Haben Sie die Artikeldaten archiviert und wollen Sie jetzt wirklich diese Artikel aus Stamm+Statistik löschen"
    Else
        If (OptAbschlussFrage(0).Value) Then
            h$ = "Haben Sie die Kundendaten archiviert und wollen Sie jetzt wirklich diese Kunden und deren Bezüge löschen ?"
            ind% = 0
        Else
            h$ = "Haben Sie die Kundendaten archiviert und wollen Sie jetzt wirklich die Bezüge dieser Kunden löschen ?"
        End If
    End If
    
    If (MsgBox(h$, vbYesNo Or vbDefaultButton2, "Datenpflege") <> vbYes) Then
        OptAbschlussFrage(ind%).Value = True
        OptAbschlussFrage(ind%).SetFocus
        Call DefErrPop: Exit Sub
    End If
    
'    h$ = "Vor dem Löschen von Daten ist eine Archivierung unbedingt empfehlenswert !"
'    h$ = h$ + vbCrLf + vbCrLf + "Löschvorgang starten ?"
'    If (MsgBox(h$, vbYesNo Or vbDefaultButton2, "Datenpflege") <> vbYes) Then
'        OptAbschlussFrage(0).Value = True
'        OptAbschlussFrage(0).SetFocus
'        Call DefErrPop: Exit Sub
'    End If
End If

If (OptAbschlussFrage(0).Value) Then
    DatenPflegeErg% = 1
ElseIf (OptAbschlussFrage(1).Value) Then
    DatenPflegeErg% = 2
Else
    DatenPflegeErg% = 3
End If

Unload Me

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
Dim i%, spBreite%, ind%, iLief%, iRufzeit%
Dim h$, h2$

DatenPflegeErg% = 0

h$ = "Aktion mit den selektierten "
If (ProgrammTyp% = 0) Then
    h$ = h$ + "Artikeln"
Else
    h$ = h$ + "Kunden"
End If
Me.Caption = h$

Call wpara.InitFont(Me)

For i% = 0 To 2
    OptAbschlussFrage(i%).Left = wpara.LinksX
    If (i% = 0) Then
        OptAbschlussFrage(i%).Top = wpara.TitelY
    Else
        OptAbschlussFrage(i%).Top = OptAbschlussFrage(i% - 1).Top + OptAbschlussFrage(i% - 1).Height + 180
    End If
Next i%
OptAbschlussFrage(0).Value = True

With cmdOk
    .Top = OptAbschlussFrage(2).Top + OptAbschlussFrage(2).Height + 450 * wpara.BildFaktor
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
End With
With cmdEsc
    .Top = cmdOk.Top
    .Width = cmdOk.Width
    .Height = cmdOk.Height
End With

Me.Width = 2 * cmdEsc.Width + 1800

cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY% + 90 + wpara.FrmCaptionHeight

Me.Left = frmAction.Left + (frmAction.Width - Me.Width) / 2
Me.Top = frmAction.Top + (frmAction.Height - Me.Height) / 2

If (ProgrammTyp% = 1) Then
    OptAbschlussFrage(0).Caption = "&Kunden inkl. &Bezüge löschen"
    OptAbschlussFrage(1).Caption = "Nur &Bezüge löschen"
    OptAbschlussFrage(2).Visible = False
ElseIf (ProgrammTyp% = 0) And (PoolAktiv) Then
    OptAbschlussFrage(0).Caption = "Artikel in den Artikel-&Pool einfügen"
    OptAbschlussFrage(1).Caption = "Artikel mit &Hinweis-Texten versehen"
    For i% = 0 To 1
        OptAbschlussFrage(i%).Width = TextWidth(OptAbschlussFrage(i%).Caption) + 450
    Next i%
    OptAbschlussFrage(2).Visible = False
End If

Call DefErrPop
End Sub

