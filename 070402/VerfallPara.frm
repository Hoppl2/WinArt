VERSION 5.00
Begin VB.Form frmVerfallPara 
   AutoRedraw      =   -1  'True
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7515
   Icon            =   "VerfallPara.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7125
   ScaleWidth      =   7515
   Begin VB.ComboBox cboVerfallPara 
      Height          =   315
      Index           =   1
      Left            =   1920
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   7
      Top             =   2760
      Width           =   1095
   End
   Begin VB.TextBox txtVerfallPara 
      Height          =   375
      Index           =   0
      Left            =   1800
      MaxLength       =   4
      TabIndex        =   1
      Top             =   720
      Width           =   975
   End
   Begin VB.CheckBox chkVerfallPara 
      Caption         =   "Artikel mit Interner Streichung berücksichtigen"
      Height          =   375
      Index           =   0
      Left            =   480
      TabIndex        =   8
      Top             =   3480
      Width           =   2415
   End
   Begin VB.ComboBox cboVerfallPara 
      Height          =   315
      Index           =   0
      Left            =   1920
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   5
      Top             =   2040
      Width           =   1095
   End
   Begin VB.TextBox txtVerfallPara 
      Height          =   375
      Index           =   1
      Left            =   1800
      MaxLength       =   4
      TabIndex        =   3
      Top             =   1440
      Width           =   975
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   600
      TabIndex        =   9
      Top             =   4320
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2280
      TabIndex        =   10
      Top             =   4320
      Width           =   1200
   End
   Begin VB.Label lblVerfallPara 
      Caption         =   "Einschränkung Lagerort"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   6
      Top             =   2760
      Width           =   1215
   End
   Begin VB.Label lblVerfallPara 
      Caption         =   "Verfalldaten &ab inkl. (MMJJ)"
      Height          =   255
      Index           =   0
      Left            =   360
      TabIndex        =   0
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label lblVerfallPara 
      Caption         =   "&Einschränkung Artikeltyp"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   4
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label lblVerfallPara 
      Caption         =   "Verfalldaten &bis inkl. (MMJJ)"
      Height          =   255
      Index           =   1
      Left            =   360
      TabIndex        =   2
      Top             =   1560
      Width           =   1215
   End
End
Attribute VB_Name = "frmVerfallPara"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Private Const DefErrModul = "VERFALLPARA.FRM"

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
Dim mm%, jj%, mm2%, jj2%, iDat%, heute%
Dim x$

If (ActiveControl.Name = cmdOk.Name) Then
    x$ = Trim(txtVerfallPara(1).text)
    mm% = Val(Left$(x$, 2))
    jj% = Val(Right$(x$, 2))
    
    If (KontrollenTyp% = 1) Then
        x$ = Trim(txtVerfallPara(0).text)
        mm2% = Val(Left$(x$, 2))
        jj2% = Val(Right$(x$, 2))
        If (jj% < jj2%) Or ((jj% = jj2%) And (mm% < mm2%)) Then
            Call MsgBox("AbDatum > BisDatum! Bitte Eingaben korrigieren!", vbCritical)
            txtVerfallPara(0).SetFocus
            Call DefErrPop: Exit Sub
        Else
            x$ = "01" + Format(mm2%, "00") + Format(jj2%, "00")
            VerfallAb% = iDate(x$)
        End If
    End If
    
    mm% = mm% + 1
    If (mm% > 12) Then
        mm% = 1
        jj% = jj% + 1
    End If
    x$ = "01" + Format(mm%, "00") + Format(jj%, "00")
    VerfallBis% = iDate(x$) - 1
    
    x$ = Format(Now, "DDMMYY")
    heute% = iDate(x$)
    If (VerfallBis% < heute%) Then
        Call MsgBox("BisDatum liegt in der Vergangenheit! Bitte Eingaben korrigieren!", vbCritical)
        txtVerfallPara(0).SetFocus
        Call DefErrPop: Exit Sub
    End If
    
    VerfallTyp% = cboVerfallPara(0).ListIndex
    VerfallLager% = cboVerfallPara(1).ListIndex
    VerfallStreichung% = chkVerfallPara(0).Value
    Unload Me
Else
    SendKeys "{TAB}", True
End If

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

VerfallAb% = 0
VerfallBis% = 0

If (KontrollenTyp% = 0) Then
    lblVerfallPara(0).Visible = False
    txtVerfallPara(0).Visible = False
    txtVerfallPara(0).text = Format(Now, "MMYY")
    txtVerfallPara(1).text = Format(Now, "MMYY")
    Caption = "Parameter Verfalldaten-Kontrolle"
Else
    txtVerfallPara(0).text = Space$(4)
    txtVerfallPara(1).text = Space$(4)
    Caption = "Parameter Verfalldaten-Vorschau"
    lblVerfallPara(0).Caption = "&Vorschau ab inkl. (MMJJ)"
    lblVerfallPara(1).Caption = "&Vorschau bis inkl. (MMJJ)"
End If

Call wpara.InitFont(Me)

TxtHe% = txtVerfallPara(0).Height
yDiff% = (TxtHe% - lblVerfallPara(0).Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY


With lblVerfallPara(0)
    .Left = wpara.LinksX
    .Top = wpara.TitelY
End With
With lblVerfallPara(1)
    .Left = lblVerfallPara(0).Left
    If (KontrollenTyp% = 0) Then
        .Top = lblVerfallPara(0).Top
    Else
        .Top = lblVerfallPara(0).Top + TxtHe% + 300
    End If
End With
For i% = 2 To 3
    With lblVerfallPara(i%)
        .Left = lblVerfallPara(0).Left
        .Top = lblVerfallPara(i% - 1).Top + TxtHe% + 300
    End With
Next i%

MaxWi% = 0
For i% = 0 To 3
    wi% = lblVerfallPara(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtVerfallPara(0).Left = lblVerfallPara(0).Left + MaxWi% + 105
For i% = 0 To 1
    txtVerfallPara(i%).Left = txtVerfallPara(0).Left
    txtVerfallPara(i%).Top = lblVerfallPara(i%).Top - yDiff%
    txtVerfallPara(i%).Width = TextWidth(String(23, "9"))
Next i%

With cboVerfallPara(0)
    .Left = txtVerfallPara(0).Left
    .Top = lblVerfallPara(2).Top - yDiff%
    .Width = txtVerfallPara(0).Width
    .Clear
    .AddItem "alle Artikel"
    .AddItem "nur Kurzläufer"
    .AddItem "nur Langläufer"
    .ListIndex = 1
End With
With cboVerfallPara(1)
    .Left = txtVerfallPara(0).Left
    .Top = lblVerfallPara(3).Top - yDiff%
    .Width = txtVerfallPara(0).Width
    .Clear
    .AddItem "alle Artikel"
    .AddItem "nur Automaten-Ware"
    .AddItem "keine Automaten-Ware"
    .ListIndex = 0
End With

With chkVerfallPara(0)
    .Left = lblVerfallPara(0).Left
    If (Rowa%) Then
        .Top = lblVerfallPara(3).Top + TxtHe% + 300
    Else
        .Top = lblVerfallPara(2).Top + TxtHe% + 300
    End If
'    .Value = 1
End With
    

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = txtVerfallPara(0).Left + txtVerfallPara(0).Width + 2 * wpara.LinksX

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Top = chkVerfallPara(0).Top + chkVerfallPara(0).Height + 450 * wpara.BildFaktor
End With

With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = cmdOk.Left + .Width + 300
    .Top = cmdOk.Top
End With

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

Me.Left = frmArtStamm.Left + (frmArtStamm.Width - Me.Width) / 2
Me.Top = frmArtStamm.Top + (frmArtStamm.Height - Me.Height) / 2

If (Rowa%) Then
Else
    lblVerfallPara(3).Visible = False
    cboVerfallPara(1).Visible = False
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

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_QueryUnload")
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

'kundBezug.CloseDatei

Call DefErrPop
End Sub

Private Sub txtVerfallPara_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtVerfallPara_GotFocus")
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

With txtVerfallPara(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ABLAUF

Call DefErrPop
End Sub

Private Sub txtVerfallPara_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtVerfallPara_LostFocus")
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
Dim mm%, jj%
Dim h$

If (iEditModus% = EDIT_ABLAUF) Then
    If (CheckTextAblauf(txtVerfallPara(index))) Then
        If (index = 0) Then
            h$ = txtVerfallPara(0).text
'            mm% = Val(Left$(h$, 2))
'            jj% = Val(Right$(h$, 2))
'
'            mm% = mm% + 1
'            If (mm% > 12) Then
'                mm% = 1
'                jj% = jj% + 1
'            End If
'            h$ = Format(mm%, "00") + Format(jj%, "00")
            txtVerfallPara(1).text = h$
        End If
    End If
End If
                
Call DefErrPop
End Sub

Private Function CheckTextAblauf%(cText As TextBox)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckTextAblauf%")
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
Dim h$
Static InLostFocus%

CheckTextAblauf% = True

If (InLostFocus%) Then
    Call DefErrPop: Exit Function
End If

If (ActiveControl.Name = cmdEsc.Name) Then
    Call DefErrPop: Exit Function
End If

InLostFocus% = True

With cText
    h$ = "01" + Trim(.text)
    If (h$ <> "") Then
        If (iDate(h$) = 0) Then
            Call MsgBox("Bitte ein gültiges Verfall-Datum eingeben!", vbCritical)
            .Enabled = True
            .SetFocus
            DoEvents
            CheckTextAblauf% = 0
        End If
    End If
End With

InLostFocus% = 0

Call DefErrPop
End Function
