VERSION 5.00
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmVerfallPara 
   AutoRedraw      =   -1  'True
   ClientHeight    =   5760
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5115
   Icon            =   "VerfallPara.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5760
   ScaleWidth      =   5115
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   3240
      Picture         =   "VerfallPara.frx":030A
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   3000
      Picture         =   "VerfallPara.frx":03C3
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   2760
      Picture         =   "VerfallPara.frx":0477
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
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
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   2280
      TabIndex        =   14
      Top             =   4920
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   840
      TabIndex        =   15
      Top             =   4920
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lblchkVerfallPara 
      Caption         =   "aaa"
      Height          =   255
      Index           =   0
      Left            =   3360
      TabIndex        =   16
      Top             =   3600
      Visible         =   0   'False
      Width           =   1335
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

If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    x$ = Trim(txtVerfallPara(1).text)
    mm% = Val(Left$(x$, 2))
    jj% = Val(Right$(x$, 2))
    
    If (KontrollenTyp% = 1) Then
        x$ = Trim(txtVerfallPara(0).text)
        mm2% = Val(Left$(x$, 2))
        jj2% = Val(Right$(x$, 2))
        If (jj% < jj2%) Or ((jj% = jj2%) And (mm% < mm2%)) Then
            Call MessageBox("AbDatum > BisDatum! Bitte Eingaben korrigieren!", vbCritical)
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
        Call MessageBox("BisDatum liegt in der Vergangenheit! Bitte Eingaben korrigieren!", vbCritical)
        txtVerfallPara(0).SetFocus
        Call DefErrPop: Exit Sub
    End If
    
    VerfallTyp% = cboVerfallPara(0).ListIndex
    VerfallLager% = cboVerfallPara(1).ListIndex
    VerfallStreichung% = chkVerfallPara(0).Value
    Unload Me
Else
    MySendKeys "{TAB}", True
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
Dim TxtHe%, yDiff%, MaxWi%
Dim iAdd%, iAdd2%, x%, y%, wi%
Dim sp&
Dim h$, h2$
Dim c As Control

VerfallAb% = 0
VerfallBis% = 0

If (KontrollenTyp% = 0) Then
    lblVerfallPara(0).Visible = False
    txtVerfallPara(0).Visible = False
    txtVerfallPara(0).tag = "0"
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

''''''''
If (Rowa%) Then
Else
    lblVerfallPara(3).Visible = False
    cboVerfallPara(1).Visible = False
    cboVerfallPara(1).tag = "0"
End If

If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    On Error Resume Next
    For Each c In Controls
        If (c.Container Is Me) Then
            c.Top = c.Top + iAdd2
        End If
    Next
    On Error GoTo DefErr
    
'    For i = 0 To 3
'        lblVerfallPara(i).Top = lblVerfallPara(i).Top + iAdd2
'    Next i
'    For i = 0 To 1
'        txtVerfallPara(i).Top = txtVerfallPara(i).Top + iAdd2
'        cboVerfallPara(i).Top = cboVerfallPara(i).Top + iAdd2
'    Next i
'    chkVerfallPara(0).Top = chkVerfallPara(0).Top + iAdd2
'    cmdOk.Top = cmdOk.Top + iAdd2
'    cmdEsc.Top = cmdEsc.Top + iAdd2
    Height = Height + iAdd2
    
    Me.Width = txtVerfallPara(0).Left + txtVerfallPara(0).Width + 600
    
    With nlcmdOk
        .Init
'        .Left = (Me.ScaleWidth - 2 * .Width - 300)
        .Top = chkVerfallPara(0).Top + chkVerfallPara(0).Height + iAdd + 600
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
'        .Left = Me.ScaleWidth - .Width - 150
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

    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + 450

    Call wpara.NewLineWindow(Me, nlcmdOk.Top)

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
                If (c.Name = "chkVerfallPara") Then
                    If (c.Index > 0) Then
                        Load lblchkVerfallPara(c.Index)
                    End If
                    With lblchkVerfallPara(c.Index)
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
Else
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
End If
'''''''

Me.Left = frmAction.Left + (frmAction.Width - Me.Width) / 2
Me.Top = frmAction.Top + (frmAction.Height - Me.Height) / 2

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

Private Sub txtVerfallPara_GotFocus(Index As Integer)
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

With txtVerfallPara(Index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ABLAUF

Call DefErrPop
End Sub

Private Sub txtVerfallPara_LostFocus(Index As Integer)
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
    If (CheckTextAblauf(txtVerfallPara(Index))) Then
        If (Index = 0) Then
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

If (ActiveControl.Name = cmdEsc.Name) Or (ActiveControl.Name = nlcmdEsc.Name) Then
    Call DefErrPop: Exit Function
End If

InLostFocus% = True

With cText
    h$ = "01" + Trim(.text)
    If (h$ <> "") Then
        If (iDate(h$) = 0) Then
            Call MessageBox("Bitte ein gültiges Verfall-Datum eingeben!", vbCritical)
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

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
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

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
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

Private Sub picControlBox_Click(Index As Integer)

If (Index = 0) Then
    Me.WindowState = vbMinimized
ElseIf (Index = 1) Then
    Me.WindowState = vbNormal
Else
    Unload Me
End If

End Sub

Private Sub lblchkVerfallPara_Click(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblchkVerfallPara_Click")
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

With chkVerfallPara(Index)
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

Private Sub chkVerfallPara_GotFocus(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkVerfallPara_GotFocus")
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

Call nlCheckBox(chkVerfallPara(Index).Name, Index)

Call DefErrPop
End Sub

Private Sub chkVerfallPara_LostFocus(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkVerfallPara_LostFocus")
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

Call nlCheckBox(chkVerfallPara(Index).Name, Index, 0)

Call DefErrPop
End Sub

Sub nlCheckBox(sCheckBox$, Index As Integer, Optional GotFocus% = True)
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

Such = "lbl" + sCheckBox

On Error Resume Next
For Each c In Controls
    If (c.Name = Such) Then
        ok = True
        If (Index >= 0) Then
            ok = (c.Index = Index)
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

Call DefErrPop
End Sub

