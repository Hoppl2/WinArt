VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmEsvdaAuf 
   AutoRedraw      =   -1  'True
   Caption         =   "Kalkulation KP für Ergänzungssortiment"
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
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   840
      TabIndex        =   1
      Top             =   2400
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2760
      TabIndex        =   2
      Top             =   2400
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxEsvdaAuf 
      Height          =   720
      Left            =   720
      TabIndex        =   0
      Top             =   840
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
Attribute VB_Name = "frmEsvdaAuf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DefErrModul = "ESVDAAUF.FRM"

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

With flxEsvdaAuf
    frmArtStamm.txtStammdaten2(5) = .TextMatrix(.row, 2)
End With
EsvdaErg% = True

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
Dim i%, spBreite%, iTop%
Dim Aep#, kp#
Dim h$, h2$, h3$, FormStr$

EsvdaErg% = 0

Call wpara.InitFont(Me)

Font.Bold = False   ' True
With flxEsvdaAuf
    .Left = wpara.LinksX
    .Top = wpara.TitelY

    .Rows = 8
    .Cols = 3
    .FixedRows = 1
    .FixedCols = 2
     
    .Top = 3 * wpara.TitelY
    .Left = wpara.LinksX
    .Height = .RowHeight(0) * .Rows + 90
     
     FormStr$ = "<Artikelgruppe|>Auschlag in %|>KP"
    .FormatString = FormStr$
    
    .Rows = .FixedRows
    .SelectionMode = flexSelectionByRow

    .Width = TextWidth(String(35, "W")) + 90
    .ColWidth(0) = TextWidth(String(18, "W"))
    .ColWidth(1) = 0
    .ColWidth(2) = TextWidth(String(7, "W"))

    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(1) = .Width - spBreite% - 90
    
    Aep# = xVal(frmArtStamm.txtStammdaten2(3))
    
    .Rows = 1
    For i% = 0 To 6
        If (EsvdaAufschläge#(i%) - Int(EsvdaAufschläge#(i%))) > 0 Then
            h2$ = Format(EsvdaAufschläge#(i%), "0.00")
        Else
            h2$ = Format(EsvdaAufschläge#(i%), "0")
        End If
        
        kp# = Aep# * (1 + EsvdaAufschläge#(i%) / 100#)
        h3$ = Format(kp#, "0.00")
        
        h$ = EsvdaNamen$(i%) + vbTab + h2$ + vbTab + h3$
        .AddItem h$
    Next i%
        
    .FillStyle = flexFillRepeat
    .row = .FixedRows
    .col = .FixedCols
    .RowSel = .Rows - 1
    .ColSel = .Cols - 1
    .CellBackColor = vbWhite
    .FillStyle = flexFillSingle
    
    .row = .FixedRows
    h2$ = frmArtStamm.txtStammdaten(4)
    If (h2$ = "SG") Then
    ElseIf (h2$ = "S1") Then
    ElseIf (h2$ = "S5") Then
    ElseIf (Left$(h2$, 1) = "A") Then
        .row = .FixedRows
    ElseIf (Left$(h2$, 1) = "V") Then
        .row = .FixedRows + 1
    ElseIf (h2$ = "SD") Then
        .row = .FixedRows + 2
    ElseIf (h2$ = "SG") Then
    ElseIf (h2$ = "SH") Then
        .row = .FixedRows + 3
    ElseIf (h2$ = "SM") Then
        .row = .FixedRows + 4
    ElseIf (h2$ = "SR") Then
        .row = .FixedRows + 5
    ElseIf (Left$(h2$, 1) = "S") Then
        .row = .FixedRows + 6
    End If
    .col = .FixedCols
    .ColSel = .Cols - 1
    
End With



Me.Width = flxEsvdaAuf.Width + TextWidth(String(10, "X")) + 2 * wpara.LinksX

With cmdOk
    .Top = flxEsvdaAuf.Top + flxEsvdaAuf.Height + 450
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

With frmArtStamm
    iTop% = .Top + .picBack(0).Top + .tabStammdaten.Top
    iTop% = iTop% + wpara.FrmBorderHeight + wpara.FrmCaptionHeight + wpara.FrmMenuHeight
    iTop% = iTop% + .fmeStammdaten(1).Top + .txtStammdaten2(5).Top + .txtStammdaten2(5).Height + 300
End With
Me.Top = iTop%

Me.Left = (Screen.Width - Width) / 2

Call DefErrPop
End Sub
