VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmPkEdit 
   AutoRedraw      =   -1  'True
   Caption         =   "Editierung Pk-Schema"
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7515
   Icon            =   "PkEdit.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7125
   ScaleWidth      =   7515
   Begin VB.CommandButton cmdF2 
      Caption         =   "Einfügen (F2)"
      Height          =   450
      Left            =   5160
      TabIndex        =   3
      Top             =   360
      Width           =   1200
   End
   Begin VB.CommandButton cmdF5 
      Caption         =   "Entfernen (F5)"
      Height          =   450
      Left            =   5280
      TabIndex        =   4
      Top             =   1200
      Width           =   1200
   End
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
      Left            =   2640
      TabIndex        =   2
      Top             =   2400
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxPkEdit 
      Height          =   1320
      Index           =   0
      Left            =   720
      TabIndex        =   0
      Top             =   480
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   2328
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      HighLight       =   2
      GridLines       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
End
Attribute VB_Name = "frmPkEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim PkNr%
Dim PkName$

Private Const DefErrModul = "PKEDIT.FRM"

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
    Call AuslesenFlexKontrollen
    Call SpeicherIniPkWerte(PkNr%, PkName$)
    Unload Me
ElseIf (ActiveControl.Name = flxPkEdit(0).Name) Then
    Call EditOptionenTxt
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

Private Sub cmdF2_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF2_Click")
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
        
With flxPkEdit(0)
    For j% = (.Rows - 2) To .row Step -1
        For i% = 1 To .Cols - 1
            .TextMatrix(j% + 1, i%) = .TextMatrix(j%, i%)
        Next i%
    Next j%
    For i% = 1 To .Cols - 1
        .TextMatrix(.row, i%) = ""
    Next i%
End With

Call DefErrPop
End Sub

Private Sub cmdF5_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF5_Click")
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

With flxPkEdit(0)
    For i% = 1 To (.Cols - 1)
        .TextMatrix(.row, i%) = ""
    Next i%
End With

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

If (KeyCode = vbKeyF2) Then
    cmdF2.Value = True
ElseIf (KeyCode = vbKeyF5) Then
    cmdF5.Value = True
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
Dim i%, j%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%
Dim TxtHe%, yDiff%, MaxWi%, wi%, Hoehe1%, Breite1%
Dim sp&
Dim h$, h2$

Call wpara.InitFont(Me)

'''''''''''''''''''''''''''''''''''''''''''''''
With flxPkEdit(0)
    .Rows = 41
    .Cols = 3
    .FixedRows = 1
    .FixedCols = 1
    
    .Top = wpara.TitelY
    .Left = wpara.LinksX
    .Height = .RowHeight(0) * 11 + 90
    
    .FormatString = "|<Bedingung/Wert|"
    .SelectionMode = flexSelectionByRow
        
    .Width = TextWidth(String(50, "W")) + 90
    .ColWidth(0) = TextWidth(String(12, "X"))
    .ColWidth(1) = 0
    .ColWidth(2) = 0

    spBreite% = 0
    For i% = 0 To (.Cols - 2)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(1) = .Width - spBreite% - 90

    .FillStyle = flexFillRepeat
    For i% = 1 To 10
        j% = 1 + (i% - 1) * 4
        .row = j%
        .col = .FixedCols
        .RowSel = j% + 1
        .ColSel = .Cols - 1
        .CellBackColor = vbWhite
    Next i%
    For i% = 1 To 20
        j% = 1 + (i% - 1) * 2
        .TextMatrix(j%, 0) = Format(i%, "0") + ".Bedingung"
        .TextMatrix(j% + 1, 0) = "Formel"
    Next i%
    .FillStyle = flexFillSingle
    .ColAlignment(0) = flexAlignRightCenter
    
    .row = .FixedRows
    .col = .FixedCols
    .ColSel = .Cols - 1
End With

'''''''''''''''''''''''''''''''''

PkNr% = frmPreisKalkA.flxOptionen(0).row
PkName$ = Trim(frmPreisKalkA.flxOptionen(0).TextMatrix(PkNr%, 1))
Caption = Caption + PkName$

Call HoleIniPkWerte(PkNr%)
   
Call FlexBefuellen
'

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

With cmdF2
    .Width = TextWidth(cmdF5.Caption) + 150
    .Height = wpara.ButtonY
    .Left = flxPkEdit(0).Left + flxPkEdit(0).Width + 150
    .Top = flxPkEdit(0).Top
End With

With cmdF5
    .Width = cmdF2.Width
    .Height = cmdF2.Height
    .Left = cmdF2.Left
    .Top = cmdF2.Top + cmdF2.Height + 90
End With

Hoehe1% = flxPkEdit(0).Top + flxPkEdit(0).Height + 180
Breite1% = cmdF2.Left + cmdF2.Width + wpara.LinksX

Me.Width = Breite1% + 2 * wpara.LinksX

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = Hoehe1%
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
End With

With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = cmdOk.Top
    .Left = cmdOk.Left + cmdEsc.Width + 300
End With



Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

Breite1% = frmArtStamm.Left + (frmArtStamm.Width - Me.Width) / 2
If (Breite1% < 0) Then Breite1% = 0
Me.Left = Breite1%
Hoehe1% = frmArtStamm.Top + (frmArtStamm.Height - Me.Height) / 2
If (Hoehe1% < 0) Then Hoehe1% = 0
Me.Top = Hoehe1%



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

Sub FlexBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FlexBefuellen")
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

With flxPkEdit(0)
    For i% = 1 To 20
        j% = 1 + (i% - 1) * 2
        .TextMatrix(j%, 1) = Trim(PkBedingungen$(i% - 1))
        .TextMatrix(j% + 1, 1) = Trim(PkFormeln$(i% - 1))
    Next i%
    .row = .FixedRows
    .col = .FixedCols
    .ColSel = .Cols - 1
End With

Call DefErrPop
End Sub

Sub EditOptionenTxt()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditOptionenTxt")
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
Dim i%, hTab%, row%, col%, aRow%, uhr%, st%, min%, iZeilenTyp%
Dim s$, h$

editmodus% = 1

hTab% = 0
row% = flxPkEdit(hTab%).row
col% = 1    'flxOptionen(hTab%).col
                
With flxPkEdit(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            
With frmEdit.txtEdit
    .MaxLength = 0
    h$ = flxPkEdit(hTab%).TextMatrix(row%, col%)
    .text = h$
    
    Load frmEdit
    
    With frmEdit
        .Left = flxPkEdit(hTab%).Left + flxPkEdit(hTab%).ColPos(col%) + 45
        .Left = .Left + Me.Left + wpara.FrmBorderHeight
        .Top = flxPkEdit(hTab%).Top + (row% - flxPkEdit(hTab%).TopRow + 1) * flxPkEdit(hTab%).RowHeight(0)
        .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxPkEdit(hTab%).ColWidth(col%)
        .Height = frmEdit.txtEdit.Height 'flxarbeit(0).RowHeight(1)
    End With
    With frmEdit.txtEdit
        .Width = frmEdit.ScaleWidth
'            .Height = frmEdit.ScaleHeight
        .Left = 0
        .Top = 0
        .BackColor = vbWhite
        .Visible = True
    End With
    
    
    frmEdit.Show 1
    
    With flxPkEdit(hTab%)
        aRow% = .row
        .row = 0
        .CellFontBold = False
        .row = aRow%
    End With
            

    If (EditErg%) Then

'        h$ = UCase$(Trim$(EditTxt$))
        h$ = Trim$(EditTxt$)
        
        With flxPkEdit(hTab%)
            .TextMatrix(row%, col%) = h$

            If (.row < .Rows - 1) Then
                .row = .row + 1
            End If
        End With
    End If

End With

Call DefErrPop
End Sub

Private Sub AuslesenFlexKontrollen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslesenFlexKontrollen")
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
Dim i%, j%, k%
Dim h2$

For i% = 0 To MAX_PK_WERTE
    PkBedingungen$(i%) = ""
    PkFormeln$(i%) = ""
Next i%

k% = 0
With flxPkEdit(0)
    For i% = 1 To 20
        j% = 1 + (i% - 1) * 2
        h2$ = .TextMatrix(j% + 1, 1)
        If (h2$ <> "") Then
            PkBedingungen$(k%) = Trim(.TextMatrix(j%, 1))
            PkFormeln$(k%) = h2$
            k% = k% + 1
        End If
    Next i%
End With

Call DefErrPop
End Sub



