VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlbutton.ocx"
Begin VB.Form frmSecurPharm 
   AutoRedraw      =   -1  'True
   Caption         =   "Form1"
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10785
   Icon            =   "SecurPharm.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7125
   ScaleWidth      =   10785
   Begin VB.ComboBox cboLagerBew 
      Height          =   315
      Index           =   2
      Left            =   7800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   23
      Top             =   1320
      Width           =   1095
   End
   Begin VB.CheckBox chkLagerBew 
      Caption         =   "alle Packungen dieser Pzn"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   2
      Top             =   960
      Width           =   2415
   End
   Begin VB.ComboBox cboLagerBew 
      Height          =   315
      Index           =   1
      Left            =   1680
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   6
      Top             =   1800
      Width           =   1095
   End
   Begin VB.ComboBox cboLagerBew 
      Height          =   315
      Index           =   0
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   4
      Top             =   1320
      Width           =   1095
   End
   Begin VB.TextBox txtLagerBew 
      Height          =   375
      Index           =   2
      Left            =   4440
      MaxLength       =   6
      TabIndex        =   8
      Top             =   1800
      Width           =   975
   End
   Begin VB.TextBox txtLagerBew 
      Height          =   375
      Index           =   1
      Left            =   3120
      MaxLength       =   6
      TabIndex        =   7
      Top             =   1800
      Width           =   975
   End
   Begin VB.TextBox txtLagerBew 
      Height          =   375
      Index           =   0
      Left            =   1560
      MaxLength       =   100
      TabIndex        =   1
      Top             =   240
      Width           =   975
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   6720
      Picture         =   "SecurPharm.frx":030A
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   480
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   6960
      Picture         =   "SecurPharm.frx":03B3
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   480
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   7200
      Picture         =   "SecurPharm.frx":0467
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   480
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.CommandButton cmdF8 
      Caption         =   "Ausführen (F8)"
      Height          =   450
      Left            =   9120
      TabIndex        =   13
      Top             =   1200
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   240
      TabIndex        =   9
      Top             =   4680
      Width           =   1200
   End
   Begin VB.CommandButton cmdF6 
      Caption         =   "Drucken (F6)"
      Height          =   450
      Left            =   5280
      TabIndex        =   12
      Top             =   4560
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   1680
      TabIndex        =   10
      Top             =   4680
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxLagerBew 
      Height          =   1320
      Index           =   0
      Left            =   360
      TabIndex        =   11
      Top             =   2880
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
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   1800
      TabIndex        =   17
      Top             =   5280
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   360
      TabIndex        =   18
      Top             =   5280
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF8 
      Height          =   375
      Left            =   9240
      TabIndex        =   19
      Top             =   1800
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF6 
      Height          =   375
      Left            =   5400
      TabIndex        =   20
      Top             =   5160
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin MSFlexGridLib.MSFlexGrid flxLagerBew 
      Height          =   1320
      Index           =   1
      Left            =   4800
      TabIndex        =   21
      Top             =   2640
      Width           =   1815
      _ExtentX        =   3201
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
   Begin VB.Label lblLagerBew 
      Caption         =   "&Markierte Packungen"
      Height          =   255
      Index           =   3
      Left            =   6480
      TabIndex        =   24
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label lblchkLagerBew 
      Caption         =   "aaa"
      Height          =   255
      Index           =   0
      Left            =   3120
      TabIndex        =   22
      Top             =   840
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label lblLagerBew 
      Caption         =   "&Datum"
      Height          =   255
      Index           =   2
      Left            =   240
      TabIndex        =   5
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label lblLagerBew 
      Caption         =   "&Packungen"
      Height          =   255
      Index           =   1
      Left            =   480
      TabIndex        =   3
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Label lblLagerBew 
      Caption         =   "&Name/Pzn/DMC"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   1215
   End
End
Attribute VB_Name = "frmSecurPharm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim ProgrammNamen$(18)

Dim iEditModus%

Dim SollPzn$
Dim AbDatum%, BisDatum%, SollPersonal%

Dim SortCol%
Dim SortModus%

Dim SortCols%(5)
Dim AnzSortCols%
Dim SortTypen$

Private Const DefErrModul = "SECURPHARM.FRM"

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

If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    Call LagerBewBefuellen
ElseIf (ActiveControl.Name = txtLagerBew(0).Name) Then
    If (ActiveControl.index = 0) Then
        Call CheckPznEingabe
    Else
        MySendKeys "{TAB}", True
    End If
ElseIf (ActiveControl.Name = cboLagerBew(0).Name) Then
    MySendKeys "{TAB}", True
ElseIf (ActiveControl.Name = chkLagerBew(0).Name) Then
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
Dim i%

If (ActiveControl.Name = flxLagerBew(0).Name) Then
    For i% = 0 To 2
        txtLagerBew(i%).text = ""
    Next i%
    cboLagerBew(0).ListIndex = 0
    cboLagerBew(0).ListIndex = 1
'    chkLagerBew(0).Value = 1
    txtLagerBew(0).SetFocus
Else
    Unload Me
End If

Call DefErrPop
End Sub

Private Sub cmdF6_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF6_Click")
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

Call LagerBewAusdruck

Call DefErrPop
End Sub

Private Sub cmdF8_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF8_Click")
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

'SortModus% = (SortModus% + 1) Mod 2
'
'With flxLagerBew(0)
'    If (.Rows > 1) Then
'        .Redraw = False
'        .row = 1
'        .col = 12
'        .RowSel = .Rows - 1
'        .ColSel = .col
'        If (SortModus% = 1) Then
'            .Sort = 5
'        Else
'            .Sort = 6
'        End If
'        .Redraw = True
'
'        .row = 1
'        .col = 0
'        .ColSel = .Cols - 1
'    End If
'End With

Dim i%, ind%, gef%
Dim txt$

gef = 0
With flxLagerBew(0)
    For i = .FixedRows To (.Rows - 1)
        If (.TextMatrix(i, 0) <> "") Then
            gef = i
            Exit For
        End If
    Next i
    If (gef) Then
        txt = cboLagerBew(2).text
        ind = InStr(txt, "(")
        If (ind > 0) Then
            txt = Mid(txt, ind + 1)
            ind = InStr(txt, ")")
        End If
        If (ind > 0) Then
            txt = Left(txt, ind - 1)
            If (MessageBox("Markierte Packungen - Aktion '" + txt + "' ausführen ?", vbYesNo Or vbDefaultButton2, vbQuestion) = vbYes) Then
                Dim bErg As Boolean
                For i = .FixedRows To (.Rows - 1)
                    If (.TextMatrix(i, 0) <> "") Then
                        bErg = SecurPharmAufruf(2, Val(.TextMatrix(i, 1)), .TextMatrix(i, 6), "", txt)
                    End If
                Next i
                nlcmdOk.SetFocus
                nlcmdOk.Value = True
            End If
        End If
        
    End If
End With

Call DefErrPop
End Sub

Private Sub chkLagerBew_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkLagerBew_Click")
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

'If (chkLagerBew(0).Value) Then
'    lstLagerBew(0).Enabled = 0
'    With lstLagerBew(0)
'        For i% = 1 To (.ListCount)
'            .Selected(i% - 1) = True
'        Next i%
'    End With
'Else
'    lstLagerBew(0).Enabled = True
'End If

If (Len(txtLagerBew(0).text) <= 8) Then
    chkLagerBew(0).Value = 1
End If

For i = 1 To 2
'    lblLagerBew(i).Visible = chkLagerBew(0).Value
    txtLagerBew(i).Enabled = chkLagerBew(0).Value
    cboLagerBew(i - 1).Enabled = chkLagerBew(0).Value
Next i


Call DefErrPop
End Sub

Private Sub flxLagerBew_RowColChange(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxLagerBew_RowColChange")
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

'If (flxLagerBew(index).Visible) Then
If (flxLagerBew(index).Redraw) Then
    If (index = 0) Then
        With flxLagerBew(1)
            .Rows = 1
            If (flxLagerBew(0).TextMatrix(1, 1) <> "") Then
                .Redraw = False
            
                SQLStr$ = "SELECT * FROM SecurPharm_Aktionen WHERE Pzn=" + flxLagerBew(0).TextMatrix(flxLagerBew(0).row, 1)
                SQLStr = SQLStr + " AND SN='" + flxLagerBew(0).TextMatrix(flxLagerBew(0).row, 6) + "'"
                SQLStr = SQLStr + " ORDER BY Datum"
            '    MsgBox (SQLStr)
                On Error Resume Next
                ArtikelRec.Close
                Err.Clear
                On Error GoTo DefErr
                ArtikelRec.Open SQLStr, Artikel.ActiveConn
                    
                Do
                    If (ArtikelRec.EOF) Then
                        Exit Do
                    End If
                    
            
                    h = Format(CheckNullDate(ArtikelRec!datum), "DD.MM.YYYY HH:mm") + vbTab
                    h = h + CheckNullStr(ArtikelRec!Action) + vbTab + CheckNullStr(ArtikelRec!HttpOut) + vbTab + CheckNullStr(ArtikelRec!HttpIn) + vbTab
                    
                    h = h + Format(CheckNullInt(ArtikelRec!Http), "0") + vbTab + CheckNullStr(ArtikelRec!Code) + vbTab
                    h = h + CheckNullStr(ArtikelRec!Status) + vbTab + CheckNullStr(ArtikelRec!Grund) + vbTab
                    .AddItem h, 1
                    
                    ArtikelRec.MoveNext
                Loop
                
    '            If (.Rows > 1) Then
    '        '        .row = 1
    '        '        .col = 6
    '        '        .RowSel = .Rows - 1
    '        '        .ColSel = .col
    '        '        .Sort = 5
    '        '
    '                .FillStyle = flexFillRepeat
    '
    '                .row = 1
    '                .col = 8
    '                .RowSel = .Rows - 1
    '                .ColSel = .col
    '                .CellFontName = "Symbol"
    '                .row = 1
    '                .col = 8
    '                .RowSel = .Rows - 1
    '                .ColSel = .col + 1
    '                .CellBackColor = RGB(220, 220, 220)
    '
    '                .row = 1
    '                .col = 10
    '                .RowSel = .Rows - 1
    '                .ColSel = .col
    '                .CellFontName = "Symbol"
    '                .row = 1
    '                .col = 10
    '                .RowSel = .Rows - 1
    '                .ColSel = .col + 1
    '                .CellBackColor = RGB(180, 180, 180)
    '
    '                .FillStyle = flexFillSingle
    '
    '        '        .row = 1
    '        '        .SelectionMode = flexSelectionFree
    '        '        .col = 2
    '        '        .ColSel = .col
    '            End If
            End If
                
            .Redraw = True
        End With
    
    End If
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

If ((Shift And vbShiftMask) = vbShiftMask) And ((Shift And vbCtrlMask) = vbCtrlMask) And (KeyCode = 83) Then
'    Call Stuttgart
ElseIf ((Shift And vbShiftMask) = vbShiftMask) And ((Shift And vbCtrlMask) = vbCtrlMask) And (KeyCode = 120) Then
'    Call cmdOM_Click
ElseIf (KeyCode = vbKeyF6) Then
    cmdF6.Value = True
ElseIf (KeyCode = vbKeyF8) Then
    cmdF8.Value = True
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
Dim TxtHe%, yDiff%, MaxWi%, OrgHe%
Dim iAdd%, iAdd2%, X%, y%, wi%
Dim sp&
Dim h$, h2$
Dim c As Control

Call wpara.InitFont(Me)

With frmAction
    If (para.Newline) Then
        Width = .ScaleWidth - (1200 * wpara.BildFaktor)
        Height = .ScaleHeight - (1200 * wpara.BildFaktor)
'        Top = .Top + (.ScaleHeight - Height) / 2
'        Left = .Left + (.ScaleWidth - Width) / 2
    Else
        Width = .ScaleWidth - (450 * wpara.BildFaktor)
        Height = .ScaleHeight - (450 * wpara.BildFaktor)
'        Top = (Screen.Height - Height) / 2
'        Left = (Screen.Width - Width) / 2
    End If
End With

Caption = "SecurPharm Aktionen"

TxtHe% = txtLagerBew(0).Height
yDiff% = (TxtHe% - lblLagerBew(0).Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY

'With chkLagerBew(0)
'    .Left = wpara.LinksX
'    .Top = wpara.TitelY
'    .Value = 1
'End With

''''''''''''''''''''''''''''''''''''
With lblLagerBew(0)
    .Left = wpara.LinksX
    .Top = wpara.TitelY
End With
MaxWi% = 0
For i% = 0 To 0
    wi% = lblLagerBew(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
With txtLagerBew(0)
    .Left = lblLagerBew(0).Left + MaxWi% + 210
    .Top = lblLagerBew(0).Top - yDiff%
    .Width = TextWidth(String(25, "9"))
End With

With chkLagerBew(0)
    .Left = lblLagerBew(0).Left
    .Top = lblLagerBew(0).Top + TxtHe% + 450
End With

With lblLagerBew(1)
    .Left = chkLagerBew(0).Left + 600
    .Top = chkLagerBew(0).Top + TxtHe% + 300
End With
For i% = 2 To 2
    With lblLagerBew(i%)
        .Left = lblLagerBew(1).Left
        .Top = lblLagerBew(i% - 1).Top + TxtHe% + 300
    End With
Next i%

MaxWi% = 0
For i% = 1 To 2
    wi% = lblLagerBew(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%

With cboLagerBew(0)
    .Left = txtLagerBew(0).Left + 600
    .Top = lblLagerBew(1).Top - yDiff%
    .Width = txtLagerBew(0).Width
    .Clear
    .AddItem " "
    .AddItem "Abgaben"
    .AddItem "Abgaben FEHLER"
    .AddItem "Zustand ACTIVE"
    .AddItem "Zustand INACTIVE"
End With
With cboLagerBew(1)
    .Left = txtLagerBew(0).Left + 600
    .Top = lblLagerBew(2).Top - yDiff%
    .Width = txtLagerBew(0).Width
    .Clear
    .AddItem " "
    .AddItem "Abgabe"
    .AddItem "Anlage"
End With
With txtLagerBew(1)
    .Top = lblLagerBew(2).Top - yDiff%
    .Left = cboLagerBew(1).Left + cboLagerBew(1).Width + 150
    .Width = TextWidth(String(10, "9"))
End With
With txtLagerBew(2)
    .Top = txtLagerBew(1).Top
    .Left = txtLagerBew(1).Left + txtLagerBew(1).Width + 150
    .Width = TextWidth(String(10, "9"))
End With





''''''''''''''''''''''''''''''''''''

With flxLagerBew(0)
    .Rows = 2
    RowHe% = .RowHeight(0)
    
    .Top = cboLagerBew(1).Top + TxtHe% + 300
    .Left = wpara.LinksX
    .Width = Me.ScaleWidth - .Left - 2 * wpara.LinksX
    .Height = Me.ScaleHeight - .Top - 3 * RowHe%
    
    For i% = .Font.Size To 5 Step -1
        Font.Size = i%
        If (TextWidth(String(105, "X")) < .Width) Then
            Exit For
        End If
    Next i%
    .Font.Size = Font.Size
    
    .Cols = 20
    .Rows = 2
    .FixedRows = 1
'    .FormatString = "<Datum|<Zeit|<Name|>|^|^*|>Meng.ALT|>Meng.NEU|^Programm|^Comp|<Personal|||"
    .FormatString = "^|<Pzn|<Artikel|<AnlageDatum|<Charge|<Verfall|<SerienNr|<LieferDatum|<Beleg|<Lieferant|<AbholNr|^|<Verifiziert|^|<Ausgebucht|^Status|^Grund||"
        
    SortTypen = "310202020013232" + String(20, "0")
            
    iAnzZeilen% = (.Height - 95) \ RowHe%
    .Height = RowHe% * iAnzZeilen% + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth(String(3, "9"))
    .ColWidth(1) = TextWidth(String(10, "9"))
    .ColWidth(2) = 0
    .ColWidth(3) = TextWidth("99.99.9999 99:99")
    .ColWidth(4) = TextWidth(String(15, "X"))
    .ColWidth(5) = TextWidth("99.99.9999")
    .ColWidth(6) = TextWidth(String(15, "X"))
    .ColWidth(7) = TextWidth("99.99.9999")
    .ColWidth(8) = TextWidth(String(10, "X"))
    .ColWidth(9) = TextWidth(String(10, "X"))
    .ColWidth(10) = TextWidth(String(7, "9"))
    .ColWidth(11) = TextWidth(String(3, "9"))
    .ColWidth(12) = TextWidth("99.99.9999 99:99")
    .ColWidth(13) = TextWidth(String(3, "9"))
    .ColWidth(14) = TextWidth("99.99.9999 99:99")
    .ColWidth(15) = TextWidth(String(10, "X"))
    .ColWidth(16) = TextWidth(String(12, "X"))
    .ColWidth(17) = 0
    .ColWidth(18) = 0
    .ColWidth(19) = wpara.FrmScrollHeight
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    If ((.Width - spBreite% - 90) < 0) Then
        .ColWidth(2) = TextWidth(String(10, "9"))
    Else
        .ColWidth(2) = .Width - spBreite% - 90
    End If
    
    .SelectionMode = flexSelectionByRow
    
    .row = 1
    .col = 0
    .ColSel = .Cols - 1
    
    OrgHe = .Height
    .Height = .Height - 7 * RowHe%
End With

With flxLagerBew(1)
    .Rows = 2
    RowHe% = .RowHeight(0)
    
    .Top = flxLagerBew(0).Top + flxLagerBew(0).Height + 60
    .Left = flxLagerBew(0).Left
    .Width = flxLagerBew(0).Width
    .Height = Me.ScaleHeight - .Top - 3 * RowHe%
    
    For i% = .Font.Size To 5 Step -1
        Font.Size = i%
        If (TextWidth(String(105, "X")) < .Width) Then
            Exit For
        End If
    Next i%
    .Font.Size = Font.Size
    
    .Cols = 9
    .Rows = 2
    .FixedRows = 1
'    .FormatString = "<Datum|<Zeit|<Name|>|^|^*|>Meng.ALT|>Meng.NEU|^Programm|^Comp|<Personal|||"
    .FormatString = "<Datum|<Aktion|<HttpOut|<HttpIn|<Http|<Code|^Status|^Grund|"
        
    iAnzZeilen% = (.Height - 95) \ RowHe%
    .Height = RowHe% * iAnzZeilen% + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth("99.99.9999 99:99")
    .ColWidth(1) = TextWidth(String(15, "X"))
    .ColWidth(2) = TextWidth(String(50, "X"))
    .ColWidth(3) = 0    'TextWidth(String(30, "X"))
    .ColWidth(4) = TextWidth("9999")
    .ColWidth(5) = TextWidth(String(10, "X"))
    .ColWidth(6) = TextWidth(String(10, "X"))
    .ColWidth(7) = TextWidth(String(15, "X"))
    .ColWidth(8) = wpara.FrmScrollHeight
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    If ((.Width - spBreite% - 90) < 0) Then
        .ColWidth(3) = TextWidth(String(10, "9"))
    Else
        .ColWidth(3) = .Width - spBreite% - 90
    End If
    
    .SelectionMode = flexSelectionByRow
    
    .row = 1
    .col = 0
    .ColSel = .Cols - 1
    
'    OrgHe = .Height
'    .Height = .Height - 7 * RowHe%
End With

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)


With cmdEsc
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = flxLagerBew(1).Top + flxLagerBew(1).Height + 150 * wpara.BildFaktor
    .Left = flxLagerBew(0).Left + flxLagerBew(0).Width - .Width
End With
With cmdOk
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = cmdEsc.Top
    .Left = cmdEsc.Left - .Width - 150
'    .TabStop = False
'    .ZOrder 1
End With

With cmdF6
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = flxLagerBew(0).Left
    .Top = cmdEsc.Top
End With
With cmdF8
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Left = cmdF6.Left + cmdF6.Width + 150
    .Top = cmdEsc.Top
    .Left = flxLagerBew(0).Left + flxLagerBew(0).Width - .Width
    .Top = flxLagerBew(0).Top - .Height - 300
End With
With cboLagerBew(2)
'    .Width = txtLagerBew(0).Width
    .Clear
    .AddItem "Ausbuchen - ABGABE (DISPENSE)"
    .AddItem "Ausbuchen - VERNICHTUNG (DESTROY)"
    .AddItem "Ausbuchen - DIEBSTAHL (STOLEN)"
    .AddItem "Ausbuchen - ABGABE,MANUELL (DISPENSE_MANUAL)"
    .AddItem "Ausbuchen - DIEBSTAHL,MANUELL (STOLEN_MANUAL)"
    .AddItem "Rücknahme (UNDO_DISPENSE)"
    .AddItem "Verifizieren (CHECK)"
    .Width = TextWidth("Ausbuchen - ABGABE,MANUELL (SUPPLIED_MANUAL)") + 300
    .Left = cmdF8.Left - .Width - 450
    .Top = cmdF8.Top
End With
With lblLagerBew(3)
    .Left = cboLagerBew(2).Left - .Width - 300
    .Top = cmdF8.Top
End With

txtLagerBew(0).text = StammdatenPzn$


''''''''''
If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    For i% = 0 To 2
        With lblLagerBew(i%)
            .Top = .Top + iAdd2
        End With
    Next i%
    For i% = 0 To 2
        With txtLagerBew(i%)
            .Top = .Top + iAdd2
        End With
    Next i%
    With chkLagerBew(0)
        .Top = .Top + iAdd2
    End With
    For i% = 0 To 1
        With cboLagerBew(i)
            .Top = .Top + iAdd2
        End With
    Next i

    For i = 0 To 1
        With flxLagerBew(i)
    '        .ScrollBars = flexScrollBarNone
            .BorderStyle = 0
            .Width = .Width - 90
            .Height = .Height - 90
            .GridLines = flexGridFlat
            .GridLinesFixed = flexGridFlat
            .GridColorFixed = .GridColor
            .BackColor = wpara.nlFlexBackColor    'vbWhite
            .BackColorBkg = wpara.nlFlexBackColor    'vbWhite
            .BackColorFixed = wpara.nlFlexBackColorFixed   ' RGB(199, 176, 123)
            .BackColorSel = wpara.nlFlexBackColorSel  ' RGB(232, 217, 172)
            .ForeColorSel = vbBlack
            
            .Left = .Left + iAdd
            .Top = .Top + iAdd
        End With
        
        With flxLagerBew(i)
            .Top = .Top + iAdd2
        End With
    Next i
    
'    With chkLagerBew(0)
'        .Top = .Top + iAdd2
'    End With
'''
    cmdOk.Top = cmdOk.Top + iAdd2
    cmdEsc.Top = cmdEsc.Top + iAdd2
    cmdF6.Top = cmdF6.Top + iAdd2
    cmdF8.Top = cmdF8.Top + iAdd2
    
    Height = Height + iAdd2
    Width = Width + iAdd2
    
    With nlcmdOk
        .Init
        .Top = flxLagerBew(1).Top + flxLagerBew(1).Height + iAdd + 600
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

    With nlcmdF6
        .Init
        .Left = cmdF6.Left
        .Top = nlcmdOk.Top
        .Caption = cmdF6.Caption
        .TabIndex = cmdF6.TabIndex
        .Enabled = cmdF6.Enabled
        .Default = cmdF6.Default
        .Cancel = cmdF6.Cancel
        .Visible = True
        .AutoSize = True
    End With
    cmdF6.Visible = False

    With nlcmdF8
        .Init
'        .Left = nlcmdF6.Left + nlcmdF6.Width + 150
'        .Top = nlcmdOk.Top
        .Left = cboLagerBew(2).Left + cboLagerBew(2).Width + 300
        .Top = cboLagerBew(2).Top
        .Caption = cmdF8.Caption
        .TabIndex = cmdF8.TabIndex
        .Enabled = cmdF8.Enabled
        .Default = cmdF8.Default
        .Cancel = cmdF8.Cancel
        .Visible = True
        .AutoSize = True
    End With
    cmdF8.Visible = False

    nlcmdEsc.Left = flxLagerBew(0).Left + flxLagerBew(0).Width + iAdd - nlcmdEsc.Width
    nlcmdOk.Left = nlcmdEsc.Left - 150 - nlcmdOk.Width

    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + 450

    With nlcmdOk
        .Top = cboLagerBew(1).Top
        .Left = txtLagerBew(2).Left + txtLagerBew(2).Width + 1200
    End With
    
    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
    RoundRect hdc, (flxLagerBew(0).Left - iAdd) / Screen.TwipsPerPixelX, (flxLagerBew(0).Top - iAdd) / Screen.TwipsPerPixelY, (flxLagerBew(0).Left + flxLagerBew(0).Width + iAdd) / Screen.TwipsPerPixelX, (flxLagerBew(1).Top + flxLagerBew(1).Height + iAdd) / Screen.TwipsPerPixelY, 20, 20

    On Error Resume Next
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
                
                If (c.Enabled) Then
                    c.BackColor = vbWhite
                Else
                    c.BackColor = Me.BackColor
                End If
                
'                If (c.Visible) Then
                    With c.Container
                        .ForeColor = RGB(180, 180, 180) ' vbWhite
                        .FillStyle = vbSolid
                        .FillColor = c.BackColor
        
                        RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
                    End With
'                End If
            ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
                With c
                    .BackColor = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, .Top / Screen.TwipsPerPixelY)
                    .Height = 0
                    .Width = .Height * 3 / 4 '- 30
                End With
                If (c.Name = "chkLagerBew") Then
                    If (c.index > 0) Then
                        Load lblchkLagerBew(c.index)
                    End If
                    With lblchkLagerBew(c.index)
                        .BackStyle = 0 'duchsichtig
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
    On Error GoTo DefErr
    
'    nlcmdOk.Visible = False
    nlcmdF6.Visible = False
    nlcmdF8.Visible = False
    
Else
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
    nlcmdF6.Visible = False
    nlcmdF8.Visible = False
End If
'''''''''
Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

'Call LagerBewBefuellen

Call WheelHook(Me.hWnd)

Call DefErrPop
End Sub

Private Sub Form_Unload(Cancel As Integer)
Call WheelUnHook(Me.hWnd)
End Sub

'Private Sub Form_KeyPress(KeyAscii As Integer)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("Form_KeyPress")
'Call DefErrMod(DefErrModul)
'On Error GoTo DefErr
'GoTo DefErrEnd
'DefErr:
'Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
'Case vbRetry
'  Resume
'Case vbIgnore
'  Resume Next
'End Select
'End
'DefErrEnd:
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'
'If (TypeOf ActiveControl Is TextBox) Then
'    If (iEditModus% <> EDIT_ALLES) Then
'        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
'        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> EDIT_KOMMA) Or (Chr$(KeyAscii) <> ".")) Then
'            Beep
'            KeyAscii = 0
'        End If
'    End If
'End If
'
'Call DefErrPop
'End Sub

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

Private Sub txtLagerBew_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtLagerBew_GotFocus")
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

With txtLagerBew(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

If (index = 0) Then
    iEditModus% = EDIT_ALLES
Else
    iEditModus% = EDIT_DATUM
End If

Call DefErrPop
End Sub

Private Sub txtLagerBew_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtLagerBew_LostFocus")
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

If (iEditModus% = EDIT_DATUM) Then
    Call CheckTextDatum(txtLagerBew(index))
End If
                
Call DefErrPop
End Sub

Private Sub LagerBewBefuellen(Optional SN$ = "")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LagerBewBefuellen")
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
Dim i%, ende%, iPers%, ok%, iDatum%, iLief%, iAbholNr%, SollZustand%, SollDatumTyp%, DatumOk%
Dim Zeiger!, Groesse!, DateiMax!, satz!, AnfSatz!, SuchMax!, Anzgefunden!, zeit!
Dim links!, rechts!, Mitte!, gefunden!
Dim pzn$, txt$, h$, h2$, h3$
'Dim LagerBewRec As New ADODB.Recordset
Dim SP_Rec As New ADODB.Recordset
    
Me.MousePointer = vbHourglass

SollPzn$ = ""
h$ = Trim(txtLagerBew(0).text)
If (h$ <> "") Then
    SollPzn$ = h$
End If

AbDatum% = 0
h$ = Trim(txtLagerBew(1).text)
If (h$ <> "") Then
    AbDatum% = iDate(h$)
End If

BisDatum% = 0
h$ = Trim(txtLagerBew(2).text)
If (h$ <> "") Then
    BisDatum% = iDate(h$)
End If

SollZustand = cboLagerBew(0).ListIndex
SollDatumTyp = cboLagerBew(1).ListIndex
If (AbDatum = 0) And (BisDatum = 0) Then
    SollDatumTyp = 0
End If
'SollPersonal% = 0
'h$ = Trim(cboLagerBew(0).text)
'If (h$ <> "") Then
'    For i% = 1 To 80
'        If (Trim(para.Personal(i% - 1)) = h$) Then
'            SollPersonal% = i% - 1
'            Exit For
'        End If
'    Next i%
'End If

SN = ""
On Error Resume Next
SN = SecurPharmValue(2)
Err.Clear
On Error GoTo DefErr
If (chkLagerBew(0).Value) Then
    SN = ""
End If

With flxLagerBew(0)
    .Rows = 1
    .Redraw = False

    Dim Sql2 As String
    Sql2 = ""
    If (SollZustand = 1) Or (SollZustand = 2) Then
        SQLStr$ = "SELECT MAX(Datum),Pzn,SN FROM SecurPharm_Aktionen"
        SQLStr = SQLStr + " where (Action='Dispense') " '+ IIf(SollZustand = 1, "", " and (http<>200)")
        If (SollPzn <> "") Then
            SQLStr = SQLStr + " and (Pzn=" + SollPzn + ")"
        End If
        SQLStr = SQLStr + " GROUP BY Pzn,SN"
        SP_Rec.Open SQLStr, Artikel.ActiveConn
    Else
        SQLStr$ = "SELECT * FROM QR_SecurPharm"
        If (SollPzn <> "") Then
            Sql2 = "Pzn=" + SollPzn
        End If
        If (SN <> "") Then
            If (Sql2 <> "") Then
                Sql2 = Sql2 + " AND "
            End If
            Sql2 = Sql2 + "SerienNr='" + SN + "'"
        ElseIf (SollZustand = 3) Then
            If (Sql2 <> "") Then
                Sql2 = Sql2 + " AND "
            End If
            Sql2 = Sql2 + "Status='ACTIVE'"
        ElseIf (SollZustand = 4) Then
            If (Sql2 <> "") Then
                Sql2 = Sql2 + " AND "
            End If
            Sql2 = Sql2 + "Status<>'ACTIVE'"
        End If
        SQLStr = SQLStr + IIf(Sql2 <> "", " WHERE " + Sql2, "")
    '    If (chkLagerBew(0).Value) Then
    '    Else
    '        SQLStr = SQLStr + " AND Status<>'INACTIVE'"
    '    End If
        SQLStr = SQLStr + " ORDER BY AnlageDatum"
    
        On Error Resume Next
        ArtikelRec.Close
        Err.Clear
        On Error GoTo DefErr
        ArtikelRec.Open SQLStr, Artikel.ActiveConn
    End If
        
    Do
        DatumOk = True
        If (SollZustand = 1) Or (SollZustand = 2) Then
            If (SP_Rec.EOF) Then
                Exit Do
            End If
            
            SQLStr$ = "SELECT * FROM QR_SecurPharm WHERE"
            SQLStr = SQLStr + " Pzn=" + CStr(CheckNullLong(SP_Rec!pzn)) + " AND SerienNr='" + CheckNullStr(SP_Rec!SN) + "'"
            On Error Resume Next
            ArtikelRec.Close
            Err.Clear
            On Error GoTo DefErr
            ArtikelRec.Open SQLStr, Artikel.ActiveConn
        Else
            If (ArtikelRec.EOF) Then
                Exit Do
            End If
        End If
        
        If (SollZustand = 2) Then
            DatumOk = (CheckNullLong(ArtikelRec!Ausgebucht) <> 1)
        End If
        
        If (SollDatumTyp > 0) Then
        
            If (AbDatum > 0) Then
                If (SollDatumTyp = 1) And (Year(CheckNullDate(ArtikelRec!AusgebuchtDatum)) < 2019) Then
                    DatumOk = False
                Else
                    DatumOk = (AbDatum <= iDate(IIf(SollDatumTyp = 2, Format(CheckNullDate(ArtikelRec!AnlageDatum), "DDMMYY"), Format(CheckNullDate(ArtikelRec!AusgebuchtDatum), "DDMMYY"))))
                End If
            End If
            If (DatumOk) Then
                If (BisDatum > 0) Then
                    If (SollDatumTyp = 1) And (Year(CheckNullDate(ArtikelRec!AusgebuchtDatum)) < 2019) Then
                        DatumOk = False
                    Else
                        DatumOk = (BisDatum >= iDate(IIf(SollDatumTyp = 2, Format(CheckNullDate(ArtikelRec!AnlageDatum), "DDMMYY"), Format(CheckNullDate(ArtikelRec!AusgebuchtDatum), "DDMMYY"))))
                    End If
                End If
            End If
        End If
        
        If (DatumOk) Then
            pzn = CStr(CheckNullLong(ArtikelRec!pzn))
            txt = ""
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
            'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            On Error Resume Next
            TaxeRec.Close
            Err.Clear
            On Error GoTo DefErr
            TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
            If (TaxeRec.EOF = False) Then
                FabsErrf = 0
                Call Taxe2ast(pzn$)
                txt = Trim(ast.KurzNeu) + "  " + Trim(ast.MengNeu) + " " + Trim(ast.meh)
            End If

        
            h2 = ""
            iLief = CheckNullLong(ArtikelRec!LiefNr)
            If (LieferantenDbOk) Then
                SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(iLief)
                LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
                If (LieferantenRec.RecordCount <> 0) Then
                    h2$ = CheckNullStr(LieferantenRec!kurz)
                End If
                LieferantenRec.Close
            End If
            h2$ = Trim$(h2$)
            h2$ = h2$ + " (" + Mid$(Str$(iLief), 2) + ")"
            
            iAbholNr = CheckNullLong(ArtikelRec!AbholNr)
    
            h = vbTab
            h = h + pzn + vbTab
            h = h + txt + vbTab
            h = h + Format(CheckNullDate(ArtikelRec!AnlageDatum), "DD.MM.YYYY HH:mm") + vbTab
            h = h + CheckNullStr(ArtikelRec!Charge) + vbTab + Format(CheckNullDate(ArtikelRec!Verfall), "DD.MM.YYYY") + vbTab
            h = h + CheckNullStr(ArtikelRec!SerienNr) + vbTab + IIf(Year(CheckNullDate(ArtikelRec!LieferDatum)) >= 2019, Format(CheckNullDate(ArtikelRec!LieferDatum), "DD.MM.YYYY"), "") + vbTab
            h = h + CheckNullStr(ArtikelRec!Beleg) + vbTab + h2 + vbTab
            h = h + IIf(iAbholNr > 0, Format(iAbholNr, "0"), "") + vbTab
            
            h = h + IIf(CheckNullInt(ArtikelRec!Verifiziert) > 0, Chr(214), "") + vbTab + IIf(Year(CheckNullDate(ArtikelRec!VerifiziertDatum)) >= 2019, Format(CheckNullDate(ArtikelRec!VerifiziertDatum), "DD.MM.YYYY HH:mm"), "") + vbTab
            h = h + IIf(CheckNullInt(ArtikelRec!Ausgebucht) > 0, Chr(214), "") + vbTab + IIf(Year(CheckNullDate(ArtikelRec!AusgebuchtDatum)) >= 2019, Format(CheckNullDate(ArtikelRec!AusgebuchtDatum), "DD.MM.YYYY HH:mm"), "") + vbTab
            
            h = h + CheckNullStr(ArtikelRec!Status) + vbTab + CheckNullStr(ArtikelRec!Grund) + vbTab
            .AddItem h, 1
        End If
        
        If (SollZustand = 1) Or (SollZustand = 2) Then
            SP_Rec.MoveNext
        Else
            ArtikelRec.MoveNext
        End If
    Loop
    
    If (.Rows > 1) Then
'        .row = 1
'        .col = 6
'        .RowSel = .Rows - 1
'        .ColSel = .col
'        .Sort = 5
'
        .FillStyle = flexFillRepeat
        
        .row = 1
        .col = 0
        .RowSel = .Rows - 1
        .ColSel = .col
        .CellFontName = "Symbol"
        
        .row = 1
        .col = 11
        .RowSel = .Rows - 1
        .ColSel = .col
        .CellFontName = "Symbol"
        .row = 1
        .col = 11
        .RowSel = .Rows - 1
        .ColSel = .col + 1
        .CellBackColor = RGB(220, 220, 220)
        
        .row = 1
        .col = 13
        .RowSel = .Rows - 1
        .ColSel = .col
        .CellFontName = "Symbol"
        .row = 1
        .col = 13
        .RowSel = .Rows - 1
        .ColSel = .col + 1
        .CellBackColor = RGB(180, 180, 180)
        
        .FillStyle = flexFillSingle
        
'        .ColWidth(0) = IIf((SollZustand = 2) Or (SN <> ""), TextWidth(String(4, "9")), 0)
        .ColWidth(0) = TextWidth(String(4, "9"))
        If (SN <> "") Then
            .TextMatrix(1, 0) = Chr(214)
        End If
        
        nlcmdF8.Visible = True  ' (SollZustand = 2)

        
'        .row = 1
'        .SelectionMode = flexSelectionFree
'        .col = 2
'        .ColSel = .col
    End If

        

'
'SollPzn$ = ""
'h$ = Trim(txtLagerBew(0).text)
'If (h$ <> "") Then
'    SollPzn$ = h$
'End If
'
'AbDatum% = 0
'h$ = Trim(txtLagerBew(1).text)
'If (h$ <> "") Then
'    AbDatum% = iDate(h$)
'End If
'
'BisDatum% = 0
'h$ = Trim(txtLagerBew(2).text)
'If (h$ <> "") Then
'    BisDatum% = iDate(h$)
'End If
'
'SollPersonal% = 0
'h$ = Trim(cboLagerBew(0).text)
'If (h$ <> "") Then
'    For i% = 1 To 80
'        If (Trim(para.Personal(i% - 1)) = h$) Then
'            SollPersonal% = i% - 1
'            Exit For
'        End If
'    Next i%
'End If
'
'If (LagerBewDB.DBvorhanden) Then
'    SQLStr$ = "SELECT * FROM Lagerbewegungen"
'    If (SollPzn <> "") Then
'        SQLStr$ = SQLStr + " WHERE Pzn=" + SollPzn$
'    End If
'    SQLStr = SQLStr + " ORDER BY Datum"
'    LagerBewRec.Open SQLStr, LagerBewDB.ActiveConn
'
'    Anzgefunden! = 0!
'    Do
'        If (LagerBewRec.EOF) Then
'            Exit Do
'        End If
'
'        With LagerBew
'            .pzn = PznString(LagerBewRec!pzn)
'            .datum = iDate(Format(LagerBewRec!datum, "DDMMYY"))
'            .LagAlt = LagerBewRec!LagAlt
'            .LagNeu = LagerBewRec!LagNeu
'            .pers = LagerBewRec!Benutzer
'            .prog = LagerBewRec!Programm
'            .User = LagerBewRec!Computer
'
'            pzn$ = .pzn
'
'            ok% = True
'            If (SollPzn$ <> "") And (pzn$ <> SollPzn$) Then
'                ok% = 0
'            End If
'            If (ok%) Then
'                If (AbDatum% > 0) Or (BisDatum% > 0) Then
'                    If (.datum = 0) Then
'                        ok% = 0
'                    ElseIf (AbDatum% > 0) And (.datum < AbDatum%) Then
'                        ok% = 0
'                    ElseIf (BisDatum% > 0) And (.datum > BisDatum%) Then
'                        ok% = 0
'                    End If
'                End If
'            End If
'            If (ok%) Then
'                If (SollPersonal% > 0) And (.pers <> SollPersonal%) Then
'                    ok% = 0
'                End If
'            End If
'            If (ok%) Then
'                If (lstLagerBew(0).Selected(.prog - 1) = False) Then
'                    ok% = 0
'                End If
'            End If
'
'            If (ok%) Then
'                h2$ = sDate(.datum)
'                h$ = Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + "." + Right$(h2$, 2)
'                h$ = h$ + vbTab
'                h$ = h$ + Format(LagerBewRec!datum, "HH:MM:SS")
'                h$ = h$ + vbTab
'
'                SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
'            '    SQLStr = SQLStr + " AND LagerKz<>0"
'                FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
'                If (FabsErrf = 0) Then
'                    h$ = h$ + ast.KurzNeu
'                    h$ = h$ + vbTab + ast.MengNeu
'                    h$ = h$ + vbTab + ast.meh
'                Else
'                    h$ = h$ + vbTab + vbTab
'                End If
'                ArtikelRec.Close
'
'                h$ = h$ + vbTab
'                If (SollPzn$ <> "") And (flxLagerBew(0).Rows > 1) Then
'                    If (.LagAlt <> Val(flxLagerBew(0).TextMatrix(flxLagerBew(0).Rows - 1, 7))) Then
'                        h$ = h$ + "*"
'                    End If
'                End If
'
'
'                h$ = h$ + vbTab + Format(.LagAlt, "0")
'                h$ = h$ + vbTab + Format(.LagNeu, "0")
'                h$ = h$ + vbTab + ProgrammName$(.prog)
'
'                h2$ = Format(.User, "0") + " "
'                h$ = h$ + vbTab + h2$
'
'                h$ = h$ + vbTab
'                iPers% = .pers
'                If (iPers% = 99) Then
'                    h$ = h$ + "AUTOMAT"
'                ElseIf (iPers% > 0) Then
'                    h2$ = Trim(para.Personal(iPers%))
'                    h$ = h$ + h2$
'                End If
'                h$ = h$ + vbTab + pzn$
'
''                h2$ = sDate(.datum)
''                If (Val(Right$(h2$, 2)) > 90) Then
''                    h3$ = "19"
''                Else
''                    h3$ = "20"
''                End If
''                h3$ = h3$ + Right$(h2$, 2) + Mid$(h2$, 3, 2) + Left$(h2$, 2)
''                h3$ = h3$ + Format(zeit! \ 3600!, "00") + Format((zeit! Mod 3600!) \ 60, "00")
'                h3$ = Format(LagerBewRec!datum, "YYYYMMDDHHMMSS")
'
'                h$ = h$ + vbTab + h3$
'
'                flxLagerBew(0).AddItem h$
'            End If
'
'            LagerBewRec.MoveNext
'        End With
'    Loop
'    LagerBewRec.Close
'
'End If
'
'SortModus% = 1
'cmdF8.Value = True
'
    .Redraw = True
    .SetFocus
End With

Me.MousePointer = vbNormal

Call DefErrPop
End Sub

Function LagerBewAusdruck%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LagerBewAusdruck%")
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
Dim i%, j%, k%, ret%, rInd%, y%, sp%(5), anz%, ind%, AktLief%, Erst%, AnzRetourArtikel%, Handle%
Dim ZentrierX%, DruckerWechsel%, ErstZeile%
Dim RetourWert#
Dim tx$, h$, AktDruckerName$

Dim AktLaufnr%, drucken%, Multi%, ze%, geb%
Dim Ungleich&, AltRecno&
Dim Preis#
Dim AktBeleg$, Key$, AltKey$, h2$, h3$(1)
Dim LKUngleich$

BezugTitel$ = "SecurPharm"

If (SollPzn$ <> "") Then
    h2$ = "PZN " + SollPzn$
Else
    h2$ = "Alle Artikel"
End If
BezugKopfTxt$ = h2$ + "    "

If (AbDatum% > 0) Then
    h2$ = sDate(AbDatum%)
    h2$ = Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + "." + Right$(h2$, 2)
    BezugKopfTxt$ = BezugKopfTxt$ + "von " + h2$ + "   "
End If
If (BisDatum% > 0) Then
    h2$ = sDate(BisDatum%)
    h2$ = Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + "." + Right$(h2$, 2)
    BezugKopfTxt$ = BezugKopfTxt$ + "bis " + h2$
End If
BezugKopfTxt$ = BezugKopfTxt$ + "    "

If (SollPersonal% > 0) Then
    h2 = para.Personal(SollPersonal%)
    BezugKopfTxt$ = BezugKopfTxt$ + "für " + h2$
End If

'If (chkLagerBew(0).Value = 0) Then
''    With lstLagerBew(0)
''        h2$ = ""
''        For i% = 1 To .ListCount
''            If (.Selected(i% - 1)) Then
''                h2$ = h2$ + " " + ProgrammNamen$(i% - 1)
''            End If
''        Next i%
''        BezugKopfTxt$ = BezugKopfTxt$ + h2$
''    End With
'End If

'''''''''''''''
AnzDruckSpalten% = 11
ReDim DruckSpalte(AnzDruckSpalten% - 1)

With DruckSpalte(0)
    .Titel = "Datum"
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "Zeit"
    .TypStr = String$(9, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    .Titel = "A R T I K E L"
    .TypStr = String$(31, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(3)
    .Titel = ""
    .TypStr = String$(6, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(4)
    .Titel = ""
    .TypStr = String$(4, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(5)
    .Titel = "*"
    .TypStr = String$(3, "X")
    .Ausrichtung = "Z"
End With
With DruckSpalte(6)
    .Titel = "Meng.ALT"
    .TypStr = String$(9, "9")
    .Ausrichtung = "Z"
End With
With DruckSpalte(7)
    .Titel = "Meng.NEU"
    .TypStr = String$(9, "9")
    .Ausrichtung = "Z"
End With
With DruckSpalte(8)
    .Titel = "Programm"
    .TypStr = String$(13, "X")
    .Ausrichtung = "Z"
End With
With DruckSpalte(9)
    .Titel = "Comp"
    .TypStr = String$(4, "X")
    .Ausrichtung = "Z"
End With
With DruckSpalte(10)
    .Titel = "Personal"
    .TypStr = String$(13, "X")
    .Ausrichtung = "L"
End With

Call InitDruckZeile(True)
        
        
DruckSeite% = 0
ze% = 0
            
Erst% = True
ErstZeile% = True
With flxLagerBew(0)
    For i% = 1 To (.Rows - 1)
        
        If (ErstZeile%) Then
            Call DruckBezugKopf
            ErstZeile% = 0
        End If
        
        h$ = ""
        For j% = 1 To AnzDruckSpalten%
            h$ = h$ + .TextMatrix(i%, j% - 1) + vbTab
        Next j%
        
            
        Call DruckZeile(h$)
            
        ze% = ze% + 1
        If (ze% Mod 3 = 0) Then
            Printer.CurrentY = Printer.CurrentY + 60
        End If
                
        If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
            Call DruckFuss
            Call DruckBezugKopf
        End If
    Next i%
End With
    
If (ErstZeile% = 0) Then
'    Call DruckBezugSumme
    Call DruckFuss(False)
    Printer.EndDoc
End If

LagerBewAusdruck% = Not (ErstZeile%)

Call DefErrPop
End Function

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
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

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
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

Private Sub nlcmdF6_Click()
Call cmdF6_Click
End Sub

Private Sub nlcmdF8_Click()
Call cmdF8_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If (para.Newline) Then
    If (KeyAscii = 13) Then
        Call nlcmdOk_Click
        Exit Sub
    ElseIf (KeyAscii = 27) And (nlcmdEsc.Visible) Then
        Call nlcmdEsc_Click
        Exit Sub
'    ElseIf (TypeOf ActiveControl Is TextBox) Then
'        If (iEditModus% <> 1) Then
'            If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
'            If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And (((iEditModus% <> 2) And (iEditModus% <> 4)) Or (Chr$(KeyAscii) <> ".")) Then
'                Beep
'                KeyAscii = 0
'            End If
'        End If
    End If
End If

If (TypeOf ActiveControl Is TextBox) Then
    If (iEditModus% <> EDIT_ALLES) Then
        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> EDIT_KOMMA) Or (Chr$(KeyAscii) <> ".")) Then
            Beep
            KeyAscii = 0
        End If
    End If
End If

End Sub

Private Sub picControlBox_Click(index As Integer)

If (index = 0) Then
    Me.WindowState = vbMinimized
ElseIf (index = 1) Then
    Me.WindowState = vbNormal
Else
    Unload Me
End If

End Sub

Private Sub lblchkLagerBew_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblchkLagerBew_Click")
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

With chkLagerBew(index)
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

Private Sub chkLagerBew_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkLagerBew_GotFocus")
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

Call nlCheckBox(chkLagerBew(index).Name, index)

Call DefErrPop
End Sub

Private Sub chkLagerBew_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkLagerBew_LostFocus")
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

Call nlCheckBox(chkLagerBew(index).Name, index, 0)

Call DefErrPop
End Sub
'
Sub nlCheckBox(sCheckBox$, index As Integer, Optional GotFocus% = True)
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
        If (index >= 0) Then
            ok = (c.index = index)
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

Private Function CheckTextDatum%(cText As TextBox)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckTextDatum%")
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

CheckTextDatum% = True

If (InLostFocus%) Then
    Call DefErrPop: Exit Function
End If

InLostFocus% = True

With cText
    h$ = Trim(.text)
    If (h$ <> "") Then
        If (iDate(h$) = 0) Then
            Call MessageBox("Bitte ein gültiges Datum eingeben!", vbCritical)
            .Enabled = True
            .SetFocus
            DoEvents
            CheckTextDatum% = 0
        End If
    End If
End With

InLostFocus% = 0

Call DefErrPop
End Function

Sub CheckPznEingabe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckPznEingabe")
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
Dim pzn$, txt$, sErg$

ok% = True
chkLagerBew(0).Value = 1
txt$ = Trim(txtLagerBew(0).text)
If (txt$ <> "") Then
    txt = CheckSecurPharm(txt)
    If (SecurPharmValue(0) <> "") And (SecurPharmValue(2) <> "") Then
        chkLagerBew(0).Value = 0
        pzn = SecurPharmValue(0)
    End If
    sErg$ = Matchcode(0, pzn$, txt$, True, True, True)
    
'    If (Len(txt) > 15) Then
'        txt = CheckSecurPharm(txt)
'        If (SecurPharmValue(0) <> "") And (SecurPharmValue(2) <> "") Then
'            chkLagerBew(0).Value = 0
'            pzn = SecurPharmValue(0)
'            txtLagerBew(0).text = pzn$
'            Call LagerBewBefuellen(SecurPharmValue(2))
'            Call DefErrPop: Exit Sub
'        End If
'    Else
'        sErg$ = Matchcode(0, pzn$, txt$, True, True, True)
'    End If
    If (sErg$ <> "") Then
        txtLagerBew(0).text = pzn$
    Else
        ok% = 0
    End If
End If
        
If (ok%) Then
    MySendKeys "{TAB}", True
End If

Call DefErrPop
End Sub

Private Sub flxLagerBew_KeyPress(index As Integer, KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxLagerBew_KeyPress")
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

If (index = 0) Then
    If (KeyAscii = vbKeySpace) Then
        Call ToggleAuswahlZeile
        Call NaechsteAuswahlZeile
    ElseIf (InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZ", UCase(Chr$(KeyAscii))) > 0) Then
        Call SelectZeile(UCase(Chr$(KeyAscii)))
    End If
End If

Call DefErrPop
End Sub


Sub ToggleAuswahlZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ToggleAuswahlZeile")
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

KeinRowColChange% = True
With flxLagerBew(0)
    h$ = .TextMatrix(.row, 0)
    If (h$ <> "") Then
        h$ = ""
    Else
        h$ = Chr$(214)
    End If
    .TextMatrix(.row, 0) = h$
    
    .col = 0
    .ColSel = .Cols - 1
End With
KeinRowColChange% = False

'Call ActProgram.SumArtikelListe

Call DefErrPop
End Sub

Sub NaechsteAuswahlZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NaechsteAuswahlZeile")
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
Dim iArbeitAnzzeilen%

With flxLagerBew(0)
    If (.row < .Rows - 1) Then
        .row = .row + 1
        iArbeitAnzzeilen% = (.Height - 90) \ .RowHeight(0)
        If (.TopRow + iArbeitAnzzeilen - 1 <= .row) Then
            .TopRow = .row
        End If
    End If
    .col = 0
    .ColSel = .Cols - 1
End With

Call DefErrPop
End Sub

Sub SelectZeile(SearchLetter$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SelectZeile")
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
Dim i%, gef%, erg%
Dim ch$
        
'erg% = SuchArtikel%(UCase(SearchLetter$), opBereich.ArbeitAnzZeilen)

Call DefErrPop
End Sub

Private Sub flxLagerBew_MouseUp(index As Integer, Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxLagerBew_MouseUp")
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
Dim i%, col%, row%, iSortModus%, OrgSortCol%, SortNeu%
Dim KeyCol%
Dim dKey#
Dim h$, Key$
Dim iDat As Date

OrgSortCol% = SortCol%
SortNeu% = True
With flxLagerBew(0)
    KeyCol% = .Cols - 2
    
    row% = .row
    
    If (.Rows <= 2) Then
        Call DefErrPop: Exit Sub
    End If
    
    If (y <= .RowHeight(0)) Then
        col% = .Cols - 1
        For i% = 1 To (.Cols - 1)
            If (X < .ColPos(i%)) Then
                col% = i% - 1
                Exit For
            End If
        Next i%
        
        SortCol% = col%
        
        .Redraw = False
        
        If ((Shift And 2) = 0) Then
            .FillStyle = flexFillRepeat
            .row = 1
            .col = KeyCol%
            .RowSel = .Rows - 1
            .ColSel = .col
            .text = ""
        
            .row = 0
            .col = 0
            .RowSel = .row
            .ColSel = .Cols - 1
'            .CellFontBold = False
            .CellBackColor = .BackColor
            .FillStyle = flexFillSingle
        
            If (SortCol% <> OrgSortCol%) Then
                SortModus% = 0
            Else
                SortModus% = (SortModus% + 1) Mod 2
            End If
            
            AnzSortCols% = 1
            SortCols%(0) = SortCol%
        ElseIf (SortCol% = OrgSortCol%) Then
            SortModus% = (SortModus% + 1) Mod 2
            SortNeu% = 0
        Else
            SortCols%(AnzSortCols%) = SortCol%
            AnzSortCols% = AnzSortCols% + 1
        End If
        
        If (SortNeu%) Then
            For i% = 1 To (.Rows - 1)
                iSortModus% = Mid(SortTypen, col% + 1, 1)
                h$ = .TextMatrix(i%, col%)
                
                Select Case iSortModus%
                
                    Case 0
                        Key$ = h$
                    Case 1
'                        dKey# = xVal(h$)
'                        If (dKey# >= 0) Then
'                            key$ = Format(dKey#, "+000000.00")
'                        Else
'                            key$ = Format(dKey#, "000000.00")
'                        End If
                        dKey# = xVal(h$) + 100000000
'                        If (dKey# >= 0) Then
'                            key$ = Format(dKey#, "+000000.00")
'                        Else
                            Key$ = Format(dKey#, "000000000.00")
'                        End If
                    Case 2
                        If (h$ = "") Then
                            iDat = "01.01.1900"
                        Else
'                            iDat = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "." + "20" + Right$(h$, 2)
                            iDat = h$
                        End If
                        Key$ = Format(iDat, "YYYYMMDD")
                    Case 3
                        If (h$ = Chr$(214)) Then
                            Key$ = "0"
                        Else
                            Key$ = "1"
                        End If
                    
                End Select
                
                .TextMatrix(i%, KeyCol%) = .TextMatrix(i%, KeyCol%) + Key$
            Next i%
        End If
        
        .row = 1
        .col = KeyCol%
        .RowSel = .Rows - 1
        .ColSel = .col
        .Sort = 5 + SortModus%
        .TopRow = 1
        .row = 1
        .col = 0
        .ColSel = .Cols - 1
        
'        .FillStyle = flexFillRepeat
'        .row = 0
'        .col = 0
'        .RowSel = .row
'        .ColSel = .Cols - 1
'        .CellBackColor = .BackColorFixed
'        .row = 0
'        .col = SortCol%
'        .RowSel = .row
'        .ColSel = .col
''        .CellFontBold = True
''        .CellBackColor = RGB(255, 170, 120) ' vbMagenta
'        .FillStyle = flexFillSingle
        
        .row = row%
        .col = 0
        .ColSel = .Cols - 1
        
        .Redraw = True
    End If
End With

Call DefErrPop
End Sub


