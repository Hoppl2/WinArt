VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlbutton.ocx"
Begin VB.Form frmLagerBew 
   AutoRedraw      =   -1  'True
   Caption         =   "Form1"
   ClientHeight    =   7125
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7515
   Icon            =   "LagerBew.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7125
   ScaleWidth      =   7515
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   6720
      Picture         =   "LagerBew.frx":030A
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   18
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
      Picture         =   "LagerBew.frx":03B3
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   17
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
      Picture         =   "LagerBew.frx":0467
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   480
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.CommandButton cmdOM 
      Caption         =   "POS Update"
      Height          =   450
      Left            =   5640
      TabIndex        =   15
      Top             =   6240
      Width           =   1200
   End
   Begin VB.ListBox lstLagerBew 
      Height          =   510
      Index           =   0
      Left            =   4200
      Style           =   1  'Kontrollkästchen
      TabIndex        =   9
      Top             =   1320
      Width           =   2415
   End
   Begin VB.CheckBox chkLagerBew 
      Caption         =   "alle Progra&mme"
      Height          =   375
      Index           =   0
      Left            =   4320
      TabIndex        =   8
      Top             =   120
      Width           =   2415
   End
   Begin VB.ComboBox cboLagerBew 
      Height          =   315
      Index           =   0
      Left            =   1800
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   7
      Top             =   1800
      Width           =   1095
   End
   Begin VB.TextBox txtLagerBew 
      Height          =   375
      Index           =   2
      Left            =   1560
      MaxLength       =   6
      TabIndex        =   5
      Top             =   1080
      Width           =   975
   End
   Begin VB.TextBox txtLagerBew 
      Height          =   375
      Index           =   1
      Left            =   1680
      MaxLength       =   6
      TabIndex        =   3
      Top             =   600
      Width           =   975
   End
   Begin VB.TextBox txtLagerBew 
      Height          =   375
      Index           =   0
      Left            =   1680
      MaxLength       =   50
      TabIndex        =   1
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton cmdF8 
      Caption         =   "Sortierung (F8)"
      Height          =   450
      Left            =   3480
      TabIndex        =   14
      Top             =   4560
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   240
      TabIndex        =   10
      Top             =   4680
      Width           =   1200
   End
   Begin VB.CommandButton cmdF6 
      Caption         =   "Drucken (F6)"
      Height          =   450
      Left            =   5280
      TabIndex        =   13
      Top             =   4560
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   1680
      TabIndex        =   11
      Top             =   4680
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxLagerBew 
      Height          =   1320
      Index           =   0
      Left            =   360
      TabIndex        =   12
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
      TabIndex        =   19
      Top             =   5280
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   360
      TabIndex        =   20
      Top             =   5280
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF8 
      Height          =   375
      Left            =   3600
      TabIndex        =   22
      Top             =   5160
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF6 
      Height          =   375
      Left            =   5400
      TabIndex        =   23
      Top             =   5160
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lblchkLagerBew 
      Caption         =   "aaa"
      Height          =   255
      Index           =   0
      Left            =   4200
      TabIndex        =   21
      Top             =   720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label lblLagerBew 
      Caption         =   "&Personal"
      Height          =   255
      Index           =   3
      Left            =   240
      TabIndex        =   6
      Top             =   1920
      Width           =   1215
   End
   Begin VB.Label lblLagerBew 
      Caption         =   "&Bis-Datum"
      Height          =   255
      Index           =   2
      Left            =   120
      TabIndex        =   4
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label lblLagerBew 
      Caption         =   "&Ab-Datum"
      Height          =   255
      Index           =   1
      Left            =   240
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.Label lblLagerBew 
      Caption         =   "&Name/Pzn"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   1215
   End
End
Attribute VB_Name = "frmLagerBew"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim SortModus%

Dim ProgrammNamen$(18)

Dim iEditModus%

Dim SollPzn$
Dim AbDatum%, BisDatum%, SollPersonal%

Private Const DefErrModul = "LAGERBEW.FRM"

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
    chkLagerBew(0).Value = 1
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

SortModus% = (SortModus% + 1) Mod 2

With flxLagerBew(0)
    If (.Rows > 1) Then
        .Redraw = False
        .row = 1
        .col = 12
        .RowSel = .Rows - 1
        .ColSel = .col
        If (SortModus% = 1) Then
            .Sort = 5
        Else
            .Sort = 6
        End If
        .Redraw = True
        
        .row = 1
        .col = 0
        .ColSel = .Cols - 1
    End If
End With

Call DefErrPop
End Sub

Private Sub cmdOM_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdOM_Click")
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
Dim i%, diff%, anz%, zeit%, BisZeit%
Dim h$, pzn$

anz% = 0
h$ = "1800"
h$ = MyInputBox("Lagerstand-Update bis Uhrzeit (HHMM)", "Lagerstand Update", h$)
If (Val(h$) > 0) Then
    BisZeit% = Val(h$)
    With flxLagerBew(0)
        h$ = ""
        For i% = .FixedRows To (.Rows - 1)
            pzn$ = .TextMatrix(i%, 11)
            zeit% = Val(Left$(.TextMatrix(i%, 1), 2) + Mid$(.TextMatrix(i%, 1), 4))
            diff% = Val(.TextMatrix(i%, 7)) - Val(.TextMatrix(i%, 6))
            
            If (zeit% <= BisZeit%) Then
                h$ = h$ + pzn$ + " " + Format(zeit%)
                
                If (ArtikelDbOk) Then
                    SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
                '    SQLStr = SQLStr + " AND LagerKz<>0"
                    FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
                    If (FabsErrf = 0) Then
                        h$ = h$ + " " + Format(ass.poslag, "0")
                        ass.poslag = ass.poslag + diff
                        h$ = h$ + " " + Format(ass.poslag, "0")
                        
                        SQLStr = "UPDATE Artikel SET"
                        SQLStr = SQLStr + " Poslag=" + CStr(ass.poslag)
                        SQLStr = SQLStr + " WHERE Pzn=" + pzn
                        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                        
                        anz = anz + 1
                    End If
                Else
                    FabsErrf% = ass.IndexSearch(0, pzn, FabsRecno&)
                    If (FabsErrf% = 0) Then
                        ass.GetRecord (FabsRecno& + 1)
                        h$ = h$ + " " + Format(ass.poslag, "0")
                        ass.poslag = ass.poslag + diff
                        h$ = h$ + " " + Format(ass.poslag, "0")
                        ass.PutRecord (FabsRecno& + 1)
                        
                        anz = anz + 1
                    End If
                End If
                h$ = h$ + vbCrLf
            End If
        Next i%
'        MsgBox (h$)
    End With
    Call MessageBox(Str(anz) + " Ersetzungen durchgeführt", vbInformation)
End If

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

If (chkLagerBew(0).Value) Then
    lstLagerBew(0).Enabled = 0
    With lstLagerBew(0)
        For i% = 1 To (.ListCount)
            .Selected(i% - 1) = True
        Next i%
    End With
Else
    lstLagerBew(0).Enabled = True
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
    Call Stuttgart
ElseIf ((Shift And vbShiftMask) = vbShiftMask) And ((Shift And vbCtrlMask) = vbCtrlMask) And (KeyCode = 120) Then
    Call cmdOM_Click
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
Dim TxtHe%, yDiff%, MaxWi%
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

Caption = "Auswertung Lagerbewegung"

Call InitProgrammNamen

TxtHe% = txtLagerBew(0).Height
yDiff% = (TxtHe% - lblLagerBew(0).Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY


With lblLagerBew(0)
    .Left = wpara.LinksX
    .Top = wpara.TitelY
End With
For i% = 1 To 3
    With lblLagerBew(i%)
        .Left = lblLagerBew(0).Left
        .Top = lblLagerBew(i% - 1).Top + TxtHe% + 150
    End With
Next i%

MaxWi% = 0
For i% = 0 To 3
    wi% = lblLagerBew(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtLagerBew(0).Left = lblLagerBew(0).Left + MaxWi% + 105
'txtStammdaten(0).Width = txtStammdaten(2).Width
For i% = 1 To 2
    txtLagerBew(i%).Left = txtLagerBew(i% - 1).Left
    txtLagerBew(i%).Width = txtLagerBew(0).Width
Next i%
For i% = 0 To 2
    txtLagerBew(i%).Top = lblLagerBew(i%).Top - yDiff%
    txtLagerBew(i%).Width = TextWidth(String(20, "9"))
Next i%

With cboLagerBew(0)
    .Left = txtLagerBew(0).Left
    .Top = lblLagerBew(3).Top - yDiff%
    .Width = txtLagerBew(0).Width
    .Clear
    .AddItem " "
    For i% = 1 To 80
        h$ = Trim(para.Personal(i% - 1))
        If (h$ <> "") Then
            .AddItem h$
        End If
    Next i%
End With



With flxLagerBew(0)
    .Rows = 2
    RowHe% = .RowHeight(0)
    
    .Top = lblLagerBew(3).Top + TxtHe% + 300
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
    
    .Cols = 14
    .Rows = 2
    .FixedRows = 1
    .FormatString = "<Datum|<Zeit|<Name|>|^|^*|>Meng.ALT|>Meng.NEU|^Programm|^Comp|<Personal|||"
        
    iAnzZeilen% = (.Height - 95) \ RowHe%
    .Height = RowHe% * iAnzZeilen% + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth("99.99.999")
    .ColWidth(1) = TextWidth("99:999:99")
    .ColWidth(2) = TextWidth(String(25, "X"))
    .ColWidth(3) = TextWidth("9999")
    .ColWidth(4) = TextWidth("XX")
    .ColWidth(5) = TextWidth(String(2, "X"))
    .ColWidth(6) = TextWidth(String(9, "9"))
    .ColWidth(7) = TextWidth(String(9, "9"))
    .ColWidth(8) = TextWidth(String(13, "X"))
    .ColWidth(9) = TextWidth("999XX")
    .ColWidth(10) = TextWidth(String(18, "X"))
    .ColWidth(11) = 0
    .ColWidth(12) = 0
    .ColWidth(13) = wpara.FrmScrollHeight
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(2) = .Width - spBreite% + .ColWidth(2) - 90
    
    .SelectionMode = flexSelectionByRow
    
    .row = 1
    .col = 0
    .ColSel = .Cols - 1
End With

With chkLagerBew(0)
    .Left = txtLagerBew(0).Left + txtLagerBew(0).Width + 2700
    .Top = txtLagerBew(0).Top
    .Value = 1
End With
With lstLagerBew(0)
    .Left = chkLagerBew(0).Left + chkLagerBew(0).Width
    .Top = chkLagerBew(0).Top
    .Height = cboLagerBew(0).Top + cboLagerBew(0).Height - .Top
    For i% = 0 To 17
        .AddItem ProgrammNamen$(i%)
        .Selected(i%) = True
    Next i%
    .ListIndex = -1
    .Enabled = False
End With
    

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)


With cmdEsc
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = flxLagerBew(0).Top + flxLagerBew(0).Height + 150 * wpara.BildFaktor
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
End With
With cmdOM
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Left = cmdF8.Left + cmdF8.Width + 150
    .Top = cmdEsc.Top
    .Visible = False
End With

txtLagerBew(0).text = StammdatenPzn$

''''''''''
If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    With flxLagerBew(0)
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
    
    For i% = 0 To 3
        With lblLagerBew(i%)
            .Top = .Top + iAdd2
        End With
    Next i%
    For i% = 0 To 2
        With txtLagerBew(i%)
            .Top = .Top + iAdd2
        End With
    Next i%
    With cboLagerBew(0)
        .Top = .Top + iAdd2
    End With
    With flxLagerBew(0)
        .Top = .Top + iAdd2
    End With
    With chkLagerBew(0)
        .Top = .Top + iAdd2
    End With
    With lstLagerBew(0)
        .Top = .Top + iAdd2
    End With
'''
    cmdOk.Top = cmdOk.Top + iAdd2
    cmdEsc.Top = cmdEsc.Top + iAdd2
    cmdF6.Top = cmdF6.Top + iAdd2
    cmdF8.Top = cmdF8.Top + iAdd2
    
    Height = Height + iAdd2
    Width = Width + iAdd2
    
    With nlcmdOk
        .Init
        .Top = flxLagerBew(0).Top + flxLagerBew(0).Height + iAdd + 600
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
        .Left = nlcmdF6.Left + nlcmdF6.Width + 150
        .Top = nlcmdOk.Top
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

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
    RoundRect hdc, (flxLagerBew(0).Left - iAdd) / Screen.TwipsPerPixelX, (flxLagerBew(0).Top - iAdd) / Screen.TwipsPerPixelY, (flxLagerBew(0).Left + flxLagerBew(0).Width + iAdd) / Screen.TwipsPerPixelX, (flxLagerBew(0).Top + flxLagerBew(0).Height + iAdd) / Screen.TwipsPerPixelY, 20, 20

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
    
Else
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
    nlcmdF6.Visible = False
    nlcmdF8.Visible = False
End If
'''''''''
Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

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

Private Sub lstLagerBew_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lstLagerBew_GotFocus")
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

lstLagerBew(index).ListIndex = 0

Call DefErrPop
End Sub

Private Sub lstLagerBew_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lstLagerBew_LostFocus")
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

lstLagerBew(index).ListIndex = -1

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

Private Sub LagerBewBefuellen()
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
Dim i%, ende%, iPers%, ok%, iDatum%
Dim Zeiger!, Groesse!, DateiMax!, satz!, AnfSatz!, SuchMax!, Anzgefunden!, zeit!
Dim links!, rechts!, Mitte!, gefunden!
Dim pzn$, h$, h2$, h3$
Dim LagerBewRec As New ADODB.Recordset
    
Me.MousePointer = vbHourglass

flxLagerBew(0).Rows = 1
flxLagerBew(0).Redraw = False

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

SollPersonal% = 0
h$ = Trim(cboLagerBew(0).text)
If (h$ <> "") Then
    For i% = 1 To 80
        If (Trim(para.Personal(i% - 1)) = h$) Then
            SollPersonal% = i% - 1
            Exit For
        End If
    Next i%
End If

If (LagerBewDB.DBvorhanden) Then
    SQLStr$ = "SELECT * FROM Lagerbewegungen"
    If (SollPzn <> "") Then
        SQLStr$ = SQLStr + " WHERE Pzn=" + SollPzn$
    End If
    SQLStr = SQLStr + " ORDER BY Datum"
    LagerBewRec.Open SQLStr, LagerBewDB.ActiveConn
    
    Anzgefunden! = 0!
    Do
        If (LagerBewRec.EOF) Then
            Exit Do
        End If
        
        With LagerBew
            .pzn = PznString(LagerBewRec!pzn)
            .datum = iDate(Format(LagerBewRec!datum, "DDMMYY"))
            .LagAlt = LagerBewRec!LagAlt
            .LagNeu = LagerBewRec!LagNeu
            .pers = LagerBewRec!Benutzer
            .prog = LagerBewRec!Programm
            .User = LagerBewRec!Computer
    
            pzn$ = .pzn
            
            ok% = True
            If (SollPzn$ <> "") And (pzn$ <> SollPzn$) Then
                ok% = 0
            End If
            If (ok%) Then
                If (AbDatum% > 0) Or (BisDatum% > 0) Then
                    If (.datum = 0) Then
                        ok% = 0
                    ElseIf (AbDatum% > 0) And (.datum < AbDatum%) Then
                        ok% = 0
                    ElseIf (BisDatum% > 0) And (.datum > BisDatum%) Then
                        ok% = 0
                    End If
                End If
            End If
            If (ok%) Then
                If (SollPersonal% > 0) And (.pers <> SollPersonal%) Then
                    ok% = 0
                End If
            End If
            If (ok%) Then
                If (lstLagerBew(0).Selected(.prog - 1) = False) Then
                    ok% = 0
                End If
            End If
            
            If (ok%) Then
                h2$ = sDate(.datum)
                h$ = Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + "." + Right$(h2$, 2)
                h$ = h$ + vbTab
                h$ = h$ + Format(LagerBewRec!datum, "HH:MM:SS")
                h$ = h$ + vbTab
                
                SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
            '    SQLStr = SQLStr + " AND LagerKz<>0"
                FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
                If (FabsErrf = 0) Then
                    h$ = h$ + ast.KurzNeu
                    h$ = h$ + vbTab + ast.MengNeu
                    h$ = h$ + vbTab + ast.meh
                Else
                    h$ = h$ + vbTab + vbTab
                End If
                ArtikelRec.Close
                
                h$ = h$ + vbTab
                If (SollPzn$ <> "") And (flxLagerBew(0).Rows > 1) Then
                    If (.LagAlt <> Val(flxLagerBew(0).TextMatrix(flxLagerBew(0).Rows - 1, 7))) Then
                        h$ = h$ + "*"
                    End If
                End If
        
                
                h$ = h$ + vbTab + Format(.LagAlt, "0")
                h$ = h$ + vbTab + Format(.LagNeu, "0")
                h$ = h$ + vbTab + ProgrammName$(.prog)
                
                h2$ = Format(.User, "0") + " "
                h$ = h$ + vbTab + h2$
                
                h$ = h$ + vbTab
                iPers% = .pers
                If (iPers% = 99) Then
                    h$ = h$ + "AUTOMAT"
                ElseIf (iPers% > 0) Then
                    h2$ = Trim(para.Personal(iPers%))
                    h$ = h$ + h2$
                End If
                h$ = h$ + vbTab + pzn$
    
'                h2$ = sDate(.datum)
'                If (Val(Right$(h2$, 2)) > 90) Then
'                    h3$ = "19"
'                Else
'                    h3$ = "20"
'                End If
'                h3$ = h3$ + Right$(h2$, 2) + Mid$(h2$, 3, 2) + Left$(h2$, 2)
'                h3$ = h3$ + Format(zeit! \ 3600!, "00") + Format((zeit! Mod 3600!) \ 60, "00")
                h3$ = Format(LagerBewRec!datum, "YYYYMMDDHHMMSS")
                
                h$ = h$ + vbTab + h3$
            
                flxLagerBew(0).AddItem h$
            End If
            
            LagerBewRec.MoveNext
        End With
    Loop
    LagerBewRec.Close
    
Else
    With LagerBew
        .GetFirstRecord
    
        Zeiger! = .erstzeiger
        Groesse! = .erstgroesse
        
        DateiMax! = (.DateiLen / .RecordLen) - 1
        
        satz! = Zeiger! + 1
        If (satz! > DateiMax!) Then
            satz! = 1
        End If
        
        If (AbDatum% > 0) Then
            '* Binaersuche
            links! = 1: rechts! = DateiMax!
            gefunden! = 0
            While (gefunden! = 0) And (links! <= rechts!)
                Mitte! = Int((links! + rechts!) / 2)
                satz! = Mitte! + Zeiger!
                If (satz! > DateiMax!) Then
                    satz! = satz! - DateiMax!
                End If
            
                .GetRecord (satz! + 1)
                If (.datum > AbDatum%) Then
                    rechts! = Mitte! - 1
                ElseIf (.datum < AbDatum%) Then
                    links! = Mitte! + 1
                Else
                    gefunden! = Mitte!
                End If
            Wend
            
            If (gefunden! > 0) Then
                While (.datum = AbDatum%)
                    gefunden! = gefunden! - 1
                    satz! = gefunden! + Zeiger!
                    If (satz! > DateiMax!) Then
                        satz! = satz! - DateiMax!
                    End If
                    .GetRecord (satz! + 1)
                Wend
                gefunden! = gefunden! + 1
            Else
                gefunden! = Mitte!
            End If
            
            satz! = gefunden! + Zeiger!
            If (satz! > DateiMax!) Then
                satz! = satz! - DateiMax!
            End If
        End If
        
        ende% = 0
        Anzgefunden! = 0!
    
        AnfSatz! = satz!
        If (AnfSatz! > Zeiger!) Then
            SuchMax! = Zeiger! + (DateiMax! - AnfSatz!) + 1
        Else
            SuchMax! = Zeiger! - AnfSatz! + 1
        End If
        
        While Not ende%
            .GetRecord (satz! + 1)
            
    '        .prog = 17
            
            pzn$ = .pzn
            
            ok% = True
            If (SollPzn$ <> "") And (pzn$ <> SollPzn$) Then
                ok% = 0
            End If
            If (ok%) Then
                If (AbDatum% > 0) Or (BisDatum% > 0) Then
                    If (.datum = 0) Then
                        ok% = 0
                    ElseIf (AbDatum% > 0) And (.datum < AbDatum%) Then
                        ok% = 0
                    ElseIf (BisDatum% > 0) And (.datum > BisDatum%) Then
                        ok% = 0
                    End If
                End If
            End If
            If (ok%) Then
                If (SollPersonal% > 0) And (.pers <> SollPersonal%) Then
                    ok% = 0
                End If
            End If
            If (ok%) Then
                If (lstLagerBew(0).Selected(.prog - 1) = False) Then
                    ok% = 0
                End If
            End If
            
            If (ok%) Then
                h2$ = sDate(.datum)
                h$ = Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + "." + Right$(h2$, 2)
                
                h$ = h$ + vbTab
            
                zeit! = .zeit * 3!
                h$ = h$ + Format(zeit! \ 3600!, "00") + ":" + Format((zeit! Mod 3600!) \ 60, "00")
                
                h$ = h$ + vbTab
                
                SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
            '    SQLStr = SQLStr + " AND LagerKz<>0"
                FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
                If (FabsErrf = 0) Then
                    h$ = h$ + ast.kurz
                    h$ = h$ + vbTab + ast.meng
                    h$ = h$ + vbTab + ast.meh
                Else
                    h$ = h$ + vbTab + vbTab
                End If
                ArtikelRec.Close
                
                h$ = h$ + vbTab
                If (SollPzn$ <> "") And (flxLagerBew(0).Rows > 1) Then
                    If (.LagAlt <> Val(flxLagerBew(0).TextMatrix(flxLagerBew(0).Rows - 1, 7))) Then
                        h$ = h$ + "*"
                    End If
                End If
        
                
                h$ = h$ + vbTab + Format(.LagAlt, "0")
                h$ = h$ + vbTab + Format(.LagNeu, "0")
                h$ = h$ + vbTab + ProgrammName$(.prog)
                
                h2$ = Format(.User, "0") + " "
                h$ = h$ + vbTab + h2$
                
                h$ = h$ + vbTab
                iPers% = .pers
                If (iPers% = 99) Then
                    h$ = h$ + "AUTOMAT"
                ElseIf (iPers% > 0) Then
                    h2$ = Trim(para.Personal(iPers%))
                    h$ = h$ + h2$
                End If
                h$ = h$ + vbTab + pzn$
                
    '            h$ = h$ + vbTab + Format(flxLagerBew(0).Rows, "0")
    
                h2$ = sDate(.datum)
                If (Val(Right$(h2$, 2)) > 90) Then
                    h3$ = "19"
                Else
                    h3$ = "20"
                End If
                h3$ = h3$ + Right$(h2$, 2) + Mid$(h2$, 3, 2) + Left$(h2$, 2)
                h3$ = h3$ + Format(zeit! \ 3600!, "00") + Format((zeit! Mod 3600!) \ 60, "00")
                
                h$ = h$ + vbTab + h3$
            
                flxLagerBew(0).AddItem h$
            End If
            
            satz! = satz! + 1
            If (satz! = Zeiger! + 1) Then
                ende% = True
            End If
            If (satz! > DateiMax!) Then
                satz! = 1
            End If
        Wend
    
    End With
End If

SortModus% = 1
cmdF8.Value = True

flxLagerBew(0).Redraw = True
flxLagerBew(0).SetFocus

Me.MousePointer = vbNormal

Call DefErrPop
End Sub

Sub InitProgrammNamen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitProgrammNamen")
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
  
ProgrammNamen$(0) = "VK" '"Scanner-Kasse"
ProgrammNamen$(1) = "Art-Aus"   '"Artikelauskunft"
ProgrammNamen$(2) = "Art-Stamm" '"Artikel-Stammdaten"
ProgrammNamen$(3) = "LB-Korr"   '"Lagerbestandskorr."
ProgrammNamen$(4) = "Eti-Druck" '"Etikettendruck"
ProgrammNamen$(5) = "Fakt"  '"Fakturierung"
ProgrammNamen$(6) = "WÜ" '"Warenübernahme"
ProgrammNamen$(7) = "Merkzett"  '"Merkzettel"
ProgrammNamen$(8) = " Palette" '"Produktpalette"
ProgrammNamen$(9) = "POS-Inv"   '"POS-Inventur"
ProgrammNamen$(10) = "Inv"   '"Inventur"
ProgrammNamen$(11) = "VK-Fil" '"Verkauf Filiale"
ProgrammNamen$(12) = "Vorrat" '"Vorratsverwaltung"
ProgrammNamen$(13) = "Automat"  '"Shuttle"   '"Shuttle Dienstpgm. "
ProgrammNamen$(14) = "Corisamed"
ProgrammNamen$(15) = "Euromed"
ProgrammNamen$(16) = "FlexKasse"
ProgrammNamen$(17) = "WinStat"

Call DefErrPop
End Sub

Function ProgrammName$(prog%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ProgrammName$")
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
Dim ret$
  
If (prog% <= 18) Then
    ret$ = ProgrammNamen$(prog% - 1)
Else
    ret$ = "Prg" + Str$(prog%)
End If

ProgrammName$ = ret$

Call DefErrPop
End Function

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
txt$ = Trim(txtLagerBew(0).text)
If (txt$ <> "") Then
    sErg$ = Matchcode(0, pzn$, txt$, True, True, True)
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

BezugTitel$ = "Lagerbewegungen"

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

If (chkLagerBew(0).Value = 0) Then
    With lstLagerBew(0)
        h2$ = ""
        For i% = 1 To .ListCount
            If (.Selected(i% - 1)) Then
                h2$ = h2$ + " " + ProgrammNamen$(i% - 1)
            End If
        Next i%
        BezugKopfTxt$ = BezugKopfTxt$ + h2$
    End With
End If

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

Private Sub Stuttgart()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Stuttgart")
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
Dim i%, diff%, anz%, BisZeit%, LagAlt%, LagNeu%, iOk%
Dim zeit!
Dim h$, pzn$, s$
Dim LagerBewRec As New ADODB.Recordset
Dim LagerBewRec2 As New ADODB.Recordset

If (MessageBox("Aktualisierungen der Stuttgart-Daten durchführen?", vbQuestion Or vbYesNo Or vbDefaultButton2) <> vbYes) Then
    Call DefErrPop: Exit Sub
End If

SQLStr = "SELECT pzn, sum(LagAlt-lagNeu) AS diff From Lagerbewegungen WHERE datum>=cdate('2014-12-09 13:50') And (Computer=18) and (benutzer=18) GROUP BY pzn ORDER BY pzn;"
LagerBewRec.Open SQLStr, LagerBewDB.ActiveConn

anz = 0
Do
    If (LagerBewRec.EOF) Then
        Exit Do
    End If
    
    pzn = CStr(LagerBewRec!pzn)
    SQLStr = "SELECT * From Lagerbewegungen WHERE datum>=cdate('2014-12-09 13:50') And (Programm=3) AND (pzn=" + pzn + ")"
    LagerBewRec2.Open SQLStr, LagerBewDB.ActiveConn
    iOk = LagerBewRec2.EOF
    LagerBewRec2.Close
    If (iOk) Then
        SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
    '    SQLStr = SQLStr + " AND LagerKz<>0"
        FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
        If (FabsErrf = 0) Then
            LagAlt = ass.poslag
            ass.poslag = ass.poslag + LagerBewRec!diff
            LagNeu = ass.poslag
            
            SQLStr = "UPDATE Artikel SET"
            SQLStr = SQLStr + " Poslag=" + CStr(ass.poslag)
            SQLStr = SQLStr + " WHERE Pzn=" + pzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            
            With LagerBew
                .datum = iDate(Format(Now, "DDMMYY"))
                .zeit = Int(((Val(Left$(Time$, 2)) * 60! + Val(Mid$(Time$, 4, 2))) * 60! + Val(Right$(Time$, 2))) / 3!)
                .pzn = pzn
                .LagAlt = LagAlt%
                .LagNeu = LagNeu%
                .User = Val(para.User)
                .prog = 4
                .pers = 1 ' ActBenutzer%
        
                zeit! = .zeit * 3!
                s = sDate(.datum)
                s = Left(s, 2) + "." + Mid(s, 3, 2) + ".20" + Mid(s, 5, 2) + " " + Format(zeit! \ 3600!, "00") + ":" + Format((zeit! Mod 3600!) \ 60, "00")
                
                SQLStr = "INSERT INTO Lagerbewegungen (Pzn,Datum,LagAlt,LagNeu,Computer,Programm,Benutzer)"
                SQLStr = SQLStr + " VALUES (" + .pzn + ",'" + s + "'," + CStr(.LagAlt) + "," + CStr(.LagNeu) + "," + CStr(.User) + "," + CStr(.prog) + "," + CStr(.pers)
                SQLStr = SQLStr + ")"
                Call LagerBewDB.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End With
            
            anz = anz + 1
        End If
    Else
        Beep
    End If
    
    LagerBewRec.MoveNext
Loop
LagerBewRec.Close

Call MessageBox("Aktualisierungen durchgeführt !")

Call DefErrPop
End Sub


