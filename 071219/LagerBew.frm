VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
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
   Begin VB.CommandButton cmdOM 
      Caption         =   "POS Update"
      Height          =   450
      Left            =   5640
      TabIndex        =   15
      Top             =   5280
      Width           =   1200
   End
   Begin VB.ListBox lstLagerBew 
      Height          =   510
      Index           =   0
      Left            =   4320
      Style           =   1  'Kontrollkästchen
      TabIndex        =   9
      Top             =   840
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
      MaxLength       =   7
      TabIndex        =   1
      Top             =   120
      Width           =   975
   End
   Begin VB.CommandButton cmdF8 
      Caption         =   "Sortierung (F8)"
      Height          =   450
      Left            =   3120
      TabIndex        =   14
      Top             =   4800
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
      Left            =   3240
      TabIndex        =   13
      Top             =   5520
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   240
      TabIndex        =   11
      Top             =   5520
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

Dim ProgrammNamen$(14)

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

If (ActiveControl.Name = cmdOk.Name) Then
    Call LagerBewBefuellen
ElseIf (ActiveControl.Name = txtLagerBew(0).Name) Then
    If (ActiveControl.index = 0) Then
        Call CheckPznEingabe
    Else
        SendKeys "{TAB}", True
    End If
ElseIf (ActiveControl.Name = cboLagerBew(0).Name) Then
    SendKeys "{TAB}", True
ElseIf (ActiveControl.Name = chkLagerBew(0).Name) Then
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
        .col = 11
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
h$ = InputBox("Lagerstand-Update bis Uhrzeit (HHMM)", "Lagerstand Update", h$)
If (Val(h$) > 0) Then
    BisZeit% = Val(h$)
    With flxLagerBew(0)
        h$ = ""
        For i% = .FixedRows To (.Rows - 1)
            pzn$ = .TextMatrix(i%, 10)
            zeit% = Val(Left$(.TextMatrix(i%, 1), 2) + Mid$(.TextMatrix(i%, 1), 4))
            diff% = Val(.TextMatrix(i%, 7)) - Val(.TextMatrix(i%, 6))
            
            If (zeit% <= BisZeit%) Then
                h$ = h$ + pzn$ + " " + Format(zeit%)
                
                FabsErrf% = ass.IndexSearch(0, pzn, FabsRecno&)
                If (FabsErrf% = 0) Then
                    ass.GetRecord (FabsRecno& + 1)
                    h$ = h$ + " " + Format(ass.poslag, "0")
                    ass.poslag = ass.poslag + diff
                    h$ = h$ + " " + Format(ass.poslag, "0")
                    ass.PutRecord (FabsRecno& + 1)
                    
                    anz = anz + 1
                End If
                h$ = h$ + vbCrLf
            End If
        Next i%
'        MsgBox (h$)
    End With
    Call MsgBox(Str(anz) + " Ersetzungen durchgeführt", vbInformation)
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

If (KeyCode = vbKeyF6) Then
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
Dim TxtHe%, yDiff%, MaxWi%, wi%
Dim sp&
Dim h$, h2$

Call wpara.InitFont(Me)

Width = frmArtStamm.ScaleWidth - (450 * wpara.BildFaktor)
Height = frmArtStamm.ScaleHeight - (450 * wpara.BildFaktor)
Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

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
    
    .Cols = 13
    .Rows = 2
    .FixedRows = 1
    .FormatString = "<Datum|<Zeit|<Name|>|^|^*|>Meng.ALT|>Meng.NEU|^Programm|^Comp|<Personal||"
        
    iAnzZeilen% = (.Height - 95) \ RowHe%
    .Height = RowHe% * iAnzZeilen% + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth("99.99.999")
    .ColWidth(1) = TextWidth("99:999")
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
    .ColWidth(12) = wpara.FrmScrollHeight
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
    For i% = 0 To 13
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
Dim AltDatC$, pzn$, h$, h2$, h3$
    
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
    AltDatC$ = ""
    Anzgefunden! = 0!

    AnfSatz! = satz!
    If (AnfSatz! > Zeiger!) Then
        SuchMax! = Zeiger! + (DateiMax! - AnfSatz!) + 1
    Else
        SuchMax! = Zeiger! - AnfSatz! + 1
    End If
    
    While Not ende%
        .GetRecord (satz! + 1)
        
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
            
            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
                h$ = h$ + ast.kurz
                h$ = h$ + vbTab + ast.meng
                h$ = h$ + vbTab + ast.meh
            Else
                h$ = h$ + vbTab + vbTab
            End If
            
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
'            h$ = h$ + pzn$
            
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
        
'        AltDatC$ = xc$
    Wend

End With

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
ProgrammNamen$(13) = "Shuttle"   '"Shuttle Dienstpgm. "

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
  
If (prog% <= 14) Then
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
            Call MsgBox("Bitte ein gültiges Datum eingeben!", vbCritical)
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
    SendKeys "{TAB}", True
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
Dim i%, j%, k%, ret%, rInd%, Y%, sp%(5), anz%, ind%, AktLief%, Erst%, AnzRetourArtikel%, Handle%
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
    .TypStr = String$(10, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "Zeit"
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    .Titel = "A R T I K E L"
    .TypStr = String$(25, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(3)
    .Titel = ""
    .TypStr = String$(6, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(4)
    .Titel = ""
    .TypStr = String$(5, "X")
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
    .TypStr = String$(5, "X")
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

