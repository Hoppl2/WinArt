VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmArtPflegePara 
   AutoRedraw      =   -1  'True
   Caption         =   "Ausdruck Kundendaten"
   ClientHeight    =   8355
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14805
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   14805
   Begin nlCommandButton.nlCommand nlcmdF5 
      Height          =   495
      Left            =   2160
      TabIndex        =   21
      Top             =   7200
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   873
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF2 
      Height          =   375
      Left            =   2040
      TabIndex        =   20
      Top             =   6480
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   1560
      Picture         =   "ArtPflegePara.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   1800
      Picture         =   "ArtPflegePara.frx":00A9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   2040
      Picture         =   "ArtPflegePara.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picArtPflegePara 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   2775
      Left            =   7560
      ScaleHeight     =   2775
      ScaleWidth      =   7095
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   2160
      Width           =   7095
      Begin VB.TextBox txtArtPflegePara 
         Alignment       =   2  'Zentriert
         Height          =   375
         Index           =   0
         Left            =   480
         TabIndex        =   4
         Text            =   "Text1"
         Top             =   1080
         Width           =   2535
      End
      Begin VB.ComboBox cboArtPflegePara 
         Height          =   315
         Index           =   0
         Left            =   4200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown-Liste
         TabIndex        =   5
         Top             =   960
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.Label lblArtPflegePara 
         BackStyle       =   0  'Transparent
         Caption         =   "Auswahl-Kriterien:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   3
         Top             =   240
         Width           =   3735
      End
   End
   Begin VB.CommandButton cmdF2 
      Caption         =   "&Matchcode-Auswahl (F2)"
      Height          =   450
      Left            =   360
      TabIndex        =   6
      Top             =   6360
      Width           =   1200
   End
   Begin VB.CommandButton cmdF5 
      Caption         =   "&Löschen (F5)"
      Height          =   450
      Left            =   360
      TabIndex        =   7
      Top             =   7200
      Width           =   1200
   End
   Begin VB.ComboBox cboListenAuswahl 
      Height          =   315
      Index           =   0
      Left            =   3960
      Sorted          =   -1  'True
      Style           =   2  'Dropdown-Liste
      TabIndex        =   1
      Top             =   360
      Width           =   975
   End
   Begin VB.Timer tmrStart 
      Interval        =   100
      Left            =   6120
      Top             =   480
   End
   Begin VB.PictureBox picQuittieren 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000018&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   5880
      ScaleHeight     =   465
      ScaleWidth      =   825
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   2160
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2040
      Left            =   5880
      ScaleHeight     =   2010
      ScaleWidth      =   4065
      TabIndex        =   10
      Top             =   5640
      Visible         =   0   'False
      Width           =   4095
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   11
         Top             =   840
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1931
         _Version        =   327681
         Center          =   -1  'True
         BackColor       =   -2147483624
         FullWidth       =   73
         FullHeight      =   73
      End
      Begin VB.Label lblAnimation 
         Alignment       =   2  'Zentriert
         BackColor       =   &H80000018&
         Caption         =   "Aufgabe wird bearbeitet ..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         TabIndex        =   12
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&Starten"
      Default         =   -1  'True
      Height          =   450
      Left            =   2400
      TabIndex        =   8
      Top             =   4920
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3840
      TabIndex        =   9
      Top             =   4920
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxSortierung 
      Height          =   480
      Left            =   5880
      TabIndex        =   13
      Top             =   1440
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   847
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   2640
      TabIndex        =   18
      Top             =   5520
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   3840
      TabIndex        =   19
      Top             =   5520
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin VB.Label lblListenAuswahl 
      Caption         =   "Auswahl Datenpflege-&Liste"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   3360
   End
End
Attribute VB_Name = "frmArtPflegePara"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim HochfahrenAktiv%

Dim WINPFLEG_OP As String
Dim WINPFLEG_APO As String
'Dim OUTPFLEG_OP As String
'Dim OUTPFLEG_APO As String

Dim EditAktiv%

Dim iEditModus%

Dim MaxListenNr%

Dim AktIndex%

Dim OkAktiv%

Dim OrgAuswahlPara$(41)

Private Const DefErrModul = "ARTPFLEGEPARA.FRM"

Private Sub cboArtPflegePara_Change(index As Integer)
'Beep
End Sub

Private Sub cboArtPflegePara_Click(index As Integer)
'Beep
End Sub

Private Sub cboArtPflegePara_DropDown(index As Integer)
'Beep
End Sub

Private Sub cboArtPflegePara_KeyPress(index As Integer, KeyAscii As Integer)
'Beep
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

AuswahlPara$(1) = ""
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
Dim i%, sp%, lInd%, WertInd%, OrgAktIndex%, SollFeldTyp%
Dim l&
Dim h$, h2$

'Debug.Print "cmdOk" + Str$(AktIndex%)

sp% = AktIndex Mod 6
If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    If ((sp% = 3) Or (sp% = 5)) And (cboArtPflegePara(0).Visible = False) Then
        h$ = Trim(txtArtPflegePara(AktIndex))
        AuswahlPara$(AktIndex) = "<WERT>" + h$
    End If
    
    EditAktiv% = 0
    For i% = 0 To 41
        If (AuswahlPara$(i%) <> OrgAuswahlPara$(i%)) Then
            EditAktiv% = True
            Exit For
        End If
    Next i%
    
    AktListenName$ = ""
    AktListenNr% = 0
    If (cboListenAuswahl(0).ListIndex = 0) Then
        EditAktiv% = True
    Else
        h$ = cboListenAuswahl(0).text
        AktListenName$ = Trim(Left$(h$, 100))
        AktListenNr% = Val(Right$(h$, 5))
    End If
    
    If (EditAktiv%) Then
        Call SpeicherListenDefinition
    End If
    If (AktListenNr% > 0) Then
        h$ = ActProgram.ListenDatei + Format(AktListenNr%, "000")
        l& = WritePrivateProfileString("LetzteAktionen", h$, Format$(Now, "DD.MM.YYYY HH:MM"), CurDir + "\SysManag.ini")
    End If
    FortschrittModus% = 0
    frmFortschritt3.Show 1
    Unload Me
ElseIf (cboArtPflegePara(0).Visible) Then
    OkAktiv% = True
    cboArtPflegePara(0).Visible = False
ElseIf (ActiveControl.Name = txtArtPflegePara(0).Name) Then
    With txtArtPflegePara(AktIndex)
        h$ = Trim(.text)
        If (h$ = "") Then
            With cboArtPflegePara(0)
                .Clear
                .AddItem Space$(100) + Str$(0)
                If (sp% = 3) Or (sp% = 5) Then
                    lInd% = HoleParaIndex%((AktIndex \ 6) * 6 + 1)
                    SollFeldTyp% = ActProgram.FeldTyp(lInd%)
                    For i% = 1 To ActProgram.AnzAuswahlFelder
                        If (ActProgram.FeldTyp(i%) = SollFeldTyp%) Then
                            h2$ = ActProgram.FeldName$(i%)
                            If (h2$ <> "") Then
                                .AddItem h2$ + Space$(50) + Str$(i%)
                            End If
                        End If
                    Next i%
                End If
                
                .TabIndex = txtArtPflegePara(AktIndex).TabIndex + 1
                txtArtPflegePara(AktIndex + 1).TabIndex = .TabIndex + 1
                
                lInd% = 1
                .ListIndex = lInd%
                
'                For i% = 0 To (.ListCount - 1)
'                    .List(i%) = Space$(2) + .List(i%)
'                Next i%
            
                .Left = txtArtPflegePara(AktIndex).Left
                .Top = txtArtPflegePara(AktIndex).Top
                .Width = txtArtPflegePara(AktIndex).Width
                .Visible = True
                .SetFocus

                Call ArtPflegeParaRefresh
            End With
            .Visible = False
        Else
            AuswahlPara$(AktIndex) = "<WERT>" + h$
            
            If (AktIndex Mod 6 = 5) Then
                txtArtPflegePara(AktIndex + 1).Visible = True
            End If
            
            txtArtPflegePara(AktIndex + 1).SetFocus
        End If
    End With
Else
    MySendKeys "{TAB}", True
End If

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
Dim sErg$, pzn$
Dim PoolRec2 As Recordset

If (cmdF2.Visible) Or (nlcmdF2.Visible) Then
    sErg$ = Matchcode(0, "", "", False, True, True)
    If (sErg$ <> "") Then
        pzn$ = sErg$
        SQLStr$ = "SELECT * FROM ArtPool WHERE Pzn=" + SqlPzn(pzn$, 0)
        Set PoolRec = PoolDB.OpenRecordset(SQLStr$)
        If (PoolRec.EOF) Then
            Set PoolRec2 = PoolDB.OpenRecordset("ArtPool", dbOpenTable)
            PoolRec2.index = "Unique"
        
            PoolRec2.AddNew
            PoolRec2!pzn = Val(pzn$)
            PoolRec2.Update
        End If
    End If
                
    With frmAction.flxarbeit(0)
        .ColWidth(3) = .ColWidth(3) + .ColWidth(0)
        .ColWidth(0) = 0
    End With
    
    ProgrammTyp = 2
    Call frmAction.PoolPflegeListe
    Unload Me
End If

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
Dim k%, ind%, iListenNr%
Dim l&
Dim sSection$, sKey$, h$

With cboListenAuswahl(0)
    If (.Visible) Then
        ind% = .ListIndex
        If (ind% > 0) Then
            iListenNr% = Val(Right$(.text, 5))
            If (iListenNr% > 300) Then
                h$ = Trim(Left$(.text, Len(.text) - 5))
                If (MessageBox("Liste '" + h$ + "' löschen ?", vbYesNo Or vbDefaultButton2 Or vbQuestion) = vbYes) Then
                    sSection$ = Format(iListenNr% - 300, "000")
                    
                    l& = WritePrivateProfileString(sSection$, "Name", "", WINPFLEG_APO)
                    
                    For k% = 1 To 7
                        sKey$ = "Feld" + Format(k%, "00")
                        l& = WritePrivateProfileString(sSection$, sKey$, "", WINPFLEG_APO)
                    Next k%
                    
                    .RemoveItem ind%
                    .ListIndex = 0
                End If
            End If
        End If
    End If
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

If (para.Newline) Then
    If (KeyCode = vbKeyF2) Then
        nlcmdF2.Value = True
    ElseIf (KeyCode = vbKeyF5) Then
        nlcmdF5.Value = True
    End If
Else
    If (KeyCode = vbKeyF2) Then
        cmdF2.Value = True
    ElseIf (KeyCode = vbKeyF5) Then
        cmdF5.Value = True
    End If
End If

Call DefErrPop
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
'    If (iEditModus% <> 1) Then
'        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
'        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> 4) Or (Chr$(KeyAscii) <> ".")) Then
'            Beep
'            KeyAscii = 0
'        End If
'    End If
''ElseIf (KeyAscii = vbKeySpace) Then
''    Call ToggleBlattZeile
''ElseIf (KeyAscii = Asc("<")) Then
''    cmdChange(0).Value = True
''ElseIf (KeyAscii = Asc(">")) Then
''    cmdChange(1).Value = True
'End If
'
'Call DefErrPop
'End Sub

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
Dim i%, j%, k%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, iTop%, yDiff%, wi%, MaxWi%, X%, iNr%, ab%
Dim iAdd%, iAdd2%
Dim sp&, l&
Dim h$, h2$, ListenName$, sIniDatei$
Dim c As Control

HochfahrenAktiv% = True

For i% = 1 To 41
    AuswahlPara$(i%) = ""

    Load txtArtPflegePara(i%)
    txtArtPflegePara(i%).TabIndex = txtArtPflegePara(i% - 1).TabIndex + 1
Next i%

Call wpara.InitFont(Me)

Call InitAnimation

WINPFLEG_OP = CurDir + "\" + ActProgram.ListenDatei + ".op"
WINPFLEG_APO = CurDir + "\" + ActProgram.ListenDatei + ".apo"
'OUTPFLEG_OP = CurDir + "\" + ActProgram.AusgabeDatei + ".op"
'OUTPFLEG_APO = CurDir + "\" + ActProgram.AusgabeDatei + ".apo"

Caption = "Parameter " + ActProgram.Kennung

'yDiff% = (cboArtPflegePara(0).Height - lblArtPflegePara(0).Height) / 2

txtArtPflegePara(0).Width = TextWidth(String(12, "X"))
txtArtPflegePara(1).Width = TextWidth(String(27, "X"))
txtArtPflegePara(2).Width = TextWidth(String(7, "X"))
txtArtPflegePara(3).Width = TextWidth(String(27, "X"))
txtArtPflegePara(4).Width = TextWidth(String(12, "X"))
txtArtPflegePara(5).Width = TextWidth(String(27, "X"))
For i% = 6 To 41
    txtArtPflegePara(i%).Width = txtArtPflegePara(i% - 6).Width
Next i%

For i% = 0 To 41
    With txtArtPflegePara(i%)
        .text = ""
        .Visible = False ' True
    End With
Next i%

'''''''''''''''''''''
With lblListenAuswahl(0)
    .Top = wpara.TitelY
    .Left = wpara.LinksX
End With

With cboListenAuswahl(0)
    .Top = lblListenAuswahl(0).Top - yDiff%
    .Left = lblListenAuswahl(0).Left + lblListenAuswahl(0).Width + 30
    .Width = TextWidth(String(30, "X"))
End With


'''''''''''''''''''''

With lblArtPflegePara
    .Top = wpara.TitelY
    .Left = wpara.LinksX
End With
With txtArtPflegePara(0)
    .Top = lblArtPflegePara.Top + lblArtPflegePara.Height + 210
    .Left = 2 * wpara.LinksX
End With
For i% = 1 To 5
    With txtArtPflegePara(i%)
        .Top = txtArtPflegePara(0).Top
        .Left = txtArtPflegePara(i% - 1).Left + txtArtPflegePara(i% - 1).Width + 150
    End With
Next i%

For j% = 1 To 6
    k% = (j% * 6)
    iTop% = txtArtPflegePara(k% - 1).Top + txtArtPflegePara(k% - 1).Height + 300
    For i% = 0 To 5
        With txtArtPflegePara(k%)
            .Top = iTop%
            .Left = txtArtPflegePara(k% - 6).Left
        End With
        k% = k% + 1
    Next i%
Next j%

'With fmeArtPflegePara
'    .Top = cboListenAuswahl(0).Top + cboListenAuswahl(0).Height + 210
'    .Left = wpara.LinksX
'    .Width = txtArtPflegePara(41).Left + txtArtPflegePara(41).Width + 2 * wpara.LinksX
'    .Height = txtArtPflegePara(41).Top + txtArtPflegePara(41).Height + 450
'End With
With picArtPflegePara
    If (para.Newline) Then
        .BackColor = wpara.nlRoundRectColor  ' vbWhite
    Else
        .BackColor = Me.BackColor
    End If
    .Top = cboListenAuswahl(0).Top + cboListenAuswahl(0).Height + 210
    .Left = wpara.LinksX
    .Width = txtArtPflegePara(41).Left + txtArtPflegePara(41).Width + 2 * wpara.LinksX
    .Height = txtArtPflegePara(41).Top + txtArtPflegePara(41).Height + 450
    RoundRect Me.hdc, (.Left - iAdd) / Screen.TwipsPerPixelX, (.Top - iAdd) / Screen.TwipsPerPixelY, (.Left + .Width + iAdd) / Screen.TwipsPerPixelX, (.Top + .Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
End With

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)

With cboListenAuswahl(0)
    .Clear
    ListenName$ = "  (Neue Liste)"
    MaxWi% = TextWidth(ListenName$)
    ListenName$ = ListenName$ + Space$(100) + Str$(9999)
    .AddItem ListenName$

    MaxListenNr% = 300
    For j% = 0 To 1
        If (j% = 0) Then
            sIniDatei$ = WINPFLEG_OP
            ab% = 0
        Else
            sIniDatei$ = WINPFLEG_APO
            ab% = 300
        End If
        For i% = 1 To 256
            h$ = Space$(100)
            l& = GetPrivateProfileString(Format(i%, "000"), "Name", h$, h$, 101, sIniDatei$)
            h$ = Trim$(Left$(h$, l&))
            If (h$ <> "") Then
                iNr% = i% + ab%
                If (j% = 1) Then
                    MaxListenNr% = iNr%
                End If

                ListenName$ = h$

                wi% = TextWidth(ListenName$)
                If (wi% >= MaxWi%) Then
                    MaxWi% = wi%
                End If

                ListenName$ = ListenName$ + Space$(100) + Str$(iNr%)
                .AddItem ListenName$
            End If
        Next i
    Next j%

    .ListIndex = 0

    .Width = MaxWi% + wpara.FrmScrollHeight + 300   ' 450
End With

With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
'    .Top = fmeArtPflegePara.Top + fmeArtPflegePara.Height + 450
'    .Left = fmeArtPflegePara.Left + fmeArtPflegePara.Width - .Width
    .Top = picArtPflegePara.Top + picArtPflegePara.Height + 450
    .Left = picArtPflegePara.Left + picArtPflegePara.Width - .Width
End With
With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = cmdEsc.Left - .Width - 150
End With

With cmdF2
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
'    .Left = fmeArtPflegePara.Left
    .Left = picArtPflegePara.Left
    .Visible = (PoolAktiv)
End With
With cmdF5
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    If (PoolAktiv) Then
        .Left = cmdF2.Left + cmdF2.Width + 150
    Else
        .Left = cmdF2.Left
    End If
End With


'Me.Width = fmeArtPflegePara.Left + fmeArtPflegePara.Width + 2 * wpara.LinksX
Me.Width = picArtPflegePara.Left + picArtPflegePara.Width + 2 * wpara.LinksX
Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

'cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
'cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    With picArtPflegePara
        .Left = .Left + iAdd
        .Top = .Top + iAdd
    End With
    
    cmdOk.Top = cmdOk.Top + 2 * iAdd
    cmdEsc.Top = cmdEsc.Top + 2 * iAdd
    cmdF2.Top = cmdF2.Top + 2 * iAdd
    cmdF5.Top = cmdF5.Top + 2 * iAdd
    
    Width = Width + 2 * iAdd
    Height = Height + 2 * iAdd

    lblListenAuswahl(0).Top = lblListenAuswahl(0).Top + iAdd2
    cboListenAuswahl(0).Top = cboListenAuswahl(0).Top + iAdd2
    picArtPflegePara.Top = picArtPflegePara.Top + iAdd2
    cmdOk.Top = cmdOk.Top + iAdd2
    cmdEsc.Top = cmdEsc.Top + iAdd2
    cmdF2.Top = cmdF2.Top + iAdd2
    cmdF5.Top = cmdF5.Top + iAdd2
    
    Height = Height + iAdd2

    With nlcmdEsc
        .Init
        .Left = picArtPflegePara.Left + picArtPflegePara.Width - .Width
        .Top = picArtPflegePara.Top + picArtPflegePara.Height + iAdd + 600 * wpara.FaktorY
        .Caption = cmdEsc.Caption
        .TabIndex = cmdEsc.TabIndex
        .Enabled = cmdEsc.Enabled
        .Default = cmdEsc.Default
        .Cancel = cmdEsc.Cancel
        .Visible = True
    End With
    cmdEsc.Visible = False

    With nlcmdOk
        .Init
        .Left = nlcmdEsc.Left - .Width - 150
        .Top = nlcmdEsc.Top
        .Caption = cmdOk.Caption
        .TabIndex = cmdOk.TabIndex
        .Enabled = cmdOk.Enabled
        .Default = cmdOk.Default
        .Cancel = cmdOk.Cancel
        .Visible = True
    End With
    cmdOk.Visible = False

    With nlcmdF2
        .Init
        .Left = cmdF2.Left
        .Top = nlcmdOk.Top
        .Caption = cmdF2.Caption
        .TabIndex = cmdF2.TabIndex
        .Enabled = cmdF2.Enabled
        .Visible = (PoolAktiv)
        .AutoSize = True
    End With
    cmdF2.Visible = False

    With nlcmdF5
        .Init
        If (PoolAktiv) Then
            .Left = nlcmdF2.Left + nlcmdF2.Width + 150
        Else
            .Left = cmdF2.Left
        End If
        .Left = cmdF2.Left
        .Top = nlcmdOk.Top
        .Caption = cmdF5.Caption
        .TabIndex = cmdF5.TabIndex
        .Enabled = cmdF5.Enabled
        .Visible = True
        .AutoSize = True
    End With
    cmdF5.Visible = False

    Me.Width = picArtPflegePara.Left + picArtPflegePara.Width + 600 * wpara.FaktorX
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + iAdd2

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
    With picArtPflegePara
        RoundRect hdc, (.Left - iAdd) / Screen.TwipsPerPixelX, (.Top - iAdd) / Screen.TwipsPerPixelY, (.Left + .Width + iAdd) / Screen.TwipsPerPixelX, (.Top + .Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
    End With
    
On Error Resume Next
For Each c In Controls
    If (c.Tag <> "0") Then
        If (TypeOf c Is Label) Then
            c.BackStyle = 0 'duchsichtig
        ElseIf (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
            If (TypeOf c Is ComboBox) Then
'                Call wpara.ControlBorderless(c)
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
        ElseIf (TypeOf c Is CheckBox) Then
            c.Height = 0
            c.Width = c.Height
        End If
    End If
Next
On Error GoTo DefErr

'    Me.Left = ProjektForm.Left + (ProjektForm.Width - Me.Width) / 2
'    Me.Top = ProjektForm.Top + (ProjektForm.Height - Me.Height) / 2
Else
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
    nlcmdF2.Visible = False
    nlcmdF5.Visible = False
End If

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
Dim i%

If (HochfahrenAktiv%) And (Me.Visible) Then
    AktIndex = 0
    txtArtPflegePara(AktIndex).text = "oder" + Space$(50) + Str$(2)
    AuswahlPara$(0) = Format(PARA_Oder, "0")
    For i% = 1 To 5
        txtArtPflegePara(AktIndex + i%).Visible = True
    Next i%
        
    For i% = 0 To 41
        OrgAuswahlPara$(i%) = ""
    Next i%

    If (AktListenName$ <> "") Then
        With cboListenAuswahl(0)
            For i% = 0 To (.ListCount - 1)
                If (Trim(Left$(.List(i%), 100)) = AktListenName$) Then
                    .ListIndex = i%
                    Exit For
                End If
            Next i%
        End With
    End If

'    txtArtPflegePara(AktIndex + 1).SetFocus
    
'    With txtArtPflegePara(0)
'        .Visible = True
'        .SetFocus
'    End With
    HochfahrenAktiv% = 0
End If

If (para.Newline) And (Me.Visible) Then
    CurrentX = wpara.NlFlexBackY
    CurrentY = (wpara.NlCaptionY - TextHeight(Caption)) / 2
    ForeColor = vbBlack
    Me.Print Caption
End If

Call ArtPflegeParaRefresh

Call DefErrPop
End Sub

Private Sub tmrStart_Timer()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tmrStart_Timer")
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
Dim i%, ind%, SollListenNr%, iListenNr%

tmrStart.Enabled = False
If (AufrufsListe$ <> "") Then
    SollListenNr% = Val(AufrufsListe$)
    AufrufsListe$ = ""
    ind% = 0
    With cboListenAuswahl(0)
        For i% = 1 To .ListCount
            iListenNr% = Val(Right$(.List(i% - 1), 5))
            If (iListenNr% = SollListenNr%) Then
                ind% = i% - 1
                Exit For
            End If
        Next i%
    End With
    If (ind% > 0) Then
        cboListenAuswahl(0).ListIndex = ind%
        cmdOk.SetFocus
        cmdOk.Value = True
    End If
End If

Call DefErrPop
End Sub

Function ConvertWg$(wagr$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ConvertWg$")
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
Dim ind%, iVon%, iBis%
Dim ret$, x2$, x3$, xVon$

Do
    ind% = InStr(wagr$, " ")
    If (ind% > 0) Then
        wagr$ = Left$(wagr$, ind% - 1) + Mid$(wagr$, ind% + 1)
    Else
        Exit Do
    End If
Loop

If (Right$(wagr$, 1) <> ",") Then
    wagr$ = wagr$ + ","
End If

ret$ = ""
While (Len(wagr$) <> 0)
    x3$ = Left$(wagr$, 1)
    wagr$ = Mid$(wagr$, 2)
    If (InStr("0123456789", x3$) = 0) Then
        If (x3$ = "-") Then
            If (Len(x2$) = 1) Then
                x2$ = x2$ + "0"
            End If
            xVon$ = x2$
            x2$ = ""
        Else
            If (xVon$ <> "") Then
                If (Len(x2$) = 1) Then
                    x2$ = x2$ + "9"
                End If
                iBis% = Val(x2$)
                If (iBis% = 0) Then
                    iBis% = 99
                End If
                For iVon% = Val(xVon$) To iBis%
                    ret$ = ret$ + "," + Right$(Str$(iVon%), 2)
                    If (Len(ret$) > 252) Then
                        iVon% = iBis%
                    End If
                Next iVon%
            Else
                If (Len(x2$) = 1) Then
                    iVon% = Val(x2$) * 10
                    iBis% = iVon% + 9
                    For iVon% = iVon% To iBis%
                        ret$ = ret$ + "," + Right$(Str$(iVon%), 2)
                    Next iVon%
                Else
                    ret$ = ret$ + "," + x2$
                End If
            End If
            xVon$ = "": x2$ = ""
        End If
    Else
        x2$ = x2$ + x3$
    End If
Wend

ConvertWg$ = Mid$(ret$, 2)

Call DefErrPop
End Function

Function ConvertBereich$(bereich$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ConvertBereich$")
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
Dim ind%, iVon%, iBis%
Dim ret$, x2$, x3$, xVon$

Do
    ind% = InStr(bereich$, " ")
    If (ind% > 0) Then
        bereich$ = Left$(bereich$, ind% - 1) + Mid$(bereich$, ind% + 1)
    Else
        Exit Do
    End If
Loop

If (Right$(bereich$, 1) <> ",") Then
    bereich$ = bereich$ + ","
End If

ret$ = ""
While (Len(bereich$) <> 0)
    x3$ = Left$(bereich$, 1)
    bereich$ = Mid$(bereich$, 2)
    If (InStr("0123456789", x3$) = 0) Then
        If (x3$ = "-") Then
'            If (Len(x2$) = 1) Then
'                x2$ = x2$ + "0"
'            End If
            xVon$ = x2$
            x2$ = ""
        Else
            If (xVon$ <> "") Then
'                If (Len(x2$) = 1) Then
'                    x2$ = x2$ + "9"
'                End If
                iBis% = Val(x2$)
                If (iBis% = 0) Then
                    iBis% = 99
                End If
                For iVon% = Val(xVon$) To iBis%
                    ret$ = ret$ + "," + Right$(Str$(iVon%), 2)
                    If (Len(ret$) > 252) Then
                        iVon% = iBis%
                    End If
                Next iVon%
            Else
'                If (Len(x2$) = 1) Then
'                    iVon% = Val(x2$) * 10
'                    iBis% = iVon% + 9
'                    For iVon% = iVon% To iBis%
'                        ret$ = ret$ + "," + Right$(Str$(iVon%), 2)
'                    Next iVon%
'                Else
                    ret$ = ret$ + "," + x2$
'                End If
            End If
            xVon$ = "": x2$ = ""
        End If
    Else
        x2$ = x2$ + x3$
    End If
Wend

ConvertBereich$ = Mid$(ret$, 2)

Call DefErrPop
End Function

Sub InitAnimation()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitAnimation")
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

With lblAnimation
    .Left = wpara.LinksX
    .Top = wpara.TitelY
    .Width = TextWidth("Parameter werden eingelesen ...") + 300
    .Height = TextHeight("Äg") + 150
End With

With aniAnimation
    .Left = lblAnimation.Left + (lblAnimation.Width - .Width) / 2
    .Top = lblAnimation.Top + lblAnimation.Height + 90
End With

With picAnimationBack
    .Width = lblAnimation.Width + 2 * wpara.LinksX
    .Height = aniAnimation.Top + aniAnimation.Height + 90
End With

Call DefErrPop
End Sub

Sub AnzeigeKommentar()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AnzeigeKommentar")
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
Dim i%, wi%, MaxWi%, ind%, sperren%, spBreite%(3), AnzR%
Dim lNr&
Dim h$, h2$

'h$ = ""
'With flxListArt
'    ind% = Val(.TextMatrix(.row, 0))
'    If (ind% = 10) Then
'        h$ = "mehrere Warengruppen mit Komma trennen (zB: 1-3,5,6)"
'    ElseIf (ind% = 13) Then
'        h$ = "mehrere Hersteller mit Komma trennen"
'    ElseIf (ind% = 17) Then
'        h$ = "mehrere Lagercodes mit Komma trennen"
'    ElseIf (ind% = 24) Then
'        h$ = "mehrere Artikel-Gruppen mit Komma trennen"
'    ElseIf (ind% = 39) Then
'        h$ = "mehrere Preiskalk-Schemata mit Komma trennen"
'    End If
'End With
'
'If (h$ <> "") Then
'    With picQuittieren
'        .Visible = False
'        .Font.Name = wpara.FontName(0)
'        .Font.Size = wpara.FontSize(0)
'        .Width = flxListArt.Width
'        .Height = flxListArt.Height
'        .Cls
'        .CurrentY = 90
'        MaxWi% = 0
'
'        .CurrentX = 90
'        picQuittieren.Print h$
'
'        .Width = TextWidth(h$) + 450
'        .Height = .CurrentY + 150
'
'        .Left = flxListArt.Left + flxListArt.Width - .Width
'        .Top = flxListArt.Top + (flxListArt.row - flxListArt.TopRow + 1 + 1) * flxListArt.RowHeight(0) + 90
'
'        .Visible = True
'    End With
'End If

Call DefErrPop
End Sub

Sub HoleListenDefinition(ListenNr%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleListenDefinition")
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
Dim i%, j%, ind%, iVal%, iListenNr%
Dim l&
Dim h$, h2$, sKey$, sSection$, IniName$
    
iListenNr% = ListenNr%
If (ListenNr% <= 100) Then
    IniName$ = WINPFLEG_OP
Else
    IniName$ = WINPFLEG_APO
    iListenNr% = iListenNr% - 300
End If

sSection$ = Format(iListenNr%, "000")

h$ = Space$(100)
l& = GetPrivateProfileString(sSection$, "Name", h$, h$, 101, IniName$)
h$ = Trim$(Left$(h$, l&))
AktListenName$ = h$

For i% = 1 To 7
    h$ = Space$(100)
    sKey$ = "Feld" + Format(i%, "00")
    l& = GetPrivateProfileString(sSection$, sKey$, h$, h$, 101, IniName$)
    If (Trim(h$) = "") Then
        Exit For
    End If

    ind% = InStr(h$, ";")
    If (ind% = 0) Then
        Exit For
    End If
    
    If (Right$(h$, 1) <> ",") Then
        h$ = h$ + ";"
    End If
    
    For j% = 0 To 5
        ind% = InStr(h$, ";")
        If (ind% = 0) Then
            Exit For
        End If
    
        AuswahlPara$((i% - 1) * 6 + j%) = Left$(h$, ind% - 1)
        h$ = Mid$(h$, ind% + 1)
    Next j%
Next i%

Call DefErrPop
End Sub

Sub SpeicherListenDefinition()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherListenDefinition")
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
Dim i%, j%, k%, wi%, MaxWi%, ind%, sperren%, spBreite%(3), AnzR%, ret%
Dim iListenNr%, TuEs%
Dim lNr&, l&
Dim h$, h2$, sSection$, sKey$

Do
    h$ = Trim(MyInputBox("Name der Datenpflege-Liste:", "Datenpflege-Liste", AktListenName$))
    If (h$ = "") Then
        Call DefErrPop: Exit Sub
    End If

    If (UCase(h$) <> UCase(AktListenName$)) Then
        With cboListenAuswahl(0)
            For i% = 1 To .ListCount
                h2$ = UCase(.List(i% - 1))
                h2$ = Trim(Left$(h2$, Len(h2$) - 5))
                If (h2$ = UCase(h$)) Then
                    iListenNr% = Val(Right$(.List(i% - 1), 5))
                    If (iListenNr% <= 100) Then
                        Call MessageBox("Problem: Liste '" + h$ + "' darf NICHT verändert werden!", vbInformation)
                        Call DefErrPop: Exit Sub
                    Else
                        ret% = MessageBox("Liste '" + h$ + "' bereits vorhanden!" + vbCr + "Überschreiben ?", vbYesNo Or vbDefaultButton2 Or vbQuestion)
                        If (ret% = vbYes) Then
                            AktListenNr% = iListenNr%
                            AktListenName$ = h$
                            Exit For
                        Else
                            Call DefErrPop: Exit Sub
                        End If
                    End If
                End If
            Next i%
        End With
    End If

    If (AktListenNr% > 0) And (AktListenNr% <= 100) And (UCase(h$) = UCase(AktListenName$)) Then
        Call MessageBox("Problem: Liste '" + h$ + "' darf NICHT verändert werden!", vbInformation)
    Else
        Exit Do
    End If
Loop
If (AktListenNr% = 0) Or (UCase(h$) <> UCase(AktListenName$)) Then
    MaxListenNr% = MaxListenNr% + 1
    AktListenNr% = MaxListenNr%
End If

sSection$ = Format(AktListenNr% - 300, "000")

AktListenName$ = h$
l& = WritePrivateProfileString(sSection$, "Name", AktListenName$, WINPFLEG_APO)

For k% = 1 To 7
    j% = (k% - 1) * 6
            
    If (Val(AuswahlPara$(j%)) = 0) Then
        Exit For
    End If
    
    h$ = ""
    For i% = 0 To 5
        h$ = h$ + AuswahlPara$(j% + i%) + ";"
    Next i%
            
    sKey$ = "Feld" + Format(k%, "00")
    l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
Next k%

h$ = ""
Do
    If (k% > 7) Then
        Exit Do
    End If

    sKey$ = "Feld" + Format(k%, "00")
    l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
    k% = k% + 1
Loop

Call DefErrPop
End Sub

Private Sub cboListenAuswahl_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboListenAuswahl_Click")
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
Dim i%, j%, k%, ind%
Dim h$

With cboListenAuswahl(0)
    If (.Visible) Then
        ind% = .ListIndex

        For i% = 0 To 41
            AuswahlPara$(i%) = ""
            With txtArtPflegePara(i%)
                .text = ""
                .Visible = False ' True
            End With
        Next i%

        If (ind% = 0) Then
            AktIndex = 0
            txtArtPflegePara(AktIndex).text = "oder" + Space$(50) + Str$(2)
            AuswahlPara$(0) = Format(PARA_Oder, "0")
            For i% = 1 To 5
                txtArtPflegePara(AktIndex + i%).Visible = True
            Next i%
'            txtArtPflegePara(AktIndex + 1).SetFocus
        Else
            AktListenNr% = Val(Right$(.text, 5))
            Call HoleListenDefinition(AktListenNr%)
        End If

        For i% = 0 To 41
            OrgAuswahlPara$(i%) = AuswahlPara$(i%)
        Next i%

        For i% = 0 To 6
            j% = (i% * 6)
            If (AuswahlPara$(j%) = "") Then
                Exit For
            End If
            
            For k% = 0 To 5
                txtArtPflegePara(j% + k%).Visible = True
            Next k%
            
            For k% = 0 To 5
                ind% = HoleParaIndex(j% + k%)
                If (ind% = 0) Or (ind% >= 100) Then
                    h$ = HoleParaWert$(j% + k%)
                ElseIf (ind% < 100) Then
                    h$ = ActProgram.FeldName$(ind%)
                End If
                
                txtArtPflegePara(j% + k%).text = h$
            Next k%
        Next i%
        Call ArtPflegeParaRefresh

        txtArtPflegePara(0).Visible = False
    End If
End With

Call DefErrPop
End Sub

Private Sub txtArtPflegePara_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtArtPflegePara_Click")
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

'If (cboArtPflegePara(0).Visible) Then
'    cboArtPflegePara(0).Visible = False
'    txtArtPflegePara(AktIndex).Visible = True
'End If

Call DefErrPop
End Sub

Private Sub txtArtPflegePara_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtArtPflegePara_GotFocus")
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
Dim i%, sp%, lInd%, SollInd%, FeldTyp%
Dim txt$, h$

AktIndex% = index
With txtArtPflegePara(index)
    .SelStart = 0
    .SelLength = Len(.text)
    
'    txt$ = Trim(.text)
    
    sp% = index Mod 6
    
    lInd% = HoleParaIndex%((AktIndex \ 6) * 6 + 1)
    FeldTyp% = ActProgram.FeldTyp(lInd%)
    
    If ((sp% = 3) Or (sp% = 5)) And (HoleParaIndex%(AktIndex) = 0) Then
    Else
        With cboArtPflegePara(0)
            .Clear
            If (sp% = 0) Then
                .AddItem Space$(100) + Str$(0)
                .AddItem "und" + Space$(50) + Str$(PARA_Und)
                .AddItem "oder" + Space$(50) + Str$(PARA_Oder)
                .AddItem "und nicht" + Space$(50) + Str$(PARA_UndNicht)
            ElseIf (sp% = 2) Then
                .AddItem "<" + Space$(50) + Str$(PARA_Kleiner)
                .AddItem "<=" + Space$(50) + Str$(PARA_KleinerGleich)
                .AddItem "=" + Space$(50) + Str$(PARA_Gleich)
                .AddItem ">=" + Space$(50) + Str$(PARA_GrösserGleich)
                .AddItem ">" + Space$(50) + Str$(PARA_Grösser)
            ElseIf (sp% = 4) Then
                .AddItem "" + Space$(50) + Str$(0)
                If (FeldTyp% = 3) Then 'Datum
                    .AddItem "+  (Tage)" + Space$(50) + Str$(PARA_PlusTage)
                    .AddItem "+  (Monate)" + Space$(50) + Str$(PARA_PlusMonate)
                    .AddItem "+  (Jahre)" + Space$(50) + Str$(PARA_PlusJahre)
                    .AddItem "-  (Tage)" + Space$(50) + Str$(PARA_MinusTage)
                    .AddItem "-  (Monate)" + Space$(50) + Str$(PARA_MinusMonate)
                    .AddItem "-  (Jahre)" + Space$(50) + Str$(PARA_MinusJahre)
                Else
                    .AddItem "+" + Space$(50) + Str$(PARA_Plus)
                    .AddItem "-" + Space$(50) + Str$(PARA_Minus)
                    .AddItem "*" + Space$(50) + Str$(PARA_Mal)
                    .AddItem "/" + Space$(50) + Str$(PARA_Dividiert)
                End If
            Else
                If (sp% <> 1) Then
                    .AddItem Space$(100) + Str$(0)
                End If
                For i% = 1 To ActProgram.AnzAuswahlFelder
                    h$ = ActProgram.FeldName$(i%)
                    If (h$ <> "") Then
                        .AddItem h$ + Space$(50) + Str$(i%)
                    End If
                Next i%
            End If
            
            .TabIndex = txtArtPflegePara(AktIndex).TabIndex '+ 1
            txtArtPflegePara(AktIndex + 1).TabIndex = .TabIndex + 1
                
            lInd% = -1
'            If (sp% > 0) Then
                SollInd% = HoleParaIndex%(AktIndex)
                For i% = 0 To (.ListCount - 1)
                    If (Val(Right(.List(i%), 3)) = SollInd%) Then
                        lInd% = i%
                        Exit For
                    End If
                Next i%
                If (lInd% = -1) Then
                    If (sp% = 0) Then
                    ElseIf (sp% = 1) Then
                        lInd% = 0   '4
                    Else
                        lInd% = 0
                    End If
                End If
'            End If
            .ListIndex = lInd%
            
'            For i% = 0 To (.ListCount - 1)
'                .List(i%) = Space$(2) + .List(i%)
'            Next i%
            
            .Left = txtArtPflegePara(index).Left
            .Top = txtArtPflegePara(index).Top
            .Width = txtArtPflegePara(index).Width
            .Visible = True
            .SetFocus

            Call ArtPflegeParaRefresh
        End With
        .Visible = False
    End If
    
'    If (txt$ = "") Then
'    End If
End With

iEditModus% = 1

Call DefErrPop
End Sub

Private Sub cboArtPflegePara_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboArtPflegePara_LostFocus")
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
Dim i%, sp%
Dim h$

'Debug.Print "cbo Lost" + Str$(AktIndex%)

With cboArtPflegePara(0)
    .Visible = False
'    .TabIndex = 100
    h$ = Trim(.text)
End With

For i% = 0 To 41
    txtArtPflegePara(i%).TabIndex = i% + 2
Next i%

AuswahlPara$(AktIndex) = Format(Val(Right$(h$, 3)), "0")

i% = Len(h$) - 3
If (i% > 0) Then
    h$ = Trim(Left$(h$, Len(h$) - 3))
Else
    h$ = ""
End If
With txtArtPflegePara(AktIndex)
    .text = h$
    .Visible = True
End With

If (OkAktiv%) Then
    sp% = AktIndex Mod 6
    If (sp% = 0) Then
        If (Trim(txtArtPflegePara(AktIndex).text) <> "") Then
            For i% = 0 To 5
                txtArtPflegePara(AktIndex + i%).Visible = True
            Next i%
            txtArtPflegePara(AktIndex + 1).SetFocus
        Else
            txtArtPflegePara(AktIndex).Visible = False
            If (para.Newline) Then
                nlcmdOk.SetFocus
            Else
                cmdOk.SetFocus
            End If
        End If
    ElseIf (AktIndex Mod 6 = 4) Then
        If (Trim(txtArtPflegePara(AktIndex).text) <> "") Then
            txtArtPflegePara(AktIndex + 1).SetFocus
        Else
            txtArtPflegePara(AktIndex + 2).Visible = True
            txtArtPflegePara(AktIndex + 2).SetFocus
        End If
    ElseIf (sp% = 3) Or (sp% = 5) Then
        If (Trim(txtArtPflegePara(AktIndex).text) <> "") Then
            txtArtPflegePara(AktIndex + 1).Visible = True
            txtArtPflegePara(AktIndex + 1).SetFocus
        Else
            txtArtPflegePara(AktIndex).SetFocus
        End If
    Else
        txtArtPflegePara(AktIndex + 1).SetFocus
    End If
    
    OkAktiv% = 0
End If

Call DefErrPop
End Sub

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

Private Sub nlcmdOk_Click()
Call cmdOk_Click
End Sub

Private Sub nlcmdEsc_Click()
Call cmdEsc_Click
End Sub

Private Sub nlcmdF2_Click()
Call cmdF2_Click
End Sub

Private Sub nlcmdF5_Click()
Call cmdF5_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If (para.Newline) Then
    If (KeyAscii = 13) And (nlcmdOk.Visible) Then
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

Private Sub ArtPflegeParaRefresh()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ArtPflegeParaRefresh")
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

If (para.Newline = 0) Then
    Call DefErrPop: Exit Sub
End If

picArtPflegePara.Cls

On Error Resume Next
For Each c In Controls
    If (c.Tag <> "0") Then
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

            If (c.Visible) Then
                With c.Container
                    .ForeColor = RGB(180, 180, 180) ' vbWhite
                    .FillStyle = vbSolid
                    .FillColor = c.BackColor

                    RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
                End With
            End If
        ElseIf (TypeOf c Is CheckBox) Then
            c.Height = 0
            c.Width = c.Height
        End If
    End If
Next
On Error GoTo DefErr

Call DefErrPop
End Sub

