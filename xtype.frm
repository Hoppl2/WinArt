VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmXtype 
   AutoRedraw      =   -1  'True
   Caption         =   "Ausdruck Kundendaten"
   ClientHeight    =   8355
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10305
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   10305
   Begin VB.ComboBox cboXtype 
      Height          =   315
      Index           =   1
      Left            =   5640
      Style           =   2  'Dropdown-Liste
      TabIndex        =   3
      Top             =   360
      Width           =   975
   End
   Begin VB.ComboBox cboXtype 
      Height          =   315
      Index           =   0
      Left            =   2160
      Style           =   2  'Dropdown-Liste
      TabIndex        =   1
      Top             =   360
      Width           =   975
   End
   Begin VB.CommandButton cmdChange 
      Caption         =   "Hinauf (<)"
      Height          =   450
      Index           =   0
      Left            =   5400
      TabIndex        =   11
      Top             =   2640
      Width           =   1200
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2040
      Left            =   5880
      ScaleHeight     =   2010
      ScaleWidth      =   4065
      TabIndex        =   8
      Top             =   5640
      Visible         =   0   'False
      Width           =   4095
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   9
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
         TabIndex        =   10
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.CommandButton cmdChange 
      Caption         =   "Hinunter (>)"
      Height          =   450
      Index           =   1
      Left            =   5400
      TabIndex        =   7
      Top             =   3360
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&Drucken"
      Default         =   -1  'True
      Height          =   450
      Left            =   960
      TabIndex        =   5
      Top             =   7320
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2640
      TabIndex        =   6
      Top             =   7320
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxXtype 
      Height          =   2760
      Left            =   600
      TabIndex        =   4
      Top             =   2400
      Width           =   3975
      _ExtentX        =   7011
      _ExtentY        =   4868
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
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid flxHidden 
      Height          =   1200
      Left            =   6960
      TabIndex        =   12
      Top             =   1680
      Visible         =   0   'False
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   2117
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
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin VB.Label lblXtype 
      Caption         =   "&Sortierung"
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
      Index           =   1
      Left            =   3840
      TabIndex        =   2
      Top             =   360
      Width           =   1680
   End
   Begin VB.Label lblXtype 
      Caption         =   "Listen&typ"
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
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   1680
   End
End
Attribute VB_Name = "frmXtype"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Private Const DefErrModul = "XTYPE.FRM"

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

Call XtypeAusdruck

Call DefErrPop
End Sub

Private Sub cboXtype_Click(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboXtype_Click")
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

If (cboXtype(Index).Visible) Then
    If (Index = 0) Then
        Call ChangeListenTyp
    Else
        Call ChangeListenSortierung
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

If (KeyAscii = Asc("<")) Then
    cmdChange(0).Value = True
ElseIf (KeyAscii = Asc(">")) Then
    cmdChange(1).Value = True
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
Dim i%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, iTop%, yDiff%, wi%, MaxWi%, x%
Dim sp&
Dim h$, h2$, FormStr$

'KundenBlattModus% = 0

Call wpara.InitFont(Me)

Width = frmArtStamm.ScaleWidth - (450 * wpara.BildFaktor)
Height = frmArtStamm.ScaleHeight - (450 * wpara.BildFaktor)
Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2



Call InitAnimation

iAnzZeilen% = 16
Caption = "Ausdruck Artikellisten"

With lblXtype(0)
    .Left = wpara.LinksX
    .Top = wpara.TitelY
    yDiff% = (cboXtype(0).Height - .Height) / 2
End With
With cboXtype(0)
    .Left = lblXtype(0).Left + lblXtype(0).Width + 30
    .Top = lblXtype(0).Top - yDiff%
    .Clear
    .AddItem "Lagerwert"
    .AddItem "Preise"
    .AddItem "Rohaufschlag"
    .AddItem "Standard"
    .AddItem "Substanzliste"
    .ListIndex = 3
    .Width = TextWidth(.List(4)) + wpara.FrmScrollHeight + 150
End With
With lblXtype(1)
    .Left = cboXtype(0).Left + cboXtype(0).Width + 900
    .Top = lblXtype(0).Top
End With
With cboXtype(1)
    .Left = lblXtype(1).Left + lblXtype(1).Width + 30
    .Top = cboXtype(0).Top
    .Clear
    .AddItem "Alphabetisch"
    .AddItem "PZN"
    .AddItem "WG + Alphabet"
    .ListIndex = 0
    .Width = TextWidth(.List(2)) + wpara.FrmScrollHeight + 150
End With

With flxXtype
    .Top = lblXtype(0).Top + lblXtype(0).Height + 300
    .Left = wpara.LinksX
    
    .Rows = 2
    .FixedRows = 1
    RowHe% = .RowHeight(0)
    .Width = Me.ScaleWidth - .Left - 2 * wpara.LinksX
    
    .Height = Me.ScaleHeight - .Top - 3 * RowHe%
    iAnzZeilen% = (.Height - 90) \ RowHe%
    .Height = RowHe% * iAnzZeilen% + 90
    
    For i% = .Font.Size To 5 Step -1
        Font.Size = i%
        If (TextWidth(String(90, "X")) < .Width) Then
            Exit For
        End If
    Next i%
    .Font.Size = Font.Size
End With
    
Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

'With cmdChange(0)
'    .Width = TextWidth(cmdChange(1).Caption) + 450
'    .Height = wpara.ButtonY
'    .Left = flxKundenBlatt.Left + flxKundenBlatt.Width + 150
'    .Top = flxKundenBlatt.Top
'End With
'With cmdChange(1)
'    .Width = cmdChange(0).Width
'    .Height = wpara.ButtonY
'    .Left = cmdChange(0).Left
'    .Top = cmdChange(0).Top + cmdChange(0).Height + 150
'End With
'

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

With cmdEsc
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = flxXtype.Top + flxXtype.Height + 150 * wpara.BildFaktor
    .Left = flxXtype.Left + flxXtype.Width - .Width
End With
With cmdOk
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = cmdEsc.Top
    .Left = cmdEsc.Left - .Width - 150
'    .TabStop = False
'    .ZOrder 1
End With

For i% = 0 To 1
    cmdChange(i%).Visible = False
Next i%

If (XtypeModus% = 0) Then
    Call EinlesenListArt
Else
    Call EinlesenAlteListe
End If

If (flxHidden.Rows = 0) Then
    flxHidden.Rows = 1
    Call MsgBox("Problem: leere Liste!", vbInformation)
End If
    
Call ChangeListenTyp
'Call ChangeListenSortierung

Call SpeicherMenglistDat

Call DefErrPop
End Sub

Private Sub cmdChange_Click(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdChange_Click")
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
'Dim i%, j%, row%
'Dim h$
'
'With flxKundenBlatt
'    .Redraw = False
'    row% = .row
'    If (Index = 0) Then
'        If (row% > 1) Then
'            For i% = 0 To .Cols - 1
'                h$ = .TextMatrix(row% - 1, i%)
'                .TextMatrix(row% - 1, i%) = .TextMatrix(row%, i%)
'                .TextMatrix(row%, i%) = h$
'            Next i%
'            .row = row% - 1
'        End If
'    Else
'        If (row% < (.Rows - 1)) Then
'            For i% = 0 To .Cols - 1
'                h$ = .TextMatrix(row% + 1, i%)
'                .TextMatrix(row% + 1, i%) = .TextMatrix(row%, i%)
'                .TextMatrix(row%, i%) = h$
'            Next i%
'            .row = row% + 1
'        End If
'    End If
'
'    If (KundenBlattModus% = 1) Then
'    Else
'        .col = 0
'        .ColSel = .Cols - 1
'    End If
'
'    .Redraw = True
'End With

Call DefErrPop
End Sub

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

Sub EinlesenListArt()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EinlesenListArt")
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
Dim i%, j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurOhneLief%, NurVbm%, NurEigene%, NurKurzLäufer%
Dim NettoVk#, RohAufschlag#
Dim h$, Key$, AltKey$, pzn$, s$, vbm$

Call StartAnimation(frmListArt, "Liste wird erstellt ...")

ass.GetFirstRecord

Call InitPatternTest

With flxHidden
    .Rows = 1
    .FixedRows = 0
    .Rows = 0
    .Cols = 32
End With

With frmListArt
    IntStreichungTyp% = .cboEinschränkung(0).ListIndex
    VkLagerTyp% = .cboEinschränkung(1).ListIndex
    NurOhneLief% = .chkEinschränkung(0).Value
    NurVbm% = .chkEinschränkung(1).Value
    NurEigene% = .chkEinschränkung(2).Value
    NurKurzLäufer% = .chkEinschränkung(3).Value
End With

For i% = 1 To ass.erstmax
        
    ass.GetRecord (i% + 1)
    
    pzn$ = ass.pzn
    
    FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        ast.GetRecord (FabsRecno& + 1)
    End If
    
    drucken% = (FabsErrf% = 0)
    
    If (drucken%) Then
        If (IntStreichungTyp% = 1) And (ass.halt <> "S") Then
            drucken% = 0
        End If
        If (IntStreichungTyp% = 2) And (ass.halt = "S") Then
            drucken% = 0
        End If
        If (VkLagerTyp% = 1) And (ass.tplatz = 0) Then
            drucken% = 0
        End If
        If (VkLagerTyp% = 2) And (ass.tplatz <> 0) Then
            drucken% = 0
        End If
        If (NurOhneLief%) And (ass.lief > 0) Then
            drucken% = 0
        End If
        If (NurVbm%) And (ass.vbm = 0) Then
            drucken% = 0
        End If
        If (NurKurzLäufer%) And (Left$(ast.abl, 1) <> "A") Then
            drucken% = 0
        End If
    End If
    
    If (drucken%) Then
        If (NurEigene%) Then
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + ast.pzn
            Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            If (TaxeRec.EOF = False) Then
                drucken% = 0
            End If
        End If
    End If
    
    If (drucken%) Then
        drucken% = CheckListArt%
    End If
    
    If (drucken%) Then
        RohAufschlag# = 0#
        If (ast.aep > 0) Then
            NettoVk# = ast.AVP / (100# + para.Mwst(Val(ast.mw))) * 100#
            RohAufschlag# = (NettoVk# - ast.aep) * 100# / ast.aep
        End If
        
        h$ = ast.pzn
        h$ = h$ + vbTab + ast.kurz + vbTab + ast.meng + vbTab + ast.meh + vbTab + ast.wg1
        h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + Format(ass.poslag, "0") + vbTab + Format(ast.aep * ass.poslag, "0.00")
        h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + Format(ast.kp, "0.00") + vbTab + Format(ast.AVP, "0.00")
        h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + Format(ast.AVP, "0.00") + vbTab + Format(RohAufschlag#, "0.00")
        
        h$ = h$ + vbTab
        If (ast.vc = "S") Then
            h$ = h$ + "S"
        End If
        h$ = h$ + vbTab + ast.rez
        h$ = h$ + vbTab
        If (ass.vbm > 0) Then
            h$ = h$ + Format(ass.vbm, "0")
        End If
        h$ = h$ + vbTab + Format(ass.bm, "0") + vbTab + Format(ass.mm, "0") + vbTab + sDate(ass.lld)
        h$ = h$ + vbTab + Format(ass.llm, "0") + vbTab + Left$(ast.kas, 1) + vbTab + Format(ass.lief, "0")
        h$ = h$ + vbTab + Format(ass.poslag, "0")
        
        h$ = h$ + vbTab + sDate(ass.lld) + vbTab + Format(ass.llm, "0")
        h$ = h$ + vbTab + ast.herst + vbTab + ast.rez + ast.kas + ast.kasz
        
        flxHidden.AddItem h$
    End If
Next i%

Call StopAnimation(frmListArt)

Call DefErrPop
End Sub

Sub EinlesenAlteListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EinlesenAlteListe")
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
Dim i%, j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurVbm%, NurEigene%, NurKurzLäufer%
Dim MENGLIST%
Dim NettoVk#, RohAufschlag#
Dim h$, Key$, AltKey$, pzn$, s$, vbm$

Call StartAnimation(frmListArt, "Liste wird erstellt ...")

With flxHidden
    .Rows = 1
    .FixedRows = 0
    .Rows = 0
    .Cols = 32
End With

MENGLIST% = FileOpen("menglist.dat", "I")

Do
    If (EOF(MENGLIST%)) Then
        Exit Do
    End If
    
    Line Input #MENGLIST%, s$
    pzn$ = Left$(s$, 7)
    
    FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        ast.GetRecord (FabsRecno& + 1)
    End If
    drucken% = (FabsErrf% = 0)
    
    If (drucken%) Then
        FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            ass.GetRecord (FabsRecno& + 1)
        End If
        drucken% = (FabsErrf% = 0)
    End If
    
    If (drucken%) Then
        RohAufschlag# = 0#
        If (ast.aep > 0) Then
            NettoVk# = ast.AVP / (100# + para.Mwst(Val(ast.mw))) * 100#
            RohAufschlag# = (NettoVk# - ast.aep) * 100# / ast.aep
        End If
        
        h$ = ast.pzn
        h$ = h$ + vbTab + ast.kurz + vbTab + ast.meng + vbTab + ast.meh + vbTab + ast.wg1
        h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + Format(ass.poslag, "0") + vbTab + Format(ast.aep * ass.poslag, "0.00")
        h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + Format(ast.kp, "0.00") + vbTab + Format(ast.AVP, "0.00")
        h$ = h$ + vbTab + Format(ast.aep, "0.00") + vbTab + Format(ast.AVP, "0.00") + vbTab + Format(RohAufschlag#, "0.00")
        
        h$ = h$ + vbTab
        If (ast.vc = "S") Then
            h$ = h$ + "S"
        End If
        h$ = h$ + vbTab + ast.rez
        h$ = h$ + vbTab
        If (ass.vbm > 0) Then
            h$ = h$ + Format(ass.vbm, "0")
        End If
        h$ = h$ + vbTab + Format(ass.bm, "0") + vbTab + Format(ass.mm, "0") + vbTab + sDate(ass.lld)
        h$ = h$ + vbTab + Format(ass.llm, "0") + vbTab + Left$(ast.kas, 1) + vbTab + Format(ass.lief, "0")
        h$ = h$ + vbTab + Format(ass.poslag, "0")
        
        h$ = h$ + vbTab + sDate(ass.lld) + vbTab + Format(ass.llm, "0")
        h$ = h$ + vbTab + ast.herst + vbTab + ast.rez + ast.kas + ast.kasz
        
        flxHidden.AddItem h$
    End If
Loop

Close #MENGLIST%

Call StopAnimation(frmListArt)

Call DefErrPop
End Sub

Sub SpeicherMenglistDat()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherMenglistDat")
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
Dim i%, j%, drucken%, MENGLIST%
Dim NettoVk#, RohAufschlag#
Dim h$, Key$, AltKey$, pzn$, s$, vbm$
Dim ListArtRec As ListArtStruct

Call StartAnimation(frmListArt, "Liste wird gespeichert ...")

On Error Resume Next
Kill "menglist.dat"
On Error GoTo DefErr
MENGLIST% = FileOpen("menglist.dat", "RW")

For i% = 1 To (flxXtype.Rows - 1)
    With ListArtRec
        .pzn = flxXtype.TextMatrix(i%, 0)
        .Leer1 = Space$(1)
        .wg = flxXtype.TextMatrix(i%, 4)
        .Leer2 = Space$(1)
        .kurz = flxXtype.TextMatrix(i%, 1)
        .meng = flxXtype.TextMatrix(i%, 2)
        .Leer3 = Space$(1)
        .meh = flxXtype.TextMatrix(i%, 3)
        .Leer4 = Space$(1)
        .vc = Right(Space$(1) + flxXtype.TextMatrix(i%, 5), 1)
        .rez = flxXtype.TextMatrix(i%, 6)
        .Leer5 = Space$(1)
        .vbm = Right(Space$(3) + flxXtype.TextMatrix(i%, 7), 3)
        .bm = Right(Space$(4) + flxXtype.TextMatrix(i%, 8), 4)
        .mm = Right(Space$(3) + flxXtype.TextMatrix(i%, 9), 3)
        .Leer6 = Space$(1)
        .lldat = flxXtype.TextMatrix(i%, 10)
        .Leer7 = Space$(1)
        .llm = Right(Space$(4) + flxXtype.TextMatrix(i%, 11), 4)
        .Leer8 = Space$(1)
        .kas1 = flxXtype.TextMatrix(i%, 12)
        .Leer9 = Space$(1)
        .uelief = Right(Space$(2) + flxXtype.TextMatrix(i%, 13), 2)
        .CrLf = vbCrLf
    End With
    Put #MENGLIST%, , ListArtRec
Next i%

Close #MENGLIST%
    
Call StopAnimation(frmListArt)

Call DefErrPop
End Sub

Function CheckListArt%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckListArt%")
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
Dim i%, j%, TuEs%, ret%

ret% = True

With frmListArt.flxListArt
    For i% = 1 To (.Rows - 1)
        TuEs% = 0
        For j% = 2 To 4
            If (Trim(.TextMatrix(i%, j%)) <> "") Then
                TuEs% = True
                Exit For
            End If
        Next j%
        
        If (TuEs%) Then
            ret% = CheckListArtZeile%(i%)
            If (ret% = 0) Then
                Exit For
            End If
        End If
    Next i%
End With

CheckListArt% = ret%

Call DefErrPop
End Function

Function CheckListArtZeile%(FlxRow%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckListArtZeile%")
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
Dim i%, l%, SortNr%, iTab%, iNr%, pos%, iTyp%, ret%, KeyInd%, KeyTyp%
Dim dVon#, dBis#, dWert#
Dim sWert$, von$, bis$, Pattern$, Key$

ret% = True

With frmListArt.flxListArt
    Key$ = Trim(.TextMatrix(FlxRow%, 1))
    von$ = UCase(Trim(.TextMatrix(FlxRow%, 2)))
    bis$ = UCase(Trim(.TextMatrix(FlxRow%, 3)))
    Pattern$ = UCase(Trim(.TextMatrix(FlxRow%, 4)))
End With

KeyInd% = 0
With frmListArt.flxSortierung
    For i% = (.FixedRows) To (.Rows - 1)
        If (.TextMatrix(i%, 2) = Key$) Then
            KeyTyp% = Val(.TextMatrix(i%, 0))
            KeyInd% = Val(.TextMatrix(i%, 1))
            Exit For
        End If
    Next i%
End With
    
If (KeyInd% > 0) Then
    sWert$ = ListArtWert$(KeyInd%)

    If (KeyTyp% = 3) Then
        dVon# = iDate(von$)
        dBis# = iDate(bis$)
        dWert# = xVal(sWert$)
    ElseIf (KeyTyp% > 0) Then
        dVon# = xVal(von$)
        dBis# = xVal(bis$)
        dWert# = xVal(sWert$)
    End If

    If (ret%) Then
        If (von$ <> "") Then
            l% = Len(von$)
            If (KeyTyp% = 0) Then
                If (Left$(sWert$, l%) < von$) Then
                    ret% = 0
                End If
            Else
                If (dWert# < dVon#) Then
                    ret% = 0
                End If
            End If
        End If
    End If
    If (ret%) Then
        If (bis$ <> "") Then
            l% = Len(bis$)
            If (KeyTyp% = 0) Then
                If (Left$(sWert$, l%) > bis$) Then
                    ret% = 0
                End If
            Else
                If (dWert# > dBis#) Then
                    ret% = 0
                End If
            End If
        End If
    End If
    If (ret%) Then
        If (Pattern$ <> "") Then
            If (KeyTyp% = 1) Or (KeyTyp% = 2) Then
                If (Left$(Pattern$, 1) <> ",") Then
                    Pattern$ = "," + Pattern$
                End If
                If (Right$(Pattern$, 1) <> ",") Then
                    Pattern$ = Pattern$ + ","
                End If
                ret% = (InStr(Pattern$, "," + sWert$ + ",") > 0)
            Else
                ret% = PatternTest(Pattern$, sWert$)
            End If
        End If
    End If

End If

CheckListArtZeile% = ret%

Call DefErrPop
End Function

Function ListArtWert$(KeyInd%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ListArtWert$")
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
Dim iWg%
Dim NettoVk#, RohAufschlag#
Dim ret$
    
If (KeyInd% = 1) Then
    ret$ = ast.pzn
ElseIf (KeyInd% = 2) Then
    ret$ = ast.kurz
ElseIf (KeyInd% = 3) Then
    ret$ = ast.meng
ElseIf (KeyInd% = 4) Then
    ret$ = ast.meh
ElseIf (KeyInd% = 5) Then
    ret$ = Format(ast.aep, "0.00")
ElseIf (KeyInd% = 6) Then
    ret$ = Format(ast.kp, "0.00")
ElseIf (KeyInd% = 7) Then
    ret$ = Format(ast.AVP, "0.00")
ElseIf (KeyInd% = 8) Then
    ret$ = Format(ast.mw, "0")
ElseIf (KeyInd% = 9) Then
    ret$ = ast.ka
ElseIf (KeyInd% = 10) Then
    iWg% = Val(ast.wg)
    If (iWg% < 10) Then
        iWg% = iWg% * 10
    End If
    ret$ = Format(iWg%, "0")
ElseIf (KeyInd% = 11) Then
    ret$ = ast.wg1
ElseIf (KeyInd% = 12) Then
    ret$ = ast.wg2
ElseIf (KeyInd% = 13) Then
    ret$ = ast.herst
ElseIf (KeyInd% = 14) Then
    ret$ = ast.lic
ElseIf (KeyInd% = 15) Then
    ret$ = ast.vc
ElseIf (KeyInd% = 16) Then
    ret$ = ast.gc
ElseIf (KeyInd% = 17) Then
    ret$ = ast.lac
ElseIf (KeyInd% = 18) Then
    ret$ = ast.rez
ElseIf (KeyInd% = 19) Then
    ret$ = ast.kas
ElseIf (KeyInd% = 20) Then
    ret$ = ast.kasz
ElseIf (KeyInd% = 21) Then
    ret$ = ast.Vnr
ElseIf (KeyInd% = 22) Then
    ret$ = ast.kz
ElseIf (KeyInd% = 23) Then
    ret$ = ast.abl
ElseIf (KeyInd% = 24) Then
    ret$ = Format(ast.ArtGruppe, "0")
ElseIf (KeyInd% = 25) Then
    ret$ = Format(ass.lief, "0")
ElseIf (KeyInd% = 26) Then
    ret$ = ass.halt
ElseIf (KeyInd% = 27) Then
    ret$ = Format(ass.lld, "0")
ElseIf (KeyInd% = 28) Then
    ret$ = Format(ass.llm, "0")
ElseIf (KeyInd% = 29) Then
    ret$ = Format(ass.abl1, "0")
ElseIf (KeyInd% = 30) Then
    ret$ = Format(ass.abl2, "0")
ElseIf (KeyInd% = 31) Then
    ret$ = Format(ass.vbm, "0")
ElseIf (KeyInd% = 32) Then
    ret$ = Format(ass.vmm, "0")
ElseIf (KeyInd% = 33) Then
    ret$ = Format(ass.bm, "0")
ElseIf (KeyInd% = 34) Then
    ret$ = Format(ass.mm, "0")
ElseIf (KeyInd% = 35) Then
    ret$ = Format(ass.opt, "0.00")
ElseIf (KeyInd% = 36) Then
    ret$ = ass.pp
ElseIf (KeyInd% = 37) Then
    ret$ = Format(ass.poslag, "0")
ElseIf (KeyInd% = 38) Then
    ret$ = ass.ean
ElseIf (KeyInd% = 39) Then
    ret$ = Format(ass.pk, "0")
ElseIf (KeyInd% = 40) Then
    ret$ = Format(ass.tplatz, "0")
ElseIf (KeyInd% = 41) Then
    ret$ = Format(ass.tlager, "0")
ElseIf (KeyInd% = 42) Then
    ret$ = Format(ass.tmm, "0")
ElseIf (KeyInd% = 43) Then
    ret$ = Format(ass.llief(0), "0")
ElseIf (KeyInd% = 44) Then
    ret$ = Format(ass.lldat(0), "0")
ElseIf (KeyInd% = 45) Then
    ret$ = Format(ass.llrm(0), "0")
ElseIf (KeyInd% = 46) Then
    ret$ = Format(ass.llnm(0), "0")
ElseIf (KeyInd% = 47) Then
    ret$ = Format(ass.fplatz, "0")
ElseIf (KeyInd% = 48) Then
    ret$ = Format(ass.flager, "0")
ElseIf (KeyInd% = 49) Then
    ret$ = Format(ass.fmm, "0")
ElseIf (KeyInd% = 50) Then
    ret$ = Format(ass.Max(0), "0")
ElseIf (KeyInd% = 51) Then
    ret$ = Format(ass.akt(0), "0")
ElseIf (KeyInd% = 52) Then
    ret$ = Format(ass.min(0), "0")
ElseIf (KeyInd% = 53) Then
    ret$ = Format(ass.Max(1), "0")
ElseIf (KeyInd% = 54) Then
    ret$ = Format(ass.akt(1), "0")
ElseIf (KeyInd% = 55) Then
    ret$ = Format(ass.min(1), "0")
ElseIf (KeyInd% = 56) Then
    ret$ = Format(ass.Max(2), "0")
ElseIf (KeyInd% = 57) Then
    ret$ = Format(ass.akt(2), "0")
ElseIf (KeyInd% = 58) Then
    ret$ = Format(ass.min(2), "0")
ElseIf (KeyInd% = 59) Then
    ret$ = Format(ass.Max(3), "0")
ElseIf (KeyInd% = 60) Then
    ret$ = Format(ass.akt(3), "0")
ElseIf (KeyInd% = 61) Then
    ret$ = Format(ass.min(3), "0")
ElseIf (KeyInd% = 62) Then
    ret$ = Format(ass.vkdat(0), "0")
ElseIf (KeyInd% = 63) Then
    ret$ = Format(ass.vkmng(0), "0")
ElseIf (KeyInd% = 64) Then
    ret$ = Format(ass.anlage, "0")
ElseIf (KeyInd% = 65) Then
    ret$ = ass.lac2
ElseIf (KeyInd% = 66) Then
    RohAufschlag# = 0#
    If (ast.aep > 0) Then
        NettoVk# = ast.AVP / (100# + para.Mwst(Val(ast.mw))) * 100#
        RohAufschlag# = (NettoVk# - ast.aep) * 100# / ast.aep
    End If
    ret$ = Format(RohAufschlag#, "0.00")
ElseIf (KeyInd% = 67) Then
    ret$ = Format(ast.aep * ass.poslag, "0.00")
End If

ListArtWert$ = UCase(ret$)

Call DefErrPop
End Function

Sub ChangeListenTyp()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ChangeListenTyp")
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
Dim i%, j%, spBreite%, ListenTyp%, ab%
Dim FormStr$

ListenTyp% = cboXtype(0).ListIndex

With flxXtype
    .Rows = 2
    FormStr$ = "<Pzn|<Artikel|>|<|^Wg|"
    Select Case ListenTyp%
        Case 0
            FormStr$ = FormStr$ + ">Aep|>POS|>Lagerwert||"
            .Cols = 10
        Case 1
            FormStr$ = FormStr$ + ">Aep|>Festbetr.|>Avp||"
            .Cols = 10
        Case 2
            FormStr$ = FormStr$ + ">Aep|>Avp|>Rohaufschlag||"
            .Cols = 10
        Case 3
            FormStr$ = FormStr$ + "^S|<Rez|>vBM|>BM|>MM|>l.Ldat|>l.Lmenge|^*|>Lief|>POS||"
            .Cols = 17
        Case 4
            FormStr$ = FormStr$ + "<l.Ldat|>l.Lmenge|>Menge|<Pzn||"
            .Cols = 11
    End Select
    .FormatString = FormStr$
    .Rows = 1
    
    .ColWidth(0) = TextWidth(String(7, "X"))
    .ColWidth(1) = 0
    .ColWidth(2) = TextWidth(String(5, "9"))
    .ColWidth(3) = TextWidth(String(2, "X"))
    .ColWidth(4) = TextWidth(String(2, "9"))
    
    Select Case ListenTyp%
        Case 0
            .ColWidth(5) = TextWidth(String(8, "9"))
            .ColWidth(6) = TextWidth(String(5, "9"))
            .ColWidth(7) = TextWidth(String(8, "9"))
        
        Case 1
            .ColWidth(5) = TextWidth(String(8, "9"))
            .ColWidth(6) = TextWidth(String(8, "9"))
            .ColWidth(7) = TextWidth(String(8, "9"))
        
        Case 2
            .ColWidth(5) = TextWidth(String(8, "9"))
            .ColWidth(6) = TextWidth(String(8, "9"))
            .ColWidth(7) = TextWidth(String(10, "9"))
        
        Case 3
            .ColWidth(5) = TextWidth(String(2, "X"))
            .ColWidth(6) = TextWidth(String(2, "X"))
            .ColWidth(7) = TextWidth(String(4, "9"))
            .ColWidth(8) = TextWidth(String(4, "9"))
            .ColWidth(9) = TextWidth(String(4, "9"))
            .ColWidth(10) = TextWidth("99.99.99")
            .ColWidth(11) = TextWidth(String(7, "9"))
            .ColWidth(12) = TextWidth(String(2, "X"))
            .ColWidth(13) = TextWidth(String(4, "9"))
            .ColWidth(14) = TextWidth(String(4, "9"))
            
        Case 4
            .ColWidth(5) = TextWidth("99.99.99")
            .ColWidth(6) = TextWidth(String(7, "9"))
            .ColWidth(7) = TextWidth(String(7, "9"))
            .ColWidth(8) = TextWidth(String(7, "X"))
        
    End Select
        
'    If AusTyp% = 1 Then
'            Print #pr, "                                                Rez           letztes letzte  "
'            Print #pr, "PZN    WG Artikelbezeichnung                   S Z vBM  BM MM Lief.Dat LM * L"
'    ElseIf AusTyp% = 2 Then
'            Print #pr,
'            Print #pr, "PZN    WG Artikelbezeichnung                        AEP        KP       AVP"
'    ElseIf AusTyp% = 3 Then
'            GoSub StatistikKopfZeile
'    ElseIf AusTyp% = 4 Then
'    ElseIf AusTyp% = 5 Then
'    ElseIf AusTyp% = 6 Then
'    ElseIf AusTyp% = 7 Then
'            Print #pr,
'            Print #pr, "PZN    WG Artikelbezeichnung                        VK-Lagerstand "
'    ElseIf AusTyp% = 8 Then
'    ElseIf AusTyp% = 9 Then   'Žnderung 24.1. GS Typ 9 dazu
'    ElseIf AusTyp% = 10 Then
'    Else
'            Print #pr,: Print #pr,
'    End If
'    Print #pr, STRICH$
    
    
    .ColWidth(.Cols - 2) = 0
    .ColWidth(.Cols - 1) = wpara.FrmScrollHeight
    
    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) > 0) And (i% < (.Cols - 1)) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(1) = .Width - spBreite% - 90
    
    For i% = 1 To flxHidden.Rows
        .AddItem " "
        For j% = 0 To 4
            .TextMatrix(i%, j%) = flxHidden.TextMatrix(i% - 1, j%)
        Next j%
        
        If (ListenTyp% = 0) Then
            ab% = 5
        ElseIf (ListenTyp% = 1) Then
            ab% = 8
        ElseIf (ListenTyp% = 2) Then
            ab% = 11
        ElseIf (ListenTyp% = 3) Then
            ab% = 14
        Else
            ab% = 24
        End If
        
        For j% = 5 To (.Cols - 3)
            .TextMatrix(i%, j%) = flxHidden.TextMatrix(i% - 1, ab% + (j% - 5))
        Next j%
    Next i%
    
    .row = 1
    .col = 0
    .ColSel = .Cols - 1
    
    Call ChangeListenSortierung
    
    .Redraw = True
End With
    
Font.Bold = False

Call DefErrPop
End Sub

Sub ChangeListenSortierung()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ChangeListenSortierung")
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
Dim i%, j%, spBreite%, SortTyp%, ab%
Dim h$

Me.MousePointer = vbHourglass

SortTyp% = cboXtype(1).ListIndex

With flxXtype
    .Redraw = False
    For i% = 1 To (.Rows - 1)
        If (SortTyp% = 0) Then
            h$ = .TextMatrix(i%, 1) + .TextMatrix(i%, 2) + .TextMatrix(i%, 3)
        ElseIf (SortTyp% = 1) Then
            h$ = .TextMatrix(i%, 0)
        Else
            h$ = .TextMatrix(i%, 4) + .TextMatrix(i%, 1) + .TextMatrix(i%, 2) + .TextMatrix(i%, 3)
        End If
        .TextMatrix(i%, .Cols - 2) = h$
    Next i%
    
    .row = 1
    .col = .Cols - 2
    .RowSel = .Rows - 1
    .ColSel = .col
    .Sort = 5
    
    .TopRow = 1
    .row = 1
    .col = 0
    .ColSel = .Cols - 1
    
    .Redraw = True
End With
    
Me.MousePointer = vbNormal

Call DefErrPop
End Sub

Function XtypeAusdruck%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("XtypeAusdruck%")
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

Dim AktLaufnr%, drucken%, Multi%, ze%, geb%, ListenTyp%, TuEs%
Dim Ungleich&, AltRecno&
Dim preis#
Dim AktBeleg$, Key$, AltKey$, h2$, h3$
Dim LKUngleich$

BezugTitel$ = "Artikel-Liste"

BezugKopfTxt$ = ""
With frmListArt.flxListArt
    For i% = 1 To (.Rows - 1)
        TuEs% = 0
        For j% = 2 To 4
            If (Trim(.TextMatrix(i%, j%)) <> "") Then
                TuEs% = True
                Exit For
            End If
        Next j%
        
        If (TuEs%) Then
            h2$ = "  " + .TextMatrix(i%, 1)
            
            h3$ = Trim(.TextMatrix(i%, 2))
            If (h3$ <> "") Then
                h2$ = h2$ + " von " + h3$
            End If
            h3$ = Trim(.TextMatrix(i%, 3))
            If (h3$ <> "") Then
                h2$ = h2$ + " bis " + h3$
            End If
            h3$ = Trim(.TextMatrix(i%, 4))
            If (h3$ <> "") Then
                h2$ = h2$ + " (" + h3$ + ")"
            End If
            BezugKopfTxt$ = BezugKopfTxt$ + h2$
        End If
    Next i%
End With


'''''''''''''''
AnzDruckSpalten% = flxXtype.Cols - 2
ReDim DruckSpalte(AnzDruckSpalten% - 1)

For i% = 0 To (AnzDruckSpalten% - 1)
    DruckSpalte(i%).Titel = flxXtype.TextMatrix(0, i%)
Next i%

With DruckSpalte(0)
    'PZN
    .TypStr = String$(7, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    'A R T I K E L
    .TypStr = String$(25, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    'Menge
    .TypStr = String$(6, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(3)
    'Meh
    .TypStr = String$(5, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(4)
    'Wg
    .TypStr = String$(2, "X")
    .Ausrichtung = "Z"
End With


ListenTyp% = cboXtype(0).ListIndex

Select Case ListenTyp%
    Case 0
        With DruckSpalte(5)
            'Aep
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(6)
            'POS
            .TypStr = String$(5, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(7)
            'Lagerwert
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        
    Case 1
        With DruckSpalte(5)
            'Aep
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(6)
            'Festbetr.
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(7)
            'Avp
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        
    Case 2
        With DruckSpalte(5)
            'Aep
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(6)
            'Avp
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(7)
            'Rohaufschlag
            .TypStr = String$(12, "9")
            .Ausrichtung = "R"
        End With
        
    Case 3
        With DruckSpalte(5)
            'S
            .TypStr = String$(2, "X")
            .Ausrichtung = "Z"
        End With
        With DruckSpalte(6)
            'Rez
            .TypStr = String$(2, "X")
            .Ausrichtung = "L"
        End With
        With DruckSpalte(7)
            'vBM
            .TypStr = String$(4, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(8)
            'BM
            .TypStr = String$(4, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(9)
            'MM
            .TypStr = String$(4, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(10)
            'l.Ldat
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(11)
            'l.Lmenge
            .TypStr = String$(7, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(12)
            '*
            .TypStr = String$(2, "X")
            .Ausrichtung = "Z"
        End With
        With DruckSpalte(13)
            'Lief
            .TypStr = String$(4, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(14)
            'POS
            .TypStr = String$(4, "9")
            .Ausrichtung = "R"
        End With
        
    Case 4
        With DruckSpalte(5)
            'l.Ldat
            .TypStr = String$(8, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(6)
            'l.Lmenge
            .TypStr = String$(7, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(7)
            'Menge
            .TypStr = String$(7, "9")
            .Ausrichtung = "R"
        End With
        With DruckSpalte(8)
            'PZN
            .TypStr = String$(7, "X")
            .Ausrichtung = "L"
        End With
End Select


Call InitDruckZeile(True)
        
        
DruckSeite% = 0
ze% = 0
            
Erst% = True
ErstZeile% = True
With flxXtype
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

XtypeAusdruck% = Not (ErstZeile%)

Call DefErrPop
End Function


