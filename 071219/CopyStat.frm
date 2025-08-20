VERSION 5.00
Begin VB.Form frmCopyStat 
   AutoRedraw      =   -1  'True
   Caption         =   "Artikeldaten übernehmen"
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
   Begin VB.Frame fmeCopyStatArtikel 
      Caption         =   "Betroffene Artikel"
      Height          =   1695
      Left            =   480
      TabIndex        =   0
      Top             =   840
      Width           =   6135
      Begin VB.Label lblCopyStatWert 
         Caption         =   "lblCopyStatWert"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Index           =   1
         Left            =   2280
         TabIndex        =   4
         Top             =   840
         Width           =   3615
      End
      Begin VB.Label lblCopyStat 
         Caption         =   "Ziel"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   3
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label lblCopyStatWert 
         Caption         =   "lblCopyStatWert"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Index           =   0
         Left            =   2400
         TabIndex        =   2
         Top             =   240
         Width           =   3615
      End
      Begin VB.Label lblCopyStat 
         Caption         =   "Quelle"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   360
         Width           =   1815
      End
   End
   Begin VB.Frame fmeCopyStatParameter 
      Caption         =   "Übernahme-Parameter"
      Height          =   2535
      Left            =   360
      TabIndex        =   5
      Top             =   3000
      Width           =   6135
      Begin VB.CheckBox chkCopyStat 
         Caption         =   "Strich&code übernehmen"
         Height          =   375
         Index           =   0
         Left            =   720
         TabIndex        =   6
         Top             =   360
         Width           =   4455
      End
      Begin VB.CheckBox chkCopyStat 
         Caption         =   "&Preise übernehmen"
         Height          =   375
         Index           =   1
         Left            =   720
         TabIndex        =   7
         Top             =   840
         Width           =   4455
      End
      Begin VB.CheckBox chkCopyStat 
         Caption         =   "&Statistik des Quell-Artikels löschen"
         Height          =   375
         Index           =   2
         Left            =   720
         TabIndex        =   8
         Top             =   1440
         Width           =   4455
      End
      Begin VB.CheckBox chkCopyStat 
         Caption         =   "Stamm&daten des Quell-Artikels löschen"
         Height          =   375
         Index           =   3
         Left            =   720
         TabIndex        =   9
         Top             =   1920
         Width           =   4455
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1680
      TabIndex        =   10
      Top             =   6240
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3600
      TabIndex        =   11
      Top             =   6240
      Width           =   1200
   End
End
Attribute VB_Name = "frmCopyStat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DefErrModul = "COPYSTAT.FRM"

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

Call CopyStatAction

Unload Me

Call frmArtStamm.StammdatenBefuellen
Call frmArtStamm.DisableAuswahl
        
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

Call MsgBox("Übernahme der Artikeldaten abgebrochen!", vbInformation)

Unload Me

Call DefErrPop
End Sub

Private Sub chkCopyStat_Click(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkCopyStat_Click")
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

If (Index = 0) Then
    chkCopyStat(2).Value = chkCopyStat(0).Value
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
Dim h$, h2$, DestPzn$, DestTxt$

With frmArtStamm
    DestPzn$ = StammdatenPzn$
    DestTxt$ = .txtHeader(0) + "  -  " + Trim(.txtHeader(1)) + "  " + .txtHeader(2) + " " + .txtHeader(3)
End With

For i% = 0 To 1
    lblCopyStatWert(i%).Caption = String(45, "X")
Next i%

Call wpara.InitFont(Me)

With lblCopyStat(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
End With
For i% = 1 To 1
    lblCopyStat(i%).Left = lblCopyStat(i% - 1).Left
    lblCopyStat(i%).Top = lblCopyStat(i% - 1).Top + lblCopyStat(i% - 1).Height + 90
Next i%
For i% = 0 To 1
    lblCopyStatWert(i%).Top = lblCopyStat(i%).Top
Next i%

MaxWi% = 0
For i% = 0 To 1
    wi% = lblCopyStat(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%

lblCopyStatWert(0).Left = lblCopyStat(0).Left + MaxWi% + 300
For i% = 1 To 1
    lblCopyStatWert(i%).Left = lblCopyStatWert(i% - 1).Left
Next i%

With fmeCopyStatArtikel
    .Left = wpara.LinksX
    .Top = wpara.TitelY
    .Width = lblCopyStatWert(0).Left + lblCopyStatWert(0).Width + 2 * wpara.LinksX
    .Height = lblCopyStatWert(1).Top + lblCopyStatWert(1).Height + wpara.TitelY
End With



With chkCopyStat(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
End With
For i% = 1 To 3
    With chkCopyStat(i%)
        .Left = chkCopyStat(0).Left
        .Top = chkCopyStat(i% - 1).Top + chkCopyStat(i% - 1).Height + 300
    End With
Next i%

With fmeCopyStatParameter
    .Left = wpara.LinksX
    .Top = fmeCopyStatArtikel.Top + fmeCopyStatArtikel.Height + 300
    .Width = fmeCopyStatArtikel.Width
    .Height = chkCopyStat(3).Top + chkCopyStat(3).Height + wpara.TitelY
End With


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = fmeCopyStatArtikel.Width + 3 * wpara.LinksX

With cmdOk
    .Top = fmeCopyStatParameter.Top + fmeCopyStatParameter.Height + 450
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
Me.Top = (Screen.Height - Height) / 2
Me.Left = (Screen.Width - Width) / 2

For i% = 0 To 1
    chkCopyStat(i%).Value = 1
Next i%

lblCopyStatWert(0).Caption = SrcTxt$
lblCopyStatWert(1).Caption = DestTxt$

Call DefErrPop
End Sub

Private Sub CopyStatAction()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CopyStatAction")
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
Dim SrcAep#, SrcAvp#, SrcKp#
Dim SrcEan$, NewEan$, OrgEan$, sDebug$
        
SrcEan$ = Space$(13)

sDebug$ = ""
Call WinArtDebug(sDebug$)
sDebug$ = "CopyStatAction von " + SrcPzn$ + " auf " + StammdatenPzn$
Call WinArtDebug(sDebug$)

FabsErrf% = 0

If (chkCopyStat(1)) Then
    FabsErrf% = ast.IndexSearch(0, SrcPzn$, FabsRecno&)
    sDebug$ = "ast.IndexSearch(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + SrcPzn$
    Call WinArtDebug(sDebug$)
    If (FabsErrf% = 0) Then
        ast.GetRecord (FabsRecno& + 1)
    End If
Else
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + StammdatenPzn$
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    If (TaxeRec.EOF = False) Then
        FabsErrf = 0
        Call Taxe2ast(StammdatenPzn$)
    End If
End If
    
If (FabsErrf% = 0) Then
    SrcAep# = ast.Aep
    SrcAvp# = ast.avp
    SrcKp# = ast.kp
    
    FabsErrf% = ast.IndexSearch(0, StammdatenPzn$, FabsRecno&)
    sDebug$ = "ast.IndexSearch(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + StammdatenPzn$
    Call WinArtDebug(sDebug$)
    If (FabsErrf% = 0) Then
        Asatz& = FabsRecno&
        ast.GetRecord (Asatz& + 1)
        
        If (SrcAep# <> 0) Then
            ast.Aep = SrcAep#
        End If
        If (SrcAvp# <> 0) Then
            ast.avp = SrcAvp#
        End If
        If (SrcKp# <> 0) Then
            ast.kp = SrcKp#
        End If
        
        ast.PutRecord (Asatz& + 1)
        
        sDebug$ = "ast.PutRecord " + Format(Asatz&, "0")
        Call WinArtDebug(sDebug$)
    End If
End If

If (FabsErrf% = 0) Then
    FabsErrf% = ass.IndexSearch(0, StammdatenPzn$, FabsRecno&)
    sDebug$ = "ass.IndexSearch(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + StammdatenPzn$
    Call WinArtDebug(sDebug$)
End If
If (FabsErrf% = 0) Then
    Ssatz& = FabsRecno&
    ass.GetRecord (Ssatz& + 1)
    OrgEan$ = CheckEan$(ass.ean)

    FabsErrf% = ass.IndexSearch(0, SrcPzn$, FabsRecno&)
    sDebug$ = "ass.IndexSearch(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + SrcPzn$
    Call WinArtDebug(sDebug$)
    If (FabsErrf% = 0) Then
        ass.GetRecord (FabsRecno& + 1)
        SrcEan$ = CheckEan$(ass.ean)
        ass.pzn = StammdatenPzn$
        If (chkCopyStat(0) = 0) Then
            ass.ean = OrgEan$
        End If
        NewEan$ = CheckEan$(ass.ean)
        ass.PutRecord (Ssatz& + 1)
    
        sDebug$ = "ass.PutRecord " + Format(Ssatz&, "0")
        Call WinArtDebug(sDebug$)
        
        If (NewEan$ <> OrgEan$) Then
            FabsErrf% = ass.IndexReplace(1, Ssatz&, OrgEan$, NewEan$, FabsRecno&)
            sDebug$ = "ass.IndexReplace(1) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + OrgEan$ + "   " + NewEan$
            Call WinArtDebug(sDebug$)
        End If
    End If
End If
If (FabsErrf% = 0) Then
    If (chkCopyStat(2)) Then
        Call frmArtStamm.ArtikelLöschen(SrcPzn$, 2)
    ElseIf (chkCopyStat(0)) And (Trim(NewEan$) <> "") Then
        Call MsgBox("Achtung: der Strichcode ist nun doppelt gespeichert !!!", vbInformation)
    End If

    If (chkCopyStat(3)) Then
        Call frmArtStamm.ArtikelLöschen(SrcPzn$, 1)
    End If
End If

If (FabsErrf% <> 0) Then
    sDebug$ = "Übernahme nicht durchführbar! Bitte Artikeldaten reorganisieren!"
    Call MsgBox(sDebug$, vbOKOnly Or vbCritical)
    Call WinArtDebug(sDebug$)
End If
        

'NNAEP
FabsErrf% = nnek.IndexSearch(0, SrcPzn$, FabsRecno&)
If (FabsErrf% = 0) Then
    nnek.GetRecord (FabsRecno& + 1)

    FabsErrf% = nnek.IndexSearch(0, StammdatenPzn$, FabsRecno&)
    If (FabsErrf% > 0) Then
        FabsErrf% = nnek.IndexInsert(0, StammdatenPzn$, FabsRecno&)
        sDebug$ = "nnek.IndexInsert(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "   " + StammdatenPzn$
        Call WinArtDebug(sDebug$)
    End If
    If (FabsErrf% = 0) Then
        Nsatz& = FabsRecno&
        nnek.pzn = StammdatenPzn$
        nnek.PutRecord (Nsatz& + 1)
    
        sDebug$ = "nnek.PutRecord: " + Format(Nsatz&, "0")
        Call WinArtDebug(sDebug$)
        
        nnek.GetFirstRecord
        If (Nsatz& > nnek.ErstMax) Then
            nnek.ErstMax = Nsatz&
            nnek.PutRecord (1)
            sDebug$ = "nnek.erstmax: " + Format(nnek.ErstMax, "0")
            Call WinArtDebug(sDebug$)
        End If
    End If
End If

'If f.nn% > 0 And altnnsatz > 0 Then   '1.43
'        GET #f.nn%, altnnsatz + 1
'        LSet f.nn$ = String$(Len(f.nn$), 0)
'        PUT #f.nn%, altnnsatz + 1
'        Cmnd$ = "D\" + Str$(altnnsatz) + "\N\11\" + altPzn$: GoSub fabs: If errf% <> 0 Then Error 255
'End If

Call DefErrPop
End Sub
