VERSION 5.00
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlbutton.ocx"
Begin VB.Form frmCopyStat 
   AutoRedraw      =   -1  'True
   Caption         =   "Artikeldaten übernehmen"
   ClientHeight    =   7770
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7590
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7770
   ScaleWidth      =   7590
   Begin VB.PictureBox picfmeCopyStatParameter 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   3735
      Left            =   600
      ScaleHeight     =   3735
      ScaleWidth      =   5775
      TabIndex        =   5
      Tag             =   "Übernahme-Parameter"
      Top             =   2640
      Width           =   5775
      Begin VB.OptionButton optCopyStat 
         Caption         =   "Artikeldaten des Quell-Artikels& beibehalten"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   9
         Top             =   3120
         Width           =   4815
      End
      Begin VB.OptionButton optCopyStat 
         Caption         =   "Quell-Artikel vom &Lager nehmen"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   8
         Top             =   2760
         Width           =   4815
      End
      Begin VB.CheckBox chkCopyStat 
         Caption         =   "&Preise übernehmen"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   600
         Width           =   2895
      End
      Begin VB.CheckBox chkCopyStat 
         Caption         =   "Strich&code übernehmen"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   6
         Top             =   120
         Width           =   2775
      End
      Begin VB.Label lbloptCopyStat 
         Caption         =   "aaa"
         Height          =   255
         Index           =   0
         Left            =   3960
         TabIndex        =   18
         Top             =   2400
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.Label lblchkCopyStat 
         Caption         =   "aaa"
         Height          =   255
         Index           =   0
         Left            =   4200
         TabIndex        =   17
         Top             =   240
         Visible         =   0   'False
         Width           =   1335
      End
   End
   Begin VB.PictureBox picfmeCopyStatArtikel 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   1575
      Left            =   600
      ScaleHeight     =   1575
      ScaleWidth      =   4695
      TabIndex        =   0
      Tag             =   "Betroffene Artikel"
      Top             =   720
      Width           =   4695
      Begin VB.Label lblCopyStat 
         Caption         =   "Quelle"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   1
         Top             =   240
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
         Top             =   120
         Width           =   3615
      End
      Begin VB.Label lblCopyStat 
         Caption         =   "Ziel"
         Height          =   375
         Index           =   1
         Left            =   120
         TabIndex        =   3
         Top             =   720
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
         Index           =   1
         Left            =   2280
         TabIndex        =   4
         Top             =   720
         Width           =   3615
      End
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   6600
      Picture         =   "CopyStat.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   6840
      Picture         =   "CopyStat.frx":00A9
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
      Index           =   2
      Left            =   7080
      Picture         =   "CopyStat.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1680
      TabIndex        =   10
      Top             =   6600
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3600
      TabIndex        =   11
      Top             =   6600
      Width           =   1200
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   3360
      TabIndex        =   15
      Top             =   7200
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   1920
      TabIndex        =   16
      Top             =   7200
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
End
Attribute VB_Name = "frmCopyStat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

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

Call frmAction.StammdatenBefuellen
Call frmAction.DisableAuswahl
        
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

Call MessageBox("Übernahme der Artikeldaten abgebrochen!", vbInformation)

Unload Me

Call DefErrPop
End Sub

Private Sub chkCopyStat_Click(index As Integer)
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

If (index = 0) Then
'    chkCopyStat(2).Value = chkCopyStat(0).Value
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
Dim sp&, lColor&(1)
Dim h$, h2$, DestPzn$, DestTxt$
Dim c As Control

With frmAction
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

With picfmeCopyStatArtikel
    .Left = wpara.LinksX
    .Top = wpara.TitelY
    .Width = lblCopyStatWert(0).Left + lblCopyStatWert(0).Width + 2 * wpara.LinksX
    .Height = lblCopyStatWert(1).Top + lblCopyStatWert(1).Height + wpara.TitelY
End With



With chkCopyStat(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
End With
For i% = 1 To 1
    With chkCopyStat(i%)
        .Left = chkCopyStat(0).Left
        .Top = chkCopyStat(i% - 1).Top + chkCopyStat(i% - 1).Height + 300
    End With
Next i%

With optCopyStat(0)
    .Left = wpara.LinksX
    .Top = chkCopyStat(1).Top + chkCopyStat(1).Height + 450
End With
For i% = 1 To 1
    With optCopyStat(i%)
        .Left = optCopyStat(0).Left
        .Top = optCopyStat(i% - 1).Top + optCopyStat(i% - 1).Height + 60
    End With
Next i%
'chkCopyStat(3).Visible = False

With picfmeCopyStatParameter
    .Left = wpara.LinksX
    .Top = picfmeCopyStatArtikel.Top + picfmeCopyStatArtikel.Height + 300
    .Width = picfmeCopyStatArtikel.Width
'    .Height = chkCopyStat(3).Top + chkCopyStat(3).Height + wpara.TitelY
    .Height = optCopyStat(1).Top + optCopyStat(1).Height + wpara.TitelY
End With


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = picfmeCopyStatArtikel.Width + 3 * wpara.LinksX

With cmdOk
    .Top = picfmeCopyStatParameter.Top + picfmeCopyStatParameter.Height + 450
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
    
'    picfmeCopyStatArtikel.Top = picfmeCopyStatArtikel.Top + iAdd2
'    picfmeCopyStatParameter.Top = picfmeCopyStatParameter.Top + iAdd2
'    cmdOk.Top = cmdOk.Top + iAdd2
'    cmdEsc.Top = cmdEsc.Top + iAdd2
    
    Height = Height + iAdd2
    Width = Width + iAdd2
    
    With nlcmdOk
        .Init
'        .Left = (Me.ScaleWidth - 2 * .Width - 300)
        .Top = picfmeCopyStatParameter.Top + picfmeCopyStatParameter.Height + iAdd + 600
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

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)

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
                If (c.Name = "chkCopyStat") Then
                    If (c.index > 0) Then
                        Load lblchkCopyStat(c.index)
                    End If
                    With lblchkCopyStat(c.index)
                        .BackStyle = 0 'duchsichtig
                        .Caption = c.Caption
                        .Left = c.Left + c.Width + 60
                        .Top = c.Top
                        .Width = TextWidth(.Caption) + 90
                        .TabIndex = c.TabIndex
                        .Visible = True
                    End With
                ElseIf (c.Name = "optCopyStat") Then
                    If (c.index > 0) Then
                        Load lbloptCopyStat(c.index)
                    End If
                    With lbloptCopyStat(c.index)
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
    Call wpara.NewLineFrame(Me)
    
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
End If
'''''''''

Me.Top = (Screen.Height - Height) / 2
Me.Left = (Screen.Width - Width) / 2

For i% = 0 To 1
    chkCopyStat(i%).Value = 1
Next i%
optCopyStat(0).Value = True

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
Dim i%
Dim lRecs&
Dim SrcAep#, SrcAvp#, SrcKp#
Dim h$, NewEan$, OrgEan$, sDebug$
        
sDebug$ = ""
Call WinArtDebug(sDebug$)
sDebug$ = "CopyStatAction von " + SrcPzn$ + " auf " + StammdatenPzn$
Call WinArtDebug(sDebug$)

FabsErrf% = 0

If (chkCopyStat(1)) Then
'    FabsErrf% = ast.IndexSearch(0, SrcPzn$, FabsRecno&)
'    sDebug$ = "ast.IndexSearch(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + SrcPzn$
'    Call WinArtDebug(sDebug$)
'    If (FabsErrf% = 0) Then
'        ast.GetRecord (FabsRecno& + 1)
'    End If
        
    SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SrcPzn
'    SQLStr = SQLStr + " AND LagerKz<>0"
    FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
    ArtikelRec.Close
Else
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + StammdatenPzn$
    'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    On Error Resume Next
    TaxeRec.Close
    Err.Clear
    On Error GoTo DefErr
    TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
    If (TaxeRec.EOF = False) Then
        FabsErrf = 0
        Call Taxe2ast(StammdatenPzn$)
    End If
End If
    
If (FabsErrf% = 0) Then
    SrcAep# = ast.Aep
    SrcAvp# = ast.avp
    SrcKp# = ast.kp
    
    SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + StammdatenPzn
'    SQLStr = SQLStr + " AND LagerKz<>0"
    FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
    If (FabsErrf = 0) Then
        If (SrcAep# <> 0) Then
            ast.Aep = SrcAep#
        End If
        If (SrcAvp# <> 0) Then
            ast.avp = SrcAvp#
        End If
        If (SrcKp# <> 0) Then
            ast.kp = SrcKp#
        End If
        
        SQLStr = "UPDATE Artikel SET"
        SQLStr = SQLStr + " EK=" + uFormat(ast.Aep, "0.00")
        SQLStr = SQLStr + ", VK=" + uFormat(ast.avp, "0.00")
        SQLStr = SQLStr + ", KP=" + uFormat(ast.kp, "0.00")
        SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
    ArtikelRec.Close
End If

NewEan = ""
If (FabsErrf% = 0) Then
    SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SrcPzn
'    SQLStr = SQLStr + " AND LagerKz<>0"
    FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
    If (FabsErrf = 0) Then
        NewEan = Trim(ass.ean)
        
        SQLStr = "UPDATE Artikel SET"
        SQLStr = SQLStr + " Poslag=" + CStr(ass.poslag)
        SQLStr = SQLStr + ", OptBM=" + uFormat(ass.opt, "0.0")
        SQLStr = SQLStr + ", Lief=" + CStr(ass.Lief)
        SQLStr = SQLStr + ", BM=" + CStr(ass.bm)
        SQLStr = SQLStr + ", MM=" + CStr(ass.mm)
        SQLStr = SQLStr + ", vBM=" + CStr(ass.vbm)
        SQLStr = SQLStr + ", vMM=" + CStr(ass.vmm)
        SQLStr = SQLStr + ", halt='" + SqlString(ass.halt) + "'"
                
'        h = sDate(ass.lld)
'        If (h = "") Then
'            h = "01.01.1900"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
        h = OpDatum2String(ass.lld)
        SQLStr = SQLStr + ", LetztLieferDatum='" + h + "'"
        
        SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(ass.llm)
        
'        h = sDate(ass.abl1)
'        If (h = "") Then
'            h = "01.01.1900"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
        h = OpDatum2String(ass.abl1)
        SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
        
'        h = sDate(ass.abl2)
'        If (h = "") Then
'            h = "01.01.1900"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
        h = OpDatum2String(ass.abl2)
        SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
        
        SQLStr = SQLStr + ", Lag=" + CStr(ass.lag)
        SQLStr = SQLStr + ", pp='" + SqlString(ass.pp) + "'"
        
        If (chkCopyStat(0)) Then
            SQLStr = SQLStr + ", Ean='" + SqlString(ass.ean) + "'"
        End If
    
'        h = sDate(ass.anlage)
'        If (h = "") Then
'            h = "01.01.1900"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
        h = OpDatum2String(ass.anlage)
        SQLStr = SQLStr + ", AnlageDatum='" + h + "'"
    
        SQLStr = SQLStr + ", TaraPlatz=" + CStr(ass.tplatz)
        SQLStr = SQLStr + ", TaraLager=" + CStr(ass.tlager)
        SQLStr = SQLStr + ", TaraMM=" + CStr(ass.tmm)
        SQLStr = SQLStr + ", FilialePlatz=" + CStr(ass.fplatz)
        SQLStr = SQLStr + ", FilialeLager=" + CStr(ass.flager)
        SQLStr = SQLStr + ", FilialeMM=" + CStr(ass.fmm)
        SQLStr = SQLStr + ", Pk=" + CStr(ass.pk)
        SQLStr = SQLStr + ", LagerBew='" + SqlString(ass.lagbew) + "'"
        SQLStr = SQLStr + ", Lac2='" + SqlString(ass.Lac2) + "'"
        SQLStr = SQLStr + ", RowaÜberlagerKz='" + SqlString(ass.RowaUeberLagerKz) + "'"
    
        For i = 1 To 4
            SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "=" + CStr(ass.Max(i - 1))
            SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "=" + CStr(ass.akt(i - 1))
            SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "=" + CStr(ass.min(i - 1))
        Next i
    
        SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
    
'    If (Artikel.SqlServerDB) Then
'        SQLStr$ = "DELETE ABGABEN WHERE Pzn=" + StammdatenPzn
'        Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'        SQLStr$ = "DELETE Lieferungen WHERE Pzn=" + StammdatenPzn
'        Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'    Else
'        SQLStr$ = "DELETE * FROM ABGABEN WHERE Pzn=" + StammdatenPzn
'        Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'        SQLStr$ = "DELETE * FROM Lieferungen WHERE Pzn=" + StammdatenPzn
'        Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'    End If

    SQLStr$ = "SELECT * FROM Abgaben WHERE PZN = " + SrcPzn
    SQLStr = SQLStr + " ORDER BY Datum DESC"
    AbgabenRec.Open SQLStr, Artikel.ActiveConn
    Do
        If (AbgabenRec.EOF) Then
            Exit Do
        End If
        
        h = Format(AbgabenRec!datum, "DD.MM.YYYY")
        SQLStr = "INSERT INTO Abgaben (Pzn,Datum,AbgabeMenge)"
        SQLStr = SQLStr + " VALUES (" + StammdatenPzn$ + "," + "'" + h + "'" + "," + CStr(CheckNullLong(AbgabenRec!AbgabeMenge))
        SQLStr = SQLStr + ")"
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        
        AbgabenRec.MoveNext
    Loop
    AbgabenRec.Close
    
    SQLStr$ = "SELECT * FROM Lieferungen WHERE PZN = " + SrcPzn
    SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
    LieferungenRec.Open SQLStr, Artikel.ActiveConn
    Do
        If (LieferungenRec.EOF) Then
            Exit Do
        End If
        
        h = Format(LieferungenRec!BelegDatum, "DD.MM.YYYY")
        SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR,RetMenge,Art,NNAEP,Beleg)"
        SQLStr = SQLStr + " VALUES (" + StammdatenPzn$ + "," + "'" + h + "'" + "," + CStr(CheckNullLong(LieferungenRec!LiefNr))
        SQLStr = SQLStr + "," + CStr(CheckNullLong(LieferungenRec!lm))
        SQLStr = SQLStr + "," + CStr(CheckNullLong(LieferungenRec!rm)) + "," + CStr(CheckNullLong(LieferungenRec!NR))
        SQLStr = SQLStr + "," + CStr(CheckNullLong(LieferungenRec!RetMenge)) + "," + CStr(CheckNullLong(LieferungenRec!art))
        SQLStr = SQLStr + "," + uFormat(CheckNullDouble(LieferungenRec!NNAEP), "0.00") + "," + "'" + CheckNullStr(LieferungenRec!Beleg) + "'"
        SQLStr = SQLStr + ")"
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        
        LieferungenRec.MoveNext
    Loop
    LieferungenRec.Close
    
    If (LagerOk) Then
        SQLStr = "DELETE * FROM Lagereinteilung "
        SQLStr = SQLStr + " WHERE PZN=" + StammdatenPzn
        LagerDB.Execute (SQLStr)
        DBEngine.Idle dbRefreshCache
        
        SQLStr = "SELECT * FROM LagerEinteilung WHERE PZN=" + SrcPzn
        Set LagerRec = LagerDB.OpenRecordset(SQLStr)
        Do
            If (LagerRec.EOF) Then
                Exit Do
            End If
            
            SQLStr = "INSERT INTO LagerEinteilung (Pzn,LagerId,Ist,Min,Max)"
            SQLStr = SQLStr + " VALUES (" + StammdatenPzn$ + "," + CStr(CheckNullLong(LagerRec!LagerId))
            SQLStr = SQLStr + "," + CStr(CheckNullLong(LagerRec!Ist)) + "," + CStr(CheckNullLong(LagerRec!min)) + "," + CStr(CheckNullLong(LagerRec!Max))
            SQLStr = SQLStr + ")"
            LagerDB.Execute (SQLStr)
            DBEngine.Idle dbRefreshCache
            
            LagerRec.MoveNext
        Loop
    End If


'    SQLStr$ = "UPDATE ABGABEN SET Pzn=" + StammdatenPzn + " WHERE Pzn=" + SrcPzn
'    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'    SQLStr$ = "UPDATE LIEFERUNGEN SET Pzn=" + StammdatenPzn + " WHERE Pzn=" + SrcPzn
'    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
End If
If (FabsErrf% = 0) Then
'    If (chkCopyStat(2)) Then
'        Call frmAction.ArtikelLöschen(SrcPzn$, 2)
'    ElseIf (chkCopyStat(0)) And (Trim(NewEan$) <> "") Then
'        Call MessageBox("Achtung: der Strichcode ist nun doppelt gespeichert !!!", vbInformation)
'    End If
'
'    If (chkCopyStat(3)) Then
'        Call frmAction.ArtikelLöschen(SrcPzn$, 1)
'    End If
    
    If (optCopyStat(0).Value) Then
        Call ArtikelLöschen(SrcPzn$, 2)
    ElseIf (Trim(NewEan$) <> "") Then
        Call MessageBox("Achtung: der Strichcode ist nun doppelt gespeichert !!!", vbInformation)
    End If
End If

If (FabsErrf% <> 0) Then
    sDebug$ = "Übernahme nicht durchführbar! Bitte Artikeldaten reorganisieren!"
    Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
    Call WinArtDebug(sDebug$)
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

Private Sub picControlBox_Click(index As Integer)

If (index = 0) Then
    Me.WindowState = vbMinimized
ElseIf (index = 1) Then
    Me.WindowState = vbNormal
Else
    Unload Me
End If

End Sub

Private Sub lblchkCopyStat_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblchkCopyStat_Click")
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

With chkCopyStat(index)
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

Private Sub chkCopyStat_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkCopyStat_GotFocus")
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

Call nlCheckBox(chkCopyStat(index).Name, index)

Call DefErrPop
End Sub

Private Sub chkCopyStat_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkCopyStat_LostFocus")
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

Call nlCheckBox(chkCopyStat(index).Name, index, 0)

Call DefErrPop
End Sub

Private Sub lbloptCopyStat_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lbloptCopyStat_Click")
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

With optCopyStat(index)
    If (.Enabled) Then
        .SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub optCopyStat_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optCopyStat_GotFocus")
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

Call nlCheckBox(optCopyStat(index).Name, index)

Call DefErrPop
End Sub

Private Sub optCopyStat_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optCopyStat_LostFocus")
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

Call nlCheckBox(optCopyStat(index).Name, index, 0)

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
