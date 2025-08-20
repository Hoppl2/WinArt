VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmAufTab 
   Caption         =   "Kalkulations-Tabellen"
   ClientHeight    =   7620
   ClientLeft      =   -15
   ClientTop       =   585
   ClientWidth     =   8610
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   8610
   Begin VB.CommandButton cmdAMPV 
      Caption         =   "&AMPV"
      Height          =   450
      Left            =   2280
      TabIndex        =   2
      Top             =   4920
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdF5 
      Caption         =   "Entfernen (F5)"
      Height          =   450
      Left            =   7080
      TabIndex        =   6
      Top             =   6000
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdF2 
      Caption         =   "Einfügen (F2)"
      Height          =   450
      Left            =   5760
      TabIndex        =   5
      Top             =   6000
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2280
      TabIndex        =   8
      Top             =   6240
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   840
      TabIndex        =   7
      Top             =   6240
      Width           =   1200
   End
   Begin TabDlg.SSTab tabOptionen 
      Height          =   6765
      Left            =   360
      TabIndex        =   9
      Top             =   360
      Width           =   10380
      _ExtentX        =   18309
      _ExtentY        =   11933
      _Version        =   393216
      Style           =   1
      Tabs            =   2
      Tab             =   1
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&1 - Aufschlagstab."
      TabPicture(0)   =   "AufTab.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "fmeWuOptionen(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "&2 - Preiserstellung"
      TabPicture(1)   =   "AufTab.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "fmeWuOptionen(1)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame fmeWuOptionen 
         Caption         =   "Frame1"
         Height          =   2415
         Index           =   1
         Left            =   600
         TabIndex        =   4
         Top             =   540
         Width           =   6975
         Begin MSFlexGridLib.MSFlexGrid flxOptionen 
            Height          =   1560
            Index           =   1
            Left            =   2280
            TabIndex        =   1
            Top             =   600
            Width           =   3495
            _ExtentX        =   6165
            _ExtentY        =   2752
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
      Begin VB.Frame fmeWuOptionen 
         Caption         =   "Frame1"
         Height          =   3015
         Index           =   0
         Left            =   -74400
         TabIndex        =   3
         Top             =   540
         Width           =   7215
         Begin MSFlexGridLib.MSFlexGrid flxOptionen 
            Height          =   720
            Index           =   0
            Left            =   1800
            TabIndex        =   0
            Top             =   1200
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
   End
End
Attribute VB_Name = "frmAufTab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DefErrModul = "AUFTAB.FRM"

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
        
With flxOptionen(tabOptionen.Tab)
    For j% = (.Rows - 2) To .row Step -1
        For i% = 0 To .Cols - 1
            .TextMatrix(j% + 1, i%) = .TextMatrix(j%, i%)
        Next i%
    Next j%
    For i% = 0 To .Cols - 1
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
Dim i%, start%, hTab%

hTab% = tabOptionen.Tab
With flxOptionen(hTab%)
    start% = 0
    If (hTab% = 0) Then start% = 1
    For i% = start% To (.Cols - 1)
        .TextMatrix(.row, i%) = ""
    Next i%
End With

Call DefErrPop
End Sub

Private Sub cmdAMPV_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdAMPV_Click")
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
Dim i%, start%, hTab%

hTab% = tabOptionen.Tab
With flxOptionen(hTab%)
    .TextMatrix(.row, 2) = "AMPV"
    .SetFocus
End With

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
Dim i%, j%, l%, hTab%, row%, col%, Anzgefunden%, ind%, gef%(19)
Dim uhr%, st%, min%, MultiAuswahl%, LiefGef%, BmMulti%
Dim h$, h2$, s$, BetrLief$, Lief2$

If (ActiveControl.Name = cmdOk.Name) Then
    Call AuslesenFlexKontrollen
    Call SpeicherIniAufschlagsTabelle
    Call SpeicherIniRundungen

    Unload Me
Else
    hTab% = tabOptionen.Tab
    If (hTab% < 5) Then
        row% = flxOptionen(hTab%).row
        col% = flxOptionen(hTab%).col
        If (hTab% = 0) And (row% = MAX_AUFSCHLAEGE) Then
            Call MessageBox("Falls Sie in dieser Zeile Werte eintragen, werden diese zur Kalkulation der Besorger herangezogen !", vbInformation)
        End If
        
        s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, 0))
        
        Select Case flxOptionen(hTab%).col
            Case 0
                If (hTab% = 1) Then
                    Call EditOptionenLst
                End If
            Case 1
                Call EditOptionenLst
            Case 2
                Call EditOptionenTxt
            Case 3
                Call EditOptionenTxt
        End Select
    End If
End If

Call DefErrPop
End Sub

Private Sub flxOptionen_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_KeyDown")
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

Private Sub flxOptionen_KeyPress(index As Integer, KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_KeyPress")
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

'If (KeyAscii = Asc("<")) Then
'    cmdChange(0).Value = True
'ElseIf (KeyAscii = Asc(">")) Then
'    cmdChange(1).Value = True
'End If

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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim h$, h2$, FormStr$


Call wpara.InitFont(Me)

Hoehe2% = 0
Breite2% = 0

tabOptionen.Left = wpara.LinksX
tabOptionen.Top = wpara.TitelY

For j% = 0 To 1
    With flxOptionen(j%)
        .Rows = 2
        .FixedRows = 1
        
        .Top = 3 * wpara.TitelY
        .Left = wpara.LinksX
        .Height = .RowHeight(0) * 11 + 90
        
        If (j% = 0) Then
            .Cols = 3
            FormStr$ = "^Nr|^Preisbasis|^+ Aufschlag in %"
        ElseIf (j% = 1) Then
            .Cols = 5
            FormStr$ = "^Wert1|^Bedingung|^Wert2|^Rundung"
        End If
        FormStr$ = FormStr$ + "|^ "
       
        .FormatString = FormStr$
        .Rows = 1
        .SelectionMode = flexSelectionFree
    End With
Next j%
        


Font.Bold = False   ' True

tabOptionen.Tab = 0
With flxOptionen(0)
    .Width = TextWidth(String(40, "W")) + 90
    .ColWidth(0) = TextWidth("9999")
    .ColWidth(1) = .Width / 2
    .ColWidth(2) = 0
    .ColWidth(3) = 0

    spBreite% = 0
    For i% = 0 To (.Cols - 2)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(2) = .Width - spBreite% - 90
End With

tabOptionen.Tab = 1
With flxOptionen(1)
    .Width = flxOptionen(0).Width
    
    .ColWidth(0) = 0
    .ColWidth(1) = TextWidth(" Bedingung  ")
    .ColWidth(2) = TextWidth(" Bedingung  ")
    .ColWidth(3) = TextWidth(" Bedingung       ")
    .ColWidth(4) = 0
    
    spBreite% = 0
    For i% = 1 To .Cols - 2
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(0) = .Width - spBreite% - 90
End With

'''''''''''''''''''''''''''''''''

Call HoleIniAufschlagsTabelle
Call HoleIniRundungen
   
Call OptionenBefuellen
'

fmeWuOptionen(0).Left = wpara.LinksX
fmeWuOptionen(0).Top = 900


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

cmdF2.Width = TextWidth(cmdF5.Caption) + 150
cmdF2.Height = wpara.ButtonY
cmdF2.Left = tabOptionen.Left + fmeWuOptionen(0).Left + flxOptionen(0).Left + flxOptionen(0).Width + 150
cmdF2.Top = tabOptionen.Top + fmeWuOptionen(0).Top + flxOptionen(0).Top

Hoehe1% = flxOptionen(1).Top + flxOptionen(1).Height + 180
Hoehe2% = Hoehe1%

Breite1% = cmdF2.Left + cmdF2.Width + wpara.LinksX - tabOptionen.Left
Breite2% = Breite1%

'------------------------
''''''''''''''''''''''''''''


With fmeWuOptionen(0)
    .Left = wpara.LinksX
    .Top = 900
    
    If (Hoehe1% > Hoehe2%) Then
        .Height = Hoehe1%
    Else
        .Height = Hoehe2%
    End If
    If (Breite1% > Breite2%) Then
        .Width = Breite1%
    Else
        .Width = Breite2%
    End If
    
    .Caption = ""
End With
For i% = 1 To 1
    With fmeWuOptionen(i%)
        .Left = fmeWuOptionen(0).Left
        .Top = fmeWuOptionen(0).Top
        .Width = fmeWuOptionen(0).Width
        .Height = fmeWuOptionen(0).Height
        .Caption = ""
    End With
Next i%

With tabOptionen
    .Width = fmeWuOptionen(0).Left + fmeWuOptionen(0).Width + 2 * wpara.LinksX
    .Height = fmeWuOptionen(0).Top + fmeWuOptionen(0).Height + wpara.TitelY
End With


cmdF5.Width = cmdF2.Width
cmdF5.Height = cmdF2.Height
cmdF5.Left = cmdF2.Left
cmdF5.Top = cmdF2.Top + cmdF2.Height + 90

cmdAMPV.Width = cmdF2.Width
cmdAMPV.Height = cmdF2.Height
cmdAMPV.Left = cmdF2.Left
cmdAMPV.Top = cmdF2.Top

cmdOk.Top = tabOptionen.Top + tabOptionen.Height + 150
cmdEsc.Top = cmdOk.Top

Me.Width = tabOptionen.Width + 2 * wpara.LinksX

cmdOk.Width = wpara.ButtonX
cmdOk.Height = wpara.ButtonY
cmdEsc.Width = wpara.ButtonX
cmdEsc.Height = wpara.ButtonY
cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

Breite1% = frmAction.Left + (frmAction.Width - Me.Width) / 2
If (Breite1% < 0) Then Breite1% = 0
Me.Left = Breite1%
Hoehe1% = frmAction.Top + (frmAction.Height - Me.Height) / 2
If (Hoehe1% < 0) Then Hoehe1% = 0
Me.Top = Hoehe1%


tabOptionen.Tab = 0
Call TabDisable
fmeWuOptionen(0).Visible = True
cmdAMPV.Visible = True
cmdF2.Visible = False
cmdF5.Visible = True

Call DefErrPop
End Sub

Private Sub tabOptionen_Click(PreviousTab As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tabOptionen_Click")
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
If (tabOptionen.Visible = False) Then Call DefErrPop: Exit Sub

Call TabDisable
Call TabEnable(tabOptionen.Tab)

'Select Case tabOptionen.Tab
'    Case 0
'        flxOptionen(0).SetFocus
'    Case 1
'        flxOptionen(1).SetFocus
'    Case 2
'        flxOptionen(2).SetFocus
'    Case 3
'        txtOptionenAutomatik(0).SetFocus
'End Select

Call DefErrPop
End Sub

Sub OptionenBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OptionenBefuellen")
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
Dim i%, j%, k%, l%, ind%
Dim h$, h2$, h3$

For j% = 0 To 1
    With flxOptionen(j%)
        .Rows = 1
        If (j% = 0) Then
            For i% = 0 To (MAX_AUFSCHLAEGE - 1)
                If (i% = (MAX_AUFSCHLAEGE - 1)) Then
                    h$ = "v"
                Else
                    h$ = Str$(i% + 1)
                End If
                ind% = AufschlagsTabelle(i%).PreisBasis
                If (ind% > 0) Then
                    If (ind% = 1) Then
                        h2$ = "NN-AEP"
                    ElseIf (ind% = 2) Then
                        h2$ = "Stamm-AEP"
                    Else
                        h2$ = "Taxe-AEP"
                    End If
                    h$ = h$ + vbTab + h2$ + vbTab
                    If (AufschlagsTabelle(i%).Aufschlag = 211) Then
                        h2$ = "AMPV"
                    Else
                        h2$ = Str$(AufschlagsTabelle(i%).Aufschlag)
                    End If
                    h$ = h$ + h2$
                End If
                .AddItem h$
            Next i%
            .Rows = MAX_AUFSCHLAEGE + 1
            .FillStyle = flexFillRepeat
            .row = .Rows - 1
            .col = 0
            .RowSel = .row
            .ColSel = .Cols - 1
            .CellBackColor = vbWhite
            .FillStyle = flexFillSingle
        ElseIf (j% = 1) Then
            For i% = 0 To (AnzRundungen% - 1)
                h$ = RTrim$(Rundungen(i%).bedingung.wert1)
                h$ = h$ + vbTab + RTrim$(Rundungen(i%).bedingung.op)
                h$ = h$ + vbTab + RTrim$(Rundungen(i%).bedingung.wert2)
                h$ = h$ + vbTab + RTrim$(Rundungen(i%).Gerundet)
                .AddItem h$
            Next i%
            .Rows = MAX_RUNDUNGEN
        End If
        .row = 1
        .col = 0
    End With
Next j%

Call DefErrPop
End Sub

Private Sub flxOptionen_DblClick(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_DblClick")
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

Call cmdOk_Click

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
Dim i%, j%, k%, ind%
Dim h$, Send$, BetrLief$, Lief2$, BetrTage$, tag$, Aktiv$

With flxOptionen(0)
    For i% = 1 To (.Rows - 1)
        h$ = RTrim$(.TextMatrix(i%, 1))
        If (h$ <> "") Then
            If (h$ = "NN-AEP") Then
                ind% = 1
            ElseIf (h$ = "Stamm-AEP") Then
                ind% = 2
            ElseIf (h$ = "Taxe-AEP") Then
                ind% = 3
            End If
        Else
            ind% = 0
        End If
        AufschlagsTabelle(i% - 1).PreisBasis = ind%
        If (ind% > 0) Then
            h$ = RTrim$(.TextMatrix(i%, 2))
            If (h$ = "AMPV") Then
                AufschlagsTabelle(i% - 1).Aufschlag = 211
            Else
                AufschlagsTabelle(i% - 1).Aufschlag = Val(h$)
            End If
        End If
    Next i%
End With

With flxOptionen(1)
    j% = 0
    For i% = 1 To (.Rows - 1)
        h$ = RTrim$(.TextMatrix(i%, 0))
        If (h$ <> "") Then
            Rundungen(j%).bedingung.wert1 = h$
            Rundungen(j%).bedingung.op = RTrim$(.TextMatrix(i%, 1))
            
            h$ = RTrim$(.TextMatrix(i%, 2))
            Rundungen(j%).bedingung.wert2 = h$
            
            h$ = RTrim$(.TextMatrix(i%, 3))
            Rundungen(j%).Gerundet = h$
            
            j% = j% + 1
        End If
    Next i%
End With
AnzRundungen% = j%

Call DefErrPop
End Sub

Sub TabDisable()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabDisable")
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

For i% = 0 To 1
    fmeWuOptionen(i%).Visible = False
Next i%

cmdF2.Visible = False
cmdF5.Visible = False
cmdAMPV.Visible = False

Call DefErrPop
End Sub

Sub TabEnable(hTab%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabEnable")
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

fmeWuOptionen(hTab%).Visible = True

flxOptionen(hTab%).Visible = True
flxOptionen(hTab%).SetFocus
If (hTab% = 0) Then
    flxOptionen(hTab%).col = 1
    cmdAMPV.Visible = True
    cmdF5.Visible = True
Else
    cmdF2.Visible = True
    cmdF5.Visible = True
End If

Call DefErrPop
End Sub

Sub EditOptionenLst()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditOptionenLst")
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
Dim i%, hTab%, row%, col%, xBreit%, ind%, aRow%
Dim s$, h$

hTab% = tabOptionen.Tab
row% = flxOptionen(hTab%).row
col% = flxOptionen(hTab%).col
s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, 0))

xBreit% = False
                
With flxOptionen(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            

With frmEdit.lstEdit
    .Clear
    Select Case col%
        Case 0
            If (hTab% = 1) Then
                .AddItem "wenn"
                .AddItem "sonst"
                .AddItem String$(50, "-")
                .AddItem "1.1x"
                .AddItem "1.xx"
                .AddItem String$(50, "-")
                .AddItem "Abbruch:billiger(%)"
                .AddItem "Abbruch:billiger(DM)"
                .AddItem "Abbruch:teurer(%)"
                .AddItem "Abbruch:teurer(DM)"
            End If
            
        Case 1
            If (hTab% = 0) Then
                .AddItem "NN-AEP"
                .AddItem "Stamm-AEP"
                .AddItem "Taxe-AEP"
            ElseIf (hTab% = 1) Then
                .AddItem "<"
                .AddItem "<="
                .AddItem "="
                .AddItem "<>"
                .AddItem ">="
                .AddItem ">"
            End If
            
    
        Case 2
            If (s$ = "Lieferant") Then
                For i% = 1 To AnzLiefNamen%
                    h$ = LiefNamen$(i% - 1)
                    .AddItem h$
                Next i%
            End If
    End Select


    .ListIndex = 0
    s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, col%))
    If (InStr(s$, "*") > 0) Then s$ = "?-fach"
    If (s$ <> "") Then
        If (col% = 5) Or (col% = 6) Then
            s$ = "(" + s$ + ")"
        End If
        For i% = 0 To (.ListCount - 1)
            .ListIndex = i%
            h$ = .text
            If (col% = 4) Or (col% = 5) Then
                If (InStr(h$, s$) > 0) Then
                    Exit For
                End If
            ElseIf (s$ = h$) Then
                Exit For
            End If
        Next i%
    End If
    
    Load frmEdit
    
    With frmEdit
        .Left = tabOptionen.Left + fmeWuOptionen(hTab%).Left + flxOptionen(hTab%).Left + flxOptionen(hTab%).ColPos(col%) + 45
        .Left = .Left + Me.Left + wpara.FrmBorderHeight
'        .Top = tabOptionen.Top + flxOptionen(hTab%).Top + flxOptionen(hTab%).RowPos(1)
        .Top = tabOptionen.Top + fmeWuOptionen(hTab%).Top + flxOptionen(hTab%).Top + flxOptionen(hTab%).RowHeight(0)
        .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        If (xBreit%) Then
            .Width = TextWidth("Zeilenwert-Auftrag (ZW)") + wpara.FrmScrollHeight + 90
        Else
            .Width = flxOptionen(hTab%).ColWidth(col%)
        End If
'        .Height = flxOptionen(hTab%).Height - flxOptionen(hTab%).RowPos(1)
        .Height = flxOptionen(hTab%).Height - flxOptionen(hTab%).RowHeight(0)
    End With
    With frmEdit.lstEdit
        .Height = frmEdit.ScaleHeight
        frmEdit.Height = .Height
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        
        .Visible = True
    End With
    
    frmEdit.Show 1
    
    With flxOptionen(hTab%)
        aRow% = .row
        .row = 0
        .CellFontBold = False
        .row = aRow%
    End With
            

    If (EditErg%) Then

        h$ = EditTxt$
            
            With flxOptionen(hTab%)
                If (Left$(h$, 1) <> "-") Then
                    If (col% = 5) Or (col% = 6) Then
                        ind% = InStr(h$, "(")
                        If (ind% > 0) Then
                            h$ = Mid$(h$, ind% + 1, 2)
                        End If
                    End If
                    .TextMatrix(row%, col%) = h$
                    If (.col < .Cols - 2) Then .col = .col + 1
                    If (.col < .Cols - 2) And (.ColWidth(.col) = 0) Then .col = .col + 1
                End If
            End With
        
    End If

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

EditModus% = 4

hTab% = tabOptionen.Tab
row% = flxOptionen(hTab%).row
col% = flxOptionen(hTab%).col
s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, 0))
iZeilenTyp% = ZeilenTyp%(s$)
                
With flxOptionen(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            
With frmEdit.txtEdit
    Select Case col%
        Case 0, 1
            .MaxLength = 3
            h$ = flxOptionen(hTab%).TextMatrix(row%, col%)
            .text = h$
            EditModus% = 1
        Case 2
            If (hTab% = 0) Then
                .MaxLength = 0
                h$ = flxOptionen(hTab%).TextMatrix(row%, col%)
                .text = h$
            ElseIf (hTab% = 1) Then
                h$ = Trim(flxOptionen(hTab%).TextMatrix(row%, col%))
                If (h$ = "") Then
                    If (iZeilenTyp% = 0) Then
                        .MaxLength = 1
                        h$ = "0"
                    ElseIf (iZeilenTyp% = 1) Then
                        .MaxLength = 2
                        h$ = "00"
                    Else
                        .MaxLength = 3
                        h$ = "000"
                    End If
                Else
                    .MaxLength = 0
                End If
                .text = h$
            End If
        Case 3
            If (iZeilenTyp% > 1) Then Call DefErrPop: Exit Sub

            .MaxLength = 4
            h$ = Trim(flxOptionen(hTab%).TextMatrix(row%, col%))
            If (h$ = "") Then
                If (iZeilenTyp% = 0) Then
                    h$ = "1.10"
                ElseIf (iZeilenTyp% = 1) Then
                    h$ = "1.00"
                End If
            Else
                .MaxLength = 0
            End If
            .text = h$
    End Select


    
    Load frmEdit
    
    With frmEdit
        .Left = tabOptionen.Left + fmeWuOptionen(hTab%).Left + flxOptionen(hTab%).Left + flxOptionen(hTab%).ColPos(col%) + 45
        .Left = .Left + Me.Left + wpara.FrmBorderHeight
        .Top = tabOptionen.Top + fmeWuOptionen(hTab%).Top + flxOptionen(hTab%).Top + (row% - flxOptionen(hTab%).TopRow + 1) * flxOptionen(hTab%).RowHeight(0)
        .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxOptionen(hTab%).ColWidth(col%)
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
    
    With flxOptionen(hTab%)
        aRow% = .row
        .row = 0
        .CellFontBold = False
        .row = aRow%
    End With
            

    If (EditErg%) Then

        h$ = UCase$(Trim$(EditTxt$))
        
        With flxOptionen(hTab%)
            flxOptionen(hTab%).TextMatrix(row%, col%) = h$
            If (.col < .Cols - 2) Then .col = .col + 1
            If (.col < .Cols - 2) And (.ColWidth(.col) = 0) Then .col = .col + 1
        End With
    End If

End With

Call DefErrPop
End Sub

