VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAction 
   Caption         =   "Apotheken-Nachrichten-System"
   ClientHeight    =   4590
   ClientLeft      =   90
   ClientTop       =   660
   ClientWidth     =   6885
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "ApoMess.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Quelle
   LinkTopic       =   "Fernsteuerung"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4590
   ScaleWidth      =   6885
   Visible         =   0   'False
   Begin VB.Timer tmrCheck 
      Interval        =   1000
      Left            =   2880
      Top             =   240
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Height          =   450
      Left            =   720
      TabIndex        =   0
      Top             =   2760
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Caption         =   "ESC"
      Height          =   450
      Left            =   2160
      TabIndex        =   1
      Top             =   2760
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxMessage 
      Height          =   615
      Left            =   480
      TabIndex        =   2
      Top             =   240
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      _Version        =   393216
      FixedCols       =   0
      FocusRect       =   0
      HighLight       =   0
      GridLines       =   0
   End
   Begin VB.Menu mnuDatei 
      Caption         =   "&Datei"
      Begin VB.Menu mnuBeenden 
         Caption         =   "&Beenden"
      End
   End
   Begin VB.Menu mnuExtras 
      Caption         =   "E&xtras"
      Begin VB.Menu mnuOptionen 
         Caption         =   "&Optionen ..."
      End
   End
End
Attribute VB_Name = "frmAction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const APOMESS_SECTION = "ApoMessaging"

Dim AnzMulti%, AnfordSpalte0%
Dim ActMessage$

Private Const DefErrModul = "APOMESS.FRM"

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
Dim OrgTimerEnabled%
Dim l&
Dim h$, sPzn$, sInfo$

h$ = Space$(255)
l& = GetPrivateProfileString(APOMESS_SECTION, "Message", h$, h$, 255, INI_DATEI)
sInfo$ = Trim(Left$(h$, l&))

SendMessage$ = ""
If (sInfo$ = "") Then
    SendAnPlatz% = -1
Else
    SendAnPlatz% = Val(Left$(sInfo, 3))
    sPzn$ = Mid$(sInfo$, 4, 7)
    sInfo$ = Mid$(sInfo$, 11)
    
    If (sPzn$ <> "XXXXXXX") Then
        SendMessage$ = Left$(sInfo$, 36) '+ vbCrLf
        h$ = h$ + "  " + SendMessage$
    End If
End If
    
OrgTimerEnabled% = tmrCheck.Enabled
tmrCheck.Enabled = False
Me.Visible = False
frmApoMessNachricht.Show 1
Me.Visible = True
tmrCheck.Enabled = OrgTimerEnabled%

If (SendMessage$ <> "") Then
    Call Message(SendAnPlatz% / 10, SendAnPlatz% Mod 10, SendMessage$)
    cmdOk.Value = True
End If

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
Dim i%
Dim l&
Dim h$, h2$, sDat$(1), sInfo$
Dim iDat As Date

sInfo$ = ""
l& = WritePrivateProfileString(APOMESS_SECTION, "Message", sInfo$, INI_DATEI)
AnzMulti% = 0
l& = WritePrivateProfileString(APOMESS_SECTION, "AnzMulti", Str$(AnzMulti%), INI_DATEI)

Me.Visible = False
Call CheckAktionen(True)

Call DefErrPop
End Sub

Private Sub Form_Load()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtAction_GotFocus")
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
Dim i%, wi%, MaxWi%, yDiff%

Call ApoMessDebug("START")

Call InitFont(Me)

Font.Bold = False   ' True

With flxMessage
    .Left = LINKSX
    .Top = TITELY
    
    .Cols = 2
    .Rows = 2
    .FixedRows = 1
    .FormatString = "<Nachricht|^Anzahl"
    .Rows = .FixedRows
    
    .ColWidth(0) = TextWidth(String(50, "X"))
    .ColWidth(1) = TextWidth(String(10, "X"))
    wi% = 0
    For i% = 0 To (.Cols - 1)
        wi% = wi% + .ColWidth(i%)
    Next i%
    .Width = wi% + 90
    AnfordSpalte0% = .ColWidth(0)

    .Height = .RowHeight(0) * 6 + 90
    
'    .GridLines = flexGridNone
'    .GridLinesFixed = flexGridNone
    .HighLight = flexHighlightNever
    .ScrollBars = flexScrollBarVertical
'    .BackColor = vbWhite
End With

Me.Width = flxMessage.Left + flxMessage.Width + 2 * LINKSX

With cmdOk
    .Caption = "Erledigt (F9)"
    .Width = 1.5 * BUTTONX
    .Height = 1.5 * BUTTONY
'    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Left = flxMessage.Left + (flxMessage.Width - .Width) / 2
    .Top = flxMessage.Top + flxMessage.Height + 450
End With
With cmdEsc
    .Caption = "Nachricht (F5)"
    .Width = TextWidth(.Caption) + 300
    .Height = BUTTONY
'    .Left = cmdOk.Left + .Width + 300
    .Left = flxMessage.Left + flxMessage.Width - .Width
    .Top = cmdOk.Top
End With

Me.Height = cmdOk.Top + cmdOk.Height + TITELY + 90 + 600

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

Call HoleProgIniWerte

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

If (KeyCode = vbKeyF5) Then
    cmdEsc.Value = True
ElseIf (KeyCode = vbKeyF9) And (cmdOk.Visible) Then
    cmdOk.Value = True
End If

Call DefErrPop
End Sub

Private Sub Form_LinkExecute(CmdStr As String, Cancel As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_LinkExecute")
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

Cancel = 0
If (CmdStr = "BEENDEN") Then
    Call mnuBeenden_Click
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

If (UnloadMode = 1) Then
    Call ProgrammEnde
Else
    Cancel = 1
    Me.Visible = False
    tmrCheck.Enabled = True
End If

Call DefErrPop
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_Click")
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
    
Select Case (x \ Screen.TwipsPerPixelX)
    Case WM_LBUTTONDOWN
        If (Me.Visible = False) Then
            tmrCheck.Enabled = False
            Me.WindowState = vbNormal
            Me.Visible = True
'            Height = cmdOk.Top + cmdOk.Height + TITELY + 90 + FrmMenuHeight + FrmCaptionHeight
            Call FensterImVordergrund
        End If
    Case WM_RBUTTONDOWN
    Case WM_LBUTTONDBLCLK, WM_RBUTTONDBLCLK
End Select

Call DefErrPop
End Sub

Private Sub mnuBeenden_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuBeenden_Click")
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
'Close #DruckFile%

Call ProgrammEnde

Call DefErrPop
End Sub

Private Sub mnuOptionen_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuOptionen_Click")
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

frmOptionen.Show 1

Call DefErrPop
End Sub

Private Sub tmrCheck_Timer()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tmrCheck_Timer")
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

tmrCheck.Enabled = False
Call CheckAktionen
tmrCheck.Enabled = True

Call DefErrPop
End Sub

Sub frmActionUnload()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("frmActionUnload")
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
Dim l&

'Call opToolbar.SpeicherIniToolbar
'If (WindowState = vbMaximized) Then
'    l& = WritePrivateProfileString(UserSection$, "StartX", Str$(-9999), INI_DATEI)
'Else
'    l& = WritePrivateProfileString(UserSection$, "StartX", Str$(Left), INI_DATEI)
'    l& = WritePrivateProfileString(UserSection$, "StartY", Str$(Top), INI_DATEI)
'    l& = WritePrivateProfileString(UserSection$, "BreiteX", Str$(Width), INI_DATEI)
'    l& = WritePrivateProfileString(UserSection$, "HoeheY", Str$(Height), INI_DATEI)
'End If

Call KillSysTrayIcon(Me, 1)

Call DefErrPop
End Sub

Sub FensterImVordergrund()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FensterImVordergrund")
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

If (Me.WindowState = vbMinimized) Or (Me.WindowState = vbMaximized) Then Me.WindowState = vbNormal
Me.SetFocus
DoEvents
Call SetWindowPos(Me.hWnd, -1, 0, 0, 0, 0, 3)
'Call SetForegroundWindow(Me.hWnd)

Call DefErrPop
End Sub

Sub CheckAktionen(Optional TuEs% = False)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckAktionen")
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
Dim ind%, TaraNr%
Dim l&, LastCheck&
Dim h$, FlexTitel$
Static LastInfo$
Static LastAnzMulti%

FlexTitel$ = ""

h$ = Space$(255)
l& = GetPrivateProfileString(APOMESS_SECTION, "Message", h$, h$, 255, INI_DATEI)
ActMessage$ = Trim(Left$(h$, l&))

h$ = Space$(255)
l& = GetPrivateProfileString(APOMESS_SECTION, "AnzMulti", h$, h$, 255, INI_DATEI)
AnzMulti% = Val(Trim(Left$(h$, l&)))

If (TuEs% = 0) Then
    h$ = Space$(255)
    l& = GetPrivateProfileString(APOMESS_SECTION, "LastCheck", h$, h$, 255, INI_DATEI)
    h$ = Trim(Left$(h$, l&))
    If (Day(Now) < Val(Left$(h$, 2))) Then
        LastCheck& = 0
    Else
        LastCheck& = xVal(h$)
    End If
    h$ = Format(Now, "DDHHNNSS")
    TuEs% = (xVal(h$) - LastCheck& > 1)
End If

If (TuEs%) Then
    Call CheckLagerAnf
    
    h$ = Format(Now, "DDHHNNSS")
    l& = WritePrivateProfileString(APOMESS_SECTION, "LastCheck", h$, INI_DATEI)
End If

If (ActMessage$ <> "") Then
    If (AnzMulti% = 0) Then
        FlexTitel$ = "Nachricht"
    Else
        FlexTitel$ = "Anforderung"
        ActMessage$ = ActMessage$ + vbTab + Str$(AnzMulti%)
    End If
    TaraNr% = Val(Left$(ActMessage, 3))
    FlexTitel$ = FlexTitel$ + " von Platz " + Format(TaraNr% / 10, "0")
    If (TaraNr% Mod 10) Then
        FlexTitel$ = FlexTitel$ + "R"
    Else
        FlexTitel$ = FlexTitel$ + "L"
    End If
    
    If (ActMessage$ <> LastInfo$) Or (AnzMulti% <> LastAnzMulti%) Then
        If (Dir("ApoMess.wav") <> "") Then
            Call PlaySound("\user\ApoMess.wav", 0, SND_FILENAME Or SND_ASYNC)
'            MsgBox ("beep")
        End If
    End If
End If

With flxMessage
    .Redraw = False
    .Rows = .FixedRows
    .TextMatrix(0, 0) = FlexTitel$
    
    h$ = Mid$(ActMessage$, 4)
    If (ActMessage$ = "") Then
        .AddItem " "
    ElseIf (AnzMulti% = 0) Then
        h$ = Mid$(h$, 8)
        Do
            ind% = InStr(h$, Chr$(200))
            If (ind% > 0) Then
                .AddItem Left$(h$, ind% - 1)
                h$ = Mid$(h$, ind% + 1)
            Else
                Exit Do
            End If
        Loop
        
        .ColWidth(0) = .Width - 90
        .ColWidth(1) = 0
    Else
        .AddItem Left$(h$, 7) + Space$(3) + Mid$(h$, 8) + vbTab + Str$(AnzMulti%)
        .ColWidth(0) = AnfordSpalte0%
        .ColWidth(1) = .Width - .ColWidth(0)
        .Row = 1
        .Col = 1
        .CellFontBold = (AnzMulti% > 1)
    End If
    .FillStyle = flexFillRepeat
    .Row = .FixedRows
    .Col = 0
    .RowSel = .Rows - 1
    .ColSel = .Cols - 1
    .CellBackColor = vbWhite
    .FillStyle = flexFillSingle
    .Redraw = True
End With
If (ActMessage$ = "") Then
    tmrCheck.Enabled = True
    Me.Visible = False
    flxMessage.Visible = False
    cmdOk.Visible = False
Else
    flxMessage.Visible = True
    cmdOk.Visible = True
    If (Me.Visible = False) Then
        Me.WindowState = vbNormal
        Me.Visible = True
        Call FensterImVordergrund
    End If
'    cmdOk.SetFocus
    flxMessage.SetFocus
End If

LastInfo$ = ActMessage$
LastAnzMulti% = AnzMulti%

Call DefErrPop
End Sub

'Sub CheckLagerAnf(sInfo$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("CheckLageranf")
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
'Static OldAnfZaehl%
'Static CheckMessageCounter%
'
'Dim i%, TaraNr%, AbgStelle%, erg%
'Dim AnfMax%, AnfMax2%, OldMax%
'Dim AnfZaehl%, AnfZaehl2%
'Dim AnfPlatz%, AnfInd%, ManInd%, ManuellOk%
'Dim satz&
'Dim s$, cPzn$
'Dim f%
'Dim AnfErst As LageranfErstType
'Dim AnfFix As String * 32
'
'Dim l&
'Dim hStatus As Byte
'Dim h$, FertStr$
'
'h$ = "lageranf.dat"
'LAGERANF_MANUELL% = FileOpen(h$, "RW", "R", Len(anf))
'
'Call iLock(LAGERANF_MANUELL%, 1)
'Get #LAGERANF_MANUELL%, 1, AnfErst
'
''* sel = Bitwerte
''* H 1 aktuell
''* H 2 selektiert
''* H 4 erledigt
''* H 8 storno
''* H10 gelöscht
'
'TaraNr% = 0
'satz& = 1
'sInfo$ = ""
'If (AnfErst.max >= 1) Then
'    Get #LAGERANF_MANUELL%, satz& + 1, anf
'
'    If anf.sel And 8 Then   'Storno
'    ElseIf (anf.pzn = "9999999") Then
'    ElseIf (Val(anf.pzn) > 0) Then
'        TaraNr% = anf.user * 10 + anf.Seite
'
'        If (anf.asatz = -1) Then
'            hStatus = anf.Status
'            If (hStatus = 1) Then
'                FertStr$ = "     UNFERTIG"
'            ElseIf (hStatus = 2) Then
'                FertStr$ = "TEILW. FERTIG"
'            Else
'                FertStr$ = "       FERTIG"
'            End If
'            sInfo$ = "ANFERTIGUNG " + Format(Val(anf.pzn), "0") + ":      " + FertStr$
'        Else
'            FabsErrf% = ast.IndexSearch(0, anf.pzn, FabsRecno&)
'            If (FabsErrf% = 0) Then
'                ast.GetRecord (FabsRecno& + 1)
'                sInfo$ = ast.kurz + " " + ast.meng + ast.meh + Space$(10) + "PZN: " + anf.pzn
'            Else
'                sInfo$ = "Artikel " + anf.pzn + " unbekannt        "
'            End If
'
'        End If
'    End If
'
'    For satz& = 2 To AnfErst.max
'        Get #LAGERANF_MANUELL%, satz& + 1, anf
'        Put #LAGERANF_MANUELL%, satz&, anf
'    Next satz&
'
'    AnfErst.max = AnfErst.max - 1
'    Put #LAGERANF_MANUELL%, 1, AnfErst
'End If
'
'Call iUnLock(LAGERANF_MANUELL%, 1)
'Close (LAGERANF_MANUELL%)
'
'CheckMessageCounter% = CheckMessageCounter% + 1
'If (CheckMessageCounter% >= 5) Then
'    CheckMessageCounter% = 0
'    If (sInfo$ = "") Then
'        Call CheckMessage(sInfo$, TaraNr%)
'    End If
'End If
'
'l& = WritePrivateProfileString(APOMESS_SECTION, "Message", sInfo$, INI_DATEI)
'l& = WritePrivateProfileString(APOMESS_SECTION, "TaraNr", Str$(TaraNr%), INI_DATEI)
'
'Call DefErrPop
'End Sub

Sub CheckLagerAnf()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckLageranf")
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
Dim hStatus As Byte
Dim i%, TaraNr%, AnfMax%, Erst%
Dim satz&, l&
Dim s$, LetztInfo$, sInfo$, h$, FertStr$
Dim AnfErst As LageranfErstType
Static CheckMessageCounter%

h$ = "lageranf.da2"
LAGERANF_MANUELL% = FileOpen(h$, "RW", "R", Len(anf))

Call iLock(LAGERANF_MANUELL%, 1)
Get #LAGERANF_MANUELL%, 1, AnfErst

'* sel = Bitwerte
'* H 1 aktuell
'* H 2 selektiert
'* H 4 erledigt
'* H 8 storno
'* H10 gelöscht

LetztInfo$ = ""
TaraNr% = 0
Erst% = True
Do
    If (AnfErst.max <= 0) Then
        Exit Do
    End If
    
    Get #LAGERANF_MANUELL%, 2, anf
    
    sInfo$ = ""
  
    If anf.sel And 8 Then   'Storno
    ElseIf (anf.pzn = "9999999") Then
    ElseIf (Val(anf.pzn) > 0) Then
        TaraNr% = anf.user * 10 + anf.Seite
        sInfo$ = Format(TaraNr%, "000") + anf.pzn
    
        If (anf.asatz = -1) Then
            hStatus = anf.Status
            If (hStatus = 1) Then
                FertStr$ = "     UNFERTIG"
            ElseIf (hStatus = 2) Then
                FertStr$ = "TEILW. FERTIG"
            Else
                FertStr$ = "       FERTIG"
            End If
            sInfo$ = sInfo$ + "ANFERTIGUNG " + Format(Val(anf.pzn), "0") + ":      " + FertStr$
        Else
            FabsErrf% = ast.IndexSearch(0, anf.pzn, FabsRecno&)
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
                sInfo$ = sInfo$ + ast.kurz + " " + ast.meng + ast.meh
            Else
                sInfo$ = sInfo$ + "Artikel " + anf.pzn + " unbekannt        "
            End If
        End If
    End If
    
    If (Erst%) Or (sInfo$ = LetztInfo$) Then
        If (Erst%) Then
            LetztInfo$ = sInfo$
            If (ActMessage$ <> "") And (LetztInfo$ <> ActMessage$) Then
                Exit Do
            End If
            If (LetztInfo$ <> "") Then
                ActMessage$ = LetztInfo$
                Call ApoMessDebug("ActMessage: " + "<" + ActMessage + ">")
            End If
        End If
        If (LetztInfo$ <> "") Then
            AnzMulti% = AnzMulti% + 1
        End If
            
        For satz& = 2 To AnfErst.max
            Get #LAGERANF_MANUELL%, satz& + 1, anf
            Put #LAGERANF_MANUELL%, satz&, anf
        Next satz&
    
        AnfErst.max = AnfErst.max - 1
        Put #LAGERANF_MANUELL%, 1, AnfErst
    Else
        Exit Do
    End If
    
    Erst% = 0
Loop
    
Call iUnLock(LAGERANF_MANUELL%, 1)
Close (LAGERANF_MANUELL%)

CheckMessageCounter% = CheckMessageCounter% + 1
If (CheckMessageCounter% >= 3) Then
    CheckMessageCounter% = 0
    If (ActMessage$ = "") Then
        Call CheckMessage
    End If
End If

l& = WritePrivateProfileString(APOMESS_SECTION, "Message", ActMessage$, INI_DATEI)
l& = WritePrivateProfileString(APOMESS_SECTION, "AnzMulti", Str$(AnzMulti%), INI_DATEI)
'l& = WritePrivateProfileString(APOMESS_SECTION, "TaraNr", Str$(TaraNr%), INI_DATEI)

Call DefErrPop
End Sub

Sub HoleProgIniWerte()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleProgIniWerte")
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
Dim l&
Dim h$

h$ = "001"
l& = GetPrivateProfileString(APOMESS_SECTION, "AnforderungsComputer", h$, h$, 4, INI_DATEI)
h$ = Trim$(Left$(h$, l&))
AnfordUser% = xVal(h$)

h$ = Space$(100)
l& = GetPrivateProfileString(APOMESS_SECTION, "ApoMessagingComputer", h$, h$, 101, INI_DATEI)
h$ = Trim$(Left$(h$, l&))
'If (Left$(h$, 1) <> ",") Then
'    h$ = "," + h$
'End If
If (h$ <> "") Then
    If (Right$(h$, 1) <> ",") Then
        h$ = h$ + ","
    End If
End If
ProgAktivUser$ = h$

Call DefErrPop
End Sub

Sub SpeicherProgIniWerte()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherProgIniWerte")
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
Dim l&

l& = WritePrivateProfileString(APOMESS_SECTION, "AnforderungsComputer", Str$(AnfordUser%), INI_DATEI)
l& = WritePrivateProfileString(APOMESS_SECTION, "ApoMessagingComputer", ProgAktivUser$, INI_DATEI)

Call DefErrPop
End Sub


Sub Message(ByVal AnComputer As Integer, ByVal AnSeite As Integer, txt1 As String, Optional Typ% = 0, Optional mPzn$ = "       ")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Message")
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
Dim fhMes As Integer
Dim MesMax As Integer
Dim i As Integer
Dim s As String
Dim ByteFlag As Byte
Dim f As Integer
Dim txt As String, txt2$
Dim j%, GesAnzAnford%

txt = txt1
txt2$ = txt

fhMes = FreeFile
Open "\USER\MESSAGE.DAT" For Binary As #fhMes

mes.AnComputer = AnComputer
mes.VonComputer = Val(user$)
mes.AnSeite = AnSeite
mes.Benutzer = 0
mes.leer = Typ%
mes.pzn = mPzn$ ' Space(Len(mes.pzn))
mes.Text = Space(Len(mes.Text))
mes.rest = String(Len(mes.rest), 0)

On Error GoTo CheckFehler
Lock fhMes, 1 To 2
Get fhMes, 1, MesMax
On Error GoTo 0

j% = 0
Do While txt <> ""
    i = InStr(txt, vbCrLf)
    If i > 0 Then
        s = Left(txt, i - 1)
        txt = Mid(txt, i + Len(vbCrLf))
    Else
        s = txt
        txt = ""
    End If
    s = Ansi2Oem(s)
    If MesMax < 0 Or MesMax > 32000 Then MesMax = 32000
    MesMax = MesMax + 1
    mes.Text = Left(s + Space(36), 36)
    Put fhMes, CLng(MesMax) * Len(mes) + 1, mes
    j% = j% + 1
Loop

If (Typ% = 0) Or (Typ% = 3) Then
    For i = (j% + 1) To 5
        If MesMax < 0 Or MesMax > 32000 Then MesMax = 32000
        MesMax = MesMax + 1
        mes.Text = Space(36)
        Put fhMes, CLng(MesMax) * Len(mes) + 1, mes
    Next i
End If

ByteFlag = &HFF
Put fhMes, 3 + mes.AnComputer * 2 + Abs(mes.AnSeite - 1), ByteFlag

Put fhMes, 1, MesMax
Unlock #fhMes, 1 To 2
Close #fhMes

Call DefErrPop: Exit Sub

CheckFehler:

f = f + 1: If f < 10 Then Resume
Error Err.Number

Call DefErrPop
End Sub

Sub CheckMessage()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckMessage")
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
Static nStatusVorher As Integer

Dim fhMes As Integer
Dim MesMax As Integer
Dim MesNeu As Integer
Dim weitere As Boolean
Dim i As Integer
Dim f As Integer
Dim Text As Integer
Dim tx As String
Dim ByteFlag As Byte
Dim ok As Boolean
Dim s As String
Dim TaraNr%

fhMes = FreeFile
Open "\USER\MESSAGE.DAT" For Binary As #fhMes

On Error GoTo CheckFehler
Lock fhMes, 1 To 2
Get fhMes, 1, MesMax
On Error GoTo 0

Call ApoMessDebug("CheckMessage: " + Format(fhMes, "  0 ") + Format(MesMax, "  0"))

TaraNr% = 0
tx$ = ""
MesNeu = 0
weitere = False
Text = 0
i = 1
If MesMax < 0 Or MesMax > 32000 Then MesMax = 32000

While i <= MesMax
    ok = False
    Get fhMes, CLng(i) * Len(mes) + 1, mes
    
    Call ApoMessDebug("Message: " + Format(mes.VonComputer, "  0 ") + Format(mes.AnComputer, "  0 ") + "<" + mes.Text + ">")

    If (mes.AnComputer = Val(user$)) Then ok = True
    If ok Then
        If mes.leer = 0 Or mes.leer = 3 Then
            If Text < 5 Then
                s = Oem2Ansi(RTrim(mes.Text))
                If (s <> "") Then
                    If (TaraNr = 0) Then
                        TaraNr% = mes.VonComputer * 10 + 1
                        ActMessage$ = Format(TaraNr%, "000") + "XXXXXXX"
                        AnzMulti% = 0
                    End If
                
                    Text = Text + 1
                    ActMessage = ActMessage + s + Chr$(200)
                End If
                
                mes.leer = 1
                Put fhMes, CLng(i) * Len(mes) + 1, mes
            Else
                weitere = True
            End If
        End If
    End If
    
    Select Case mes.leer
        Case 0, 2, 3
            'bleibt gespeichert
            MesNeu = MesNeu + 1
            Put fhMes, CLng(MesNeu) * Len(mes) + 1, mes
    End Select
    i = i + 1
Wend

If Not weitere Then
    ByteFlag = 0
    Put #fhMes, 3 + Val(user$) * 2, ByteFlag
End If
Put #fhMes, 1, MesNeu
Unlock #fhMes, 1 To 2

Close #fhMes

If (ActMessage$ <> "") Then
    Call ApoMessDebug("ActMessage: " + "<" + ActMessage + ">")
End If

'sInfo$ = tx$

Call DefErrPop: Exit Sub

CheckFehler:

f = f + 1: If f < 10 Then Resume
Error Err.Number

Call DefErrPop
End Sub

Sub ApoMessDebug(Optional sDebug$ = " ")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ApoMessDebug")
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
Dim APOMESSDEB%
Dim s$

If (ApoMessDebugAktiv%) Then
    s$ = Format(Val(user$), " 0 ")
    s$ = s$ + Format(Now, "dd.mm.yyyy") + " " + Format(Now, "hh:nn:ss") + "   " + sDebug$

    APOMESSDEB% = FreeFile
    Open "APOMESS.DEB" For Append As #APOMESSDEB%
    Print #APOMESSDEB%, s
    Close #APOMESSDEB%
End If

Call DefErrPop
End Sub


