VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmArtikelKonv 
   Caption         =   "Konvertieren der DOS-Artikeldaten"
   ClientHeight    =   4380
   ClientLeft      =   90
   ClientTop       =   375
   ClientWidth     =   6795
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Quelle
   LinkTopic       =   "Fernsteuerung"
   ScaleHeight     =   4380
   ScaleWidth      =   6795
   Visible         =   0   'False
   Begin VB.ListBox lstMerkzettel 
      Height          =   300
      Left            =   240
      Sorted          =   -1  'True
      TabIndex        =   3
      Top             =   3480
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picStatus 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   2295
      Left            =   600
      ScaleHeight     =   2295
      ScaleWidth      =   5055
      TabIndex        =   1
      Top             =   360
      Width           =   5055
      Begin VB.PictureBox picProgress 
         Appearance      =   0  '2D
         AutoRedraw      =   -1  'True
         BackColor       =   &H80000005&
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   600
         ScaleHeight     =   465
         ScaleWidth      =   945
         TabIndex        =   2
         Top             =   600
         Visible         =   0   'False
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2400
      TabIndex        =   0
      Top             =   3000
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxStammdaten4 
      Height          =   615
      Index           =   1
      Left            =   3840
      TabIndex        =   4
      Top             =   3120
      Visible         =   0   'False
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   1085
      _Version        =   393216
      Rows            =   0
      FixedRows       =   0
   End
   Begin MSFlexGridLib.MSFlexGrid flxStammdaten4 
      Height          =   615
      Index           =   2
      Left            =   5160
      TabIndex        =   5
      Top             =   3120
      Visible         =   0   'False
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   1085
      _Version        =   393216
      Rows            =   0
      FixedRows       =   0
   End
End
Attribute VB_Name = "frmArtikelKonv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Dim CheckDatum$(1)

'Dim ActionAbbruch%

Dim CsvId%
Dim AnzDS&

'Dim OrgFontName$

Dim FtpAdr$, FtpUser$, FtpPw$, FtpPath$

Dim HochfahrenAktiv%

Private Const DefErrModul = "ARTIKELKONV.FRM"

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

'ActionAbbruch% = True
ArtikelKonvAbbruch = True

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
Dim i%

Call wpara.InitFont(Me)

ArtikelKonvAbbruch = 0

Font.Bold = False   ' True

For i% = 1 To 2
    With flxStammdaten4(i%)
        .Rows = 2
        .Cols = 3
        .FixedRows = 1
        .FixedCols = 0
        
        Font.Bold = True
        If (i% < 2) Then
            .FormatString = "<Datum|<Lieferant|>Menge|"
        Else
            .FormatString = "<Datum|<Lieferant|>RM|>NR|>KuNr|>EK|"
        End If
    End With
Next i%

With picStatus
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
    .Width = TextWidth(String(60, "X"))
    .Height = TextHeight("Äg") * 14
'    .Left = (Me.ScaleWidth - .Width) / 2
'    .Top = fmeAction.Top + fmeAction.Height + 300
    .FontBold = True
    OrgFontName = .FontName
End With
Me.Width = picStatus.Left + picStatus.Width + 2 * wpara.LinksX + 120

With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.ScaleWidth - .Width) / 2
    .Top = picStatus.Top + picStatus.Height + 150
End With
Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY + 90 + 600 ' FrmMenuHeight + FrmCaptionHeight

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

HochfahrenAktiv% = True

Call DefErrPop
End Sub

Private Sub Form_Unload(Cancel As Integer)

'Call ProgrammEnde

End Sub

'Private Sub Action()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("Action")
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
'Dim i%, j%, PanelNr%, LagerAuch%, ZipRet%, ret%, ok%, iLief%, erg%
'Dim PARAM_DAT%, SORTPAR%, LDATEI%, SortId%
'Dim l&, AnzLief&
'Dim x1$, x2$, ImsFile$, ImsFile1$, datum$, datum1$, SatzA$, SatzE$, h$, h2$, s$
'Dim sVersion$, sAnbieter$, sSystem$, sLieferanten$(300)
'Dim sIniFile$, sIniSection$
'
'ActionAbbruch% = 0
'
'sIniFile$ = CurDir + "\OpLiefer.ini"
'sIniSection$ = "PHARMABERATUNG"
'
'picStatus.Cls
'
'CsvId% = FreeFile
'If (AufrufPara = "TAG") Then
'    h = "OpLiefer.mon"
'    Open h$ For Append As #CsvId%
'    Call EinkaufDaten
'
'    l = WritePrivateProfileString("PHARMABERATUNG", "EingelesenBis", txtAction(1).text, CurDir + "\OpLiefer.ini")
'    Call DefErrPop: Exit Sub
'End If
'
'h = "OpLiefer.txt"
'Open h$ For Output As #CsvId%
'
'If (AufrufPara = "MONAT") Then
'    Call SammelDaten
'Else
'    Call EinkaufDaten
'End If
'
'Close #CsvId
'
'If Not (ActionAbbruch) Then
'    With picStatus
'        .CurrentX = 450
'        picStatus.Print "Sortierung";
'    End With
'
'    SORTPAR% = FileOpen%("sort-par.dat", "O")
'    s$ = CurDir$ + "\OpLiefer.txt/S"
'    Print #SORTPAR%, s$
'    s$ = "67"
'    Print #SORTPAR%, s$
'    s$ = "0"
'    Print #SORTPAR%, s$
'    s$ = "0"
'    Print #SORTPAR%, s$
'    s$ = "1,57"
'    Print #SORTPAR%, s$
'
'    Close #SORTPAR%
'
'    Call ExecDosJob("\user\dosrun.bat " + user$ + " sort-all.exe")
'
'    ImsFile$ = txtAction(2)
'    With picStatus
'        .CurrentX = 90
'        .FontName = "Symbol"
'        picStatus.Print Chr$(214)
'        .FontName = OrgFontName
'        .CurrentX = 450
'        picStatus.Print "Speichern von " + ImsFile;
'    End With
'
'
'    For j = 1 To 300
'        sLieferanten(j) = ""
'    Next j
'    LDATEI% = FileOpen("ldatei.dat", "R")
'    AnzLief& = (LOF(LDATEI%) / Len(lif)) - 1
'    Get #LDATEI%, , lif
'    For j% = 1 To AnzLief
'        Get #LDATEI%, , lif
'        s$ = lif.kurz
'        s$ = Trim$(s$)
'        If (s$ <> "") Then
'            If (Asc(Left$(s$, 1)) >= 32) Then
'                Call OemToChar(s$, s$)
'                sLieferanten(j%) = s$
'            End If
'        End If
'    Next j%
'    Close #LDATEI%
'
'
'    If (UCase(Right$(ImsFile, 4)) <> ".CSV") Then
'        ImsFile = ImsFile + ".csv"
'    End If
'    CsvId% = FreeFile
'    Open ImsFile$ For Output As #CsvId%
'
'    h$ = "PZN;Kurzbezeichnung;Menge;Meh;Lieferdatum;Lieferant;LiefKurz;Liefermenge;NNAEP;Vollständigkeit"
'    Print #CsvId%, h$
'
'    h = "OpLiefer.txt"
'    SortId% = FreeFile
'    Open h$ For Input As #SortId%
'    Do
'        If (EOF(SortId)) Then
'            Exit Do
'        End If
'
'        Line Input #SortId, h$
'
'        iLief = Val(Mid$(h$, 49, 3))
'
'        h2$ = Mid$(h$, 36, 7) + ";" + Trim(Mid$(h$, 1, 28)) + ";" + Trim(Mid$(h$, 29, 5)) + ";" + Trim(Mid$(h$, 34, 2)) + ";"
'        h2$ = h2$ + Mid$(h$, 47, 2) + "." + Mid$(h$, 45, 2) + ".20" + Mid$(h$, 43, 2) + ";"
'        h2$ = h2$ + CStr(iLief) + ";" + sLieferanten(iLief) + ";" + CStr(Val(Mid$(h$, 52, 4))) + ";"
'        h2$ = h2$ + CStr(xVal(Mid$(h$, 56, 9))) + ";"
'        If (Mid$(h$, 65, 1) = "1") Then
'            h2$ = h2$ + "ja"
'        End If
'        h2$ = h2$ + ";"
'        Print #CsvId, h2$
'    Loop
'    Close #SortId
'    Close #CsvId
'
'    With picStatus
'        .CurrentX = 90
'        .FontName = "Symbol"
'        picStatus.Print Chr$(214)
'        .FontName = OrgFontName
'    End With
'    DoEvents
'
'    h2 = ImsFile
'
'    On Error Resume Next
'    h$ = "archiv": erg% = CreateDirectory(h$)
'    h$ = h$ + "\OpLiefer": erg% = CreateDirectory(h$)
'    Kill CurDir + "\archiv\OpLiefer\" + h2$
'    FileCopy CurDir + "\" + h2$, CurDir + "\archiv\OpLiefer\" + h2$
'    On Error GoTo DefErr
'
'    h$ = Space$(50)
'    l = GetPrivateProfileString(sIniSection, "FTP_Adr", h$, h$, 51, sIniFile)
'    FtpAdr = Trim(Left$(h$, l&))
'    If (FtpAdr <> "") Then
'        h$ = Space$(50)
'        l = GetPrivateProfileString(sIniSection, "FTP_User", h$, h$, 51, sIniFile)
'        FtpUser = Trim(Left$(h$, l&))
'
'        h$ = Space$(50)
'        l = GetPrivateProfileString(sIniSection, "FTP_PW", h$, h$, 51, sIniFile)
'        FtpPw = Trim(Left$(h$, l&))
'
'        If (Command$ <> "") Then
'            ok = True
'        Else
'            h$ = "Folgende Datei wurde erstellt:" + ImsFile$ + vbCrLf + vbCrLf
'            h$ = h$ + "Datei zu FTP-Server übertragen?"
'
'            ok% = (MsgBox(h$, vbYesNo Or vbDefaultButton1, "OpLiefer") = vbYes)
''            FtpAbbruch% = Not (ok%)
'        End If
'
'        If (ok%) Then
'            With picStatus
''                .Cls
'                .CurrentX = 450
'        '        picStatus.Print "FTP-Verbindung: '" + Trim(FtpAdr) + "," + Trim(FtpUser) + "," + Trim(FtpPw) + "'";
'                picStatus.Print "FTP-Übertragung: '" + Trim(FtpAdr) + "'";
'            End With
'            DoEvents
'
'            ok = DateiSenden(h2$, "")
'        End If
'
'        If (Command$ <> "") Then
'        Else
'            h$ = "Datei " + h2$ + vbCrLf + vbCrLf
'            If (ok%) Then
'                h$ = h$ + "wurde ERFOLGREICH zu FTP-Server übertragen"
'                Call MsgBox(h$, vbInformation)
'            Else
'                h$ = h$ + "wurde NICHT zu FTP-Server übertragen"
'                Call MsgBox(h$, vbCritical)
'            End If
'        End If
'    Else
'        h$ = "Folgende Datei wurde erstellt:" + vbCrLf + vbCrLf + ImsFile$
'        Call MsgBox(h$)
'    End If
'
'End If
'
'Call DefErrPop
'End Sub
'
'Sub SammelDaten()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SammelDaten")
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
''Dim nil As NielsStruct
'Dim i%, j%, ok%, LiefTag%, Lieferant%, rm%, nr%, menge%, gefunden%, satzart%, ErrNumber%, voll%, SammelId%
'Dim sMax&, Ssatz&
'Dim preis#, GesPreis#, NNEK#
'Dim pzn$, SQLStr$, DBname$, h$, h2$, sEan$
'Dim AbDatum%, BisDatum%
'
'AnzDS = 0
'
'h$ = CheckDatum(0)
'AbDatum = iDate(h$) ' Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Right$(h$, 2) + " 00:00"
'h$ = CheckDatum(1)
'BisDatum = iDate(h$) ' Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Right$(h$, 2) + " 00:00"
'
'With picStatus
'    .CurrentX = 450
'    picStatus.Print "Ermittlung der EINKÄUFE: gesammelte Daten";
'End With
'
'h = "OpLiefer.mon"
'SammelId% = FreeFile
'Open h$ For Input As #SammelId%
'Do
'    If (EOF(SammelId)) Then
'        Exit Do
'    End If
'
'    Line Input #SammelId, h$
'
'    h2$ = Mid$(h$, 47, 2) + Mid$(h$, 45, 2) + Mid$(h$, 43, 2)
'    LiefTag = iDate(h2$)
'
'    If (LiefTag >= AbDatum) And (LiefTag <= BisDatum) Then
'        Print #CsvId, h$
'        AnzDS = AnzDS + 1
'    End If
'
'    DoEvents
'    If (ActionAbbruch% = True) Then
'        Exit Do
'    End If
'Loop
'Close #SammelId
'
'With picStatus
'    .CurrentX = 90
'    .FontName = "Symbol"
'    picStatus.Print Chr$(214)
'    .FontName = OrgFontName
'End With
'
'Call DefErrPop
'End Sub
'
'Sub EinkaufDaten()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("EinkaufDaten")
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
''Dim nil As NielsStruct
'Dim i%, j%, ok%, LiefTag%, Lieferant%, rm%, nr%, menge%, gefunden%, satzart%, ErrNumber%, voll%
'Dim sMax&, Ssatz&
'Dim preis#, GesPreis#, NNEK#
'Dim pzn$, SQLStr$, DBname$, h$, h2$, sEan$
'Dim AbDatum%, BisDatum%
'
'AnzDS = 0
'
'h$ = CheckDatum(0)
'AbDatum = iDate(h$) ' Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Right$(h$, 2) + " 00:00"
'h$ = CheckDatum(1)
'BisDatum = iDate(h$) ' Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Right$(h$, 2) + " 00:00"
'
'ass.GetFirstRecord
'sMax& = ass.erstmax
'
'With picStatus
'    .CurrentX = 450
'    picStatus.Print "Ermittlung der EINKÄUFE: Lagerdaten";
'End With
'
''sMax& = 1000
'For Ssatz& = 1 To sMax
'    ass.GetRecord (Ssatz& + 1)
'
'    ok% = 0
'    pzn$ = ass.pzn
'
'    If (Val(pzn$) > 0) Then
'        FabsErrf% = ast.IndexSearch(0, pzn, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            ast.GetRecord (FabsRecno& + 1)
'            ok% = True
'        Else
'            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn)
'            Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'            If (TaxeRec.EOF = False) Then
''                Call Taxe2ast(ass.pzn)
'                ast.kurz = Left$(Left$(TaxeRec!Name, 28) + Space$(28), 28)
'                ast.meng = Right$(TaxeRec!menge, 5)
'                ast.meh = TaxeRec!einheit
'                ok = True
'            End If
'        End If
'
'        If (ok%) Then
'            voll = -1
'            For i% = 0 To 4
'                LiefTag = ass.lldat(i%)
'                If (LiefTag >= AbDatum) And (LiefTag <= BisDatum) Then
'                    preis# = ast.aep
'                    Lieferant% = ass.llief(i%)
'                    rm% = ass.llrm(i%)
'                    nr% = ass.llnm(i%)
'                    menge% = rm% + nr%
'                    If (menge% > 0) Then
'                        If (voll < 0) Then
'                            voll = Abs(i > 0)
'                        End If
'                        GesPreis# = preis# * CLng(menge%)
'
'                        NNEK = HoleNNAEP(pzn, LiefTag)
'
''                        sEan$ = Trim(ass.EAN)
'                        h2$ = sDate((LiefTag))
'
'                        h$ = ast.kurz + ast.meng + ast.meh + SqlPzn(pzn$, 0) + Right$(h2$, 2) + Mid$(h2$, 3, 2) + Left$(h2$, 2)
'                        h$ = h$ + Format(Lieferant, "000") + Format(menge, "0000")
'                        h$ = h$ + Format(NNEK, "000000.00")
'                        h$ = h$ + CStr(voll)
'                        Print #CsvId, h$
'                        AnzDS = AnzDS + 1
'
'                        DoEvents
'                    End If
'                End If
'            Next i%
'        End If
'    End If
'
'    DoEvents
'    If (ActionAbbruch% = True) Then
'        Exit For
'    End If
'Next Ssatz&
'
'With picStatus
'    .CurrentX = 90
'    .FontName = "Symbol"
'    picStatus.Print Chr$(214)
'    .FontName = OrgFontName
'    .CurrentX = 450
'    picStatus.Print "Ermittlung der EINKÄUFE: Merkzettel";
'End With
'
'Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelDAORec.MoveFirst
'Do
'    If (MerkzettelDAORec.EOF) Then
'        Exit Do
'    End If
'
'    pzn$ = MerkzettelDAORec!pzn
'    If (Val(pzn$) > 0) And (MerkzettelDAORec!loesch = 0) Then
'        LiefTag = iDate(Format(MerkzettelDAORec!LieferDatum, "DDMMYY"))
'        If (LiefTag >= AbDatum) And (LiefTag <= BisDatum) Then
'            Lieferant% = MerkzettelDAORec!lief
'            menge% = MerkzettelDAORec!lm
'            If (menge% > 0) Then
'                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn)
'                Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'                If (TaxeRec.EOF = False) Then
''                    Call Taxe2ast(pzn)
'                    ast.kurz = Left$(Left$(TaxeRec!Name, 28) + Space$(28), 28)
'                    ast.meng = Right$(TaxeRec!menge, 5)
'                    ast.meh = TaxeRec!einheit
'                    preis# = 1  'ast.aep
'                    If (preis# > 0) Then
'                        GesPreis# = preis# * CLng(menge%)
'
'                        NNEK = HoleNNAEP(pzn, LiefTag)
'
'                        h2$ = sDate((LiefTag))
'
'                        h$ = ast.kurz + ast.meng + ast.meh + SqlPzn(pzn$, 0) + Right$(h2$, 2) + Mid$(h2$, 3, 2) + Left$(h2$, 2)
'                        h$ = h$ + Format(Lieferant, "000") + Format(menge, "0000")
'                        h$ = h$ + Format(NNEK, "000000.00")
'                        h$ = h$ + "1"
'                        Print #CsvId%, h$
'                        AnzDS = AnzDS + 1
'
'                        DoEvents
'                    End If
'                End If
'            End If
'        End If
'    End If
'
'    DoEvents
'    If (ActionAbbruch% = True) Then
'        Exit Do
'    End If
'
'    MerkzettelDAORec.MoveNext
'Loop
'
'With picStatus
'    .CurrentX = 90
'    .FontName = "Symbol"
'    picStatus.Print Chr$(214)
'    .FontName = OrgFontName
'End With
'
'Call DefErrPop
'End Sub
'
