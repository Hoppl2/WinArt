VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmAction 
   Caption         =   "OpLiefer - Auswertung der Lieferungen"
   ClientHeight    =   9225
   ClientLeft      =   90
   ClientTop       =   375
   ClientWidth     =   11085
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
   ScaleHeight     =   9225
   ScaleWidth      =   11085
   Visible         =   0   'False
   Begin MSFlexGridLib.MSFlexGrid flxSortierung 
      Height          =   1095
      Left            =   7080
      TabIndex        =   9
      Top             =   720
      Visible         =   0   'False
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   1931
      _Version        =   393216
   End
   Begin VB.PictureBox picStatus 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      Height          =   975
      Left            =   6120
      ScaleHeight     =   975
      ScaleWidth      =   1335
      TabIndex        =   8
      Top             =   5280
      Width           =   1335
   End
   Begin VB.Frame fmeAction 
      Height          =   4215
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   6135
      Begin VB.TextBox txtAction 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   2
         Left            =   2880
         TabIndex        =   5
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   960
         Width           =   1095
      End
      Begin VB.TextBox txtAction 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   0
         Left            =   2760
         TabIndex        =   2
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   360
         Width           =   1095
      End
      Begin VB.TextBox txtAction 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   1
         Left            =   4080
         TabIndex        =   3
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label lblAction 
         Caption         =   "&Speichern in Datei:"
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
         Left            =   240
         TabIndex        =   4
         Top             =   1080
         Width           =   2520
      End
      Begin VB.Label lblAction 
         Caption         =   "&Zeitraum"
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
         TabIndex        =   1
         Top             =   480
         Width           =   2520
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1320
      TabIndex        =   6
      Top             =   6480
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3360
      TabIndex        =   7
      Top             =   6480
      Width           =   1200
   End
End
Attribute VB_Name = "frmAction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Dim CheckDatum$(1)

Dim ActionAbbruch%

Dim CsvId%
Dim AnzDS&

Dim OrgFontName$

Dim FtpAdr$, FtpUser$, FtpPw$, FtpPath$

Dim HochfahrenAktiv%

Private Const DefErrModul = "OPLIEFER.FRM"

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

If (cmdOk.Enabled) Then
    Unload Me
Else
    ActionAbbruch% = True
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
Dim i%, tt%, mm%, jj%
Dim h$, h2$, sDat$(1)

If (ActiveControl.Name = cmdOk.Name) Then
    For i% = 0 To 1
        h$ = UCase(Trim(txtAction(i%).text))
        If (h$ = "") Then
            Call MsgBox("Dateneingabe unvollständig !", vbCritical)
            txtAction(i%).SetFocus
            Call DefErrPop: Exit Sub
        Else
            If (iDate(h$) = 0) Then
                Call MsgBox("Datum ungültig !", vbCritical)
                txtAction(i%).SetFocus
                Call DefErrPop: Exit Sub
            ElseIf (i% = 1) And (iDate(h$) < iDate(txtAction(0).text)) Then
                Call MsgBox("Bis-Datum KLEINER als Von-Datum !", vbCritical)
                If (AufrufPara = "TAG") Then
                    Call ProgrammEnde
                Else
                    txtAction(0).SetFocus
                End If
                Call DefErrPop: Exit Sub
            Else
                CheckDatum$(i%) = Left$(h$, 2) + Mid$(h$, 3, 2) + Right$(h$, 2)
            End If
        End If
    Next i%
    
    Me.Height = cmdEsc.Top + cmdEsc.Height + TITELY + 90 + 600  'wpara.FrmMenuHeight + wpara.FrmCaptionHeight
    cmdOk.Enabled = False
    fmeAction.Enabled = False
    
    If (ArtikelDBok) Then
        Call ActionSQL
    Else
'        Call Action
    End If
'    If (Command <> "") Then
        Call ProgrammEnde
'        End
'    End If
    
'    Unload Me
'
'    Me.Height = fmeAction.Top + fmeAction.Height + TITELY + 90 + 600 ' FrmMenuHeight + FrmCaptionHeight
'    cmdOk.Enabled = True
'    fmeAction.Enabled = True
    
'ElseIf (ActiveControl.Name = cboAction(0).Name) Then
'    cmdOk.SetFocus
Else
    clsSI.MySendKeys "{TAB}", True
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
Dim i%, wi%, MaxWi%, yDiff%

Call InitFont(Me)

Call InitTextControls

Font.Bold = False   ' True

yDiff% = (txtAction(0).Height - lblAction(0).Height) / 2

With lblAction(0)
    .Left = LINKSX
    .Top = 2 * TITELY
End With
For i% = 1 To 1
    With lblAction(i%)
        .Left = lblAction(i - 1).Left
        .Top = lblAction(i% - 1).Top + lblAction(i% - 1).Height + 300
    End With
Next i%

MaxWi% = 0
For i% = 0 To 1
    wi% = lblAction(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
For i% = 0 To 2
    With txtAction(i)
        If (i = 0) Then
            .Left = lblAction(0).Left + MaxWi + 60
            .Top = lblAction(0).Top - yDiff%
        ElseIf (i = 1) Then
            .Left = txtAction(0).Left + txtAction(0).Width + 60
            .Top = txtAction(0).Top
        Else
            .Left = txtAction(0).Left
            .Top = lblAction(1).Top - yDiff%
        End If
    End With
Next i
txtAction(2).text = "WE" + BGANr + Format(Now, "YYMMDD") + ".csv"

With fmeAction
    .Left = LINKSX
    .Top = TITELY
    .Width = txtAction(2).Left + txtAction(2).Width + 300
    .Height = txtAction(2).Top + txtAction(2).Height + 300
End With

With cmdOk
    .Caption = "Auswertung starten ..."
    .Width = TextWidth(.Caption) + 300
    .Height = BUTTONY
    .Left = fmeAction.Left + fmeAction.Width + 300
    .Top = fmeAction.Top + fmeAction.Height - .Height
End With

Me.Width = cmdOk.Left + cmdOk.Width + 2 * LINKSX + 120
Me.Height = fmeAction.Top + fmeAction.Height + TITELY + 90 + 600 ' FrmMenuHeight + FrmCaptionHeight


With picStatus
    .Width = TextWidth(String(50, "X"))
    .Height = TextHeight("Äg") * 8
    .Left = (Me.ScaleWidth - .Width) / 2
    .Top = fmeAction.Top + fmeAction.Height + 300
    .FontBold = True
    OrgFontName = .FontName
End With
With cmdEsc
    .Width = BUTTONX
    .Height = BUTTONY
    .Left = (Me.ScaleWidth - .Width) / 2
    .Top = picStatus.Top + picStatus.Height + 150
End With

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

HochfahrenAktiv% = True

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
Dim t%
Dim l&
Dim h$
Dim EingelesenBis As Date
Dim iDat As Date

If (Command <> "") And (Me.Visible) And (HochfahrenAktiv%) Then
    HochfahrenAktiv% = 0

    If (AufrufPara = "TAG") Then
        iDat = "01." + Format(Now, "MM.YYYY")
        EingelesenBis = DateAdd("d", -1, iDat)
        h$ = Space$(100)
        l = GetPrivateProfileString("PHARMABERATUNG", "EingelesenBis", h$, h$, 101, CurDir + "\OpLiefer.ini")
        h$ = Trim$(Left$(h$, l&))
        If (h$ <> "") Then
            EingelesenBis = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Mid$(h$, 5, 2)
        End If
        
        txtAction(0).text = Format(DateAdd("d", 1, EingelesenBis), "DDMMYY")
        txtAction(1).text = Format(DateAdd("d", -1, Now), "DDMMYY")
    ElseIf (AufrufPara = "MONAT") Then
        iDat = "01." + Format(Now, "MM.YYYY")
        txtAction(0).text = "01" + Format(DateAdd("m", -1, Now), "MMYY")
        txtAction(1).text = Format(DateAdd("d", -1, iDat), "DDMMYY")
    Else
        t% = WeekDay(Now) - 1   'Sa=6, So=0
        txtAction(1).text = Format(DateAdd("d", -t, Now), "DDMMYY")
        txtAction(0).text = Format(DateAdd("d", -t - 6, Now), "DDMMYY")
        txtAction(2).text = "opliefer.mon"
    End If
    
    cmdOk.SetFocus
    cmdOk.Value = True
End If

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

Private Sub Form_Unload(Cancel As Integer)

Call ProgrammEnde

End Sub

Private Sub txtAction_GotFocus(Index As Integer)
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

With txtAction(Index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

If (Index = 2) Then
    iEditModus% = EDIT_ALLES
Else
    iEditModus% = EDIT_DATUM
End If

Call DefErrPop
End Sub

Private Sub InitTextControls()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitTextControls")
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
Dim c As Object

txtAction(0).text = String(6, "9")
txtAction(1).text = String(6, "9")
txtAction(2).text = String(30, "9")

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is TextBox) Then
        c.MaxLength = Len(c.text)
        c.Width = TextWidth(c.text) + 150
        c.text = ""
    End If
Next
On Error GoTo DefErr

Call DefErrPop
End Sub

Private Sub ActionSQL()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ActionSQL")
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
Dim i%, j%, PanelNr%, LagerAuch%, ZipRet%, ret%, ok%, iLief%, erg%
Dim PARAM_DAT%, SORTPAR%, LDATEI%, SortId%
Dim l&, AnzLief&, lRecs&
Dim x1$, x2$, ImsFile$, ImsFile1$, datum$, datum1$, SatzA$, SatzE$, h$, h2$, S$
Dim sVersion$, sAnbieter$, sSystem$, sLieferanten$(300)
Dim sIniFile$, sIniSection$, SQLStr$
Dim ArtName$, ArtMenge$, ArtEinheit$, SortierName$, sAuftragsKennung$

ActionAbbruch% = 0

sIniFile$ = CurDir + "\OpLiefer.ini"
sIniSection$ = "PHARMABERATUNG"
    
If (AufrufPara = "TAG") Then
    l = WritePrivateProfileString("PHARMABERATUNG", "EingelesenBis", txtAction(1).text, CurDir + "\OpLiefer.ini")
    Call DefErrPop: Exit Sub
End If

picStatus.Cls

With picStatus
    .CurrentX = 450
    picStatus.Print "Ermittlung der EINKÄUFE: Lieferungen";
End With
DoEvents

'h$ = CheckDatum(0)
'AbDatum = iDate(h$) ' Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Right$(h$, 2) + " 00:00"
'h$ = CheckDatum(1)
'BisDatum = iDate(h$) ' Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Right$(h$, 2) + " 00:00"

SQLStr = "SELECT Lieferungen.*,Artikel.SortierName,Artikel.Name as ArtName,Artikel.Menge as ArtMenge,Artikel.Einheit as ArtEinheit FROM Lieferungen LEFT JOIN Artikel ON Lieferungen.Pzn=Artikel.Pzn"
h$ = CheckDatum(0)
SQLStr$ = SQLStr + " WHERE BelegDatum >= '" + Left(h, 2) + "." + Mid(h, 3, 2) + ".20" + Right(h, 2) + "'"
h$ = CheckDatum(1)
SQLStr$ = SQLStr + " AND BelegDatum <= '" + Left(h, 2) + "." + Mid(h, 3, 2) + ".20" + Right(h, 2) + "'"
SQLStr$ = SQLStr + " AND LM>0"
SQLStr$ = SQLStr + " ORDER BY SortierName,Belegdatum,LiefNr,LM"
FabsErrf = ArtikelDB1.OpenRecordset(ArtikelRec, SQLStr, 0)
    
With picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    picStatus.Print Chr$(214)
    .FontName = OrgFontName
    .CurrentX = 450
    picStatus.Print "Sortierung";
End With
DoEvents

For j = 1 To 300
    sLieferanten(j) = ""
Next j

LieferantenDbOk% = OpenLieferantenDB%
If (LieferantenDbOk%) Then
    SQLStr = "SELECT * FROM Lieferanten"
    'Set LieferantenRec = LieferantenDB.OpenRecordset(SQLStr$)
    LieferantenRec.Open SQLStr, LieferantenConn
    Do
        If (LieferantenRec.EOF) Then
            Exit Do
        End If
        
        i = LieferantenRec!LiefNr
        If (i <= 300) Then
            S$ = CheckNullStr(LieferantenRec!kurz)
            S$ = Trim$(S$)
            If (S$ <> "") Then
                If (Asc(Left$(S$, 1)) >= 32) Then
                    Call OemToChar(S$, S$)
                    sLieferanten(i) = S$
                End If
            End If
        End If
        
        LieferantenRec.MoveNext
    Loop
    LieferantenRec.Close
    LieferantenConn.Close
End If

With flxSortierung
    .Rows = 1
    .Cols = 14
    .Rows = 0
End With
Do
    If (ArtikelRec.EOF) Then
        Exit Do
    End If
    
    ArtName = ""
    ArtMenge = ""
    ArtEinheit = ""
    SortierName = ""
    If (IsNull(ArtikelRec!ArtName)) Then
        SQLStr = "SELECT * FROM Taxe WHERE Pzn=" + CStr(ArtikelRec!pzn)
        TaxeRec.Open SQLStr, TaxeConn
        If Not (TaxeRec.EOF) Then
            ArtName = CheckNullStr(TaxeRec!Name)
            ArtMenge = CheckNullStr(TaxeRec!menge)
            ArtEinheit = CheckNullStr(TaxeRec!einheit)
            SortierName = CheckNullStr(TaxeRec!SortierName)
        End If
        TaxeRec.Close
    Else
        ArtName = CheckNullStr(ArtikelRec!ArtName)
        ArtMenge = CheckNullStr(ArtikelRec!ArtMenge)
        ArtEinheit = CheckNullStr(ArtikelRec!ArtEinheit)
        SortierName = CheckNullStr(ArtikelRec!SortierName)
    End If
    
    sAuftragsKennung = ""
    On Error Resume Next
    sAuftragsKennung = CheckNullStr(ArtikelRec!AuftragsKennung)
    On Error GoTo DefErr
    
    h2$ = Right(String(8, "0") + CStr(ArtikelRec!pzn), 8) + vbTab + Trim(ArtName) + vbTab + Trim(ArtMenge) + vbTab + Trim(ArtEinheit) + vbTab
    h2$ = h2$ + Format(ArtikelRec!BelegDatum, "DD.MM.YYYY") + vbTab
    h2$ = h2$ + CStr(ArtikelRec!LiefNr) + vbTab + sLieferanten(ArtikelRec!LiefNr) + vbTab + CStr(ArtikelRec!lm) + vbTab
    h2$ = h2$ + Format(CheckNullDouble(ArtikelRec!NNAEP)) + vbTab
    h2$ = h2$ + "ja" + vbTab
    h2$ = h2$ + sAuftragsKennung + vbTab
    h2$ = h2$ + SortierName + vbTab + Format(ArtikelRec!BelegDatum, "YYYYMMDD") + vbTab + sLieferanten(ArtikelRec!LiefNr) + vbTab + CStr(ArtikelRec!lm) + vbTab
    flxSortierung.AddItem h2$
    
    ArtikelRec.MoveNext
Loop

With flxSortierung
    .FillStyle = flexFillRepeat
    .Row = 0
    .Col = 10
    .RowSel = .Rows - 1
    .ColSel = 13
    .Sort = 1
    .FillStyle = flexFillSingle
End With

ImsFile$ = txtAction(2)
With picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    picStatus.Print Chr$(214)
    .FontName = OrgFontName
    .CurrentX = 450
    picStatus.Print "Speichern von " + ImsFile;
End With
DoEvents

If (UCase(Right$(ImsFile, 4)) <> ".CSV") Then
    ImsFile = ImsFile + ".csv"
End If
CsvId% = FreeFile
Open ImsFile$ For Output As #CsvId%

h$ = "PZN;Kurzbezeichnung;Menge;Meh;Lieferdatum;Lieferant;LiefKurz;Liefermenge;NNAEP;Vollständigkeit;AuftragsKennung"
Print #CsvId%, h$

With flxSortierung
    For i = 0 To (.Rows - 1)
        h2 = ""
        For j = 0 To 10
            h2 = h2 + .TextMatrix(i, j) + ";"
        Next j
        Print #CsvId, h2$
    Next i
End With

Close #CsvId%
    
'    h2$ = Right(String(8, "0") + CStr(ArtikelRec!pzn), 8) + ";" + Trim(ArtName) + ";" + Trim(ArtMenge) + ";" + Trim(ArtEinheit) + ";"
'    h2$ = h2$ + Format(ArtikelRec!BelegDatum, "DD.MM.YYYY") + ";"
'    h2$ = h2$ + CStr(ArtikelRec!LiefNr) + ";" + sLieferanten(ArtikelRec!LiefNr) + ";" + CStr(ArtikelRec!lm) + ";"
'    h2$ = h2$ + Format(CheckNullDouble(ArtikelRec!NNAEP)) + ";"
'    h2$ = h2$ + "ja" + ";"
'    h2$ = h2$ + SortierName + ";" + Format(ArtikelRec!BelegDatum, "YYYYDDMM") + ";" + sLieferanten(ArtikelRec!LiefNr) + ";" + CStr(ArtikelRec!lm) + ";"
'    Print #CsvId, h2$
    

With picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents

h2 = ImsFile

On Error Resume Next
h$ = "archiv": erg% = CreateDirectory(h$)
h$ = h$ + "\OpLiefer": erg% = CreateDirectory(h$)
Kill CurDir + "\archiv\OpLiefer\" + h2$
FileCopy CurDir + "\" + h2$, CurDir + "\archiv\OpLiefer\" + h2$
On Error GoTo DefErr

h$ = Space$(50)
l = GetPrivateProfileString(sIniSection, "FTP_Adr", h$, h$, 51, sIniFile)
FtpAdr = Trim(Left$(h$, l&))
If (FtpAdr <> "") Then
    h$ = Space$(50)
    l = GetPrivateProfileString(sIniSection, "FTP_User", h$, h$, 51, sIniFile)
    FtpUser = Trim(Left$(h$, l&))
    
    h$ = Space$(50)
    l = GetPrivateProfileString(sIniSection, "FTP_PW", h$, h$, 51, sIniFile)
    FtpPw = Trim(Left$(h$, l&))
    
    If (Command$ <> "") Then
        ok = True
    Else
        h$ = "Folgende Datei wurde erstellt:" + ImsFile$ + vbCrLf + vbCrLf
        h$ = h$ + "Datei zu FTP-Server übertragen?"
        
        ok% = (MsgBox(h$, vbYesNo Or vbDefaultButton1, "OpLiefer") = vbYes)
'            FtpAbbruch% = Not (ok%)
    End If

    If (ok%) Then
        With picStatus
'                .Cls
            .CurrentX = 450
    '        picStatus.Print "FTP-Verbindung: '" + Trim(FtpAdr) + "," + Trim(FtpUser) + "," + Trim(FtpPw) + "'";
            picStatus.Print "FTP-Übertragung: '" + Trim(FtpAdr) + "'";
        End With
        DoEvents
        
        ok = DateiSenden(h2$, "")
    End If

    If (Command$ <> "") Then
    Else
        h$ = "Datei " + h2$ + vbCrLf + vbCrLf
        If (ok%) Then
            h$ = h$ + "wurde ERFOLGREICH zu FTP-Server übertragen"
            Call MsgBox(h$, vbInformation)
        Else
            h$ = h$ + "wurde NICHT zu FTP-Server übertragen"
            Call MsgBox(h$, vbCritical)
        End If
    End If
Else
    h$ = "Folgende Datei wurde erstellt:" + vbCrLf + vbCrLf + ImsFile$
    Call MsgBox(h$)
End If

Call DefErrPop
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
'Dim x1$, x2$, ImsFile$, ImsFile1$, datum$, datum1$, SatzA$, SatzE$, h$, h2$, S$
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
'    S$ = CurDir$ + "\OpLiefer.txt/S"
'    Print #SORTPAR%, S$
'    S$ = "67"
'    Print #SORTPAR%, S$
'    S$ = "0"
'    Print #SORTPAR%, S$
'    S$ = "0"
'    Print #SORTPAR%, S$
'    S$ = "1,57"
'    Print #SORTPAR%, S$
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
'        S$ = lif.kurz
'        S$ = Trim$(S$)
'        If (S$ <> "") Then
'            If (Asc(Left$(S$, 1)) >= 32) Then
'                Call OemToChar(S$, S$)
'                sLieferanten(j%) = S$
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
'Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelRec.MoveFirst
'Do
'    If (MerkzettelRec.EOF) Then
'        Exit Do
'    End If
'
'    pzn$ = MerkzettelRec!pzn
'    If (Val(pzn$) > 0) And (MerkzettelRec!loesch = 0) Then
'        LiefTag = iDate(Format(MerkzettelRec!LieferDatum, "DDMMYY"))
'        If (LiefTag >= AbDatum) And (LiefTag <= BisDatum) Then
'            Lieferant% = MerkzettelRec!lief
'            menge% = MerkzettelRec!lm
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
'    MerkzettelRec.MoveNext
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
'Function HoleNNAEP#(pzn$, LiefTag%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("HoleNNaep#")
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
'Dim i%, menge%, nnmax&, dWert#
'Dim ret#
'
'ret = 0#
'
'FabsErrf% = NNEK.IndexSearch(0, pzn, FabsRecno&)
'If (FabsErrf% = 0) Then
'    NNEK.GetRecord (FabsRecno& + 1)
'
'    For i = 0 To 4
'        If (NNEK.BelegDat(i) = LiefTag) Then
'            ret# = NNEK.NNAEP(i)
'            Exit For
'        End If
'    Next i
'End If
'
''nnek.LiefNr(0) = WawiRec!lief
'
'HoleNNAEP = ret
'
'Call DefErrPop
'End Function
                  
Sub ExecDosJob(ProgName$)
Dim process As New clsProcess

process.ProgramName = ProgName$
process.Arguments = ""
process.Exec
Do While Not process.IsTerminated
    DoEvents
Loop
Set process = Nothing

End Sub


'Function MakeDateStr$(iDat%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("MakeDateStr$")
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
'Dim ret$, h$
'
'h$ = sDate(iDat%)
'
'ret$ = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "."
'If (Val(Mid$(h$, 5, 2)) > 50) Then
'    ret$ = ret$ + "19"
'Else
'    ret$ = ret$ + "20"
'End If
'ret$ = ret$ + Mid$(h$, 5, 2)
'
'MakeDateStr$ = ret$
'
'Call DefErrPop
'End Function
        
Function DateiSenden%(SendeDatei$, SendeDatei2$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DateiSenden%")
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
Dim ret%, erg%, ind%
Dim l&
Dim h$, h2$

Dim Sendung As String
Dim FTP_Ordner As String
Dim FTP_PW As String
Dim FTP_Adr As String
Dim Quelle As String
Dim Ziel As String
Dim i As Long
Dim TaskID As Double
Dim CurrWnd As Long
Dim ThreadID As Long
Dim Running As Boolean
Dim x As Long
Dim txt As String
Dim file_nr As Integer
Dim TestDatei%
Dim SSLwww$, SSLdatei$

Dim FtpSenden%, ok%
Dim hWnd&
Dim WinText As String * 255
Dim timer1

ret% = False

'        h = "ftps.exe -a -e:on -user:" + Trim(FtpUser) + " -password:" + Trim(FtpPw) + " -s:" + CurDir + "\" + h2$ + " " + Trim(FtpAdr)
'        h = "ftps.exe -a -e:on -user:" + Trim(FtpUser) + " -password:" + Trim(FtpPw) + " -s:" + "c:\rowa.log" + " " + Trim(FtpAdr)
'        Shell (h)

  file_nr = FreeFile
  Open CurDir + "\SENDEN.BA2" For Output As #file_nr
  Print #file_nr, "put " + CurDir + "\" + SendeDatei$
  If (SendeDatei2 <> "") Then
      Print #file_nr, "put " + CurDir + "\" + SendeDatei2$ + " /kundenfrequenz/" + SendeDatei2$
  End If
  Close #file_nr
  
  txt = "ftps.exe -a -e:on -user:" + Trim(FtpUser) + " -password:" + Trim(FtpPw) + " -s:" + CurDir + "\senden.ba2" + " -z " + Trim(FtpAdr)
    file_nr = FreeFile
    Open CurDir + "\SENDEN.BAT" For Output As #file_nr
    Print #file_nr, txt
'    Print #file_nr, "PAUSE"
    Close #file_nr
      
      'TaskID = Shell(Sendung, vbNormalFocus)
      
  
  
    Call ExecDosJob(CurDir + "\SENDEN.BAT")
    
  
'  Running = False
'  '--- 0308 KR
'  TaskID = Shell(CurDir + "\SENDEN.BAT", vbNormalFocus)
'  'TaskID = Shell(Sendung, vbNormalFocus)
'
'  If TaskID <> 0 Then
'    Running = True
'  End If
'
'  Do While Running
'    Running = False
'    CurrWnd = GetWindow(Me.hWnd, GW_HWNDFIRST)
'    Do While CurrWnd <> 0
'      DoEvents
'      x = GetWindowThreadProcessId(CurrWnd, ThreadID)
'      If ThreadID = TaskID Then
'        Running = True
'        Exit Do
'      End If
'      CurrWnd = GetWindow(CurrWnd, GW_HWNDNEXT)
'    Loop
'  Loop
  
  ret% = True

DateiSenden% = ret%

Call DefErrPop
End Function

Function CreateDirectory%(DirName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CreateDirectory%")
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
Dim fTmp%, ret%
Dim TestDateiName$

On Error Resume Next

ret% = True

DirName$ = UCase$(RTrim$(DirName$))
TestDateiName$ = DirName$ + "\TEST.$$$"

fTmp% = FreeFile
Open TestDateiName$ For Random As #fTmp%

If Err <> 0 Then
    Err = 0
    MkDir DirName$
    If Err <> 0 Then
        Call MsgBox("Problem: Das Verzeichnis " + DirName$ + " kann nicht angelegt werden!" + vbCrLf + "Einspielvorgang wird abgebrochen !", vbExclamation)
        ret% = False
    End If
Else
    Close #fTmp%
    Kill TestDateiName$
End If

CreateDirectory% = ret%

Call DefErrPop
End Function

Function OpenLieferantenDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenLieferantenDB%")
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
Dim DbOk%, ret%
Dim ErrNumber&
Dim DBname$, h$, S$

ret% = False

If (SqlServerAktiv(SQL_LIEFERANTEN)) Then
    DBname$ = "Lieferanten"
Else
    DBname$ = "Liferant.mdb"
End If
DbOk = SqlCheckDatabase(DBname, True, SqlServerAktiv(SQL_LIEFERANTEN))
If (DbOk) Then
'    h = ConnectionString
    If (SqlServerAktiv(SQL_LIEFERANTEN)) Then
        h = SqlConnectionString(DbOk)
        LieferantenConn.ConnectionString = Left(h, Len(h) - 1) + DBname + "; Data Source=" + SqlServers(DbOk)
    Else
        LieferantenConn.ConnectionString = SqlConnectionString(0) + "Data Source=" + DBname
    End If

    LieferantenConn.CursorLocation = adUseClient
    On Error Resume Next
    Err.Clear
    LieferantenConn.Open
    ErrNumber = Err.Number

    On Error GoTo DefErr
    If (ErrNumber = 0) Then
        ret = True
        LieferantenDbOk = True
        LieferantenComm.ActiveConnection = LieferantenConn
    End If
End If

If (ret = 0) Then
    S$ = "ACHTUNG:" + vbCrLf + vbCrLf
    S$ = S$ + "Lieferanten-Datenbank NICHT vorhanden!" + vbCrLf + vbCrLf
    S$ = S$ + " Bitte durch Aufruf der Lieferanten-Stammdaten konvertieren!"
    Call MsgBox(S$, vbCritical, "WinInfo")
End If

OpenLieferantenDB% = ret

Call DefErrPop
End Function
