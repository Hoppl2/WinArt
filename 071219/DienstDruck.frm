VERSION 5.00
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmAction 
   Caption         =   "Ausdruck aus dem Dienstzeitplaner"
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
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   1800
      Left            =   6840
      ScaleHeight     =   1770
      ScaleWidth      =   3480
      TabIndex        =   9
      Top             =   2160
      Visible         =   0   'False
      Width           =   3510
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   480
         TabIndex        =   10
         Top             =   600
         Width           =   2535
         _ExtentX        =   4471
         _ExtentY        =   1931
         _Version        =   327681
         Center          =   -1  'True
         BackColor       =   -2147483624
         FullWidth       =   169
         FullHeight      =   73
      End
      Begin VB.Label lblAnimation 
         Alignment       =   2  'Zentriert
         BackColor       =   &H80000018&
         Caption         =   "Aufgabe wird bearbeitet ..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         TabIndex        =   11
         Top             =   180
         Width           =   3195
      End
   End
   Begin VB.Frame fmeAction 
      Height          =   4215
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   6135
      Begin VB.ComboBox cboAction 
         Height          =   360
         Index           =   2
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown-Liste
         TabIndex        =   6
         Top             =   1680
         Width           =   3375
      End
      Begin VB.ComboBox cboAction 
         Height          =   360
         Index           =   1
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown-Liste
         TabIndex        =   4
         Top             =   1080
         Width           =   3375
      End
      Begin VB.ComboBox cboAction 
         Height          =   360
         Index           =   0
         Left            =   2040
         Sorted          =   -1  'True
         Style           =   2  'Dropdown-Liste
         TabIndex        =   2
         Top             =   480
         Width           =   3375
      End
      Begin VB.Label lblAction 
         Caption         =   "&Ausdruck"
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
         Index           =   2
         Left            =   240
         TabIndex        =   5
         Top             =   1800
         Width           =   2400
      End
      Begin VB.Label lblAction 
         Caption         =   "&Dienstnehmer"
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
      Begin VB.Label lblAction 
         Caption         =   "&Jahr"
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
         Left            =   120
         TabIndex        =   3
         Top             =   1200
         Width           =   2520
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1320
      TabIndex        =   7
      Top             =   6480
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3360
      TabIndex        =   8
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

Dim LöscheWg$, OrgLöscheWg$
Dim LöscheBisPOS%

Dim iEditModus%

Dim DruckTitel$
Dim DruckTitel2$

Private Const DefErrModul = "DIENSTDRUCK.FRM"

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
Dim jahr%, typ%
Dim id&

If (ActiveControl.Name = cmdOk.Name) Then
    With cboAction(0)
        id& = Val(Right(.text, 5))
    End With
    With cboAction(1)
        jahr% = Val(.text)
    End With
    With cboAction(2)
        typ% = .ListIndex
    End With
    Call JahrDrucken(id&, jahr%, typ%)
'    Unload Me
Else
    SendKeys "{TAB}", True
End If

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

Call InitFont(Me)

Call InitAnimation

Call InitTextControls
Call HoleDaten

Font.Bold = False   ' True

yDiff% = (cboAction(0).Height - lblAction(0).Height) / 2

MaxWi% = 0
For i% = 0 To 2
    lblAction(i%).Left = LINKSX
    wi% = lblAction(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
cboAction(0).Left = lblAction(0).Left + MaxWi% + 150

lblAction(0).Top = 3 * TITELY
For i% = 1 To 2
    lblAction(i%).Top = lblAction(i% - 1).Top + lblAction(i% - 1).Height + 450
    cboAction(i%).Left = cboAction(i% - 1).Left
Next i%

For i% = 0 To 2
    With cboAction(i%)
        .Top = lblAction(i%).Top - yDiff%
        .Width = TextWidth(String(30, "X"))
    End With
Next i%

With fmeAction
    .Left = LINKSX
    .Top = TITELY
    .Width = cboAction(0).Left + cboAction(0).Width + 900
    .Height = cboAction(2).Top + cboAction(2).Height + 600
End With

Me.Width = fmeAction.Left + fmeAction.Width + 2 * LINKSX

With cmdOk
    .Width = BUTTONX
    .Height = BUTTONY
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Top = fmeAction.Top + fmeAction.Height + 450
End With
With cmdEsc
    .Width = BUTTONX
    .Height = BUTTONY
    .Left = cmdOk.Left + .Width + 300
    .Top = cmdOk.Top
End With

Me.Height = cmdOk.Top + cmdOk.Height + TITELY + 90 + 600

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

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

'txtAction(0).text = String(30, "X")
'txtAction(1).text = String(5, "X")
'
'On Error Resume Next
'For Each c In Controls
'    If (TypeOf c Is TextBox) Then
'        c.MaxLength = Len(c.text)
'        c.Width = TextWidth(c.text) + 150
'        c.text = ""
'    End If
'Next
'On Error GoTo DefErr

Call DefErrPop
End Sub

'Sub JahrDrucken(PersInd&, DruckJahr%, DruckTyp%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("JahrDrucken")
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
'Dim j%, k%, l%, hDat2DatumZahl%, AbDatumDatumZahl%, WoTag%, hWoTag%, ind%
'Dim st#(30)
'Dim sJahr$, tx$, tx2$, buf$, h$
'Dim iDat As Date
'Dim hDat2 As Date
'
'Call HolePersDaten(PersInd&)
'sJahr$ = "Dienstzeiten " + Format(DruckJahr%, "0")
'
'
''    ConvDatum2000(pers.Eintritt, &InitUrl.DatumZahl);
''    if (heute.DatumZahl < InitUrl.DatumZahl)  {
''        (*i)--;
''        memcpy(&heute, &AltHeute, sizeof(DATUM_REC));
''        return(TRUE);
''    } /* if */
''
''    Schrift(0);
''    strcpy(DruckStr, "     ");
''    strcat(DruckStr, JahrStr);
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''
'    Printer.Orientation = vbPRORLandscape
'    Printer.FontSize = 12
'    Printer.FontName = "Arial"
'
'    Printer.FontBold = False
'    tx$ = "Name"
'    Printer.Print tx;
'
'    Printer.FontBold = True
'    tx$ = Trim(pers.Titel)
'    If (tx$ <> "") Then
'        tx$ = tx$ + " "
'    End If
'    tx$ = tx$ + Trim(pers.VorName) + " " + Trim(pers.Name)
'    Printer.Print tx$
'
'    Printer.FontBold = False
'    tx$ = "Konfession"
'    Printer.Print tx;
'
'    Printer.FontBold = True
'    tx$ = Konfession(pers.Konfess)
'    Printer.Print tx$
'
'    Printer.FontBold = False
'    tx$ = "Beruf"
'    Printer.Print tx;
'
'    Printer.FontBold = True
'    tx$ = Beruf(pers.Beruf)
'    Printer.Print tx$
'
'    Printer.FontBold = False
'    tx$ = "Eintritt"
'    Printer.Print tx;
'
'    Printer.FontBold = True
'    tx$ = pers.Eintritt
'    Printer.Print tx$
'
'    Printer.FontBold = False
'    tx$ = "Akt. Turnus ab"
'    Printer.Print tx;
'
'    Printer.FontBold = True
'    tx$ = pers.StartTag
'    Printer.Print tx$;
'
'    tx$ = "   " + Format(xVal(hDienstAusmass), "#0.00")
'    Printer.Print tx$
'
'
'    Printer.Print
'    Printer.Print
'    Printer.Print
'
'
'    Printer.FontName = "Courier New"
'    Printer.FontSize = 10
'    Printer.FontBold = False
'
'    tx$ = "  "
'    For j% = 1 To 31
'        If (j% Mod 10) Then
'            tx$ = tx$ + "   "
'        Else
'            tx2$ = Format(j% / 10, "0  ")
'            tx$ = tx$ + tx2$
'        End If
'    Next j%
'    Printer.Print tx$
'
'    tx$ = "  "
'    For j% = 1 To 31
'        tx2$ = Format(j% Mod 10, "0  ")
'        tx$ = tx$ + tx2$
'    Next j%
'    Printer.Print tx$
'
'    hDat2 = "01.01." + Format(DruckJahr%, "0000")
'    h$ = Format(hDat2, "DDMMYY")
'    hDat2DatumZahl% = iDate(h$)
''    MachStringDatum(&hDat2);
'
'    WoTag = WeekDay(hDat2) - 1
'
'    h$ = Format(AbDatum, "DDMMYY")
'    AbDatumDatumZahl% = iDate(h$)
'    ind = (hDat2DatumZahl - AbDatumDatumZahl) * 5 + DATEN_POSITION + 1
'
'    buf$ = String(SATZLEN, 0)
'    PPLAN% = FileOpen("pplan.dat", "R", "B")
'    Seek #PPLAN%, SATZLEN * PersInd& + 1
'    Get #PPLAN%, , buf$
'    Close #PPLAN%
'
'
'    For j% = 1 To 12
'        iDat = "01." + Format(j%, "0") + ".2006"
'        tx$ = Left$(Format(iDat, "mmm"), 1)
'
'        hWoTag = WoTag
'        k% = 0
'        Do
'            h$ = Mid$(buf$, ind%, 5)
'            Call ZerlegeTag(h$)
'
'            st#(k%) = 0#
'            st#(k%) = st#(k%) + PersTag.IstVo + PersTag.IstNa
'            If (PersTag.Bereit > 0) And (pers.Bereitschaft = 0) Then
'                st#(k%) = st#(k%) + PersTag.Bereit
'            End If
'            If (PersTag.Nacht > 0) And (pers.Nacht = 0) Then
'                If (PersTag.Nacht = 15) Then
'                Else
'                    st#(k%) = st#(k%) + PersTag.Nacht
'                End If
'            End If
'
''            WocheSummeWar = WocheSummeWar + st&(k%)
''            WocheSollWar = WocheSollWar + PersTag.SollVo + PersTag.SollNa
''            WocheSollWar = WocheSollWar + PersTag.SollVo + PersTag.SollNa
'
'            If (PersTag.Urlaub) Then
'                tx$ = tx$ + "U"
'            ElseIf (PersTag.Krank) Then
'                tx$ = tx$ + "K"
'            ElseIf (PersTag.Bereit > 0) Then
'                tx$ = tx$ + "B"
'            Else
'                If (PersTag.IstVo > 0#) And (PersTag.IstNa > 0#) Then
'                    tx$ = tx$ + "V"
'                ElseIf (PersTag.IstVo > 0#) Then
'                    tx$ = tx$ + "¯"
'                ElseIf (PersTag.IstNa > 0#) Then
'                    tx$ = tx$ + "_"
'                Else
'                    tx$ = tx$ + "·"
'                End If
'            End If
'
'            If (PersTag.Nacht > 0) Then
'                tx$ = tx$ + "N"
'            Else
'                tx$ = tx$ + " "
'            End If
'
'            If (WoTag% Mod 7) Then
'                tx$ = tx$ + " "
'            Else
'                tx$ = tx$ + Chr$(124)
'            End If
'
'            ind% = ind% + 5
'            hDat2 = DateAdd("d", 1, hDat2)
''            MachStringDatum(&hDat2);
'
'            If (Month(hDat2) <> j) Then
'                Exit Do
'            End If
'
'            k% = k% + 1
'            WoTag% = WoTag% + 1
'        Loop
'
'        Printer.Print tx$
'
'        tx$ = Mid$(Format(iDat, "mmm"), 2, 1)
'
'        WoTag = hWoTag
'        For l% = 0 To k
'            tx2$ = TagKommaDruck$(st#(l))
'            If (Len(tx2$) = 2) Then
'                If (WoTag% Mod 7) Then
'                    tx2$ = tx2$ + " "
'                Else
'                    tx2$ = tx2$ + Chr$(124)
'                End If
'            End If
'            tx$ = tx$ + tx2$
'            WoTag% = WoTag% + 1
'        Next l%
'
'        Printer.Print tx$
'        Printer.Print
'    Next j%
'
''
''    MachDienstStatistik();
''
''
''    Schrift(4);
''    sprintf(DruckStr, "%s%s%s%s       ", nl, nl, nl, "šbertrag Vorjahr");
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''    Schrift(3);
''    sprintf(DruckStr, "%7.2f", GlobSummeAlt-GlobSollAlt);
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''
''    Schrift(4);
''    sprintf(DruckStr, "%s%s%s    ", nl, "Gut/Minusstunden ", &heute.DatumStr[4]);
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''    Schrift(3);
''    sprintf(DruckStr, "%7.2f", GlobSummeWar-GlobSollWar-(GlobSummeAlt-GlobSollAlt));
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''
''    Schrift(4);
''    sprintf(DruckStr, "%s------------------------------", nl);
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''    sprintf(DruckStr, "%s%s%s        ", nl, "Saldo am ", heute.DatumStr);
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''    Schrift(3);
''    sprintf(DruckStr, "%7.2f", GlobSummeWar-GlobSollWar);
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''
''    sprintf(DruckStr, "%s%s%s%s%s", nl, nl, nl, nl, nl);
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''
''    Schrift(4);
''    sprintf(DruckStr, "%s%s%s%s", nl, nl, FistamDruckStr, nl);
''    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
''
''    Drucken(&StdDrucker, ff, 1);
''  } /* else */
''
''  return(DruckOkFlag);
''}
'
'    Printer.EndDoc
'
'Call DefErrPop
'End Sub

Sub JahrDrucken(PersInd&, DruckJahr%, DruckTyp%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("JahrDrucken")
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
Dim i%, j%, k%, l%, hDat2DatumZahl%, AbDatumDatumZahl%, ind%
Dim sp%, x%, y%, MaxX%, WochenfehlerAktiv%, KopfY%
Dim lZahl&
Dim st#(30), DienstAusmass#, WochenSumme#, diff#
Dim sJahr$, tx$, tx2$, buf$, h$
Dim iDat As Date
Dim hDat2 As Date

Call HolePersDaten(PersInd&)
sJahr$ = "Dienstzeiten " + Format(DruckJahr%, "0")


hDat2 = "01.01." + Format(DruckJahr% + 1, "0000")
h$ = pers.Eintritt
tx$ = Left$(h$, 2) + "." + Mid$(h$, 3, 2)
If (xVal(Mid$(h$, 5, 2)) < 50) Then
    tx$ = tx$ + ".20"
Else
    tx$ = tx$ + ".19"
End If
iDat = tx$ + Mid$(h$, 5, 2)
If (DateDiff("d", hDat2, iDat) >= 0) Then
    Call DefErrPop: Exit Sub
End If

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

With Printer
    .Orientation = vbPRORLandscape
    
    .FontName = "Arial"
    .FontSize = 18
    .FontBold = True
    .CurrentY = 900
    
    KopfY% = .CurrentY
    tx$ = "E Wochenfehler: 999"
    .CurrentX = .ScaleWidth - .TextWidth(tx$) - 300
    x% = .CurrentX
'    Printer.Print tx$;
    
    .CurrentX = 300
    tx$ = Trim(pers.Titel)
    If (tx$ <> "") Then
        tx$ = tx$ + " "
    End If
    tx$ = tx$ + Trim(pers.VorName) + " " + Trim(pers.Name)
    Call OemToChar(tx$, tx$)
    Printer.Print tx$;
    x% = x% - .CurrentX

    tx$ = cboAction(2).text + "  " + Format(DruckJahr%, "0")
    .CurrentX = .CurrentX + (x% - .TextWidth(tx$)) / 2
    Printer.Print tx$;
    
    Printer.Print
    
    .FontSize = 11
    .FontName = "Arial"
    
    .FontBold = False
'    tx$ = "Name"
'    Printer.Print tx;
'
'    .FontBold = True
'    tx$ = Trim(pers.Titel)
'    If (tx$ <> "") Then
'        tx$ = tx$ + " "
'    End If
'    tx$ = tx$ + Trim(pers.VorName) + " " + Trim(pers.Name)
'    Printer.Print tx$
'
'    .FontBold = False
'    tx$ = "Konfession"
'    Printer.Print tx;
'
'    .FontBold = True
'    tx$ = Konfession(pers.Konfess)
'    Printer.Print tx$
'
'    .FontBold = False
'    tx$ = "Beruf"
'    Printer.Print tx;
'
'    .FontBold = True
'    tx$ = Beruf(pers.Beruf)
'    Printer.Print tx$
'
'    .FontBold = False
'    tx$ = "Eintritt"
'    Printer.Print tx;
'
'    .FontBold = True
'    tx$ = pers.Eintritt
'    Printer.Print tx$
'
'    .FontBold = False
'    tx$ = "Akt. Turnus ab"
'    Printer.Print tx;
'
'    .FontBold = True
'    tx$ = pers.StartTag
'    Printer.Print tx$;
'
'    tx$ = "   " + Format(xVal(hDienstAusmass), "#0.00")
'    Printer.Print tx$


    .FontBold = False
    .CurrentY = 1950
    sp% = (.ScaleWidth - 2250) / 31
    For j% = 1 To 31
        tx$ = Format(j%, "0")
        x% = 1800 + (j% - 1) * sp%
        x% = x% + (sp% - .TextWidth(tx$)) / 2
        .CurrentX = x%
        Printer.Print tx$;
    Next j%
    MaxX% = .CurrentX + 150
    Printer.Print
    y% = .CurrentY
    Printer.Line (1800, y%)-(MaxX%, y%)
    .CurrentY = .CurrentY + 300
    
    
    hDat2 = "01.01." + Format(DruckJahr%, "0000")
    h$ = Format(hDat2, "DDMMYY")
    hDat2DatumZahl% = iDate(h$)
'    MachStringDatum(&hDat2);

    Call HoleIniFeiertage(hDat2)
    WochenfehlerAktiv% = (WeekDay(hDat2) = 2)
    diff# = 0

    h$ = Format(AbDatum, "DDMMYY")
    AbDatumDatumZahl% = iDate(h$)
    ind = (hDat2DatumZahl - AbDatumDatumZahl) * 5 + DATEN_POSITION + 1

    buf$ = String(SATZLEN, 0)
    PPLAN% = FileOpen("pplan.dat", "R", "B")
    Seek #PPLAN%, SATZLEN * PersInd& + 1
    Get #PPLAN%, , buf$
    Close #PPLAN%
        

    For j% = 1 To 12
        .CurrentX = 300
        y% = .CurrentY
        
        Printer.Print MonatsNamen$(j% - 1);
        
        k% = 0
        Do
            If (WeekDay(hDat2) = 1) Then
                DienstAusmass# = 0
'                h$ = Format(hDat2, "DDMMYY")
'                hDat2DatumZahl% = iDate(h$)
'                For i% = 0 To (pers.AnzAnspr - 1)
'                    lZahl& = pers.UrlAnspr(i).DatumZahl
'                    If (lZahl& > 0&) And (lZahl& < 60000) Then
'                        h$ = sDate(lZahl&)
'                        tx$ = Left$(h$, 2) + "." + Mid$(h$, 3, 2)
'                        If (xVal(Mid$(h$, 5, 2)) < 50) Then
'                            tx$ = tx$ + ".20"
'                        Else
'                            tx$ = tx$ + ".19"
'                        End If
'                        iDat = tx$ + Mid$(h$, 5, 2)
'                        If (DateDiff("d", iDat, hDat2) >= 0) Then
'                            DienstAusmass# = pers.UrlAnspr(i).Anspr / 5
'                        End If
'                    End If
'                Next i%
                tx$ = pers.DienstAusmass + "." + pers.AddDienstAusmass
                DienstAusmass# = Val(tx$) * 4
                If (WochenSumme# <> DienstAusmass#) And (WochenfehlerAktiv%) Then
                    diff# = diff# + (WochenSumme# - DienstAusmass#)
                    .FontSize = 8
                    .FontName = "Small Fonts"
                    tx$ = TagKommaDruck$(WochenSumme# - DienstAusmass#)
                    x% = 1800 + (k%) * sp%
                    x% = x% + (sp% - .TextWidth(tx$)) / 2
                    .CurrentX = x%
                    .CurrentY = y% - 210
                    Printer.Print tx$;
                    .FontSize = 11
                    .FontName = "Arial"
                    .ForeColor = RGB(190, 190, 190)
                Else
                    .ForeColor = RGB(220, 220, 220)
                End If
                WochenfehlerAktiv% = True
                WochenSumme# = 0
                
                x% = 1800 + (k%) * sp%
                .DrawStyle = vbSolid
                Printer.Line (x% + 60, y% - 30)-(x% + sp% - 60, y% + 270), , BF
                .ForeColor = vbBlack
                .CurrentY = y%
'                x% = 1500 + (k% + 1) * sp%
'                .CurrentX = x%
'                Printer.Print Chr$(124);
            Else
                h$ = Format(hDat2, "DD.MM.YYYY")
                If (IstFeiertag%(h$)) Then
                    .ForeColor = RGB(220, 220, 220)
                    x% = 1800 + (k%) * sp%
                    .DrawStyle = vbSolid
                    Printer.Line (x% + 60, y% - 30)-(x% + sp% - 60, y% + 270), , BF
                    .ForeColor = vbBlack
                    .CurrentY = y%
                End If
            End If
            
            h$ = Mid$(buf$, ind%, 5)
            Call ZerlegeTag(h$)

            If (DruckTyp% = 0) Then
                st#(k%) = PersTag.IstVo + PersTag.IstNa
                If (PersTag.Bereit > 0) And (pers.Bereitschaft = 0) Then
                    st#(k%) = st#(k%) + PersTag.Bereit
                End If
                If (PersTag.Nacht > 0) And (pers.Nacht = 0) Then
                    If (PersTag.Nacht = 15) Then
                    Else
                        st#(k%) = st#(k%) + PersTag.Nacht
                    End If
                End If
            Else
                st#(k%) = PersTag.SollVo + PersTag.SollNa
            End If
            
            WochenSumme# = WochenSumme# + st#(k%)

'            WocheSummeWar = WocheSummeWar + st&(k%)
'            WocheSollWar = WocheSollWar + PersTag.SollVo + PersTag.SollNa
'            WocheSollWar = WocheSollWar + PersTag.SollVo + PersTag.SollNa

            If (PersTag.Urlaub) Or (PersTag.Krank) Or (PersTag.Bereit > 0) Then
                x% = 1800 + (k%) * sp%
'                .ForeColor = RGB(180, 180, 180)
                .ForeColor = vbBlack
                
                If (PersTag.Urlaub) Then
                    .DrawStyle = vbSolid
                ElseIf (PersTag.Krank) Then
                    .DrawStyle = vbDot
                Else
                    .DrawStyle = vbDashDot
                End If
                Printer.Line (x% + 30, y% - 60)-(x% + sp% - 30, y% + 300), , B
                .ForeColor = vbBlack
                .DrawStyle = vbSolid
                .CurrentY = y%
            End If
        
            If (PersTag.Nacht > 0) Then
                x% = 1800 + (k%) * sp%
                Printer.Line (x% + 30, y% + 270)-(x% + sp% - 30, y% + 300), , BF
                .CurrentY = y%
            End If
                
            tx$ = TagKommaDruck$(st#(k%))
            x% = 1800 + (k%) * sp%
            x% = x% + (sp% - .TextWidth(tx$)) / 2
            .CurrentX = x%
            Printer.Print tx$;
            
            ind% = ind% + 5
            hDat2 = DateAdd("d", 1, hDat2)
'            MachStringDatum(&hDat2);
            
            If (Month(hDat2) <> j) Then
                Exit Do
            End If
            
            k% = k% + 1
        Loop
        
        Printer.Print
        .DrawStyle = vbDot
        y% = .CurrentY + 90
        Printer.Line (1800, y%)-(MaxX%, y%)
        .DrawStyle = vbSolid
        For i% = 5 To 25 Step 5
            x% = 1800 + (i%) * sp%
            Printer.Line (x%, y% - 45)-(x%, y% + 45)
        Next i%
        .CurrentY = .CurrentY + 270
    Next j%

    Printer.Print
    .CurrentY = .CurrentY + 270
    
    .CurrentX = 300
    y% = .CurrentY
    x% = .CurrentX
    .DrawStyle = vbSolid
    .ForeColor = RGB(220, 220, 220)
    Printer.Line (x% + 60, y% - 30)-(x% + sp% - 60, y% + 270), , BF
    .ForeColor = vbBlack
    
    .CurrentX = .CurrentX + 60
    .CurrentY = y%
    Printer.Print "Sonntag/Feiertag";
    
    x% = .CurrentX + 300
    
    .FontSize = 8
    .FontName = "Small Fonts"
    tx$ = "3"
    .CurrentX = x% + (sp% - .TextWidth(tx$)) / 2
    .CurrentY = y% - 210
    Printer.Print tx$;
    .FontSize = 11
    .FontName = "Arial"
    
    .DrawStyle = vbSolid
    .ForeColor = RGB(190, 190, 190)
    Printer.Line (x% + 60, y% - 30)-(x% + sp% - 60, y% + 270), , BF
    .ForeColor = vbBlack
    
    .CurrentX = .CurrentX + 60
    .CurrentY = y%
    Printer.Print "Sonntag (Wochenfehler)";
    

    For i% = 0 To 2
        x% = .CurrentX + 300
'        .ForeColor = RGB(180, 180, 180)
        .ForeColor = vbBlack
        
        If (i% = 0) Then
            .DrawStyle = vbSolid
            h$ = "Urlaub"
        ElseIf (i% = 1) Then
            .DrawStyle = vbDot
            h$ = "Krank"
        Else
            .DrawStyle = vbDashDot
            h$ = "Bereitschaft"
        End If
        Printer.Line (x% + 30, y% - 60)-(x% + sp% - 30, y% + 300), , B
        .ForeColor = vbBlack
        .DrawStyle = vbSolid
    
        .CurrentX = .CurrentX + 60
        .CurrentY = y%
        Printer.Print h$;
    Next i%

    x% = .CurrentX + 300
    Printer.Line (x% + 30, y% + 270)-(x% + sp% - 30, y% + 300), , BF
    .CurrentY = y%
    Printer.Print "Nachtdienst";
    
    .CurrentY = y%
    Printer.Print

    If (diff# <> 0) Then
        .FontSize = 18
        .FontBold = True
        tx$ = " Wochenfehler: " + Str$(diff#)
        .CurrentX = .ScaleWidth - .TextWidth(tx$) - 300
        .CurrentY = KopfY%
'        .FontName = "Symbol"
'        Printer.Print Chr$(83);
'        .FontName = "Arial"
        Printer.Print tx$;
    End If

'    For j = 0 To (pers.AnzAnspr - 1)
'        Printer.Print fAusmassStr(j)
'    Next j%



'
'    MachDienstStatistik();
'
'
'    Schrift(4);
'    sprintf(DruckStr, "%s%s%s%s       ", nl, nl, nl, "šbertrag Vorjahr");
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'    Schrift(3);
'    sprintf(DruckStr, "%7.2f", GlobSummeAlt-GlobSollAlt);
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'
'    Schrift(4);
'    sprintf(DruckStr, "%s%s%s    ", nl, "Gut/Minusstunden ", &heute.DatumStr[4]);
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'    Schrift(3);
'    sprintf(DruckStr, "%7.2f", GlobSummeWar-GlobSollWar-(GlobSummeAlt-GlobSollAlt));
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'
'    Schrift(4);
'    sprintf(DruckStr, "%s------------------------------", nl);
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'    sprintf(DruckStr, "%s%s%s        ", nl, "Saldo am ", heute.DatumStr);
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'    Schrift(3);
'    sprintf(DruckStr, "%7.2f", GlobSummeWar-GlobSollWar);
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'
'    sprintf(DruckStr, "%s%s%s%s%s", nl, nl, nl, nl, nl);
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'
'    Schrift(4);
'    sprintf(DruckStr, "%s%s%s%s", nl, nl, FistamDruckStr, nl);
'    Drucken(&StdDrucker, DruckStr, strlen(DruckStr));
'
'    Drucken(&StdDrucker, ff, 1);
'  } /* else */
'
'  return(DruckOkFlag);
'}

    .EndDoc
End With

Call StopAnimation(Me)

Call DefErrPop
End Sub


Function MachLinkenRand%(SollRandInMM%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachLinkenRand%")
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
Dim ret%
Dim LRandInPixel&, ORandInPixel&
Dim PrTwipsPerPixelX!, PrTwipsPerpixelY!, LRandInMM!, ORandInMM!

'Randbreiten in Pixel
LRandInPixel& = GetDeviceCaps(Printer.hdc, PHYSICALOFFSETX)
ORandInPixel& = GetDeviceCaps(Printer.hdc, PHYSICALOFFSETY)

'Auflösung Drucker
PrTwipsPerPixelX = Printer.TwipsPerPixelX
PrTwipsPerpixelY = Printer.TwipsPerPixelY

'Randbreiten in Millimeter
LRandInMM! = Printer.ScaleX(LRandInPixel& * PrTwipsPerPixelX!, vbTwips, vbMillimeters)
ORandInMM! = Printer.ScaleY(ORandInPixel& * PrTwipsPerpixelY!, vbTwips, vbMillimeters)

ret% = 0
If (SollRandInMM% > LRandInMM!) Then
    ret% = Printer.ScaleX(SollRandInMM% - LRandInMM!, vbMillimeters, vbTwips)
End If

MachLinkenRand% = ret%
    
Call DefErrPop
End Function

Sub DruckZeile(ZeilenText$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckZeile")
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
Dim i%, ind%, x%
Dim h$, tx$

h$ = ZeilenText$

For i% = 0 To (AnzDruckSpalten% - 1)
    ind% = InStr(h$, vbTab)
    If (ind% <= 0) Then
        Exit For
    End If
    tx$ = Left$(h$, ind% - 1)
    h$ = Mid$(h$, ind% + 1)
    
    If (tx$ = Chr$(214)) Then
        Printer.Font.Name = "Symbol"
    End If
    
    If (DruckSpalte(i%).Ausrichtung = "L") Then
        x% = DruckSpalte(i%).StartX
    ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
        x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)) / 2
    Else
        x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)
    End If
    Printer.CurrentX = x%
    Printer.Print tx$;
    
    If (tx$ = Chr$(214)) Then
        Printer.Font.Name = "Arial"
    End If
Next i%
Printer.Print " "
                
Call DefErrPop
End Sub

Sub DruckKopf(Optional MitHeader% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckKopf")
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
Dim l&, he&, i%, pos%, x%, y%, GesBreite&, KuNr%
Dim h$, heute$, SeitenNr$

heute$ = Format(Day(Date), "00") + "-"
heute$ = heute$ + Format(Month(Date), "00") + "-"
heute$ = heute$ + Format(Year(Date), "0000")

With Printer
    .Font.Size = 14
    
    l& = .TextWidth(DruckTitel$)
    .CurrentX = (.ScaleWidth - l&) / 2
    .CurrentY = 60
    Printer.Print DruckTitel$;
    
    .Font.Size = 12 ' DruckFontSize% + 2
    
    l& = .TextWidth(heute$)
    .CurrentX = .ScaleWidth - l& - 150
    Printer.Print heute$
    
    .CurrentY = .CurrentY + 150
    
    l& = .TextWidth(DruckTitel2$)
    .CurrentX = (.ScaleWidth - l&) / 2
    Printer.Print DruckTitel2$
    
    .CurrentY = .CurrentY + 210
    
    DruckSeite% = DruckSeite% + 1
    
    If (MitHeader%) Then
        Printer.Print
        .Font.Size = DruckFontSize%
        Printer.Print
        Printer.Print
        
        For i% = 0 To (AnzDruckSpalten% - 1)
            h$ = RTrim(DruckSpalte(i%).Titel)
            If (DruckSpalte(i%).Ausrichtung = "L") Then
                x% = DruckSpalte(i%).StartX
            ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
                x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
            Else
                x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
            End If
            .CurrentX = x%
            Printer.Print h$;
        Next i%
        
        Printer.Print " "
        
        y% = Printer.CurrentY
        GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
        Printer.Line (DruckSpalte(0).StartX, y%)-(GesBreite&, y%)
    
        y% = Printer.CurrentY
        Printer.CurrentY = y% + 60
    End If
    .Font.Size = DruckFontSize%
End With

Call DefErrPop
End Sub

Sub DruckFuss(Optional NewPage% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckFuss")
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
Dim l&, h&, y%
Dim s$

With Printer
    .Font.Bold = False
    .Font.Size = 14
    l& = .TextWidth(Fistam1$)
    h& = .TextHeight("A")

    .CurrentX = 0
'    .CurrentY = .ScaleHeight - 3 * h&
    .CurrentY = DruckerFistamY%
    y% = .CurrentY
    Printer.Line (0, y%)-(.ScaleWidth, y%)

    .CurrentX = 0
    .CurrentY = .CurrentY + 200
    Printer.Print Fistam1$
    .CurrentX = 0
    Printer.Print Fistam2$;

    s$ = "Seite " + Str$(DruckSeite%)
    l& = .TextWidth(s$)
    .CurrentX = .ScaleWidth - l& - 150
    Printer.Print s$;
    
    If (NewPage% = True) Then .NewPage
End With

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
    .Left = LINKSX
    .Top = TITELY
    .Width = TextWidth("Parameter werden eingelesen ...") + 300
    .Height = TextHeight("Äg") + 150
End With

With aniAnimation
    .Left = lblAnimation.Left + (lblAnimation.Width - .Width) / 2
    .Top = lblAnimation.Top + lblAnimation.Height + 90
End With

With picAnimationBack
    .Width = lblAnimation.Width + 2 * LINKSX
    .Height = aniAnimation.Top + aniAnimation.Height + 90
End With

Call DefErrPop
End Sub


