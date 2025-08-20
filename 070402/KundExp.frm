VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmAction 
   Caption         =   "Exportieren von Kundendaten"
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
      Left            =   6720
      ScaleHeight     =   1770
      ScaleWidth      =   3480
      TabIndex        =   11
      Top             =   6600
      Visible         =   0   'False
      Width           =   3510
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   480
         TabIndex        =   12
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
         TabIndex        =   13
         Top             =   180
         Width           =   3195
      End
   End
   Begin MSFlexGridLib.MSFlexGrid flxSortierung 
      Height          =   735
      Left            =   6840
      TabIndex        =   10
      Top             =   5280
      Visible         =   0   'False
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   1296
      _Version        =   393216
   End
   Begin VB.Frame fmeAction 
      Height          =   4215
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   9495
      Begin VB.OptionButton optAction 
         Caption         =   "innerhalb der letzten x &Monate"
         Height          =   375
         Index           =   1
         Left            =   360
         TabIndex        =   6
         Top             =   1800
         Width           =   3615
      End
      Begin VB.OptionButton optAction 
         Caption         =   "&seit  (TTMMJJ)"
         Height          =   375
         Index           =   0
         Left            =   360
         TabIndex        =   4
         Top             =   1200
         Width           =   3015
      End
      Begin VB.ComboBox cboAction 
         Height          =   360
         Index           =   0
         Left            =   3480
         Style           =   2  'Dropdown-Liste
         TabIndex        =   2
         Top             =   360
         Width           =   1335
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
         Left            =   4080
         TabIndex        =   5
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   1200
         Width           =   2535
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
         Left            =   4200
         TabIndex        =   7
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   1800
         Width           =   2655
      End
      Begin VB.Label lblAction 
         Caption         =   "E&xportieren aller Kunden mit"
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
         Width           =   3120
      End
      Begin VB.Label lblAction 
         Caption         =   "in der Apotheke"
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
         Left            =   5160
         TabIndex        =   3
         Top             =   480
         Width           =   2520
      End
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1320
      TabIndex        =   8
      Top             =   6480
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3360
      TabIndex        =   9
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

Dim ExportTyp%
Dim ExportAbDatum%

Dim iEditModus%

Dim DruckTitel$
Dim DruckTitel2$

Private Const DefErrModul = "KUNDEXP.FRM"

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
Dim i%
Dim h$, h2$, sDat$(1)
Dim iDat As Date

If (ActiveControl.Name = cmdOk.Name) Then
    For i% = 0 To 1
        If (optAction(i%).Value) Then
            h$ = UCase(Trim(txtAction(i%).text))
            If (h$ = "") Then
                Call MsgBox("Dateneingabe unvollständig !", vbCritical)
                txtAction(i%).SetFocus
                Call DefErrPop: Exit Sub
            ElseIf (i% = 0) Then
                If (iDate(h$) = 0) Then
                    Call MsgBox("Datum ungültig !", vbCritical)
                    txtAction(i%).SetFocus
                    Call DefErrPop: Exit Sub
                Else
                    ExportAbDatum% = iDate(h$)
                End If
            Else
                If (Val(h$) <= 0) Or (Val(h$) >= 1000) Then
                    Call MsgBox("Anzahl Monate ungültig !", vbCritical)
                    txtAction(i%).SetFocus
                    Call DefErrPop: Exit Sub
                Else
                    iDat = DateAdd("m", -Val(h$), Now)
                    h$ = Format(iDat, "DDMMYY")
                    ExportAbDatum% = iDate(h$)
                End If
            End If
        End If
    Next i%
    
    ExportTyp% = cboAction(0).ListIndex

    FortschrittModus% = 1
    frmProgress.Show 1
    
    Unload Me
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

Font.Bold = False   ' True

yDiff% = (txtAction(0).Height - lblAction(0).Height) / 2

MaxWi% = 0
For i% = 0 To 0
    lblAction(i%).Left = LINKSX
    wi% = lblAction(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
With cboAction(0)
    .Left = lblAction(0).Left + MaxWi% + 150
    .Width = Me.TextWidth("Einkäufen") + 600
    .AddItem "Besuchen"
    .AddItem "Einkäufen"
    .ListIndex = 1
End With
With lblAction(1)
    .Left = cboAction(0).Left + cboAction(0).Width + 150
End With

lblAction(0).Top = 3 * TITELY
cboAction(0).Top = lblAction(0).Top - yDiff%
lblAction(1).Top = lblAction(0).Top

With optAction(0)
    .Left = 2 * LINKSX
    .Top = lblAction(0).Top + lblAction(0).Height + 450
End With
For i% = 1 To 1
    With optAction(i%)
        .Left = optAction(0).Left
        .Top = optAction(i% - 1).Top + optAction(i% - 1).Height + 90
    End With
Next i%
optAction(1).Value = True
txtAction(1).text = "12"

For i% = 0 To 1
    With txtAction(i%)
        .Left = optAction(1).Left + optAction(1).Width + 300
        .Top = optAction(i%).Top
    End With
Next i%

With fmeAction
    .Left = LINKSX
    .Top = TITELY
    .Width = lblAction(1).Left + lblAction(1).Width + 1500
    .Height = txtAction(1).Top + txtAction(1).Height + 600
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

Private Sub optAction_Click(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("optAction_Click")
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

txtAction((Index + 1) Mod 2).Enabled = False
With txtAction(Index)
    .Enabled = optAction(Index).Value
    If (.Visible) Then
        .SetFocus
    End If
End With


Call DefErrPop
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

If (Index = 0) Then
    iEditModus% = EDIT_DATUM
Else
    iEditModus% = EDIT_GANZ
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

txtAction(0).text = String(6, "X")
txtAction(1).text = String(3, "X")

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is TextBox) Then
        c.MaxLength = Len(c.text)
        c.Width = TextWidth(c.text) + 150
        c.text = ""
    End If
Next
On Error GoTo DefErr

For i% = 0 To 1
    With txtAction(i%)
        .Width = TextWidth(String(10, "X"))
    End With
Next i%

Call DefErrPop
End Sub

'KundenExport
Sub Action()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Action")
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
Dim j%, DRUCK_ID%, löschen%, AnzGef%, iWg%, lm%, KundeOk%, ok%, ind%, PARAM_DAT%
Dim i&, l&, Asatz&, Ssatz&, lRecno&, AktKuNr&, lKuNr&
Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!
Dim DruckDatei$, pzn$, h$, txt$, LastKey$
Dim Strasse$, HausNummer$, PLZ$, Ort$, GebDatum$

h$ = Space$(50)
l& = GetPrivateProfileString("Rezeptkontrolle", "InstitutsKz", h$, h$, 51, CurDir + "\winop.ini")
h$ = Trim(Left$(h$, l&))
If (h$ = "") Then
    PARAM_DAT% = FileOpen("param.dat", "I")
    For j% = 0 To 22
        If (EOF(PARAM_DAT%)) Then Exit For
        
        Line Input #PARAM_DAT%, h$
        
        If (j% = 18) Then
            h$ = Trim(h$)
            Exit For
        End If
    Next j%
    Close #PARAM_DAT%
End If
If (h$ <> "") Then h$ = Right$(Space$(7) + h$, 7)
DruckDatei$ = "K" + h$ + ".exp"
'DruckDatei$ = "KundExp.txt"

On Error Resume Next
Kill DruckDatei$
On Error GoTo DefErr
DRUCK_ID% = FileOpen(DruckDatei$, "O")

kund.GetFirstRecord

frmProgress!prgBestVors.Max = kund.erstmax
StartZeit! = Timer
AnzGef% = 0

FabsErrf% = kund.IndexFirst(0, FabsRecno&)
i& = 0
AktKuNr& = -1
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If
    
    lRecno& = FabsRecno&
    LastKey$ = GetLastKey(6)
    
    AktKuNr& = FabsRecno&
    If (CheckBezüge(AktKuNr&)) Then
        kund.GetRecord (AktKuNr& + 1)
        
        Strasse$ = Trim(kund.Name(2))
        HausNummer$ = ""
        For j% = 3 To Len(Strasse$)
            If (InStr("0123456789", Mid$(Strasse$, j%, 1)) > 0) Then
                If (InStr(" .", Mid$(Strasse$, j% - 1, 1)) > 0) Then
                    HausNummer$ = Mid$(Strasse$, j%)
                    Strasse$ = Left$(Strasse$, j% - 1)
                    Exit For
                End If
            End If
        Next j%
        
        h$ = Trim(kund.Name(3))
        ind% = InStr(h$, " ")
        If (ind% > 0) Then
            PLZ$ = Left$(h$, ind% - 1)
            Ort$ = Mid$(h$, ind% + 1)
        Else
            PLZ$ = "99999"
            Ort$ = h$
        End If
        
        h$ = Trim(kund.geburt)
        If (h$ <> "") Then
            GebDatum$ = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "."
            If (Val(Mid$(h$, 5, 2)) < 10) Then
                GebDatum$ = GebDatum$ + "20"
            Else
                GebDatum$ = GebDatum$ + "19"
            End If
            GebDatum$ = GebDatum$ + Mid$(h$, 5, 2)
        Else
            GebDatum$ = "29.02.1904"
        End If
        
        h$ = ""
        h$ = h$ + "|"                           'Titel (Dr., Prof., ....) (Char30)
        h$ = h$ + Trim(kund.Name(0)) + "|" '    '*Anrede (Herr, Frau) (Char30)
        h$ = h$ + "|"                           '*Vorname (Char30)
        h$ = h$ + Trim(kund.Name(1)) + "|" '    '*Name (Char30)
        h$ = h$ + "|"                           'Adresszusatz (Char30)
        h$ = h$ + Strasse$ + "|" '              '*Strasse (Char30)
        h$ = h$ + HausNummer$ + "|" '           'Hausnummer (inkl. Hausnummernzusatz) (char10)
        h$ = h$ + PLZ$ + "|"                    '*Postleitzahl (num5)
        h$ = h$ + Ort$ + "|"                    '*Ort (char30)
        h$ = h$ + "|"                           'Ortszusatz (char30)
        h$ = h$ + GebDatum$ + "|"                         '*Geburtsdatum (Format: DD.MM.YYYY)
        h$ = h$ + "|"                           'e-mail Adresse (char30)
        h$ = h$ + "|"                           'Festnetz Telefonnummer (num30)
        h$ = h$ '+ "|"                           'Handy Nummer (num30)
        
        Print #DRUCK_ID%, h$
        AnzGef% = AnzGef% + 1
    End If
    
    i& = i& + 1
    If (i& Mod 100 = 0) Then
        frmProgress!lblBestVorsStatusWert(0).Caption = i&
        frmProgress!lblBestVorsStatusWert(1).Caption = AnzGef%
        Dauer! = Timer - StartZeit!
        frmProgress!lblBestVorsDauerWert(0).Caption = Format$(Dauer! \ 60, "##0") + ":" + Format$(Dauer! Mod 60, "00")
        Prozent! = (i& / kund.erstmax) * 100!
        If (Prozent! > 0) Then
            GesamtDauer! = (Dauer! / Prozent!) * 100!
        Else
            GesamtDauer! = Dauer!
        End If
        RestDauer! = GesamtDauer! - Dauer!
        frmProgress!lblBestVorsDauerWert(1).Caption = Format$(RestDauer! \ 60, "##0") + ":" + Format$(RestDauer! Mod 60, "00")
        frmProgress!prgBestVors.Value = i&
        frmProgress!lblBestVorsProzent.Caption = Format$(Prozent!, "##0") + " %"
        
        h$ = Format$(Prozent!, "##0") + " %"
        With frmProgress!picBestVorsProgress
            .Cls
            .CurrentX = (.ScaleWidth - .TextWidth(h$)) \ 2
            .CurrentY = (.ScaleHeight - .TextHeight(h$)) \ 2
            frmProgress!picBestVorsProgress.Print h$
            frmProgress!picBestVorsProgress.Line (0, 0)-((Prozent! * .ScaleWidth) \ 100, .ScaleHeight), vbHighlight, BF
'                Call BitBlt(.hdc, 0, 0, .ScaleWidth, .ScaleHeight, .hdc, 0, 0, &HCC0020)
        End With
        
        DoEvents
        If (FortschrittAbbruch% = True) Then
            Exit Do
        End If
    End If

    FabsErrf% = kund.IndexNext(0, lRecno&, LastKey$, FabsRecno&)
Loop

Close #DRUCK_ID%

Call MsgBox("Datei " + DruckDatei$ + " wurde erstellt!", , Me.Caption)

Call DefErrPop
End Sub

Function CheckBezüge%(AktKuNr&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckBezüge%")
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
Dim j%, DRUCK_ID%, löschen%, AnzGef%, iWg%, lm%, KundeOk%, ret%
Dim i&, Asatz&, Ssatz&, lRecno&, lKuNr&
Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!
Dim DruckDatei$, pzn$, h$, txt$, LastKey$, key$

ret% = False

h$ = sDate$(ExportAbDatum%)
If (Val(Right$(h$, 2)) >= 50) Then
    h$ = "19" + Right$(h$, 2) + Mid$(h$, 3, 2) + Left$(h$, 2)
Else
    h$ = "20" + Right$(h$, 2) + Mid$(h$, 3, 2) + Left$(h$, 2)
End If

key$ = Right$(Space$(5) + Format(AktKuNr&, "0"), 5)
key$ = key$ + h$

FabsErrf% = kundBezug.IndexGeneric(0, key$, FabsRecno&)
Do
    If (FabsErrf% <> 0) And (FabsErrf% <> 12) And (FabsErrf% <> 13) Then    'And (FabsErrf% <> 15) Then
        Exit Do
    End If
    
    lRecno& = FabsRecno&
    LastKey$ = GetLastKey(26)
    
    lKuNr& = Val(Left$(LastKey$, 5))
    If (lKuNr& <> AktKuNr&) Then
        Exit Do
    End If
    
    h$ = Mid$(LastKey$, 8, 6)
    h$ = Right$(h$, 2) + Mid$(h$, 3, 2) + Left$(h$, 2)
    If (iDate(h$) >= ExportAbDatum%) Then
        kundBezug.GetRecord (FabsRecno& + 1)
        
        ret% = True
        If (ExportTyp% = 1) Then
            ret% = (kundBezug.RezNr <= 0) And (kundBezug.Gebuehren <= 0)
        End If
        
        If (ret%) Then
            Exit Do
        End If
    End If
    
    FabsErrf% = kundBezug.IndexNext(0, lRecno&, LastKey$, FabsRecno&)
Loop

CheckBezüge% = ret%

Call DefErrPop
End Function

Function MakeDateStr$(iDat%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MakeDateStr$")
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
Dim ret$, h$

h$ = sDate(iDat%)

ret$ = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "."
If (Val(Mid$(h$, 5, 2)) > 50) Then
    ret$ = ret$ + "19"
Else
    ret$ = ret$ + "20"
End If
ret$ = ret$ + Mid$(h$, 5, 2)

MakeDateStr$ = ret$

Call DefErrPop
End Function
        
'Sub DruckGelöschteIntStreichungen()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DruckGelöschteIntStreichungen")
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
'Dim ze%, ErstZeile%, DRUCK_ID%
'Dim he&
'Dim h$
'
'h$ = "iStreich.dat"
'DRUCK_ID% = FreeFile
'Open h$ For Input As #DRUCK_ID%
'
'Call StartAnimation(Me, "Ausdruck wird erstellt ...")
'
'Printer.ScaleMode = vbTwips
'Printer.Font.Name = "Arial"
'
'With Printer
'    .Font.Bold = False
'    .Font.Size = 14
'    he& = .TextHeight("A")
'    DruckerFistamY% = .ScaleHeight - 3 * he&
'End With
'
'AnzDruckSpalten% = 6
'ReDim DruckSpalte(AnzDruckSpalten% - 1)
'
'With DruckSpalte(0)
'    .Titel = "PZN"
'    .TypStr = String$(7, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(1)
'    .Titel = "A R T I K E L"
'    .TypStr = String$(25, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(2)
'    'Menge
'    .Titel = ""
'    .TypStr = String$(6, "X")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(3)
'    'Meh
'    .Titel = ""
'    .TypStr = String$(5, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(4)
'    'l.Ldat
'    .Titel = "l.Ldat"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(5)
'    'POS
'    .Titel = "POS"
'    .TypStr = String$(6, "9")
'    .Ausrichtung = "R"
'End With
'
'Call InitDruckZeile(True)
'
'DruckTitel$ = "Gelöschte Artikel mit Int.Streichung"
'DruckTitel2$ = "Warengruppen: " + OrgLöscheWg$ + "    bis POS:" + Str$(LöscheBisPOS%)
'
'DruckSeite% = 0
'ze% = 0
'
'ErstZeile% = True
'
'Do While Not (EOF(DRUCK_ID%))
'    Line Input #DRUCK_ID%, h$
'
'    If (ErstZeile%) Then
'        Call DruckKopf
'        ErstZeile% = 0
'        ze% = 0
'    End If
'
'    Call DruckZeile(h$)
'
'    ze% = ze% + 1
'    If (ze% Mod 3 = 0) Then
'        Printer.CurrentY = Printer.CurrentY + 60
'    End If
'
'    If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
'        Call DruckFuss
'        Call DruckKopf
'        ze% = 0
'    End If
'Loop
'
'Close #DRUCK_ID%
'
'If (ErstZeile% = 0) Then
'    Call DruckFuss(False)
'    Printer.EndDoc
'End If
'
'Call StopAnimation(Me)
'
'Call DefErrPop
'End Sub
'
'Sub InitDruckZeile(Optional ZentrierX% = False)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("InitDruckZeile")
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
'Dim i%, j%, zentr%
'Dim GesBreite&
'Dim h$
'
'DruckSpalte(0).StartX = 0
'DruckSpalte(0).StartX = MachLinkenRand%(20)
'
'For j% = 12 To 5 Step -1
'    Printer.ScaleMode = vbTwips
'    Printer.Font.Name = "Arial"
'    Printer.Font.Size = 18  'nötig wegen Canon-BJ; sonst ab 2.Ausdruck falsch
'    Printer.Font.Size = j%
'
'    For i% = 0 To (AnzDruckSpalten% - 1)
'        If (i% > 0) Then
'            DruckSpalte(i%).StartX = DruckSpalte(i% - 1).StartX + DruckSpalte(i% - 1).BreiteX + Printer.TextWidth("  ")
'        End If
'        DruckSpalte(i%).BreiteX = Printer.TextWidth(RTrim(DruckSpalte(i%).TypStr))
'    Next i%
'
'    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
'    If (GesBreite& < Printer.ScaleWidth) Then Exit For
'Next j%
'
'DruckFontSize% = j%
'
''If (ZentrierX%) Then
''    zentr% = (Printer.ScaleWidth - GesBreite&) / 2
''    For i% = 0 To (AnzDruckSpalten% - 1)
''        DruckSpalte(i%).StartX = DruckSpalte(i%).StartX + zentr%
''    Next i%
''End If
'
'Call DefErrPop
'End Sub
'
'Function MachLinkenRand%(SollRandInMM%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("MachLinkenRand%")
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
'Dim ret%
'Dim LRandInPixel&, ORandInPixel&
'Dim PrTwipsPerPixelX!, PrTwipsPerpixelY!, LRandInMM!, ORandInMM!
'
''Randbreiten in Pixel
'LRandInPixel& = GetDeviceCaps(Printer.hdc, PHYSICALOFFSETX)
'ORandInPixel& = GetDeviceCaps(Printer.hdc, PHYSICALOFFSETY)
'
''Auflösung Drucker
'PrTwipsPerPixelX = Printer.TwipsPerPixelX
'PrTwipsPerpixelY = Printer.TwipsPerPixelY
'
''Randbreiten in Millimeter
'LRandInMM! = Printer.ScaleX(LRandInPixel& * PrTwipsPerPixelX!, vbTwips, vbMillimeters)
'ORandInMM! = Printer.ScaleY(ORandInPixel& * PrTwipsPerpixelY!, vbTwips, vbMillimeters)
'
'ret% = 0
'If (SollRandInMM% > LRandInMM!) Then
'    ret% = Printer.ScaleX(SollRandInMM% - LRandInMM!, vbMillimeters, vbTwips)
'End If
'
'MachLinkenRand% = ret%
'
'Call DefErrPop
'End Function
'
'Sub DruckZeile(ZeilenText$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DruckZeile")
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
'Dim i%, ind%, x%
'Dim h$, tx$
'
'h$ = ZeilenText$
'
'For i% = 0 To (AnzDruckSpalten% - 1)
'    ind% = InStr(h$, vbTab)
'    If (ind% <= 0) Then
'        Exit For
'    End If
'    tx$ = Left$(h$, ind% - 1)
'    h$ = Mid$(h$, ind% + 1)
'
'    If (tx$ = Chr$(214)) Then
'        Printer.Font.Name = "Symbol"
'    End If
'
'    If (DruckSpalte(i%).Ausrichtung = "L") Then
'        x% = DruckSpalte(i%).StartX
'    ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
'        x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)) / 2
'    Else
'        x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)
'    End If
'    Printer.CurrentX = x%
'    Printer.Print tx$;
'
'    If (tx$ = Chr$(214)) Then
'        Printer.Font.Name = "Arial"
'    End If
'Next i%
'Printer.Print " "
'
'Call DefErrPop
'End Sub
'
'Sub DruckKopf(Optional MitHeader% = True)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DruckKopf")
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
'Dim l&, he&, i%, pos%, x%, y%, GesBreite&, KuNr%
'Dim h$, heute$, SeitenNr$
'
'heute$ = Format(Day(Date), "00") + "-"
'heute$ = heute$ + Format(Month(Date), "00") + "-"
'heute$ = heute$ + Format(Year(Date), "0000")
'
'With Printer
'    .Font.Size = 14
'
'    l& = .TextWidth(DruckTitel$)
'    .CurrentX = (.ScaleWidth - l&) / 2
'    .CurrentY = 60
'    Printer.Print DruckTitel$;
'
'    .Font.Size = 12 ' DruckFontSize% + 2
'
'    l& = .TextWidth(heute$)
'    .CurrentX = .ScaleWidth - l& - 150
'    Printer.Print heute$
'
'    .CurrentY = .CurrentY + 150
'
'    l& = .TextWidth(DruckTitel2$)
'    .CurrentX = (.ScaleWidth - l&) / 2
'    Printer.Print DruckTitel2$
'
'    .CurrentY = .CurrentY + 210
'
'    DruckSeite% = DruckSeite% + 1
'
'    If (MitHeader%) Then
'        Printer.Print
'        .Font.Size = DruckFontSize%
'        Printer.Print
'        Printer.Print
'
'        For i% = 0 To (AnzDruckSpalten% - 1)
'            h$ = RTrim(DruckSpalte(i%).Titel)
'            If (DruckSpalte(i%).Ausrichtung = "L") Then
'                x% = DruckSpalte(i%).StartX
'            ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
'                x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
'            Else
'                x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
'            End If
'            .CurrentX = x%
'            Printer.Print h$;
'        Next i%
'
'        Printer.Print " "
'
'        y% = Printer.CurrentY
'        GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
'        Printer.Line (DruckSpalte(0).StartX, y%)-(GesBreite&, y%)
'
'        y% = Printer.CurrentY
'        Printer.CurrentY = y% + 60
'    End If
'    .Font.Size = DruckFontSize%
'End With
'
'Call DefErrPop
'End Sub
'
'Sub DruckFuss(Optional NewPage% = True)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DruckFuss")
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
'Dim l&, h&, y%
'Dim s$
'
'With Printer
'    .Font.Bold = False
'    .Font.Size = 14
'    l& = .TextWidth(Fistam1$)
'    h& = .TextHeight("A")
'
'    .CurrentX = 0
''    .CurrentY = .ScaleHeight - 3 * h&
'    .CurrentY = DruckerFistamY%
'    y% = .CurrentY
'    Printer.Line (0, y%)-(.ScaleWidth, y%)
'
'    .CurrentX = 0
'    .CurrentY = .CurrentY + 200
'    Printer.Print Fistam1$
'    .CurrentX = 0
'    Printer.Print Fistam2$;
'
'    s$ = "Seite " + Str$(DruckSeite%)
'    l& = .TextWidth(s$)
'    .CurrentX = .ScaleWidth - l& - 150
'    Printer.Print s$;
'
'    If (NewPage% = True) Then .NewPage
'End With
'
'Call DefErrPop
'End Sub
'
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


