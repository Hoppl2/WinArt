VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmAction 
   Caption         =   "Löschen von Artikeln mit Int.Streichung"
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
      TabIndex        =   8
      Top             =   2160
      Visible         =   0   'False
      Width           =   3510
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   480
         TabIndex        =   9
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
         TabIndex        =   10
         Top             =   180
         Width           =   3195
      End
   End
   Begin MSFlexGridLib.MSFlexGrid flxSortierung 
      Height          =   735
      Left            =   7080
      TabIndex        =   7
      Top             =   600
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
         Index           =   0
         Left            =   2040
         TabIndex        =   2
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   360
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
         Left            =   1920
         TabIndex        =   4
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   1200
         Width           =   2655
      End
      Begin VB.Label lblAction 
         Caption         =   "&Warengruppen"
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
         Caption         =   "&POS-Lagerstand bis"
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
      TabIndex        =   5
      Top             =   6480
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3360
      TabIndex        =   6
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

Private Const DefErrModul = "ISTREICH.FRM"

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
Dim i%, tt%, mm%, jj%
Dim h$, h2$, sDat$(1)

If (ActiveControl.Name = cmdOk.Name) Then
    For i% = 0 To 1
        h$ = UCase(Trim(txtAction(i%).text))
        If (h$ = "") Then
            Call MsgBox("Dateneingabe unvollständig !", vbCritical)
            txtAction(i%).SetFocus
            Call DefErrPop: Exit Sub
        End If
    Next i%
    
    h$ = Trim(txtAction(0).text)
    LöscheWg$ = ConvertWg(h$)
    If (LöscheWg$ = "") Then
        Call MsgBox("Dateneingabe unvollständig !", vbCritical)
        txtAction(0).SetFocus
        Call DefErrPop: Exit Sub
    End If
    OrgLöscheWg$ = Trim(txtAction(0).text)
    
    LöscheBisPOS% = Val(txtAction(1).text)
    
    FortschrittModus% = 0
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
For i% = 0 To 1
    lblAction(i%).Left = LINKSX
    wi% = lblAction(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtAction(0).Left = lblAction(0).Left + MaxWi% + 150

lblAction(0).Top = 3 * TITELY
For i% = 1 To 1
    lblAction(i%).Top = lblAction(i% - 1).Top + lblAction(i% - 1).Height + 450
    txtAction(i%).Left = txtAction(i% - 1).Left
Next i%

For i% = 0 To 1
    txtAction(i%).Top = lblAction(i%).Top - yDiff%
Next i%

With fmeAction
    .Left = LINKSX
    .Top = TITELY
    .Width = txtAction(0).Left + txtAction(0).Width + 1500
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
    iEditModus% = EDIT_ALLES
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

txtAction(0).text = String(30, "X")
txtAction(1).text = String(5, "X")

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

If (Right$(ret$, 1) <> ",") Then
    ret$ = ret$ + ","
End If

ConvertWg$ = ret$   ' Mid$(ret$, 2)

Call DefErrPop
End Function


'LöscheIntStreichungen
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
Dim i%, j%, DRUCK_ID%, löschen%, AnzGef%, iWg%, lDat%, lm%
Dim Asatz&, Ssatz&
Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!
Dim DruckDatei$, pzn$, h$, txt$

With flxSortierung
    .Rows = 1
    .Cols = 6
    .FixedRows = 0
    .Rows = 0
End With

ass.GetFirstRecord

frmProgress!prgBestVors.max = ass.erstmax
StartZeit! = Timer
AnzGef% = 0

For i% = 1 To ass.erstmax
    ass.GetRecord (i% + 1)
    
    löschen% = (ass.halt = "S")
    If (löschen%) Then
        löschen% = (ass.poslag <= LöscheBisPOS%)
    End If
    If (löschen%) Then
        pzn$ = ass.pzn
        FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
        löschen% = (FabsErrf% = 0)
    End If
    If (löschen%) Then
        Asatz& = FabsRecno&
        ast.GetRecord (FabsRecno& + 1)
        txt$ = ast.kurz + ast.meng + " " + ast.meh
        
        iWg% = Val(ast.wg)
        If (iWg% < 10) Then
            iWg% = iWg% * 10
        End If
        h$ = "," + Format(iWg%, "0") + ","
        löschen% = (InStr(LöscheWg$, h$) > 0)
    End If
    
    If (löschen%) Then
        h$ = ast.pzn
        h$ = h$ + vbTab + ast.kurz
        h$ = h$ + vbTab + ast.meng
        h$ = h$ + vbTab + ast.meh
        h$ = h$ + vbTab + sDate(ass.lld)
        h$ = h$ + vbTab + Format(ass.poslag, "0")
        flxSortierung.AddItem h$
        
        For j% = 0 To 4
            lDat% = ass.lldat(j%)
            If (lDat% > 0) Then
                lm% = ass.llrm(j%) + ass.llnm(j%)
                If (lm% > 0) Then
                    Call InsertArtikelInMerkzettel(pzn$, txt$, lDat%, lDat%, ass.llief(j%), lm%)
                End If
            End If
        Next j%
        
        ast.DeleteRecord (Asatz& + 1)
        ass.DeleteRecord (i% + 1)
        
        AnzGef% = AnzGef% + 1
    End If
    
    If (i% Mod 100 = 0) Then
        frmProgress!lblBestVorsStatusWert(0).Caption = i%
        frmProgress!lblBestVorsStatusWert(1).Caption = AnzGef%
        Dauer! = Timer - StartZeit!
        frmProgress!lblBestVorsDauerWert(0).Caption = Format$(Dauer! \ 60, "##0") + ":" + Format$(Dauer! Mod 60, "00")
        Prozent! = (i% / ass.erstmax) * 100!
        If (Prozent! > 0) Then
            GesamtDauer! = (Dauer! / Prozent!) * 100!
        Else
            GesamtDauer! = Dauer!
        End If
        RestDauer! = GesamtDauer! - Dauer!
        frmProgress!lblBestVorsDauerWert(1).Caption = Format$(RestDauer! \ 60, "##0") + ":" + Format$(RestDauer! Mod 60, "00")
        frmProgress!prgBestVors.Value = i%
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
            Exit For
        End If
    End If
Next i%

DruckDatei$ = "iStreich.dat"
On Error Resume Next
Kill DruckDatei$
On Error GoTo DefErr

With flxSortierung
    If (.Rows > 0) Then
        .Row = 0
        .Col = 1
        .RowSel = .Rows - 1
        .ColSel = 3
        .Sort = 5

        DRUCK_ID% = FileOpen(DruckDatei$, "O")
        For i% = 0 To (.Rows - 1)
            h$ = ""
            For j% = 0 To (.Cols - 1)
                h$ = h$ + .TextMatrix(i%, j%) + vbTab
            Next j%
            Print #DRUCK_ID%, h$
        Next i%
        Close #DRUCK_ID%
        
        If (MsgBox("Gelöschte Artikel ausdrucken ?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
            Call DruckGelöschteIntStreichungen
        End If
        
        Call MsgBox("Bitte Artikel- und Statistikdaten REORGANISIEREN !", vbInformation)
    End If
End With

Call DefErrPop
End Sub

Sub InsertArtikelInMerkzettel(pzn$, text$, DAT%, dt%, lief%, lm%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertArtikelInMerkzettel")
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
Dim SQLStr$

SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
If (TaxeRec.EOF = False) Then text$ = UCase(text$)

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.Index = "Pzn"

MerkzettelRec.AddNew

MerkzettelRec!pzn = pzn$
MerkzettelRec!txt = text$
MerkzettelRec!BestellDatum = MakeDateStr$(DAT%)
MerkzettelRec!LieferDatum = MakeDateStr$(dt%)
MerkzettelRec!lief = lief%
MerkzettelRec!lm = lm%
MerkzettelRec!loesch = 0

MerkzettelRec.Update

Call DefErrPop
End Sub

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
        
Sub DruckGelöschteIntStreichungen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckGelöschteIntStreichungen")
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
Dim ze%, ErstZeile%, DRUCK_ID%
Dim he&
Dim h$

h$ = "iStreich.dat"
DRUCK_ID% = FreeFile
Open h$ For Input As #DRUCK_ID%

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

Printer.ScaleMode = vbTwips
Printer.Font.Name = "Arial"

With Printer
    .Font.Bold = False
    .Font.Size = 14
    he& = .TextHeight("A")
    DruckerFistamY% = .ScaleHeight - 3 * he&
End With

AnzDruckSpalten% = 6
ReDim DruckSpalte(AnzDruckSpalten% - 1)

With DruckSpalte(0)
    .Titel = "PZN"
    .TypStr = String$(7, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "A R T I K E L"
    .TypStr = String$(25, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    'Menge
    .Titel = ""
    .TypStr = String$(6, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(3)
    'Meh
    .Titel = ""
    .TypStr = String$(5, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(4)
    'l.Ldat
    .Titel = "l.Ldat"
    .TypStr = String$(8, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(5)
    'POS
    .Titel = "POS"
    .TypStr = String$(6, "9")
    .Ausrichtung = "R"
End With

Call InitDruckZeile(True)

DruckTitel$ = "Gelöschte Artikel mit Int.Streichung"
DruckTitel2$ = "Warengruppen: " + OrgLöscheWg$ + "    bis POS:" + Str$(LöscheBisPOS%)

DruckSeite% = 0
ze% = 0
            
ErstZeile% = True

Do While Not (EOF(DRUCK_ID%))
    Line Input #DRUCK_ID%, h$

    If (ErstZeile%) Then
        Call DruckKopf
        ErstZeile% = 0
        ze% = 0
    End If
        
    Call DruckZeile(h$)
        
    ze% = ze% + 1
    If (ze% Mod 3 = 0) Then
        Printer.CurrentY = Printer.CurrentY + 60
    End If
                
    If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
        Call DruckFuss
        Call DruckKopf
        ze% = 0
    End If
Loop
    
Close #DRUCK_ID%

If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If

Call StopAnimation(Me)

Call DefErrPop
End Sub

Sub InitDruckZeile(Optional ZentrierX% = False)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitDruckZeile")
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
Dim i%, j%, zentr%
Dim GesBreite&
Dim h$
        
DruckSpalte(0).StartX = 0
DruckSpalte(0).StartX = MachLinkenRand%(20)

For j% = 12 To 5 Step -1
    Printer.ScaleMode = vbTwips
    Printer.Font.Name = "Arial"
    Printer.Font.Size = 18  'nötig wegen Canon-BJ; sonst ab 2.Ausdruck falsch
    Printer.Font.Size = j%
        
    For i% = 0 To (AnzDruckSpalten% - 1)
        If (i% > 0) Then
            DruckSpalte(i%).StartX = DruckSpalte(i% - 1).StartX + DruckSpalte(i% - 1).BreiteX + Printer.TextWidth("  ")
        End If
        DruckSpalte(i%).BreiteX = Printer.TextWidth(RTrim(DruckSpalte(i%).TypStr))
    Next i%
    
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    If (GesBreite& < Printer.ScaleWidth) Then Exit For
Next j%

DruckFontSize% = j%

'If (ZentrierX%) Then
'    zentr% = (Printer.ScaleWidth - GesBreite&) / 2
'    For i% = 0 To (AnzDruckSpalten% - 1)
'        DruckSpalte(i%).StartX = DruckSpalte(i%).StartX + zentr%
'    Next i%
'End If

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


