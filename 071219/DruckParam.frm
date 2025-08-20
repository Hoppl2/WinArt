VERSION 5.00
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmDruckParam 
   Caption         =   "Parameter für den Ausdruck"
   ClientHeight    =   8175
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11205
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8175
   ScaleWidth      =   11205
   StartUpPosition =   3  'Windows-Standard
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2040
      Left            =   6600
      ScaleHeight     =   2010
      ScaleWidth      =   4065
      TabIndex        =   13
      Top             =   6720
      Visible         =   0   'False
      Width           =   4095
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   14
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
         TabIndex        =   15
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.ListBox lstRecno 
      Height          =   255
      Left            =   6720
      TabIndex        =   16
      Top             =   1800
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame fmeKurz 
      Caption         =   "&Artikelbezeichnung"
      Height          =   1095
      Left            =   480
      TabIndex        =   0
      Top             =   360
      Width           =   6135
      Begin VB.TextBox txtKurz 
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
         Left            =   4680
         TabIndex        =   4
         Text            =   "999"
         ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
         Top             =   360
         Width           =   375
      End
      Begin VB.TextBox txtKurz 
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
         Width           =   375
      End
      Begin VB.Label lblKurz 
         Caption         =   "&bis"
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
         Left            =   2880
         TabIndex        =   3
         Top             =   360
         Width           =   2520
      End
      Begin VB.Label lblKurz 
         Caption         =   "&von"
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
         Top             =   360
         Width           =   2520
      End
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   3360
      TabIndex        =   12
      Top             =   7080
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1320
      TabIndex        =   11
      Top             =   7080
      Width           =   1200
   End
   Begin VB.Frame fmeHistorie 
      Caption         =   "Einschränkungen"
      Height          =   3975
      Left            =   480
      TabIndex        =   5
      Top             =   1680
      Width           =   5895
      Begin VB.TextBox txtHistorie 
         Height          =   375
         Index           =   1
         Left            =   2400
         TabIndex        =   10
         Text            =   "Text1"
         Top             =   840
         Width           =   615
      End
      Begin VB.TextBox txtHistorie 
         Height          =   375
         Index           =   0
         Left            =   2400
         TabIndex        =   7
         Text            =   "Text1"
         Top             =   240
         Width           =   615
      End
      Begin VB.ComboBox cboHistorie 
         Height          =   315
         Index           =   0
         Left            =   3360
         Style           =   2  'Dropdown-Liste
         TabIndex        =   8
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label lblHistorie 
         Caption         =   "in den letzten x Monaten"
         Height          =   375
         Index           =   1
         Left            =   360
         TabIndex        =   9
         Top             =   840
         Width           =   1935
      End
      Begin VB.Label lblHistorie 
         Caption         =   "&Nur Artikel mit"
         Height          =   375
         Index           =   0
         Left            =   360
         TabIndex        =   6
         Top             =   240
         Width           =   1935
      End
   End
End
Attribute VB_Name = "frmDruckParam"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim MerkzettelDruckVonBis$(1)
Dim MerkzettelDruckAnzRec%
Dim MerkzettelDruckTyp%
Dim MerkzettelDruckAnzMonate%

Dim iEditModus%

Dim MerkzettelDruckBookmarks() As Variant

Private Const DefErrModul = "DRUCKPARAM.FRM"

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

MerkzettelDruckVonBis$(0) = ""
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
        MerkzettelDruckVonBis$(i%) = UCase(Trim(txtKurz(i%).text))
    Next i%
    If (MerkzettelDruckVonBis$(0) <> "") And (MerkzettelDruckVonBis$(1) <> "") Then
        If (MerkzettelDruckVonBis$(0) > MerkzettelDruckVonBis$(1)) Then
            Call MsgBox("Problem: AbBezeichnung > BisBezeichnung !", vbCritical)
            txtKurz(0).SetFocus
            Call DefErrPop: Exit Sub
        End If
    End If
    
    MerkzettelDruckAnzRec% = Val(Trim(txtHistorie(0).text))
    If (MerkzettelDruckAnzRec% = 0) Then
        MerkzettelDruckAnzRec% = 1
    End If
    
    MerkzettelDruckTyp = cboHistorie(0).ListIndex
    
    MerkzettelDruckAnzMonate% = Val(Trim(txtHistorie(1).text))
    
    Call DruckeMerkzettel
    
    Unload Me
Else
    SendKeys "{TAB}", True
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
Dim i%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, x%
Dim wi%, MaxWi%, yDiff%
Dim sp&
Dim h$, h2$

MerkzettelDruckVonBis$(0) = ""

Caption = "Parameter für Merkzettel-Ausdruck"

Call wpara.InitFont(Me)

Call InitAnimation

Call InitTextControls

Font.Bold = False   ' True

yDiff% = (txtKurz(0).Height - lblKurz(0).Height) / 2


'Artikelbezeichnung
MaxWi% = 0
For i% = 0 To 1
    lblKurz(i%).Left = wpara.LinksX
    wi% = lblKurz(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtKurz(0).Left = lblKurz(0).Left + MaxWi% + 150

lblKurz(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblKurz(i%).Top = lblKurz(i% - 1).Top + lblKurz(i% - 1).Height + 150
    txtKurz(i%).Left = txtKurz(i% - 1).Left
Next i%

For i% = 0 To 1
    txtKurz(i%).Top = lblKurz(i%).Top - yDiff%
Next i%

With fmeKurz
    .Left = wpara.LinksX
    .Top = wpara.TitelY
    .Width = txtKurz(1).Left + txtKurz(1).Width + 1500
    .Height = txtKurz(1).Top + txtKurz(1).Height + wpara.TitelY
End With


'Historie
MaxWi% = 0
For i% = 0 To 1
    lblHistorie(i%).Left = wpara.LinksX
    wi% = lblHistorie(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtHistorie(0).Left = lblHistorie(0).Left + MaxWi% + 150

lblHistorie(0).Top = 2 * wpara.TitelY
For i% = 1 To 1
    lblHistorie(i%).Top = lblHistorie(i% - 1).Top + lblHistorie(i% - 1).Height + 150
    txtHistorie(i%).Left = txtHistorie(i% - 1).Left
Next i%

For i% = 0 To 1
    txtHistorie(i%).Top = lblHistorie(i%).Top - yDiff%
Next i%

With cboHistorie(0)
    .Clear
    .AddItem "NUR Besorgungen"
    .AddItem "NUR Anfragen"
    .AddItem "Besorgungen UND Anfragen"
    .ListIndex = 2
    
    .Left = txtHistorie(0).Left + txtHistorie(0).Width + 150
    .Top = txtHistorie(0).Top
    .Width = TextWidth(.List(2)) + wpara.FrmScrollHeight + 150
End With

With fmeHistorie
    .Left = wpara.LinksX
    .Top = fmeKurz.Top + fmeKurz.Height + 300
    .Width = cboHistorie(0).Left + cboHistorie(0).Width + 600
    .Height = txtHistorie(1).Top + txtHistorie(1).Height + wpara.TitelY
    
    fmeKurz.Width = .Width
End With
''''''''''''''''''''''''''''''''''

Me.Width = fmeKurz.Left + fmeKurz.Width + 2 * wpara.LinksX

With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
    .Top = fmeHistorie.Top + fmeHistorie.Height + 450
End With
With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = cmdOk.Left + .Width + 300
    .Top = cmdOk.Top
End With

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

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

For i% = 0 To 1
    txtKurz(i%).text = String(12, "X")
    txtHistorie(i%).text = String(4, "9")
Next i%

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
    If (iEditModus% <> 1) Then
        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> 4) Or (Chr$(KeyAscii) <> ".")) Then
            Beep
            KeyAscii = 0
        End If
    End If
End If

Call DefErrPop
End Sub

Private Sub txtKurz_GotFocus(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtKurz_GotFocus")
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

With txtKurz(Index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = 1

Call DefErrPop
End Sub

Private Sub txtHistorie_GotFocus(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtHistorie_GotFocus")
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

With txtHistorie(Index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = 0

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

Function DruckeMerkzettel%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeMerkzettel%")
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
Dim i%, j%, k%, l%, ret%, rInd%, Y%, sp%(5), anz%, ind%, AktLief%, Erst%, AnzRetourArtikel%, Handle%
Dim ZentrierX%, DruckerWechsel%, ErstZeile%, gleiche%, ok%
Dim OrgRecno&, lRecno&
Dim tx$, h$, h2$, AktDruckerName$, pzn$, kurz$, OrgKey$
Dim abDat As Date, bDat As Date

Dim AktLaufnr%, drucken%, Multi%, ze%, geb%, ListenTyp%, TuEs%, AnzVerfall%
Dim iBound%
Dim Ungleich&, AltRecno&
Dim Preis#
Dim AktBeleg$, Key$, AltKey$, h3$, s$, jjmm$, Altjjmm$
Dim LKUngleich$
Dim OrgBookmark As Variant

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.Index = "Txt"

If (MerkzettelRec.RecordCount = 0) Then
    Call DefErrPop: Exit Function
End If

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

h$ = MerkzettelDruckVonBis$(0)
If (Len(h$) > 0) Then
    BezugTitel$ = "Artikel von " + h$
Else
    BezugTitel$ = "Alle Artikel"
End If

h$ = MerkzettelDruckVonBis$(1)
If (Len(h$) > 0) Then
    BezugTitel$ = BezugTitel$ + " bis " + h$
End If

BezugTitel$ = BezugTitel$ + ","

If (MerkzettelDruckTyp% = 0) Then
    BezugTitel$ = BezugTitel$ + " nur Anfragen,"
ElseIf (MerkzettelDruckTyp% = 1) Then
    BezugTitel$ = BezugTitel$ + " nur Besorgungen,"
End If



BezugKopfTxt$ = ""
anz% = MerkzettelDruckAnzRec%
If (anz% > 0) Then
    BezugKopfTxt$ = " mindestens" + Str$(anz%) + " mal"
End If
anz% = MerkzettelDruckAnzMonate%
If (anz% > 0) Then
    BezugKopfTxt$ = BezugKopfTxt$ + " in den letzten" + Str$(anz%) + " Monaten"
End If


AnzDruckSpalten% = 10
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
    .Titel = "BestDat"
    .TypStr = String$(10, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(5)
    .Titel = "LieferDat"
    .TypStr = String$(10, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(6)
    .Titel = "LM"
    .TypStr = String$(5, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(7)
    .Titel = "Lieferant"
    .TypStr = String$(7, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(8)
    .Titel = "Zusatz"
    .TypStr = String$(7, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(9)
    .Titel = "Aep"
    .TypStr = String$(8, "9")
    .Ausrichtung = "R"
End With
                
Call InitDruckZeile(True)
       

DruckSeite% = 0
ze% = 0
            
Erst% = True
ErstZeile% = True
Altjjmm$ = ""

If (MerkzettelDruckAnzMonate% > 0) Then
    abDat = DateAdd("m", -MerkzettelDruckAnzMonate%, Now)
End If

MerkzettelRec.MoveFirst
Do
    gleiche% = -1
        
    If (MerkzettelRec.EOF) Then
        Exit Do
    End If
            
    Do
        If (gleiche% < 0) Then
            ReDim MerkzettelDruckBookmarks(0)
            gleiche% = 0
            pzn$ = MerkzettelRec!pzn
            kurz$ = MerkzettelRec!txt
        End If
        
        If (MerkzettelRec!pzn <> pzn$) Or ((pzn$ = "9999999") And (MerkzettelRec!txt <> kurz$)) Then
            Exit Do
        End If
        
        drucken% = True
        If (MerkzettelRec!loesch) Then
            drucken% = 0
        End If
        If (drucken%) Then
            h$ = MerkzettelDruckVonBis$(0)
            l% = Len(h$)
            If (l% > 0) And (h$ > Left$(MerkzettelRec!txt, l%)) Then
                drucken% = 0
            End If
        End If
        If (drucken%) Then
            h$ = MerkzettelDruckVonBis$(1)
            l% = Len(h$)
            If (l% > 0) And (h$ < Left$(MerkzettelRec!txt, l%)) Then
                drucken% = 0
            End If
        End If
        
        If (drucken%) Then
'            drucken% = (BESORGT.dat > 0)
            drucken% = (DateDiff("d", "01.01.1980", MerkzettelRec!BestellDatum) > 0)
        End If
        If (drucken%) Then
            If (MerkzettelDruckAnzMonate% > 0) Then
'                bDat = MakeDateStr$
'                drucken% = (DateDiff("d", AbDat, bDat) > 0)
                drucken% = (DateDiff("d", abDat, MerkzettelRec!BestellDatum) > 0)
            End If
        End If
        
        If (drucken%) Then
            If (MerkzettelDruckTyp% = 0) And (MerkzettelRec!lm = 0) Then
                drucken% = 0
            End If
            If (MerkzettelDruckTyp% = 1) And (MerkzettelRec!lm <> 0) Then
                drucken% = 0
            End If
        End If
        
        If (drucken%) Then
            gleiche% = gleiche% + 1
            iBound% = UBound(MerkzettelDruckBookmarks()) + 1
            ReDim Preserve MerkzettelDruckBookmarks(iBound%)
            MerkzettelDruckBookmarks(iBound%) = MerkzettelRec.Bookmark
        End If
    
        MerkzettelRec.MoveNext
        If (MerkzettelRec.EOF) Then
            Exit Do
        End If
    Loop
    
    drucken% = (gleiche% >= MerkzettelDruckAnzRec%)
    If (drucken%) Then
        If (MerkzettelRec.EOF = False) Then
            OrgBookmark = MerkzettelRec.Bookmark
        End If
        
        If (ErstZeile%) Then
            Call DruckBezugKopf
            ErstZeile% = 0
            ze% = 0
        End If
        
        For i% = 1 To UBound(MerkzettelDruckBookmarks)
            MerkzettelRec.Bookmark = MerkzettelDruckBookmarks(i%)
            
            h$ = MachMerkzettelDruckZeile$
            Call DruckZeile(h$)
            
'            ze% = ze% + 1
'            If (ze% Mod 3 = 0) Then
'                Printer.CurrentY = Printer.CurrentY + 60
'            End If
                    
            If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
                Call DruckFuss
                Call DruckBezugKopf
                ze% = 0
            End If
        Next i%
        Printer.CurrentY = Printer.CurrentY + 60
        
        If (MerkzettelRec.EOF = False) Then
            MerkzettelRec.Bookmark = OrgBookmark
        End If
    End If
Loop
   
If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If

Call StopAnimation(Me)

DruckeMerkzettel% = Not (ErstZeile%)

Call DefErrPop
End Function

Function MachMerkzettelDruckZeile$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachMerkzettelDruckZeile$")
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
Dim j%, l%, bLm%, bLief%, xAktiv%, bGeloescht%
Dim ret$, h$, h2$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, LiefName$
Dim ArtName$, ArtMenge$, ArtMeh$, zusatz$, sAep$

bPzn$ = MerkzettelRec!pzn
bText$ = MerkzettelRec!txt
bGeloescht% = MerkzettelRec!loesch
bLm% = MerkzettelRec!lm
bLief% = MerkzettelRec!Lief

bBestDatum$ = Format(MerkzettelRec!BestellDatum, "dd.mm.yy")
bLieferDatum$ = Format(MerkzettelRec!LieferDatum, "dd.mm.yy")

LiefName$ = ""
If (bLief% > 0) And (bLief% <= lif.AnzRec) Then
    lif.GetRecord (bLief% + 1)
    h2$ = lif.kurz
'    If (Trim(h2$) = "") Then h2$ = "???"
    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
        h2$ = Format(bLief%, "0")
    End If
    LiefName$ = h2$
End If

If (bPzn$ = "9999999") Then
    h$ = RTrim$(bText$)
    Call OemToChar(h$, h$)
    ArtName$ = h$
    ArtMenge$ = ""
    ArtMeh$ = ""
Else
    h$ = RTrim(Left$(bText$, 34))
    Call OemToChar(h$, h$)
    l% = Len(h$)
    xAktiv% = False
    For j% = l% To 2 Step -1
        h2$ = Mid$(h$, j%, 1)
        If (h2$ = " ") Then Exit For
        If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
        If (InStr("xX", h2$) > 0) Then xAktiv% = True
    Next j%
    If (j% > 2) Then
        ArtName$ = Left$(h$, j%)
        ArtMenge$ = Mid$(h$, j% + 1)
    Else
        ArtName$ = h$
        ArtMenge$ = ""
    End If
    ArtMeh$ = Mid$(bText$, 35)
End If

zusatz$ = ""
If (bLm% = 0) Then
    zusatz$ = zusatz$ + "Anfrage "
End If
If (bGeloescht%) Then
    zusatz$ = "Gelöscht"
End If

sAep$ = ""
If (bPzn$ <> "9999999") Then
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + bPzn$
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    If (TaxeRec.EOF = False) Then
        sAep$ = Format(TaxeRec!Ek / 100, "0.00")
    End If
End If

ret$ = ""
ret$ = ret$ + bPzn$ + vbTab
ret$ = ret$ + ArtName$ + vbTab
ret$ = ret$ + ArtMenge$ + vbTab
ret$ = ret$ + ArtMeh$ + vbTab
ret$ = ret$ + bBestDatum$ + vbTab
ret$ = ret$ + bLieferDatum$ + vbTab
ret$ = ret$ + Format(bLm%, "0") + vbTab
ret$ = ret$ + LiefName$ + vbTab
ret$ = ret$ + zusatz$ + vbTab
ret$ = ret$ + sAep$ + vbTab

MachMerkzettelDruckZeile$ = ret$

Call DefErrPop
End Function

