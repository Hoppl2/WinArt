VERSION 5.00
Begin VB.Form frmBestellung 
   Caption         =   "Artikel in Bestellung aufnehmen"
   ClientHeight    =   1830
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   4245
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1830
   ScaleWidth      =   4245
   Begin VB.TextBox txtBestellung 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3000
      MaxLength       =   4
      TabIndex        =   1
      Top             =   390
      Width           =   735
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2520
      TabIndex        =   3
      Top             =   1200
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   600
      TabIndex        =   2
      Top             =   1200
      Width           =   1200
   End
   Begin VB.Label lblBestellung 
      Caption         =   "Bestellmenge (1 - 9999)"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   0
      Top             =   480
      Width           =   2415
   End
End
Attribute VB_Name = "frmBestellung"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim iEditModus%

Dim WawiDB As Database
Dim WawiRec As Recordset
Dim WawiParaRec As Recordset

Private Const DefErrModul = "BESTELLUNG.FRM"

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
Dim i%, j%, l%, hTab%, row%, col%, Anzgefunden%, ind%, gef%(19)
Dim uhr%, st%, min%, MultiAuswahl%, LiefGef%, BmMulti%
Dim h$, h2$, s$, BetrLief$, Lief2$

If (ActiveControl.Name = cmdOk.Name) Then
    Call SpeicherBestellung
    Unload Me
Else
    SendKeys "{TAB}", True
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
Dim Breite1%, Hoehe1%, TxtHe%, yDiff%

Call wpara.InitFont(Me)

TxtHe% = txtBestellung.Height
yDiff% = (TxtHe% - lblBestellung.Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY

With lblBestellung
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
End With

With txtBestellung
    .Left = lblBestellung.Left + lblBestellung.Width + 450
    .Width = TextWidth(String(5, "9"))
    .Top = lblBestellung.Top - yDiff%
    .text = "1"
End With


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Me.Width = txtBestellung.Left + txtBestellung.Width + 2 * wpara.LinksX


With cmdOk
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = txtBestellung.Top + txtBestellung.Height + 450 * wpara.BildFaktor
    .Left = (Me.Width - (.Width * 2 + 300)) / 2
End With
With cmdEsc
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Top = cmdOk.Top
    .Left = cmdOk.Left + .Width + 300
End With

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

Breite1% = frmArtStamm.Left + (frmArtStamm.Width - Me.Width) / 2
If (Breite1% < 0) Then Breite1% = 0
Me.Left = Breite1%
Hoehe1% = frmArtStamm.Top + (frmArtStamm.Height - Me.Height) / 2
If (Hoehe1% < 0) Then Hoehe1% = 0
Me.Top = Hoehe1%

Call DefErrPop
End Sub

Private Sub txtBestellung_GotFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtBestellung_GotFocus")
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

With txtBestellung
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_GANZ

Call DefErrPop
End Sub

Sub SpeicherBestellung()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherBestellung")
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
Dim i%, bMenge%, BESTZUSA%, AnzDS%, HatWinWawi%
Dim bSatz$, h$

bMenge% = Val(txtBestellung.text)
If (bMenge% > 0) Then
    HatWinWawi% = False
    h$ = Space(255)
    i% = GetPrivateProfileString("Allgemein", "WinWawi", "", h$, 255, "\USER\DP.INI")
    If (i% > 0) Then HatWinWawi% = (Val(Left(h$, i%)) <> 0)

    If (HatWinWawi%) Then
        Call ManuellErfassen(StammdatenPzn$, bMenge%)
    Else
        BESTZUSA% = FileOpen%("bestzusa.dat", "RW")
        If (BESTZUSA% > 0) Then
            If (LOF(BESTZUSA%) = 0) Then
                bSatz$ = String(11, 0)
                Put #BESTZUSA%, , bSatz$
                Seek #BESTZUSA%, 1
            End If
            Get #BESTZUSA%, , AnzDS%
            AnzDS% = AnzDS% + 1
            Seek #BESTZUSA%, AnzDS * 11& + 1
            bSatz$ = StammdatenPzn$ + Format(bMenge%, "0000")
            Put #BESTZUSA%, , bSatz$
            Seek #BESTZUSA%, 1
            Put #BESTZUSA%, , AnzDS%
            Close #BESTZUSA%
        End If
    End If
End If

Call DefErrPop
End Sub

Sub ManuellErfassen(ManuellPzn$, ManuellBm%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ManuellErfassen")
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
Dim i%, km%, bkMax%, erg%, x1%, xheute%, ind%, WINWAWI%, ErrNumber%
Dim ManuellAsatz&, ManuellSsatz&
Dim Aep#, avp#
Dim txt$, xpzn$, AbCode$, wg$, x$, h$, sHerst$, sMeng$
Dim PreisFaktor

ManuellAsatz& = Asatz&
ManuellSsatz& = Ssatz&

If (ManuellSsatz& = 0) Then
    If (ManuellPzn$ = "9999999") Or (ManuellAsatz& = 0) Then
        ManuellBm% = -ManuellBm%
    End If
End If

'''''''''''''''''''''''
'If (Asatz& > 0) Or (Tsatz& > 0) Then
'    txt$ = ast.kurz + ast.meng + ast.meh
'
'    wg$ = Left$(ast.wg, 1)
'    AbCode$ = Mid$(" AX", InStr("A ", ast.abl) + 1, 1)
'
'    sHerst$ = ast.herst
'    sMeng$ = ast.meng
'
'    Aep# = ast.Aep
'    avp# = ast.avp
'Else
    With frmArtStamm
        txt$ = Left$(Trim(.txtHeader(1).text) + Space$(50), Len(ast.kurz))
        txt$ = txt$ + Right$(Space$(50) + Trim(.txtHeader(2).text), Len(ast.meng))
        txt$ = txt$ + Left$(Trim(.txtHeader(3).text) + Space$(50), Len(ast.meh))
    
        wg$ = Left$(.txtStammdaten(10).text, 1)
        AbCode$ = Mid$(" AX", InStr("A ", .txtStammdaten(7).text) + 1, 1)
        
        sHerst$ = Left$(Trim(.txtStammdaten(2).text) + Space$(50), Len(ast.herst))
        sMeng$ = Right$(Space$(50) + Trim(.txtHeader(2).text), Len(ast.meng))
        
        If (ManuellAsatz& = 0) Then
            Aep# = xVal(.txtStammdaten2(0).text)
            avp# = xVal(.txtStammdaten2(1).text)
        Else
            Aep# = xVal(.txtStammdaten2(3).text)
            avp# = xVal(.txtStammdaten2(4).text)
        End If
    End With
'End If

If (para.Land = "A") And (wg$ = "3") Then
    sHerst$ = Left$(Trim(frmArtStamm.txtStammdaten(11).text) + Space$(50), Len(ast.herst))
    Mid$(txt$, 29, 5) = sHerst$
    If (Val(sHerst$) <> 0) And (Val(sMeng$) <> 0) Then
        PreisFaktor = Val(sHerst$) / Val(sMeng$)
        Aep# = Aep# * PreisFaktor
        avp# = avp# * PreisFaktor
    End If
'    If val(ast.PZN2$) = 0 Or val(ast.Meng2$) = 0 Then GoSub Einwieger
'    Mid$(txt$, 29, 5) = ast.Meng2$
'    If val(ast.PZN2$) = 0 Then apzn$ = "9999999"
End If


x$ = txt$
x$ = LTrim$(x$)
x$ = RTrim$(x$)
txt$ = Left$(x$ + Space$(35), 35)


km% = Abs(ManuellBm%)
ww.pzn = ManuellPzn$
ww.txt = txt$
ww.lief = 0
If (ManuellSsatz& > 0) Then
    ww.lief = ass.lief
End If

ww.bm = ManuellBm%
ww.Asatz = CInt(ManuellAsatz&)
ww.Ssatz = CInt(ManuellSsatz&)
ww.best = " "
ww.nm = 0
ww.Aep = Aep#
ww.abl = AbCode$
ww.wg = wg$
ww.avp = avp#
ww.km = km%
ww.absage = 0
ww.angebot = 0
ww.auto = Chr$(0)

ww.alt = Chr$(0)
'If (ManuellSsatz% > 0) Then
'    x1% = ass.lld
'    h$ = Format(Now, "DDMMYY")
'    xheute% = iDate(h$)
'    If ((x1% + para.MonNBest) < xheute%) Then ww.alt = "?"
'End If


ww.nnart = 0
ww.NNAEP = 0#
ww.besorger = " "
ww.AbholNr = 0

ww.aktivlief = 0
ww.aktivind = 0

ww.beklaufnr = 0 ' CalcLaufNr&(ww.pzn)


ww.zugeordnet = Chr$(0)
ww.zukontrollieren = Chr$(0)
ww.fixiert = Chr$(0)
ww.DirektTyp = 0

For i% = 0 To 5
    ww.actkontrolle(i%) = 111
Next i%
ww.actzuordnung = 111
ww.poslag = 0

ww.herst = sHerst$

ww.loesch = 0
ww.Status = 1

ww.IstAltLast = 0
ww.WuStatus = 0
ww.LmStatus = 0
ww.RmStatus = 0
ww.LmAnzGebucht = 0
ww.RmAnzGebucht = 0

ww.IstSchwellArtikel = 0
ww.OrgZeit = 0

ww.zr = -123.45 ' CInt(-123.45! * 100)

On Error Resume Next
Err.Clear
Set WawiDB = OpenDatabase("wawidat.mdb", False, False)
ErrNumber% = Err.Number
On Error GoTo 0
If (ErrNumber% = 0) Then
    Set WawiRec = WawiDB.OpenRecordset("WawiDat", dbOpenTable)
    WawiRec.AddNew

    WawiRec!pzn = ww.pzn
    WawiRec!txt = ww.txt
    WawiRec!lief = ww.lief

    WawiRec!bm = ww.bm
    WawiRec!nm = ww.nm
    WawiRec!Asatz = ww.Asatz
    WawiRec!Ssatz = ww.Ssatz

    WawiRec!best = ww.best
    WawiRec!Aep = ww.Aep
    WawiRec!avp = ww.avp
    WawiRec!abl = ww.abl
    WawiRec!wg = ww.wg
    WawiRec!km = ww.km
    WawiRec!absage = ww.absage
    WawiRec!angebot = ww.angebot
    WawiRec!auto = ww.auto

    WawiRec!alt = ww.alt

    WawiRec!nnart = ww.nnart
    WawiRec!NNAEP = ww.NNAEP
    WawiRec!besorger = ww.besorger
    WawiRec!AbholNr = ww.AbholNr

    WawiRec!aktivlief = ww.aktivlief
    WawiRec!aktivind = ww.aktivind

    WawiRec!beklaufnr = ww.beklaufnr

    WawiRec!zugeordnet = ww.zugeordnet
    WawiRec!zukontrollieren = ww.zukontrollieren
    WawiRec!fixiert = ww.fixiert
    WawiRec!DirektTyp = ww.DirektTyp

    For i% = 0 To 5
        WawiRec.Fields("ActKontrolle" + CStr(i%)) = 111
    Next i%

    WawiRec!actzuordnung = ww.actzuordnung
    WawiRec!poslag = ww.poslag

    WawiRec!herst = ww.herst

    WawiRec!loesch = ww.loesch
    WawiRec!Status = ww.Status

    WawiRec!IstAltLast = ww.IstAltLast
    WawiRec!WuStatus = ww.WuStatus
    WawiRec!LmStatus = ww.LmStatus
    WawiRec!RmStatus = ww.RmStatus
    WawiRec!LmAnzGebucht = ww.LmAnzGebucht
    WawiRec!RmAnzGebucht = ww.RmAnzGebucht

    WawiRec!IstSchwellArtikel = ww.IstSchwellArtikel
    WawiRec!OrgZeit = ww.OrgZeit

    WawiRec!zr = -123.45!

    WawiRec.Update

    Set WawiParaRec = WawiDB.OpenRecordset("Parameter", dbOpenTable)
    WawiParaRec.index = "Name"
    Call ErhoeheCounter

    WawiDB.Close
Else
    ww.SatzLock (1)
    ww.GetFirstRecord
    bkMax% = ww.ErstMax + 1
    ww.ErstMax = bkMax%
    ww.PutRecord (1)
    ww.PutRecord (bkMax% + 1)
    ww.SatzUnLock (1)
End If

Call DefErrPop
End Sub

Function ErhoeheCounter%(Optional CounterName$ = "COUNTER")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ErhoeheCounter%")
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
Dim iCounter%

iCounter% = GetWawiParameter%(CounterName$)
iCounter% = (iCounter% + 1) Mod 100
Call PutWawiParameter%(CounterName$, iCounter%)

ErhoeheCounter% = iCounter%

Call DefErrPop
End Function

Function GetWawiParameter%(ParaName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetWawiParameter%")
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

ret% = 0
With WawiParaRec
    .Seek "=", ParaName$
    If (.NoMatch) Then
        .AddNew
        WawiParaRec!Name = ParaName$
        WawiParaRec!Wert = 0
        .Update
    Else
        ret% = WawiParaRec!Wert
    End If
End With

GetWawiParameter% = ret%

Call DefErrPop
End Function

Sub PutWawiParameter(ParaName$, ParaWert%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PutWawiParameter")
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

With WawiParaRec
    .Seek "=", ParaName$
    If (.NoMatch) Then
        .AddNew
        WawiParaRec!Name = ParaName$
    Else
        .Edit
    End If
    WawiParaRec!Wert = ParaWert%
    .Update
End With

Call DefErrPop
End Sub



