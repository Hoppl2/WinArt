VERSION 5.00
Begin VB.Form frmBestellung 
   Caption         =   "Bestellung"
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
      TabIndex        =   0
      Top             =   390
      Width           =   735
   End
   Begin VB.CommandButton cmdBestellungEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2520
      TabIndex        =   2
      Top             =   1200
      Width           =   1200
   End
   Begin VB.CommandButton cmdBestellungOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   600
      TabIndex        =   1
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
      TabIndex        =   3
      Top             =   480
      Width           =   2415
   End
End
Attribute VB_Name = "frmBestellung"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdBestellungEsc_Click()

Unload Me
End Sub

Private Sub cmdBestellungOk_Click()

Call SpeicherBestellung
Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) Then
    Beep
    KeyAscii = 0
End If
End Sub

Private Sub Form_Load()

Me.Left = frmAction.Left + (frmAction.Width - Me.Width) / 2
Me.Top = frmAction.Top + (frmAction.Height - Me.Height) / 2
txtBestellung.text = "1"
txtBestellung.SelStart = 0
txtBestellung.SelLength = 1
End Sub

Sub SpeicherBestellung()
Dim i%, bMenge%, BESTZUSA%, AnzDS%, HatWinWawi%
Dim bSatz$, h$

bMenge% = val(txtBestellung.text)
If (bMenge% > 0) Then
    HatWinWawi% = False
    h$ = Space(255)
    i% = GetPrivateProfileString("Allgemein", "WinWawi", "", h$, 255, "\USER\DP.INI")
    If (i% > 0) Then HatWinWawi% = (val(Left(h$, i%)) <> 0)

    If (HatWinWawi%) Then
        h$ = Right$(String(7, "0") + Format(TaxeRec!pzn, "0"), 7)
        Call ManuellErfassen(h$, bMenge%)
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
            bSatz$ = Format(TaxeRec!pzn, "0000000") + Format(bMenge%, "0000")
            Put #BESTZUSA%, , bSatz$
            Seek #BESTZUSA%, 1
            Put #BESTZUSA%, , AnzDS%
            Close #BESTZUSA%
        End If
    End If
End If

End Sub

Sub ManuellErfassen(ManuellPzn$, ManuellBm%)
Dim i%, km%, bkMax%, erg%, x1%, xheute%, ind%, WINWAWI%
Dim ManuellAsatz%, ManuellSsatz%
Dim AEP#, avp#
Dim txt$, xpzn$, AbCode$, wg$, x$, h$

ManuellAsatz% = 0
FabsErrf% = clsfabs.cmnd("S\1\19\" + ManuellPzn$, FabsRecno&)
If (FabsErrf% = 0) Then
    ManuellAsatz% = CInt(FabsRecno&)
    Seek #ASTAMM%, FabsRecno& * 100& + 1
    Get #ASTAMM%, , ast
End If

If (ManuellAsatz% = 0) Then
    Call Taxe2ast
End If
        
        
ManuellSsatz% = 0
FabsErrf% = clsfabs.cmnd("S\1\20\" + ManuellPzn$, FabsRecno&)
If (FabsErrf% = 0) Then
    ManuellSsatz% = CInt(FabsRecno&)
    Seek #ASTATIS%, FabsRecno& * 256& + 1
    Get #ASTATIS%, , ass
End If


If (ManuellSsatz% = 0) Then
    If (ManuellPzn$ = "9999999") Or (ManuellAsatz% = 0) Then
        ManuellBm% = -ManuellBm%
    End If
End If

'''''''''''''''''''''''
txt$ = ast.kurz + ast.meng + ast.meh

wg$ = Left$(ast.wg, 1)
AbCode$ = Mid$(" AX", InStr("A ", ast.abl) + 1, 1)
        
AEP# = ast.AEP
avp# = ast.avp
        
If (wg$ = "3") Then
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
If (ManuellSsatz% > 0) Then ww.lief = ass.lief

ww.bm = ManuellBm%
ww.asatz = ManuellAsatz%
ww.ssatz = ManuellSsatz%
ww.best = " "
ww.nm = 0
ww.AEP = AEP#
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

ww.herst = ast.herst

'If (ast.Rez = "SG") Then
'    ww.IstBtm = 1
'Else
'    ww.IstBtm = 0
'End If

ww.LoeschFlag = 0
ww.Status = 1
      
ww.IstAltLast = 0
ww.WuStatus = 0
ww.LmStatus = 0
ww.RmStatus = 0
ww.LmAnzGebucht = 0
ww.RmAnzGebucht = 0

ww.IstSchwellArtikel = 0
ww.OrgZeit = 0

ww.zr = CInt(-123.45! * 100)
                            
On Error Resume Next
Err.Clear
Set WawiDB = OpenDatabase(WAWI_DB, False, False)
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
    WawiRec!asatz = ww.asatz
    WawiRec!ssatz = ww.ssatz
    
    WawiRec!best = ww.best
    WawiRec!AEP = ww.AEP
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
    
    WawiRec!Loesch = ww.LoeschFlag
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
    WINWAWI% = FreeFile
    Open "wawi.DAT" For Binary Access Read Write Shared As #WINWAWI%
    Call iLock(WINWAWI%, 1)
    Seek #WINWAWI%, 1
    Get #WINWAWI%, , bkMax%
    bkMax% = bkMax% + 1
    Seek #WINWAWI%, 1
    Put #WINWAWI%, , bkMax%
    Seek #WINWAWI%, (256& * bkMax%) + 1
    Put #WINWAWI%, , ww
    Call iUnLock(WINWAWI%, 1)
    Close #WINWAWI%
End If

End Sub

Sub Taxe2ast()
Dim i%, wg%, Appli%, nAm%
Dim dPreis#
Dim bZuz(2) As Byte, by As Byte, by2 As Byte
Dim SQLStr$, h$, h2$, x$, ascii$, gc$, mw$, rez$, arez$

'* pzn kurz meng
ast.pzn = Format$(TaxeRec!pzn, "0000000")
ast.kurz = Left$(Left$(TaxeRec!Name, 28) + Space$(28), 28)
ast.meng = Right$(TaxeRec!menge, 5)

'* meh
ast.meh = TaxeRec!einheit

'* aep
dPreis# = TaxeRec!EK / 100
Call DxToMBFd(dPreis#)
ast.AEP = dPreis#

'* avp
dPreis# = TaxeRec!Vk / 100
Call DxToMBFd(dPreis#)
ast.avp = dPreis#

'* wg
'wgconv!!!!??????????
wg% = TaxeRec!Warengruppe
Appli% = 0
If (wg% >= 10) And (wg% <= 19) Then
  Appli% = -1
  wg% = wg% - 10
End If
ast.wg = WGconvert(wg%)

'* herst
ast.herst = TaxeRec!HerstellerKB

'* abl
h$ = " "
If (TaxeRec!VerfallArt = "1") Then
  h$ = "A"
End If
ast.abl = h$

End Sub

Function WGconvert$(wg%)
Dim i%, NeuWg%, iw%, PDATEI%
Dim TestWg$, x$, iWGconv$(9)
Dim PdateiFix As String * 30

'Warengruppenkonvertierung einlesen
iWGconv$(0) = "*"

PDATEI% = FileOpen("pdatei.dat", "R")
'* Warengruppenkonvertierung
For i% = 1 To 9
    Get #PDATEI%, (30 + i% - 1) * 30 + 1, PdateiFix
    iWGconv$(i%) = "," + Trim(PdateiFix) + ","
Next i%
Close PDATEI%

NeuWg% = 0: TestWg$ = "," + Mid$(Str$(wg%), 2) + ","
For iw% = 1 To 9
  If (NeuWg% = 0) Then
    x$ = iWGconv(iw%): If (InStr(x$, TestWg$) <> 0) Then NeuWg% = iw%
  End If
Next iw%
If (NeuWg% = 0) Then NeuWg% = 9

WGconvert$ = Right$(Str$(NeuWg%), 1) + " "

End Function

Sub iLock(file%, SatzNr&)
Dim LockTime As Date

On Error GoTo DefErr
GoTo DefErrEnd
DefErr:

If Err = 70 Or Err = 75 Then
  If LockTime = 0 Then LockTime = DateAdd("s", 20, Now)
  If LockTime > Now Then
    'Sleep (1)
    Resume
  End If
End If
End

DefErrEnd:
Lock #file%, SatzNr&

End Sub

Sub iUnLock(file%, SatzNr&)
Unlock #file%, SatzNr&
End Sub

Function ErhoeheCounter%(Optional CounterName$ = "COUNTER")
Dim iCounter%

iCounter% = GetWawiParameter%(CounterName$)
iCounter% = (iCounter% + 1) Mod 100
Call PutWawiParameter%(CounterName$, iCounter%)

ErhoeheCounter% = iCounter%

End Function

Function GetWawiParameter%(ParaName$)
Dim ret%

ret% = 0
With WawiParaRec
    .Seek "=", ParaName$
    If (.NoMatch) Then
        .AddNew
        WawiParaRec!Name = ParaName$
        WawiParaRec!wert = 0
        .Update
    Else
        ret% = WawiParaRec!wert
    End If
End With

GetWawiParameter% = ret%

End Function

Sub PutWawiParameter(ParaName$, ParaWert%)

With WawiParaRec
    .Seek "=", ParaName$
    If (.NoMatch) Then
        .AddNew
        WawiParaRec!Name = ParaName$
    Else
        .Edit
    End If
    WawiParaRec!wert = ParaWert%
    .Update
End With

End Sub



