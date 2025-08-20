Attribute VB_Name = "modArtPflege"
'1.0.03     071205  AE  VIPstatus: nur Bezüge berücksichtigen, wo AEP und AVP > 0; Zusammenfassung am Ende; Menübeschriftung für sF5
'1.0.02     071129  AE  VIPstatus: nur Bezüge berücksichtigen, wo Preis <> 0
'1.0.01     070823  AE  Umbau auf MDBs (kunden, kunbezug); sF5 für Ermitteln VIP-Status, Aufrufpara 'KV'

Option Explicit

Public Const WINWAWI_INI = "\USER\WINWAWI.INI"
Public Const WAWI_DB = "wawidat.mdb"

Public Const PARA_Und = 100
Public Const PARA_Oder = 101
Public Const PARA_UndNicht = 102

Public Const PARA_Kleiner = 110
Public Const PARA_KleinerGleich = 111
Public Const PARA_Gleich = 112
Public Const PARA_GrösserGleich = 113
Public Const PARA_Grösser = 114

Public Const PARA_PlusTage = 120
Public Const PARA_PlusMonate = 121
Public Const PARA_PlusJahre = 122
Public Const PARA_MinusTage = 123
Public Const PARA_MinusMonate = 124
Public Const PARA_MinusJahre = 125

Public Const PARA_Plus = 130
Public Const PARA_Minus = 131
Public Const PARA_Mal = 132
Public Const PARA_Dividiert = 133
                    
Public Const SONDERPR_DB = "SONDERPR.MDB"
Public Const POOL_DB = "ARTPOOL.MDB"

Public TaxeDB As Database
Public TaxeRec As Recordset
Public TaxeOk%

Public KundenDB As Database
Public KundenRec As Recordset
Public KundenDbOk%

Public KunBezugDB As Database
Public KunBezugRec As Recordset
Public KunBezugDbOk%

Public MerkzettelDB As Database
Public MerkzettelRec As Recordset
Public MerkzettelParaRec As Recordset

Public WawiDB As Database
Public WawiRec As Recordset
Public WawiParaRec As Recordset

Public SonderPrDB As Database
Public SonderPrRec As Recordset
Public SonderPrOk%

Public PoolDB As Database
Public PoolRec As Recordset
Public PoolOk%

Public FabsErrf%
Public FabsRecno&

Public DruckSeite%
Public UserSection$
Public ActBenutzer%

Public ast As clsStamm
Public ass As clsStatistik
Public taxe As clsTaxe
Public Merkzettel As clsMerkzettel
Public lif As clsLieferanten
Public lifzus As clsLiefZusatz
Public arttext As clsArttext
Public para As clsOpPara
Public wpara As clsWinPara
Public artstat As clsArtStatistik
Public nnek As clsNNEK

Public ww As clsWawiDat
Public WawiMdb As clsWawiMdb

Public kund As clsKunden
Public kundzus As clsKundZusatz
Public kundText As clsKundText
Public kundBezug As clsKunBezug
Public KundenMdb As clsKundenMdb

Public EditModus%
Public EditErg%
Public EditTxt$
Public EditAnzGefunden%
Public EditGef%(49)

Public INI_DATEI As String

Public ProgrammTyp%
    
Public AufrufsListe$

Public AufrufMitLief%

Public AnzDruckSpalten%
Public DruckSpalte() As DruckSpalteStruct
Public DruckFontSize%
Public AktDruckModus%

Public DruckTyp%

Public AktDruckNr%

Public DruckParamName$

Public SQLStr$

Public LiefNamen$(250)
Public AnzLiefNamen%

Public BezugTitel$, BezugKopfTxt$

Public KeinRowColChange%

Public Rowa%
Public RowaLac$, RowaLacKuehl$

Public FortschrittAbbruch%
Public FortschrittModus%

Public SignaturBeiPoslag%

Public StartKarteiReiter%
Public MaxArtikelListeSize%

Public AktListenName$

Public AuswahlPara$(41)

Public SuchBegriff$
Public SuchSpalte%

Public DatenPflegeErg%
Public SysManagOk%

Public ActProgram As Object
Public PoolAktiv%
Public PoolText$

'Public WINPFLEG_ID%

'Public OldWinProc As Long
'Private x1 As Long, x2 As Long, Y1 As Long, Y2 As Long

Private Const DefErrModul = "ArtPflege.bas"

Sub Main()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Main")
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
Dim i%, erg%, tmp%, ind%, t%, m%, j%, c%, sMax%, stInd%
Dim h$, SQLStr$, DirRet$, FuDate$, CdInfoVer$, s$, pzn$, txt$, sErg$, Uebergabe$

If (App.PrevInstance) Then End

'ChDrive "P"
'ChDrive "C"

AufrufsListe$ = ""

Uebergabe$ = Trim(Command$)
If (Uebergabe$ <> "") Then
    AufrufsListe$ = Uebergabe$
End If

'AufrufMitLief% = (StammdatenPzn$ <> "")

If (Dir$("fistam.dat") = "") Then ChDir "\user"
INI_DATEI = CurDir + "\WinPfleg.ini"


Set para = New clsOpPara
Call para.HoleFirmenStamm
If (InStr(para.Benutz, "@@@@@") > 0) Then
    Err.Raise 429
    End
End If

SysManagOk% = (InStr(para.Benutz, "t") > 0)
'If (SysManagOk% = 0) Then
'    Call MsgBox("Problem: Dieses Programm hat Ihre Apotheke nicht gekauft!", vbCritical)
'    End
'End If

Call para.AuslesenPdatei
Call para.EinlesenPersonal
Call para.HoleRezGeb

ActBenutzer% = HoleActBenutzer%

Set ast = New clsStamm
Set ass = New clsStatistik
Set taxe = New clsTaxe
Set Merkzettel = New clsMerkzettel
Set lif = New clsLieferanten
Set lifzus = New clsLiefZusatz
Set arttext = New clsArttext
Set wpara = New clsWinPara
Set artstat = New clsArtStatistik
Set nnek = New clsNNEK

Set ww = New clsWawiDat
Set WawiMdb = New clsWawiMdb

Set kund = New clsKunden
Set kundzus = New clsKundZusatz
Set kundText = New clsKundText
Set kundBezug = New clsKunBezug
Set KundenMdb = New clsKundenMdb

'UserSection$ = "Computer" + Format(Val(para.user) Mod 10)
UserSection$ = "Computer" + Format(Val(para.User))

Call wpara.HoleGlobalIniWerte(UserSection$, INI_DATEI, "WinPfleg")
Call wpara.HoleWindowsParameter

Call CheckRowa

ast.OpenDatei
ass.OpenDatei

TaxeOk% = False
        
erg% = 0
h$ = para.TaxeLw + ":\taxe\taxe.mdb"
Set TaxeDB = taxe.OpenDatenbank(h$, False, True)

TaxeOk% = True
Set TaxeRec = TaxeDB.OpenRecordset("Taxe", dbOpenTable)

lif.OpenDatei
lifzus.OpenDatei

arttext.OpenDatei

nnek.OpenDatei

erg% = OpenCreateMerkzettelDB%

erg% = OpenCreatePoolDB%

If (Dir(WAWI_DB) <> "") Then
    Set WawiDB = WawiMdb.OpenDatenbank(WAWI_DB, False, False)
    Set WawiRec = WawiDB.OpenRecordset("WawiDat", dbOpenTable)
Else
    ww.OpenDatei
End If

KundenDbOk% = 0
If (FileExist("KunBezug.mdb")) Then
    KundenDbOk% = True
    h$ = KundenMdb.DateiName
    Set KundenDB = KundenMdb.OpenDatenbank(h$, False, False)
    Set KundenRec = KundenDB.OpenRecordset("Kunden", dbOpenTable)
    KundenRec.Index = "KundenNr"
    Set KunBezugDB = OpenDatabase("KunBezug.mdb", False, False)
Else
    kund.OpenDatei
    kundzus.OpenDatei
    kundText.OpenDatei
    kundBezug.OpenDatei
End If

ProgrammTyp% = 0
If (Command <> "") Then
    ProgrammTyp% = Val(Command)
End If

frmAction.Show

Call EinlesenLieferanten

Call frmAction.InitForm

Call DefErrPop
End Sub

Sub ProgrammEnde()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ProgrammEnde")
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
Dim erg%
Dim l&, lErg&
Dim h$

wpara.ExitEndSub

TaxeDB.Close
MerkzettelDB.Close
PoolDB.Close

ast.CloseDatei
ass.CloseDatei
lif.CloseDatei
lifzus.CloseDatei
arttext.CloseDatei
nnek.CloseDatei

If (Dir(WAWI_DB) <> "") Then
    WawiDB.Close
Else
    ww.CloseDatei
End If

If (KundenDbOk%) Then
    KundenDB.Close
    KunBezugDB.Close
Else
    kund.CloseDatei
    kundzus.CloseDatei
    kundText.CloseDatei
    kundBezug.CloseDatei
End If

ast.FreeClass
ass.FreeClass
lif.FreeClass
lifzus.FreeClass
arttext.FreeClass
nnek.FreeClass

kund.FreeClass
kundzus.FreeClass
kundText.FreeClass
kundBezug.FreeClass

Set ast = Nothing
Set ass = Nothing
Set taxe = Nothing
Set Merkzettel = Nothing
Set lif = Nothing
Set lifzus = Nothing
Set arttext = Nothing
Set para = Nothing
Set wpara = Nothing
Set artstat = Nothing

Set nnek = Nothing
Set ww = Nothing
Set WawiMdb = Nothing

Set kund = Nothing
Set kundzus = Nothing
Set kundText = Nothing
Set kundBezug = Nothing
Set KundenMdb = Nothing

Call frmAction.frmActionUnload
'End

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

Sub DruckKopf(Optional header$ = "Infotexte")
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
Dim l&, he&, i%, pos%, x%, Y%, GesBreite&
Dim h$, heute$, SeitenNr$

heute$ = Format(Day(Date), "00") + "-"
heute$ = heute$ + Format(Month(Date), "00") + "-"
heute$ = heute$ + Format(Year(Date), "0000")

With Printer
    .Font.Size = 14
    l& = .TextWidth(header$)
    .CurrentX = (.ScaleWidth - l&) / 2
    .CurrentY = 60
    Printer.Print header$;
    
    .Font.Size = 12
'    .Font.Size = DruckFontSize% + 2
    
    l& = .TextWidth(heute$)
    .CurrentX = .ScaleWidth - l& - 150
    Printer.Print heute$
    
    DruckSeite% = DruckSeite% + 1
    
    Printer.Print
    Printer.Print
    .Font.Size = DruckFontSize%
    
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
    
    Y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)

    Y% = Printer.CurrentY
    Printer.CurrentY = Y% + 60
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
Dim l&, h&, Y%
Dim s$

With Printer
    .Font.Bold = False
    .Font.Size = 12
    l& = .TextWidth(para.Fistam(0))
    h& = .TextHeight("A")
    
    .CurrentX = 0
    .CurrentY = .ScaleHeight - 2 * h& - 90
    Y% = .CurrentY
    
'    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
'    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)

    Printer.Line (0, Y%)-(.ScaleWidth, Y% + 15)
    
    .CurrentX = 0
    .CurrentY = .CurrentY + 45
    Printer.Print para.Fistam(0)
    .CurrentX = 0
    Printer.Print para.Fistam(1);
    
    s$ = "Seite " + Str$(DruckSeite%)
    l& = .TextWidth(s$)
    .CurrentX = .ScaleWidth - l& - 150
    Printer.Print s$;
    
    If (NewPage% = True) Then .NewPage
End With
Call DefErrPop
End Sub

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
    tx$ = Trim(Left$(h$, ind% - 1))
    h$ = Mid$(h$, ind% + 1)
    
    If (tx$ = Chr$(214)) Then
        Printer.Font.Name = "Symbol"
    End If
    
    Do
        If (Printer.TextWidth(tx$) <= DruckSpalte(i%).BreiteX) Then
            Exit Do
        End If
        If (tx$ = "") Then
            Exit Do
        End If
        tx$ = Left$(tx$, Len(tx$) - 1)
    Loop
    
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

Sub CheckPzn(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckPzn")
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
Dim lPzn&

lPzn& = IstNummer&(pzn$)
If (lPzn& > 0) Then
    pzn$ = Right$(String(7, "0") + Format(lPzn&, "0"), 7)
    If (MakePzn(pzn$) <> pzn$) Then
        pzn$ = ""
    End If
Else
    pzn$ = ""
End If

Call DefErrPop
End Sub

Function IstNummer&(s$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IstNummer&")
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
Dim ret&

ret& = 0

If (s$ <> "") Then
    ret& = xVal(s$)
    For i% = 1 To Len(s$)
        If (InStr("0123456789", Mid$(s$, i%, 1)) <= 0) Then
            ret& = 0
            Exit For
        End If
    Next i%
End If

IstNummer& = ret&

Call DefErrPop
End Function

Sub StartAnimation(hForm As Object, Optional text$ = "Aufgabe wird bearbeitet ...")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StartAnimation")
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

With hForm
    .MousePointer = vbHourglass
    .aniAnimation.Open "findfile.avi"
    .lblAnimation.Caption = text$
    .picAnimationBack.Left = (.ScaleWidth - .picAnimationBack.Width) / 2
    .picAnimationBack.Top = (.ScaleHeight - .picAnimationBack.Height) / 2
'    .picAnimationBack.Left = .Left + (.ScaleWidth - .picAnimationBack.Width) / 2
'    .picAnimationBack.Top = .Top + (.ScaleHeight - .picAnimationBack.Height) / 2
    .picAnimationBack.Visible = True
    .aniAnimation.Play
    .Refresh
End With

Call DefErrPop
End Sub

Sub StopAnimation(hForm As Object)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StopAnimation")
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

With hForm
    .aniAnimation.Stop
    .picAnimationBack.Visible = False
    .MousePointer = vbDefault
End With

Call DefErrPop
End Sub
Function FileOpen%(fName$, fAttr$)
Dim Handle%

On Error Resume Next
FileOpen% = False
Handle% = FreeFile
If (fAttr$ = "R") Then
    Open fName$ For Binary Access Read Shared As #Handle%
    If (Err = 0) Then
        If (LOF(Handle%) = 0) Then
            Close #Handle%
            Kill (fName$)
            Err.Raise 53
        End If
    End If
ElseIf (fAttr$ = "W") Then
    Open fName$ For Binary Access Write As #Handle%
ElseIf (fAttr$ = "RW") Then
    Open fName$ For Binary Access Read Write Shared As #Handle%
ElseIf (fAttr$ = "I") Then
    Open fName$ For Input Access Read Shared As #Handle%
ElseIf (fAttr$ = "O") Then
    Open fName$ For Output Access Write Shared As #Handle%
ElseIf (fAttr$ = "A") Then
    Open fName$ For Append Access Write Shared As #Handle%
End If

If (Err = 0) Then
    FileOpen% = Handle%
Else
    Call MsgBox("Fehler" + Str$(Err) + " beim Öffnen von " + fName$ + vbCr + Err.Description, vbCritical, "FileOpen")
'    Call ProgrammEnde
End If

End Function

Function MachNormGroesse$(zuza&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachNormGroesse$")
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
Dim i%, z%, z1%, z2%, zz%
Dim zu!
Dim ret$, ch$

ret$ = ""

zu! = zuza&
If (zu! < 0) Then zu! = zu! + 65536!

'* 1 x shift right
z% = (zu! / 2)
For z1% = 1 To 5
  z2% = (z% Mod 8)
  '* 3 x shift right
  z% = z% \ 8
  ret$ = Format(z2%, "0") + ret$
Next z1%

ch$ = Left$(ret$, 1)
ret$ = ""
If (ch$ = "3") Then
    ret$ = "N1"
ElseIf (ch$ = "5") Then
    ret$ = "N2"
ElseIf (ch$ = "6") Then
    ret$ = "N3"
End If

        
MachNormGroesse$ = ret$

Call DefErrPop
End Function

Sub DruckBezugKopf(Optional MitHeader% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckBezugKopf")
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
Dim l&, he&, i%, pos%, x%, Y%, GesBreite&, KuNr%, ind%
Dim h$, h2$, heute$, SeitenNr$

heute$ = Format(Day(Date), "00") + "-"
heute$ = heute$ + Format(Month(Date), "00") + "-"
heute$ = heute$ + Format(Year(Date), "0000")

With Printer
    .Font.Size = 14
    
    l& = .TextWidth(BezugTitel$)
    .CurrentX = (.ScaleWidth - l&) / 2
    .CurrentY = 60
    Printer.Print BezugTitel$;
    
    .Font.Size = DruckFontSize% + 2
    
    l& = .TextWidth(heute$)
    .CurrentX = .ScaleWidth - l& - 150
    Printer.Print heute$
    
    .CurrentY = .CurrentY + 150
    
    h$ = BezugKopfTxt$
    If (Right$(h$, 2) <> vbCrLf) Then
        h$ = h$ + vbCrLf
    End If
    Do
        ind% = InStr(h$, vbCrLf)
        If (ind% > 0) Then
            h2$ = Left$(h$, ind% - 1)
            l& = .TextWidth(h2$)
            .CurrentX = (.ScaleWidth - l&) / 2
            Printer.Print h2$
            
            h$ = Mid$(h$, ind% + 2)
        Else
            Exit Do
        End If
    Loop
    
'    l& = .TextWidth(BezugKopfTxt$)
'    .CurrentX = (.ScaleWidth - l&) / 2
'    Printer.Print BezugKopfTxt
    
    .CurrentY = .CurrentY + 400
    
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
        
        Y% = Printer.CurrentY
        GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
        Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)
    
        Y% = Printer.CurrentY
        Printer.CurrentY = Y% + 60
    End If
    .Font.Size = DruckFontSize%
End With

Call DefErrPop
End Sub

Sub DruckeVerfallHeader(sHeader$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeVerfallHeader")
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
Dim i%, x%, Y%
Dim GesBreite&, l&
Dim h$

With Printer
    .Font.Bold = True
    .Font.Size = DruckFontSize% + 2
    Printer.Print
    Printer.Print
    
    l& = .TextWidth(sHeader$)
    .CurrentX = (.ScaleWidth - l&) / 2
    Printer.Print sHeader$
    .Font.Bold = False
    .Font.Size = DruckFontSize%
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
    
    Y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)
    
    Y% = Printer.CurrentY
    Printer.CurrentY = Y% + 60
End With

Call DefErrPop
End Sub

Function PosArtikel%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PosArtikel%")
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

ret% = False
'If (InStr("AF", ass.pp) > 0) Then ret% = True
If (InStr("AFP123", ass.pp) > 0) Then ret% = True
If (InStr(para.PosAktivWG, Left$(ast.wg, 1)) > 0) Then ret% = True

PosArtikel% = ret%

Call DefErrPop
End Function

Sub ZeigeStatistik(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeStatistik")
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
Dim OrgDiagrammTyp%
Dim l&, TaskId&
Dim h$

'TaskId& = Shell("\user\dosrun.bat " + para.user + " WinStat.exe " + StammdatenPzn$, vbNormalFocus)
TaskId& = Shell("WinStat.exe " + pzn$, vbNormalFocus)
Call WarteAufTaskEnde(TaskId&, frmAction)
AppActivate frmAction.Caption

'frmStatBild.Show 1

Call DefErrPop
End Sub

Sub CheckRowa()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckRowa")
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
Dim l&
Dim h$

h$ = Space$(100)
l& = GetPrivateProfileString("Allgemein", "ROWA", h$, h$, 101, CurDir$ + "\dp.ini")
h$ = Trim$(Left$(h$, l&))
Rowa% = (h$ <> "")

If (Rowa%) Then
    h$ = Space$(100)
    l& = GetPrivateProfileString("Lagercodes", "LagerRowa", h$, h$, 101, CurDir$ + "\komisys.ini")
    h$ = Trim$(Left$(h$, l&))
    RowaLac$ = Left$(h$, 1)
    
    h$ = Space$(100)
    l& = GetPrivateProfileString("Lagercodes", "LagerRowaKuehl", h$, h$, 101, CurDir$ + "\komisys.ini")
    h$ = Trim$(Left$(h$, l&))
    RowaLacKuehl$ = Left$(h$, 1)
End If

Call DefErrPop
End Sub

Function HoleActBenutzer%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleActBenutzer%")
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
Dim mPos1 As clsMpos

Set mPos1 = New clsMpos
mPos1.OpenDatei
mPos1.GetRecord (Val(para.User) + 1)
HoleActBenutzer% = mPos1.pwCode
mPos1.CloseDatei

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
        

Sub ExecDosJob(ProgName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ExecDosJob")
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
Dim process As New clsProcess
                
process.ProgramName = ProgName$
process.Arguments = ""
process.Exec
Do While Not process.IsTerminated
    DoEvents
Loop
Set process = Nothing

Call DefErrPop
End Sub

Function CheckNullInt%(s As Variant)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckNullInt%")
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

If (IsNull(s)) Then
    ret% = 0
Else
    ret% = s
End If

CheckNullInt% = ret%

Call DefErrPop
End Function

Public Function IsWin95%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IsWin95%")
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
Dim osinfo As OSVERSIONINFO
Dim retvalue As Integer
Dim ret%

osinfo.dwOSVersionInfoSize = 148
osinfo.szCSDVersion = Space$(128)
retvalue = GetVersionExA(osinfo)

ret% = False
If (osinfo.dwPlatformId = 1) And (osinfo.dwMinorVersion = 0) Then ret% = True
IsWin95% = ret%

Call DefErrPop
End Function
 
'Public Sub SetMinMax(ByVal f As Form, xMin As Long, ByVal yMin As Long, ByVal xMax As Long, ByVal yMax As Long)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SetMinMax")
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
'x1 = xMin / Screen.TwipsPerPixelX
'x2 = xMax / Screen.TwipsPerPixelX
'Y1 = yMin / Screen.TwipsPerPixelY
'Y2 = yMax / Screen.TwipsPerPixelY
'
'If (x1 < 640) Then
'    x1 = 640
'End If
'If (Y1 < 600) Then
'    Y1 = 600
'End If
'
'OldWinProc = GetWindowLong(f.hwnd, GWL_WNDPROC)
'SetWindowLong f.hwnd, GWL_WNDPROC, AddressOf SubWndProc
'
'Call DefErrPop
'End Sub
'
'Private Function SubWndProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SubWndProc")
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
'Dim mm As MINMAXINFO
'
'If (uMsg = WM_GETMINMAXINFO) Then
'    CopyMemory mm, ByVal lParam, LenB(mm)
'    mm.ptMaxPosition.x = -2
'    mm.ptMaxPosition.Y = -2
'    mm.ptMinTrackSize.x = x1
'    mm.ptMinTrackSize.Y = Y1
'    mm.ptMaxTrackSize.x = x2
'    mm.ptMaxTrackSize.Y = Y2
'    CopyMemory ByVal lParam, mm, LenB(mm)
'    SubWndProc = 1
'ElseIf (uMsg = WM_DESTROY) Then
'    Beep
'    SetWindowLong frmArtStamm.hwnd, GWL_WNDPROC, OldWinProc
'Else
'    SubWndProc = CallWindowProc(OldWinProc, hwnd, uMsg, wParam, lParam)
'End If
'
'Call DefErrPop
'End Function


Function HoleParaIndex%(ind%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleParaIndex%")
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
Dim h$

h$ = AuswahlPara$(ind%)
If (Left$(h$, 6) = "<WERT>") Then
    ret% = 0
Else
    ret% = Val(h$)
End If

HoleParaIndex% = ret%

Call DefErrPop
End Function

Function HoleParaWert$(ind%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleParaWert$")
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
Dim h$, ret$

h$ = AuswahlPara$(ind%)
If (Left$(h$, 6) = "<WERT>") Then
    ret$ = Mid$(h$, 7)
Else
    ret$ = ActProgram.DecodParaIndex(Val(h$))
End If

HoleParaWert$ = UCase(ret$)

Call DefErrPop
End Function

Function CheckListArt%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckListArt%")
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
Dim i%, j%, k%, FeldInd%, FeldTyp%, OpInd%, VglInd%, BoolInd%, ZeilenOk%, ret%
Dim lWert&(2)
Dim dWert#(2)
Dim sWert$(2)
Dim DatumWert(1) As Date

ret% = 0

For i% = 0 To 6
    j% = i% * 6
    BoolInd% = HoleParaIndex%(j%)
    FeldInd% = HoleParaIndex%(j% + 1)
    VglInd% = HoleParaIndex%(j% + 2)
    If (BoolInd% > 0) And (FeldInd% > 0) And (VglInd% > 0) Then
        sWert$(0) = HoleParaWert$(j% + 1)
        FeldTyp% = ActProgram.FeldTyp(FeldInd%)

        FeldInd% = HoleParaIndex%(j% + 3)
        sWert$(1) = HoleParaWert$(j% + 3)
        If (FeldInd% = 0) Then
            If (FeldTyp% = 3) And (Len(sWert$(1)) = 6) Then 'Datum
                sWert$(1) = DecodOpDatum(sWert$(1)) ' Format(ActProgram.DatumZahl(sWert$(1)), "0")
            ElseIf (HoleParaIndex%(j% + 1) = 10) Then
                If (Val(sWert$(1)) < 10) Then
                    sWert$(1) = Format(Val(sWert$(1)) * 10, "0")
                End If
            End If
        End If

        OpInd% = HoleParaIndex%(j% + 4)
        If (OpInd% > 0) Then
            sWert$(2) = HoleParaWert$(j% + 5)
        End If
        
        ZeilenOk% = True
        
        If (FeldTyp% = 0) Then
            '0  Text
            k% = Len(sWert$(1))
            If (VglInd% <> PARA_Gleich) Then
                sWert$(0) = Left$(sWert$(0), k%)
            End If
            If (VglInd% = PARA_Kleiner) Then
                ZeilenOk% = (sWert$(0) < sWert$(1))
            ElseIf (VglInd% = PARA_KleinerGleich) Then
                ZeilenOk% = (sWert$(0) <= sWert$(1))
            ElseIf (VglInd% = PARA_Gleich) Then
                ZeilenOk% = (sWert$(0) = sWert$(1))
            ElseIf (VglInd% = PARA_GrösserGleich) Then
                ZeilenOk% = (sWert$(0) >= sWert$(1))
            Else                        '>
                ZeilenOk% = (sWert$(0) > sWert$(1))
            End If
        ElseIf (FeldTyp% = 3) Then
            '3  Datum
'            For k% = 0 To 2
'                lWert&(k%) = xVal(sWert$(k%))
'            Next k%
'
'            If (OpInd% > 0) Then
'                If (OpInd% = PARA_PlusTage) Then
'                    lWert&(1) = OpDateAdd%("D", lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_PlusMonate) Then
'                    lWert&(1) = OpDateAdd%("M", lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_PlusJahre) Then
'                    lWert&(1) = OpDateAdd%("Y", lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_MinusTage) Then
'                    lWert&(1) = OpDateAdd%("D", -lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_MinusMonate) Then
'                    lWert&(1) = OpDateAdd%("M", -lWert&(2), lWert&(1))
'                ElseIf (OpInd% = PARA_MinusJahre) Then
'                    lWert&(1) = OpDateAdd%("Y", -lWert&(2), lWert&(1))
'                End If
'            End If
'
'            If (VglInd% = PARA_Kleiner) Then
'                ZeilenOk% = (lWert&(0) < lWert&(1))
'            ElseIf (VglInd% = PARA_KleinerGleich) Then
'                ZeilenOk% = (lWert&(0) <= lWert&(1))
'            ElseIf (VglInd% = PARA_Gleich) Then
'                ZeilenOk% = (lWert&(0) = lWert&(1))
'            ElseIf (VglInd% = PARA_GrösserGleich) Then
'                ZeilenOk% = (lWert&(0) >= lWert&(1))
'            Else    'PARA_Grösser
'                ZeilenOk% = (lWert&(0) > lWert&(1))
'            End If
        
            If (sWert$(0) = "") Or (sWert$(1) = "") Then
                ZeilenOk% = 0
            Else
                For k% = 0 To 1
                    DatumWert(k%) = sWert$(k%)
                Next k%
    
                If (OpInd% > 0) Then
                    If (OpInd% = PARA_PlusTage) Then
                        DatumWert(1) = DateAdd("d", xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_PlusMonate) Then
                        DatumWert(1) = DateAdd("m", xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_PlusJahre) Then
                        DatumWert(1) = DateAdd("yyyy", xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_MinusTage) Then
                        DatumWert(1) = DateAdd("d", -xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_MinusMonate) Then
                        DatumWert(1) = DateAdd("m", -xVal(sWert$(2)), DatumWert(1))
                    ElseIf (OpInd% = PARA_MinusJahre) Then
                        DatumWert(1) = DateAdd("yyyy", -xVal(sWert$(2)), DatumWert(1))
                    End If
                End If
            
                If (VglInd% = PARA_Kleiner) Then
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) > 0)
                ElseIf (VglInd% = PARA_KleinerGleich) Then
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) >= 0)
                ElseIf (VglInd% = PARA_Gleich) Then
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) = 0)
                ElseIf (VglInd% = PARA_GrösserGleich) Then
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) <= 0)
                Else    'PARA_Grösser
                    ZeilenOk% = (DateDiff("d", DatumWert(0), DatumWert(1)) < 0)
                End If
            End If
        Else
            '1  Preise
            '2  Zahlen
            '4  Hersteller,Lagercode
            '5  Mengen
            For k% = 0 To 2
                dWert#(k%) = xVal(sWert$(k%))
            Next k%
            
            If (OpInd% > 0) Then
                If (OpInd% = PARA_Plus) Then
                    dWert#(1) = dWert#(1) + dWert#(2)
                ElseIf (OpInd% = PARA_Minus) Then
                    dWert#(1) = dWert#(1) - dWert#(2)
                ElseIf (OpInd% = PARA_Mal) Then
                    dWert#(1) = dWert#(1) * dWert#(2)
                Else
                    dWert#(1) = dWert#(1) / dWert#(2)
                End If
            End If
        
            If (VglInd% = PARA_Kleiner) Then
                ZeilenOk% = (dWert#(0) < dWert#(1))
            ElseIf (VglInd% = PARA_KleinerGleich) Then
                ZeilenOk% = (dWert#(0) <= dWert#(1))
            ElseIf (VglInd% = PARA_Gleich) Then
                ZeilenOk% = (dWert#(0) = dWert#(1))
            ElseIf (VglInd% = PARA_GrösserGleich) Then
                ZeilenOk% = (dWert#(0) >= dWert#(1))
            Else    'PARA_Grösser                        '>
                ZeilenOk% = (dWert#(0) > dWert#(1))
            End If
        End If

        If (BoolInd% = PARA_Und) Then
            If (ret%) Then
                ret% = ZeilenOk%
            End If
        ElseIf (BoolInd% = PARA_Oder) Then
            If (ret% = 0) Then
                ret% = ZeilenOk%
            End If
        Else    'PARA_UndNicht
            If (ret%) Then
                ret% = Not (ZeilenOk%)
            End If
        End If
    End If
Next i%

CheckListArt% = ret%

Call DefErrPop
End Function

Function OpDateAdd%(Typ$, add%, iDatum%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpDateAdd%")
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
Dim ret%, m%, Y%, xx%
Dim sDatum$

ret% = iDatum%
If (add% = 0) Or (iDatum% = 0) Then
    OpDateAdd% = ret%
    Call DefErrPop: Exit Function
End If

Select Case UCase$(Typ$)
    Case "D"
        ret% = iDatum% + add%
    
    Case "M"
        sDatum$ = sDate(iDatum%)
        m% = Val(Mid$(sDatum$, 3, 2))
        Y% = Val(Mid$(sDatum$, 5, 2))
        For xx% = Sgn(add%) To add% Step Sgn(add%)
            m% = m% + Sgn(add%)
            If (m% > 12) Then
                m% = 1
                Y% = Y% + 1
                If (Y% > 99) Then
                    Y% = Y% - 100
                End If
            ElseIf (m% < 1) Then
                m% = 12
                Y% = Y% - 1
                If (Y% < 0) Then
                    Y% = Y% + 100
                End If
            End If
        Next xx%
        sDatum$ = Left$(sDatum$, 2) + Right$(Str$(m%), 2) + Right$(Str$(Y%), 2)
        Do
            ret% = iDate(sDatum$)
            If (ret% = 0) Then
                sDatum$ = Right$(Str$(Val(Left$(sDatum$, 2)) - 1), 2) + Mid$(sDatum$, 3)
            End If
        Loop While (ret% = 0)
    
    Case "Y"
        sDatum$ = sDate(iDatum%)
        Y% = Val(Mid$(sDatum$, 5, 2))
        Y% = Y% + add%
        If (Y% > 99) Then
            Y% = Y% - 100
        End If
        If (Y% < 0) Then
            Y% = Y% + 100
        End If
        sDatum$ = Left$(sDatum$, 4) + Right$(Str$(Y%), 2)
        ret% = iDate(sDatum$)
End Select

OpDateAdd% = ret%

Call DefErrPop
End Function

Function OpenCreateMerkzettelDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenCreateMerkzettelDB%")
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
Dim ret%, ErrNumber%, OpenErg%
Dim DBname$

ret% = True

DBname$ = Merkzettel.DateiName
On Error Resume Next
Err.Clear
Set MerkzettelDB = OpenDatabase(DBname$, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    Call MsgBox("Problem: Merkzettel nicht bereit!")
    OpenCreateMerkzettelDB% = False
    Call DefErrPop: Exit Function
End If
On Error GoTo DefErr

OpenErg% = Merkzettel.OpenDatenbank("", False, False, MerkzettelDB)
Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
Set MerkzettelParaRec = MerkzettelDB.OpenRecordset("Parameter", dbOpenTable)
MerkzettelParaRec.Index = "Name"

OpenCreateMerkzettelDB% = ret%

Call DefErrPop
End Function

'Function OpenCreateWawiDB%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("OpenCreateWawiDB%")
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
'Dim ret%, ErrNumber%, OpenErg%
'Dim DBname$
'
'ret% = True
'
'DBname$ = "wawidat.mdb"
'On Error Resume Next
'Err.Clear
'Set WawiDB = OpenDatabase(DBname$, False, False)
'ErrNumber% = Err.Number
'On Error GoTo DefErr
'If (ErrNumber% > 0) Then
'    Call MsgBox("Problem: WAWI-DB nicht bereit!")
'    OpenCreateWawiDB% = False
'    Call DefErrPop: Exit Function
'End If
'On Error GoTo DefErr
'
''Set WawiDB = WawiMdb.OpenDatenbank(WAWI_DB, False, False)
'Set WawiRec = WawiDB.OpenRecordset("WawiDat", dbOpenTable)
'WawiRec.LockEdits = True
'Set WawiParaRec = WawiDB.OpenRecordset("Parameter", dbOpenTable)
'WawiParaRec.Index = "Name"
'
'OpenCreateWawiDB% = ret%
'
'Call DefErrPop
'End Function

Sub WawiAddNew(wRec As Recordset)
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("WawiAddNew")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:

If (Err) Then
  If LockTime = 0 Then LockTime = DateAdd("s", 20, Now)
  If LockTime > Now Then
    'Sleep (1)
    Resume
  End If
End If

Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

wRec.AddNew

Call DefErrPop
End Sub

Sub WawiEdit(wRec As Recordset)
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("WawiEdit")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:

If (Err) Then
  If LockTime = 0 Then LockTime = DateAdd("s", 20, Now)
  If LockTime > Now Then
    'Sleep (1)
    Resume
  End If
End If

Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

wRec.Edit

Call DefErrPop
End Sub

Sub WawiUpdate(wRec As Recordset)
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("WawiUpdate")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:

If (Err) Then
  If LockTime = 0 Then LockTime = DateAdd("s", 20, Now)
  If LockTime > Now Then
    'Sleep (1)
    Resume
  End If
End If

Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

wRec.Update

Call DefErrPop
End Sub

Function CalcLaufNr&(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CalcLaufNr&")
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
Static iLaufNr%

If (iLaufNr% = 0) Then
    iLaufNr% = Val(Right$(Format(Day(Date), "00"), 1) + Right$(Format(Now, "HHMMSS"), 2))
End If

iLaufNr% = iLaufNr% + 1
If (iLaufNr% > 999) Then
    iLaufNr% = 1
End If

CalcLaufNr& = Val(Format(iLaufNr%, "000") + Left$(pzn$, 6))

Call DefErrPop
End Function

Sub NeuerRetourenDS(pzn$, ActWu$, RetourenZusatz$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NeuerRetourenDS")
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
Dim i%, j%, km%, bkMax%, erg%, x1%, xheute%, ind%, Asatz%, Ssatz%
Dim Aep#, avp#
Dim txt$, xpzn$, AbCode$, wg$, x$, h$
Dim PreisFaktor

Asatz% = 0
FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
If (FabsErrf% = 0) Then
    Asatz% = CInt(FabsRecno&)
    ast.GetRecord (FabsRecno& + 1)
End If

Ssatz% = 0
FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
If (FabsErrf% = 0) Then
    Ssatz% = CInt(FabsRecno&)
    ass.GetRecord (FabsRecno& + 1)
End If

txt$ = ast.kurz + ast.meng + ast.meh

wg$ = Left$(ast.wg, 1)
AbCode$ = Mid$(" AX", InStr("A ", ast.abl) + 1, 1)

Aep# = ast.Aep
avp# = ast.avp

If (para.Land = "A") And (wg$ = "3") Then
    Mid$(txt$, 29, 5) = ast.herst
    If (Val(ast.herst) <> 0) And (Val(ast.meng) <> 0) Then
        PreisFaktor = Val(ast.herst) / Val(ast.meng)
        Aep# = Aep# * PreisFaktor
        avp# = avp# * PreisFaktor
    End If
End If


x$ = txt$
x$ = LTrim$(x$)
x$ = RTrim$(x$)
If (pzn$ = "9999999") Then
    For i% = 1 To Len(x$)
        Mid$(x$, i%, 1) = UCase$(Mid$(x$, i%, 1))
    Next i%
End If
txt$ = Left$(x$ + Space$(35), 35)


km% = 0

Call WawiAddNew(WawiRec)  'WawiRec.AddNew

WawiRec!pzn = pzn$
WawiRec!txt = txt$

WawiRec!Lief = 0
If (Ssatz% > 0) Then
    If (ass.Lief > 0) Then
        WawiRec!Lief = ass.Lief
    End If
End If

WawiRec!Asatz = Asatz%
WawiRec!Ssatz = Ssatz%
WawiRec!best = " "
WawiRec!Aep = Aep#
WawiRec!abl = AbCode$
WawiRec!wg = wg$
WawiRec!avp = avp#
WawiRec!km = km%
WawiRec!absage = 0
WawiRec!angebot = 0
WawiRec!auto = Chr$(0)

WawiRec!alt = Chr$(0)
If (Ssatz% > 0) Then
    x1% = ass.lld
    h$ = Format(Now, "DDMMYY")
    xheute% = iDate(h$)
    If ((x1% + para.MonNBest) < xheute%) Then WawiRec!alt = "?"
End If


WawiRec!nnart = 0
WawiRec!NNAEP = 0#
WawiRec!besorger = " "
WawiRec!AbholNr = 0

WawiRec!aktivlief = 0
WawiRec!aktivind = 0

WawiRec!beklaufnr = CalcLaufNr&(WawiRec!pzn)
'AnzeigeLaufNr& = WawiRec!beklaufnr


WawiRec!zugeordnet = "N"    'Chr$(0)
WawiRec!zukontrollieren = Chr$(0)
WawiRec!fixiert = Chr$(0)
WawiRec!DirektTyp = 0

For j% = 0 To 5
    WawiRec.Fields("ActKontrolle" + CStr(j%)) = 111
Next j%
WawiRec!actzuordnung = 111
WawiRec!poslag = 0

WawiRec!herst = ast.herst

WawiRec!loesch = 0
WawiRec!Status = 1

WawiRec!IstAltLast = 0
WawiRec!WuStatus = 0
WawiRec!LmStatus = 0
WawiRec!RmStatus = 0
WawiRec!LmAnzGebucht = 0
WawiRec!RmAnzGebucht = 0

WawiRec!IstSchwellArtikel = 0
WawiRec!OrgZeit = 0

WawiRec!zr = -123.45!

WawiRec!ArtikelKz = 0
WawiRec!ArtikelKz2 = 0

If (ActWu$ <> "") Then
    WawiRec!Lief = Asc(Left$(ActWu$, 1))
    WawiRec!WuBestDatum = Mid$(ActWu$, 2, 6)
    WawiRec!WuBestZeit = MKI(Mid$(ActWu$, 8, 4))

    WawiRec!Status = 2

    WawiRec!WuAEP = WawiRec!Aep

    WawiRec!WuStat = "J"

    WawiRec!WuAm = 0
    WawiRec!WuAblDatum = Space$(6)
    WawiRec!WuLa = 0     'mm%    ????
    WawiRec!WuAVP = WawiRec!avp
    WawiRec!WuBelegDatum = 0
    WawiRec!WuBeleg = Space$(10)
    WawiRec!WuRetMenge = 0
    WawiRec!WuNNaepOk = 0
    WawiRec!WuNNart = 0
    WawiRec!WuNNAep = 0
    WawiRec!WuText = Space$(WawiRec.Fields("WuText").Size)
    WawiRec!WuText = Space$(Len(WawiRec!WuText))
    WawiRec!WuNeuLm = 0
    WawiRec!WuNeuRm = 0
    WawiRec!WuNeuZiel = 0

    WawiRec!aktivlief = 0
    WawiRec!aktivind = 0

    ind% = InStr(RetourenZusatz$, "@")
    h$ = Left$(RetourenZusatz$, ind% - 1)
    RetourenZusatz$ = Mid$(RetourenZusatz$, ind% + 1)
    WawiRec!WuBeleg = h$

    ind% = InStr(RetourenZusatz$, "@")
    h$ = Left$(RetourenZusatz$, ind% - 1)
    RetourenZusatz$ = Mid$(RetourenZusatz$, ind% + 1)
    WawiRec!WuBelegDatum = iDate(h$)

    ind% = InStr(RetourenZusatz$, "@")
    h$ = Left$(RetourenZusatz$, ind% - 1)
    RetourenZusatz$ = Mid$(RetourenZusatz$, ind% + 1)
    WawiRec!bm = 0
    WawiRec!nm = 0
    WawiRec!WuNeuLm = -Val(h$)
    WawiRec!WuNeuRm = -Val(h$)

    WawiRec!WuBm = 0
    WawiRec!WuNm = 0
    WawiRec!WuRm = Val(h$)
    WawiRec!WuLm = Val(h$)

    ind% = InStr(RetourenZusatz$, "@")
    h$ = Left$(RetourenZusatz$, ind% - 1)
    RetourenZusatz$ = Mid$(RetourenZusatz$, ind% + 1)
    If (Trim$(h$) <> "") Then WawiRec!WuAblDatum = "01" + h$
    WawiRec!WuAEP = xVal(RetourenZusatz$)

    WawiRec!WuAm = 10

    WawiRec!IstAltLast = 1
End If

Call WawiUpdate(WawiRec)  'WawiRec.Update

Call DefErrPop
End Sub

Sub EinlesenLieferanten()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EinlesenLieferanten")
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
Dim i%, j%, h$

With frmAction.lstSortierung
    .Clear
    j% = 0
    For i% = 1 To lif.AnzRec
        Call lif.GetRecord(i% + 1)
        h$ = lif.kurz
        h$ = Trim$(h$)
        If (h$ <> "") Then
            If (Asc(Left$(h$, 1)) >= 32) Then
                h$ = h$ + " (" + Mid$(Str$(i%), 2) + ")"
                .AddItem h$
                If (i% <= 10) Then
                    LiefNamen$(j%) = h$
                    j% = j% + 1
                End If
            End If
        End If
    Next i%
    
    LiefNamen$(j%) = String$(50, "-")
    j% = j% + 1
    For i% = 0 To (.ListCount - 1)
        .ListIndex = i%
        LiefNamen$(j%) = RTrim$(.text)
        j% = j% + 1
    Next i%
    AnzLiefNamen = j%
End With

Call DefErrPop
End Sub

Function DecodOpDatum$(sDatum$, Optional AuchZukunft% = False)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DecodOpDatum$")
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
Dim i%, x%, dd%, mm%, yy%, ok%
Dim ret$, xDatum$

ret$ = ""

xDatum$ = sDatum$

ok% = 0
If (Len(xDatum$) = 6) Then
    If (Trim(xDatum$) <> "") Then
        Do
            x% = InStr(xDatum$, " ")
            If (x% > 0) Then
                Mid$(xDatum$, x%, 1) = "0"
            Else
                Exit Do
            End If
        Loop
        
        ok% = True
        For i% = 1 To 6
            If (InStr("0123456789", Mid$(xDatum$, i%, 1)) = 0) Then
                ok% = 0
                Exit For
            End If
        Next i%
        
        If (ok%) Then
            dd% = Val(Mid$(xDatum$, 1, 2))
            mm% = Val(Mid$(xDatum$, 3, 2))
            yy% = 2000 + Val(Mid$(xDatum$, 5, 2))
            If (AuchZukunft% = 0) And (yy% > Year(Now)) Then
                yy% = yy% - 100
            End If
            xDatum$ = Format(dd%, "00") + "." + Format(mm%, "00") + "." + Format(yy%, "0000")
            
            If (IsDate(xDatum$)) Then
                ret$ = xDatum$
            End If
        End If
    End If
End If

DecodOpDatum$ = ret$

Call DefErrPop
End Function

Function MyRecordCount&(sDB As Database, sTabelle$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MyRecordCount&")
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
Dim ret&
Dim sRec As Recordset

ret& = 0
Set sRec = sDB.OpenRecordset("SELECT COUNT(*) AS Anz FROM " + sTabelle$)
If (sRec.RecordCount > 0) Then
    ret& = sRec!anz
End If

MyRecordCount& = ret&

Call DefErrPop
End Function

Function FileExist%(sDatei$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MakeMdbStr$")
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
Dim SearchHandle&
Dim FindDataRec As WIN32_FIND_DATA

SearchHandle& = FindFirstFile(sDatei$, FindDataRec)
FileExist% = (SearchHandle& <> INVALID_HANDLE_VALUE)

Call DefErrPop
End Function

Function CheckSonderPreis#(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckSonderPreis#")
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
Dim ret#, ok%

ret# = 0

If (SonderPrOk) Then
    SQLStr$ = "SELECT * FROM SonderPreise WHERE PZN = '" + pzn$ + "'"
    Set SonderPrRec = SonderPrDB.OpenRecordset(SQLStr$)
    If (SonderPrRec.EOF = False) Then
        ok% = Not (SonderPrRec!Gelöscht) And (SonderPrRec!SonderPreis > 0#)
        If (ok%) Then
            ok% = (DateValue(SonderPrRec!GültigAb) <= DateValue(Now)) Or (DateValue(SonderPrRec!GültigAb) = DateValue("1.1.2000"))
        End If
        If (ok%) Then
            ok% = (DateValue(SonderPrRec!GültigBis) >= DateValue(Now) Or DateValue(SonderPrRec!GültigBis) = DateValue("1.1.2000"))
        End If
        If (ok%) Then
            ret# = SonderPrRec!SonderPreis / 100#
        End If
    End If
End If

CheckSonderPreis# = ret#

Call DefErrPop
End Function

Function OpenCreatePoolDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenCreatePoolDB%")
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
Dim Td As TableDef
Dim Idx As Index
Dim Fld As Field
Dim IxFld As Field
Dim i%, ret%, dummy%, DbNeu%, DOS_SONDERPR%, iDat%
Dim dPreis#
Dim h$

ret% = True

On Error Resume Next
Err.Clear
Set PoolDB = OpenDatabase(POOL_DB, False, False)
If Err.Number <> 0 Then
    On Error GoTo DefErr
    If Dir(POOL_DB) <> "" Then Kill POOL_DB
    Set PoolDB = CreateDatabase(POOL_DB, dbLangGeneral)
    
    'Tabelle ArtPool
    Set Td = PoolDB.CreateTableDef("ArtPool")
    
    Set Fld = Td.CreateField("Pzn", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 7
    Td.Fields.Append Fld
    
    ' Indizes für ArtPool
    Set Idx = Td.CreateIndex()
    Idx.Name = "Unique"
    Idx.Primary = True
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Pzn")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx
    
    PoolDB.TableDefs.Append Td
    
    PoolDB.Close
    Set PoolDB = OpenDatabase(POOL_DB, False, False)
End If
Set PoolRec = PoolDB.OpenRecordset("ArtPool", dbOpenTable)
 
On Error GoTo DefErr

OpenCreatePoolDB% = ret%

Call DefErrPop
End Function


