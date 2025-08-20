Attribute VB_Name = "modWinStat"
'1.0.1 07-01-23 Aufschlagstabelle: Aufschlag jetzt double

Option Explicit

Public Const WINWAWI_INI = "\USER\WINWAWI.INI"

Public TaxeDB As Database
Public TaxeRec As Recordset
Public TaxeOk%

'Public AutIdemDB As Database
'Public AutIdemRec As Recordset
'Public AutIdemOk%

Public FabsErrf%
Public FabsRecno&

'Public DruckSeite%
Public UserSection$

Public ast As clsStamm
Public ass As clsStatistik
Public taxe As clsTaxe
Public lif As clsLieferanten
'Public lifzus As clsLiefZusatz
'Public BESORGT As clsBesorgt
'Public arttext As clsArttext
'Public lieftext As clsLieftext
Public para As clsOpPara
Public wpara As clsWinPara
'Public rabtab As clsRabattTabellen

'Public ww As clsWawiDat
Public nnek As clsNNEK

'Public kund As clsKunden
'Public kundzus As clsKundZusatz
'Public kundText As clsKundText
'Public kundBezug As clsKunBezug
'Public kundVorlage As clsKundVorlagen

'Public fSamm As clsFaktSamm
'Public fIdx As clsFaktIdx

Public INI_DATEI As String

Public StammdatenPzn$
'Public StammdatenModus%
'Public StammdatenStart$
'Public StammdatenWert#
Public StammdatenEdit%

'Public AnzDruckSpalten%
'Public DruckSpalte() As DruckSpalteStruct
'Public DruckFontSize%
'Public AktDruckModus%
'
'Public DruckTyp%

Public SQLStr$

Public LiefNamen$(250)
Public AnzLiefNamen%

Public Asatz&, Ssatz&, Tsatz&, Nsatz&

Public BezugTitel$, BezugKopfTxt$

Public KeinRowColChange%

'Public Rowa%
'Public RowaLac$, RowaLacKuehl$

Private Const DefErrModul = "WinStat.bas"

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

'If (App.PrevInstance) Then End

'ChDrive "P"
'ChDrive "C"

StammdatenPzn$ = ""

Uebergabe$ = Trim(Command$)
'Uebergabe$ = "7402210 1"
If (Uebergabe$ <> "") Then
    Uebergabe$ = Uebergabe$ + " "
    ind% = InStr(Uebergabe$, " ")
    StammdatenPzn$ = Left$(Uebergabe$, ind% - 1)
    Uebergabe$ = Trim(Mid$(Uebergabe$, ind% + 1))
    StammdatenEdit% = (Uebergabe$ <> "")
Else
    End
End If

If (Dir$("fistam.dat") = "") Then ChDir "\user"
INI_DATEI = CurDir + "\winop.ini"


Set para = New clsOpPara
Call para.HoleFirmenStamm
Call para.AuslesenPdatei
Call para.EinlesenPersonal
Call para.HoleRezGeb


Set ast = New clsStamm
Set ass = New clsStatistik
Set taxe = New clsTaxe
Set lif = New clsLieferanten
'Set lifzus = New clsLiefZusatz
'Set BESORGT = New clsBesorgt
'Set arttext = New clsArttext
'Set lieftext = New clsLieftext
Set wpara = New clsWinPara
'Set rabtab = New clsRabattTabellen

'Set ww = New clsWawiDat
Set nnek = New clsNNEK

UserSection$ = "Computer" + Format(Val(para.User))

Call wpara.HoleGlobalIniWerte(UserSection$, INI_DATEI, "WinArt")
Call wpara.HoleWindowsParameter

'Call CheckRowa

ast.OpenDatei
ass.OpenDatei

TaxeOk% = False
        
erg% = 0
h$ = para.TaxeLw + ":\taxe\taxe.mdb"
Set TaxeDB = taxe.OpenDatenbank(h$, False, True)

TaxeOk% = True
Set TaxeRec = TaxeDB.OpenRecordset("Taxe", dbOpenTable)

'AutIdemOk% = 0
'If (para.Land = "D") Then
'    h$ = para.TaxeLw + ":\taxe\autidem.mdb"
'    If (Dir$(h$) <> "") Then
'        AutIdemOk% = True
'        Set AutIdemDB = OpenDatabase(h$, False, True)
''        Set AutIdemRec = AutIdemDB.OpenRecordset("PznIndik", dbOpenTable)
'    End If
'End If
    
lif.OpenDatei
'lifzus.OpenDatei

'arttext.OpenDatei
'lieftext.OpenDatei
'BESORGT.OpenDatei

'ww.OpenDatei
nnek.OpenDatei


frmWinStat.Show

Call Programmende

Call DefErrPop
End Sub

Sub Programmende()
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
Dim l&
Dim h$

wpara.ExitEndSub

TaxeDB.Close

'If (AutIdemOk%) Then
'    AutIdemDB.Close
'End If

ast.CloseDatei
ass.CloseDatei
lif.CloseDatei
'lifzus.CloseDatei
'BESORGT.CloseDatei
'arttext.CloseDatei
'lieftext.CloseDatei

'ww.CloseDatei
nnek.CloseDatei


ast.FreeClass
ass.FreeClass
lif.FreeClass
'lifzus.FreeClass
'BESORGT.FreeClass
'arttext.FreeClass
'lieftext.FreeClass
'rabtab.FreeClass

'ww.FreeClass
nnek.FreeClass

Set ast = Nothing
Set ass = Nothing
Set taxe = Nothing
Set lif = Nothing
'Set lifzus = Nothing
'Set BESORGT = Nothing
'Set arttext = Nothing
'Set lieftext = Nothing
Set para = Nothing
Set wpara = Nothing
'Set rabtab = Nothing

'Set ww = Nothing
Set nnek = Nothing

'End

Call DefErrPop
End Sub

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
'For j% = 12 To 5 Step -1
'    Printer.ScaleMode = vbTwips
'    Printer.Font.Name = "Arial"
'    Printer.Font.Size = 18  'nötig wegen Canon-BJ; sonst ab 2.Ausdruck falsch
'    Printer.Font.Size = j%
'
'    DruckSpalte(0).StartX = 0
'    For i% = 0 To (AnzDruckSpalten% - 1)
'        If (i% = 0) Then
'            DruckSpalte(0).StartX = 0
'        Else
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
'If (ZentrierX%) Then
'    zentr% = (Printer.ScaleWidth - GesBreite&) / 2
'    For i% = 0 To (AnzDruckSpalten% - 1)
'        DruckSpalte(i%).StartX = DruckSpalte(i%).StartX + zentr%
'    Next i%
'End If
'
'Call DefErrPop
'End Sub
'
'Sub DruckKopf(Optional Header$ = "Kundendaten")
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
'Dim l&, he&, i%, pos%, x%, y%, GesBreite&
'Dim h$, heute$, SeitenNr$
'
'heute$ = Format(Day(Date), "00") + "-"
'heute$ = heute$ + Format(Month(Date), "00") + "-"
'heute$ = heute$ + Format(Year(Date), "0000")
'
'With Printer
'    .Font.Size = 14
'    l& = .TextWidth(Header$)
'    .CurrentX = (.ScaleWidth - l&) / 2
'    .CurrentY = 60
'    Printer.Print Header$;
'
'    .Font.Size = 12
''    .Font.Size = DruckFontSize% + 2
'
'    l& = .TextWidth(heute$)
'    .CurrentX = .ScaleWidth - l& - 150
'    Printer.Print heute$
'
'    DruckSeite% = DruckSeite% + 1
'
'    Printer.Print
'    Printer.Print
'    .Font.Size = DruckFontSize%
'
'    For i% = 0 To (AnzDruckSpalten% - 1)
'        h$ = RTrim(DruckSpalte(i%).Titel)
'        If (DruckSpalte(i%).Ausrichtung = "L") Then
'            x% = DruckSpalte(i%).StartX
'        ElseIf (DruckSpalte(i%).Ausrichtung = "Z") Then
'            x% = DruckSpalte(i%).StartX + (DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)) / 2
'        Else
'            x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
'        End If
'        .CurrentX = x%
'        Printer.Print h$;
'    Next i%
'
'    Printer.Print " "
'
'    y% = Printer.CurrentY
'    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
'    Printer.Line (DruckSpalte(0).StartX, y%)-(GesBreite&, y%)
'
'    y% = Printer.CurrentY
'    Printer.CurrentY = y% + 60
'End With
'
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
'    .Font.Size = 12
'    l& = .TextWidth(para.Fistam(0))
'    h& = .TextHeight("A")
'
'    .CurrentX = 0
'    .CurrentY = .ScaleHeight - 2 * h& - 90
'    y% = .CurrentY
'
''    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
''    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)
'
'    Printer.Line (0, y%)-(.ScaleWidth, y% + 15)
'
'    .CurrentX = 0
'    .CurrentY = .CurrentY + 45
'    Printer.Print para.Fistam(0)
'    .CurrentX = 0
'    Printer.Print para.Fistam(1);
'
'    s$ = "Seite " + Str$(DruckSeite%)
'    l& = .TextWidth(s$)
'    .CurrentX = .ScaleWidth - l& - 150
'    Printer.Print s$;
'
'    If (NewPage% = True) Then .NewPage
'End With
'Call DefErrPop
'End Sub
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

'Sub StartAnimation(hForm As Object, Optional text$ = "Aufgabe wird bearbeitet ...")
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("StartAnimation")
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
'With hForm
'    .MousePointer = vbHourglass
'    .aniAnimation.Open "findfile.avi"
'    .lblAnimation.Caption = text$
'    .picAnimationBack.Left = (.ScaleWidth - .picAnimationBack.Width) / 2
'    .picAnimationBack.Top = (.ScaleHeight - .picAnimationBack.Height) / 2
''    .picAnimationBack.Left = .Left + (.ScaleWidth - .picAnimationBack.Width) / 2
''    .picAnimationBack.Top = .Top + (.ScaleHeight - .picAnimationBack.Height) / 2
'    .picAnimationBack.Visible = True
'    .aniAnimation.Play
'    .Refresh
'End With
'
'Call DefErrPop
'End Sub
'
'Sub StopAnimation(hForm As Object)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("StopAnimation")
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
'With hForm
'    .aniAnimation.Stop
'    .picAnimationBack.Visible = False
'    .MousePointer = vbDefault
'End With
'
'Call DefErrPop
'End Sub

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
End If

If (Err = 0) Then
    FileOpen% = Handle%
Else
    Call MsgBox("Fehler" + Str$(Err) + " beim Öffnen von " + fName$ + vbCr + Err.Description, vbCritical, "FileOpen")
'    Call ProgrammEnde
End If

End Function

Function CheckEan$(xEAN$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckEan$")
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
Dim ret$

ret$ = Trim(xEAN$)
If (InStr(ret$, "\") > 0) Or (InStr(ret$, Chr$(0)) > 0) Then
    ret$ = ""
End If
CheckEan$ = Right$(Space$(13) + ret$, 13)

Call DefErrPop
End Function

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

With frmWinStat.lstSortierung
    .Clear
    For i% = 1 To lif.AnzRec
        Call lif.GetRecord(i% + 1)
        h$ = lif.kurz
        h$ = Trim$(h$)
        If (h$ <> "") Then
            If (Asc(Left$(h$, 1)) >= 32) Then
                h$ = h$ + " (" + Mid$(Str$(i%), 2) + ")"
                .AddItem h$
            End If
        End If
    Next i%
    
    LiefNamen$(0) = ""
    j% = 1
    For i% = 0 To (.ListCount - 1)
        .ListIndex = i%
        LiefNamen$(j%) = RTrim$(.Text)
        j% = j% + 1
    Next i%
    AnzLiefNamen% = j%
End With

Call DefErrPop
End Sub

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
Dim ret$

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
        
MachNormGroesse$ = ret$

Call DefErrPop
End Function

Function IstKalkulierbar%(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IstKalkulierbar%")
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
Dim Aufschlag%, wg%, ret%
Dim SQLStr$, sAbgabe$

ret% = True

If (para.Land = "A") Then
    If (pzn$ <> "9999999") Then
        ret% = False
        FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            ast.GetRecord (FabsRecno& + 1)
        Else
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
            Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            If (TaxeRec.EOF = False) Then
                FabsErrf = 0
                Call Taxe2ast(pzn$)
            End If
        End If

        If (FabsErrf% = 0) Then
            wg% = Val(ast.wg1)
            Aufschlag% = Val(ast.ka)
            
            If (wg% <> 1) And (wg% <> 2) And (wg% <> 5) Then ret% = True
            If (InStr(ast.kasz, "P") <> 0) Then ret% = True
            If (Aufschlag% = 9) Then ret% = True
            If (ast.Aep = 0) Or (ast.avp = 0) Then ret% = True
        End If
    End If
    ret% = True 'Zwischenlösung
ElseIf (pzn$ <> "9999999") Then
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    If (TaxeRec.EOF = False) Then
'        If (InStr("23", Chr$(TaxeRec!AbgabeBest)) = 0) And (TaxeRec!EK > 0) And (TaxeRec!VK > 0) Then ret% = False
        sAbgabe$ = "023478"
        If (InStr(sAbgabe$, Format(TaxeRec!AbgabeBest, "0")) = 0) And (TaxeRec!Ek > 0) And (TaxeRec!VK > 0) Then
            ret% = False
        End If
    End If
End If
 
IstKalkulierbar% = ret%

Call DefErrPop
End Function

'Sub DruckBezugKopf(Optional MitHeader% = True)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DruckBezugKopf")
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
'    l& = .TextWidth(BezugTitel$)
'    .CurrentX = (.ScaleWidth - l&) / 2
'    .CurrentY = 60
'    Printer.Print BezugTitel$;
'
'    .Font.Size = DruckFontSize% + 2
'
'    l& = .TextWidth(heute$)
'    .CurrentX = .ScaleWidth - l& - 150
'    Printer.Print heute$
'
'    .CurrentY = .CurrentY + 150
'
'    l& = .TextWidth(BezugKopfTxt$)
'    .CurrentX = (.ScaleWidth - l&) / 2
'    Printer.Print BezugKopfTxt
'
'    .CurrentY = .CurrentY + 400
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

'Function PosArtikel%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("PosArtikel%")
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
'
'ret% = False
''If (InStr("AF", ass.pp) > 0) Then ret% = True
'If (InStr("AFP123", ass.pp) > 0) Then ret% = True
'If (InStr(para.PosAktivWG, Left$(ast.wg, 1)) > 0) Then ret% = True
'
'PosArtikel% = ret%
'
'Call DefErrPop
'End Function

'Sub CheckRowa()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("CheckRowa")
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
'Dim l&
'Dim h$
'
'h$ = Space$(100)
'l& = GetPrivateProfileString("Allgemein", "ROWA", h$, h$, 101, CurDir$ + "\dp.ini")
'h$ = Trim$(Left$(h$, l&))
'Rowa% = (h$ <> "")
'
'If (Rowa%) Then
'    h$ = Space$(100)
'    l& = GetPrivateProfileString("Lagercodes", "LagerRowa", h$, h$, 101, CurDir$ + "\komisys.ini")
'    h$ = Trim$(Left$(h$, l&))
'    RowaLac$ = Left$(h$, 1)
'
'    h$ = Space$(100)
'    l& = GetPrivateProfileString("Lagercodes", "LagerRowaKuehl", h$, h$, 101, CurDir$ + "\komisys.ini")
'    h$ = Trim$(Left$(h$, l&))
'    RowaLacKuehl$ = Left$(h$, 1)
'End If
'
'Call DefErrPop
'End Sub
