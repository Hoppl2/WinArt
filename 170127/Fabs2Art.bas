Attribute VB_Name = "modFabs2Art"
'1.0.01 130130  Einbau Parameter NNEK

Declare Function OemToChar Lib "user32" Alias "OemToCharA" (ByVal lpszSrc As String, ByVal lpszDst As String) As Long
Declare Function CharToOem Lib "user32" Alias "CharToOemA" (ByVal lpszSrc As String, ByVal lpszDst As String) As Long

Option Explicit

Public FabsErrf%
Public FabsRecno&

Public DruckSeite%
Public UserSection$
Public ActBenutzer%

Public ast As clsStamm
Public ass As clsStatistik
Public arttext As clsArttext
Public nnek As clsNNEK
Public para As clsOpPara
Public wpara As clsWinPara
Public artstat As clsArtStatistik

Public sqlop As clsSqlTools

Public lif As clsLieferanten
Public lifzus As clsLiefZusatz
Public lieftext As clsLieftext
Public Lieferanten As clsLieferantenDB
'Public LieferantenDB As Database
'Public LieferantenConn As New ADODB.Connection
'Public LieferantenComm As New ADODB.Command
Public LieferantenRec As New ADODB.Recordset
Public LieferantenzusatzRec As New ADODB.Recordset
Public AusnahmenRec As New ADODB.Recordset
Public RabattTabelleRec As New ADODB.Recordset
Public BmEkTabelleRec As New ADODB.Recordset
Public LieferantenDbOk%
    
Public taxeAdoDB As clsTaxeAdoDB
Public TaxeRec As New ADODB.Recordset
Public TaxeAdoDBok%

Public Artikel As clsArtikelDB
'Public ArtikelConn As New ADODB.Connection
'Public ArtikelComm As New ADODB.Command
Public ArtikelAdoRec As New ADODB.Recordset
Public ArtikelInfoRec As New ADODB.Recordset
Public AbgabenRec As New ADODB.Recordset
Public LieferungenRec As New ADODB.Recordset
Public SonderPrAdoRec As New ADODB.Recordset
'Public MerkzettelRec As New adodb.Recordset
'Public LieferantenzusatzRec As New ADODB.Recordset
'Public AusnahmenRec As New ADODB.Recordset
'Public RabattTabelleRec As New ADODB.Recordset
'Public BmEkTabelleRec As New ADODB.Recordset
Public ArtikelDbOk%
    
Public hTaxe As clsHilfsTaxe
Public Hilfstaxe As clsHilfstaxeDB
Public HilfstaxeRec As New ADODB.Recordset

Public MatchArt As clsMatchArtikelADO
Public MatchHilfsTaxe As clsMatchHilfsTaxeADO

Public Merkzettel As clsMerkzettel
Public MerkzettelDB As Database
Public MerkzettelDAORec As Recordset
Public MerkzettelParaRec As Recordset

Public SQLStr$
Public lRecs&

Public OrgFontName$
Public ArtikelKonvAbbruch%

Private Const DefErrModul = "Fabs2Art.bas"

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

If (Dir$("fistam.dat") = "") Then ChDir "\user"

Set para = New clsOpPara
Set wpara = New clsWinPara
'Load frmEndeDll
Call wpara.HoleWindowsParameter


'If (SqlInit = 0) Then
'    End
'End If
Set sqlop = New clsSqlTools
If (sqlop.SqlInit = 0) Then
    End
End If

Call para.HoleFirmenStamm
If (InStr(para.Benutz, "@@@@@") > 0) Then
    Err.Raise 429
    End
End If

Call para.AuslesenPdatei
'Call para.EinlesenPersonal
'Call para.HoleRezGeb

ActBenutzer% = HoleActBenutzer%

Set ast = New clsStamm
Set ass = New clsStatistik
Set arttext = New clsArttext
Set nnek = New clsNNEK
Set Artikel = New clsArtikelDB
Set artstat = New clsArtStatistik
Set taxeAdoDB = New clsTaxeAdoDB
Set hTaxe = New clsHilfsTaxe
Set Hilfstaxe = New clsHilfstaxeDB
Set Merkzettel = New clsMerkzettel
Set lif = New clsLieferanten
Set lifzus = New clsLiefZusatz
Set Lieferanten = New clsLieferantenDB

'UserSection$ = "Computer" + Format(Val(para.user) Mod 10)
UserSection$ = "Computer" + Format(Val(para.User))

'Call wpara.HoleWindowsParameter
'Call wpara.HoleGlobalIniWerte(UserSection$, INI_DATEI, "WinPfleg")

TaxeAdoDBok = 0
If (taxeAdoDB.DBvorhanden) Then
    TaxeAdoDBok = taxeAdoDB.OpenDB
End If
If (TaxeAdoDBok = 0) Then
    End
End If

'ast.OpenDatei
'ass.OpenDatei
'arttext.OpenDatei
'nnek.OpenDatei
'erg% = OpenCreateMerkzettelDB%
ArtikelDbOk = 0
If (Artikel.DBvorhanden) Then
    If (UCase(Command) = "NNEK") Then
        s$ = "Sollen die DOS-NNEK-Daten eingespielt werden?" + vbCrLf + vbCrLf
        If (MessageBox(s$, vbYesNo Or vbCritical Or vbDefaultButton2) = vbNo) Then
            End
        End If
    ElseIf (Trim(Command) = "") Then
        s$ = "Sollen die SQL-Artikeldaten aus den DOS-FABS-Dateien ergänzt werden (NNEK,Merkzettel,Sonderpreise, Infotexte,Hilfstaxe; also alles ausser den Lagerartikeln, Abgaben und den letzten 5 Lieferungen?" + vbCrLf + vbCrLf
        If (MessageBox(s$, vbYesNo Or vbCritical Or vbDefaultButton2) = vbNo) Then
            End
        End If
    End If

    ArtikelDbOk = Artikel.OpenDB
    If (ArtikelDbOk) Then
        ArtikelDbOk = Hilfstaxe.OpenDB
    End If
End If
If (ArtikelDbOk% = 0) Then
    End
End If

LieferantenDbOk = 0
If (Lieferanten.DBvorhanden) Then
    LieferantenDbOk = Lieferanten.OpenDB
End If
If (LieferantenDbOk% = 0) Then
    End
End If

erg% = 0

'TaxeAdoDBok = 0
'If (taxeAdoDB.DBvorhanden) Then
'    TaxeAdoDBok = taxeAdoDB.OpenDB
'End If
'If (TaxeAdoDBok = 0) Then
'    End
'End If

Call Fabs2Art

Call ProgrammEnde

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

'Unload frmEndeDll

wpara.ExitEndSub

taxeAdoDB.CloseDB
    
Lieferanten.CloseDB

If (ArtikelDbOk%) Then
    Artikel.CloseDB
    Hilfstaxe.CloseDB
End If

ast.FreeClass
ass.FreeClass
arttext.FreeClass
nnek.FreeClass

Set ast = Nothing
Set ass = Nothing
Set arttext = Nothing
Set nnek = Nothing
Set para = Nothing
Set wpara = Nothing
Set artstat = Nothing

'Call frmAction.frmActionUnload
End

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
    Call MessageBox("Fehler" + Str$(Err) + " beim Öffnen von " + fName$ + vbCr + Err.Description, vbCritical, "FileOpen")
'    Call ProgrammEnde
End If

End Function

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
        

'Sub ExecDosJob(ProgName$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ExecDosJob")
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
'Dim process As New clsProcess
'
'process.ProgramName = ProgName$
'process.Arguments = ""
'process.Exec
'Do While Not process.IsTerminated
'    DoEvents
'Loop
'Set process = Nothing
'
'Call DefErrPop
'End Sub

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

'Public Function IsWin95%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IsWin95%")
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
'Dim osinfo As OSVERSIONINFO
'Dim retvalue As Integer
'Dim ret%
'
'osinfo.dwOSVersionInfoSize = 148
'osinfo.szCSDVersion = Space$(128)
'retvalue = GetVersionExA(osinfo)
'
'ret% = False
'If (osinfo.dwPlatformId = 1) And (osinfo.dwMinorVersion = 0) Then ret% = True
'IsWin95% = ret%
'
'Call DefErrPop
'End Function
 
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

'Function FileExist%(sDatei$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("FileExist%")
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
'Dim SearchHandle&
'Dim FindDataRec As WIN32_FIND_DATA
'
'SearchHandle& = FindFirstFile(sDatei$, FindDataRec)
'FileExist% = (SearchHandle& <> INVALID_HANDLE_VALUE)
'
'Call DefErrPop
'End Function

Function Fabs2Art%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Fabs2Art%")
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
Dim j%, l%, ret%, StammKeyLen%, MitNNEk%, gef%, x%, erg%, SchonDa%, xAktiv%, iLm%
Dim i&, ssatz&, nsatz&, ErrNumber&, lRecs&, sMax&, FabsRecno2&, MaxDS&, AltRecno&, AktPzn&, bText$
Dim prozent!
Dim h$, h2$, s$, DBname$, pzn$, pzn7$, sKurz$, NewAlpha$, ArtikelKonvStr$, AltKey$
'Dim MatchArt As clsMatchArtikel

ret% = True

Load frmFabs2Art
frmFabs2Art.Show
frmFabs2Art.picStatus.Cls

With frmFabs2Art.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der NNEK-Daten"
    .CurrentX = 450
    frmFabs2Art.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

nnek.OpenDatei

With frmFabs2Art.picProgress
    .Width = 3000
    .Height = frmFabs2Art.picStatus.TextHeight("Äg") + 30
    .Left = frmFabs2Art.picStatus.CurrentX + 300
    .Top = frmFabs2Art.picStatus.CurrentY
    .Cls
    .Visible = True
End With

FabsErrf = nnek.IndexCountRecords(0, MaxDS)
i = 0
FabsErrf% = nnek.IndexFirst(0, FabsRecno&)
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If

    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(7)

    nnek.GetRecord (FabsRecno + 1)
    pzn$ = CStr(Val(nnek.pzn))

    gef% = 0
    SQLStr$ = "SELECT * FROM Lieferungen WHERE PZN = " + SqlPzn(pzn$)
    ArtikelAdoRec.Open SQLStr, Artikel.ActiveConn
    Do
        If (ArtikelAdoRec.EOF) Then
            Exit Do
        End If
        
        gef = True
        
        For j = 0 To 4
            If (nnek.LiefNr(j) = ArtikelAdoRec!LiefNr) And (nnek.lm(j) = ArtikelAdoRec!lm) Then
                If (sDate(nnek.BelegDat(j)) = Format(ArtikelAdoRec!BelegDatum, "DDMMYY")) Then
                    If (nnek.NNAEP(j) < 1000000) Then
                        SQLStr = "UPDATE Lieferungen SET"
                        SQLStr = SQLStr + " RetMenge=" + CStr(nnek.RetMenge(j))
                        SQLStr = SQLStr + ", Art=" + CStr(nnek.art(j))
                        SQLStr = SQLStr + ", NNAEP=" + uFormat(nnek.NNAEP(j), "0.00")
                        SQLStr = SQLStr + ", Beleg='" + SqlString(nnek.Beleg(j)) + "'"
                        SQLStr = SQLStr + " WHERE Id=" + CStr(ArtikelAdoRec!Id)
                        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                        
                        Exit For
                    End If
                End If
            End If
        Next j
        
        ArtikelAdoRec.MoveNext
    Loop
    ArtikelAdoRec.Close
    
    If (gef = 0) Then
        For j = 0 To 4
            x% = nnek.BelegDat(j)
            If (x <> 0) Then
                If (nnek.NNAEP(j) < 1000000) Then
            '            h = sDate(X)
            '            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
                    h = OpDatum2String(x)
                    SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR,RetMenge,Art,NNAEP,Beleg)"
                    SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(nnek.LiefNr(j))
                    SQLStr = SQLStr + "," + CStr(nnek.lm(j)) + "," + CStr(nnek.rm(j))
                    SQLStr = SQLStr + "," + CStr(nnek.lm(j) - nnek.rm(j)) + "," + CStr(nnek.RetMenge(j))
                    SQLStr = SQLStr + "," + CStr(nnek.art(j)) + "," + uFormat(nnek.NNAEP(j), "0.00") + "," + "'" + SqlString(nnek.Beleg(j)) + "'"
                    SQLStr = SQLStr + ")"
                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                End If
            End If
        Next j
    End If
    
    i = i + 1
    If (i Mod 100& = 0&) Then
        prozent = (i / MaxDS) * 100
        With frmFabs2Art.picProgress
            frmFabs2Art.picProgress.Line (0, 0)-((prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
            DoEvents
            
            If (ArtikelKonvAbbruch% = True) Then
                Exit Do
            End If
        End With
    End If

    FabsErrf% = nnek.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
Loop
nnek.CloseDatei

With frmFabs2Art.picProgress
    .Visible = False
End With

With frmFabs2Art.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmFabs2Art.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents

If (UCase(Command) = "NNEK") Then
    Call DefErrPop: Exit Function
End If


With frmFabs2Art.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren des Merkzettels"
    .CurrentX = 450
    frmFabs2Art.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr

With frmFabs2Art.picProgress
    .Width = 3000
    .Height = frmFabs2Art.picStatus.TextHeight("Äg") + 30
    .Left = frmFabs2Art.picStatus.CurrentX + 300
    .Top = frmFabs2Art.picStatus.CurrentY
    .Cls
    .Visible = True
End With

Set MatchArt = New clsMatchArtikelADO
Call MatchArt.InitMatch

erg% = OpenCreateMerkzettelDB%

frmFabs2Art.lstMerkzettel.Clear
MaxDS = 0
SQLStr = "SELECT COUNT(*) AS Anz FROM Merkzettel"
Set MerkzettelDAORec = MerkzettelDB.OpenRecordset(SQLStr)
If (MerkzettelDAORec.RecordCount > 0) Then
    MaxDS = MerkzettelDAORec!anz

    AktPzn = -1
    i = 0
    Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
    MerkzettelDAORec.Index = "Pzn"
    Do
        If (MerkzettelDAORec.EOF) Then
            Exit Do
        End If
        
        pzn$ = MerkzettelDAORec!pzn
'        If (pzn = "7233776") Then
'            Beep
'        End If
        
        If (Val(pzn) <> AktPzn) Then
            If (AktPzn >= 0) Then
                erg = InsertDosMerkzettel(PznString(AktPzn))
                frmFabs2Art.lstMerkzettel.Clear
            End If
            AktPzn = Val(pzn)
                
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(pzn$)
            ArtikelAdoRec.Open SQLStr, Artikel.ActiveConn
            SchonDa = (ArtikelAdoRec.EOF = False)
            ArtikelAdoRec.Close
            
            If Not (SchonDa) Then
                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
                If (TaxeRec.EOF = False) Then
                    Call Taxe2ast(pzn$)
                Else
                    Call ast.DeleteRecord(0, pzn, 0)
                    
                    bText$ = MerkzettelDAORec!txt
                    If (pzn$ = "9999999") Then
                        h$ = RTrim(bText)
                        Call OemToChar(h$, h$)
                        ast.kurz = h$
                        ast.meng = ""
                        ast.meh = ""
                    Else
                        h$ = RTrim(Left$(bText, 34))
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
                            ast.kurz = Left$(h$, j%)
                            ast.meng = Mid$(h$, j% + 1)
                        Else
                            ast.kurz = h$
                            ast.meng = ""
                        End If
                        ast.meh = Mid$(bText$, 35)
                    End If
                End If
                TaxeRec.Close
                
                erg = InsertDosArtikel(pzn, 0, 0)
            End If
        End If
        
        If (SchonDa) Then
    '        Beep
        Else
            iLm% = MerkzettelDAORec!lm
            h2$ = Format(MerkzettelDAORec!LieferDatum, "DDMMYY")
'            h$ = "1" + vbTab + Format(iDate(h2$), "00000")
            h$ = CStr(Abs(iLm <> 0)) + vbTab + Format(iDate(h2$), "00000")
            h$ = h$ + vbTab + Format(iLm%, "0") + vbTab + Format(MerkzettelDAORec!lief, "0")
            h$ = h$ + vbTab + Format(MerkzettelDAORec!KuNr, "0")
            h$ = h$ + vbTab + Format(MerkzettelDAORec!Ek, "0.00") + vbTab
            frmFabs2Art.lstMerkzettel.AddItem h$
        End If
    
        i = i + 1
        If (i Mod 10& = 0&) Then
            prozent = (i / MaxDS) * 100
            With frmFabs2Art.picProgress
                frmFabs2Art.picProgress.Line (0, 0)-((prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
                DoEvents
                
                If (ArtikelKonvAbbruch% = True) Then
                    Exit Do
                End If
            End With
        End If

        MerkzettelDAORec.MoveNext
    Loop
End If
If (frmFabs2Art.lstMerkzettel.ListCount > 0) Then
    erg = InsertDosMerkzettel(PznString(AktPzn))
End If
MerkzettelDB.Close

With frmFabs2Art.picProgress
    .Visible = False
End With

With frmFabs2Art.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmFabs2Art.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents


With frmFabs2Art.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der Sonderpreise"
    .CurrentX = 450
    frmFabs2Art.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr

With frmFabs2Art.picProgress
    .Width = 3000
    .Height = frmFabs2Art.picStatus.TextHeight("Äg") + 30
    .Left = frmFabs2Art.picStatus.CurrentX + 300
    .Top = frmFabs2Art.picStatus.CurrentY
    .Cls
    .Visible = True
End With

Dim SonderPrDB As Database
Dim SonderPrDaoRec As Recordset

On Error Resume Next
Err.Clear
Set SonderPrDB = OpenDatabase("SONDERPR.MDB", False, True)
ErrNumber = Err.Number
On Error GoTo DefErr
If (ErrNumber = 0) Then
    MaxDS = 0
    SQLStr = "SELECT COUNT(*) AS Anz FROM SonderPreise"
    Set SonderPrDaoRec = SonderPrDB.OpenRecordset(SQLStr)
    If (SonderPrDaoRec.RecordCount > 0) Then
        MaxDS = SonderPrDaoRec!anz
    
        AktPzn = -1
        i = 0
        Set SonderPrDaoRec = SonderPrDB.OpenRecordset("SonderPreise", dbOpenTable)
        SonderPrDaoRec.Index = "Pzn"
        Do
            If (SonderPrDaoRec.EOF) Then
                Exit Do
            End If
            
            SQLStr = "INSERT INTO SonderPreise (Pzn,GültigAb,GültigBis,AuswahlKz,SonderPreis)"
            SQLStr = SQLStr + " VALUES (" + PznString(SonderPrDaoRec!pzn)
            
            h = "01.01.1900"
            If (Not (IsNull(SonderPrDaoRec!GültigAb))) Then
                If (Year(SonderPrDaoRec!GültigAb) > 2000) Then
                    h$ = Format(SonderPrDaoRec!GültigAb, "DD.MM.YYYY")
                End If
            End If
            SQLStr = SQLStr + "," + "'" + h$ + "'"
            
            h = "01.01.1900"
            If (Not (IsNull(SonderPrDaoRec!GültigBis))) Then
                If (Year(SonderPrDaoRec!GültigBis) > 2000) Then
                    h$ = Format(SonderPrDaoRec!GültigBis, "DD.MM.YYYY")
                End If
            End If
            SQLStr = SQLStr + "," + "'" + h$ + "'"
            
            h$ = Trim(SonderPrDaoRec!AuswahlKz)
            SQLStr = SQLStr + "," + "'" + h$ + "'"
            
            h$ = uFormat(SonderPrDaoRec!SonderPreis / 100!, "0.00")
            SQLStr = SQLStr + "," + h$
            
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            
            i = i + 1
            If (i Mod 10& = 0&) Then
                prozent = (i / MaxDS) * 100
                With frmFabs2Art.picProgress
                    frmFabs2Art.picProgress.Line (0, 0)-((prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
                    DoEvents
                    
                    If (ArtikelKonvAbbruch% = True) Then
                        Exit Do
                    End If
                End With
            End If
    
            SonderPrDaoRec.MoveNext
        Loop
    End If
    SonderPrDB.Close
End If

With frmFabs2Art.picProgress
    .Visible = False
End With

With frmFabs2Art.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmFabs2Art.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents


With frmFabs2Art.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der Infotexte"
    .CurrentX = 450
    frmFabs2Art.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

With frmFabs2Art.picProgress
    .Width = 3000
    .Height = frmFabs2Art.picStatus.TextHeight("Äg") + 30
    .Left = frmFabs2Art.picStatus.CurrentX + 300
    .Top = frmFabs2Art.picStatus.CurrentY
    .Cls
    .Visible = True
End With

arttext.OpenDatei
FabsErrf = arttext.IndexCountRecords(0, MaxDS)
i = 0
FabsErrf% = arttext.IndexFirst(0, FabsRecno&)
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If

    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(7)

    arttext.GetRecord (FabsRecno& + 1)
    pzn$ = CStr(Val(arttext.pzn))

    For j% = 0 To 4
        h$ = Trim(arttext.zusatz(j%))
        If (h$ <> "") Then
            Call OemToChar(h$, h$)
            
            SQLStr = "INSERT INTO ArtikelInfo (Pzn,LaufNr,TextZeile)"
            SQLStr = SQLStr + " VALUES (" + pzn + "," + CStr(j + 1) + "," + "'" + SqlString(h) + "'"
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Next j%
    
    i = i + 1
    If (i Mod 10& = 0&) Then
        prozent = (i / MaxDS) * 100
        With frmFabs2Art.picProgress
            frmFabs2Art.picProgress.Line (0, 0)-((prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
            DoEvents
            
            If (ArtikelKonvAbbruch% = True) Then
                Exit Do
            End If
        End With
    End If

    FabsErrf% = arttext.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
Loop
arttext.CloseDatei
        
With frmFabs2Art.picProgress
    .Visible = False
End With

With frmFabs2Art.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmFabs2Art.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents



Set MatchHilfsTaxe = New clsMatchHilfsTaxeADO
Call MatchHilfsTaxe.InitMatch

With frmFabs2Art.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Konvertieren der Hilfstaxe"
    .CurrentX = 450
    frmFabs2Art.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

With frmFabs2Art.picProgress
    .Width = 3000
    .Height = frmFabs2Art.picStatus.TextHeight("Äg") + 30
    .Left = frmFabs2Art.picStatus.CurrentX + 300
    .Top = frmFabs2Art.picStatus.CurrentY
    .Cls
    .Visible = True
End With

hTaxe.OpenDatei ("RW")
FabsErrf = hTaxe.IndexCountRecords(0, MaxDS)
i = 0
FabsErrf% = hTaxe.IndexFirst(0, FabsRecno&)
Do
    If (FabsErrf% <> 0) Then
        Exit Do
    End If

    AltRecno& = FabsRecno&
    AltKey$ = GetLastKey(7)

    hTaxe.GetRecord (FabsRecno + 1)
    pzn$ = CStr(Val(hTaxe.pzn7))

    If (Val(pzn) = 0) Then
        erg = InsertDosHilfstaxe(pzn)
    End If
    
    i = i + 1
    If (i Mod 10& = 0&) Then
        prozent = (i / MaxDS) * 100
        With frmFabs2Art.picProgress
            frmFabs2Art.picProgress.Line (0, 0)-((prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
            DoEvents
            
            If (ArtikelKonvAbbruch% = True) Then
                Exit Do
            End If
        End With
    End If

    FabsErrf% = hTaxe.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
Loop
hTaxe.CloseDatei

With frmFabs2Art.picProgress
    .Visible = False
End With

With frmFabs2Art.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmFabs2Art.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents




'###################################################
'With frmFabs2Art.picStatus
'    .CurrentY = .CurrentY + 150
'    h = "Erzeugen der DOS-FABS-Artikeldaten"
'    .CurrentX = 450
'    frmArt2Fabs.picStatus.Print h;
'    DoEvents
'End With
'
'With frmArt2Fabs.picProgress
'    .Width = 3000
'    .Height = frmArt2Fabs.picStatus.TextHeight("Äg") + 30
'    .Left = frmArt2Fabs.picStatus.CurrentX + 300
'    .Top = frmArt2Fabs.picStatus.CurrentY
'    .Cls
'    .Visible = True
'End With
'
'On Error Resume Next
'Kill "artikel.tax"
'Kill "artikel1.idx"
'Kill "artikel2.idx"
'Kill "artikel3.idx"
'Kill "astatis.tax"
'Kill "astatis.idx"
'Kill "astatis2.idx"
'Kill "nnaep.dat"
'Kill "nnaep.idx"
'On Error GoTo DefErr
'
''If (para.Land = "D") Then
''    StammKeyLen% = 38
''Else
''    StammKeyLen% = 35   '10
''End If
''FabsErrf% = ast.IndexCreate%(0, 7)
''If (FabsErrf% = 0) Then
''    FabsErrf% = ast.IndexCreate%(1, StammKeyLen%)
''End If
'''If (FabsErrf% = 0) And (Para1.Land = "A") Then
'''    FabsErrf% = IndexCreate%(2, 9)
'''End If
''
''FabsErrf% = ass.IndexCreate%(0, 7)
''If (FabsErrf% = 0) Then
''    FabsErrf% = ass.IndexCreate%(1, 13)
''End If
''
''FabsErrf% = nnek.IndexCreate%(0, 7)
'
'ast.OpenDatei
'ass.OpenDatei
'nnek.OpenDatei
'nsatz = 1
'
'Set MatchArt = New clsMatchArtikel
'Call MatchArt.InitMatch
'
'Dim sRec As New ADODB.Recordset
'sMax = 0
'SQLStr = "SELECT COUNT(*) AS Anz FROM Artikel WHERE LagerKz<>0"
'sRec.Open SQLStr, Artikel.ActiveConn
'If (sRec.RecordCount <> 0) Then
'    sMax& = sRec!anz
'End If
'sRec.Close
'
'SQLStr$ = "SELECT * FROM Artikel WHERE LagerKz<>0"
'SQLStr = SQLStr + " ORDER BY SortierName"
'FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr, 0)
'For ssatz = 1 To sMax
'    If (ArtikelAdoRec.EOF) Then
'        Exit For
'    End If
'
'    Call ast.DeleteRecord(1, "0000000", False)
'    Call ass.DeleteRecord(1, "0000000")
'    Call nnek.DeleteRecord(1, "0000000")
'
'    Call Artikel.DB2DOS(ArtikelAdoRec)
'    pzn = PznString(ArtikelAdoRec!pzn)
'    pzn7 = Mid(pzn, 2)
'
'
'    FabsErrf% = ast.IndexInsert(0, pzn7$, FabsRecno&)
'    If (FabsErrf% = 0) Then
'        sKurz$ = ast.kurz + ast.meng + ast.meh
'        If (para.Land = "D") Then
'            sKurz$ = sKurz$ + vbTab + ast.Vnr
'        End If
'        NewAlpha$ = MatchArt.MakeMatchCode(sKurz$, 2)
'        h2$ = Mid$(NewAlpha$, 11, 3)
'        Call CharToOem(NewAlpha$, NewAlpha$)
'        If (para.Land = "D") Then
'            Mid$(NewAlpha$, 11, 3) = h2$
'        End If
'
'        FabsErrf% = ast.IndexInsert(1, NewAlpha$, FabsRecno2&)
'    End If
'
'    FabsErrf% = ass.IndexInsert(0, pzn7$, FabsRecno&)
'    If (FabsErrf% = 0) Then
'        FabsErrf% = ass.IndexInsert(1, ass.ean, FabsRecno&)
'    End If
'
'    FabsErrf% = nnek.IndexInsert(0, pzn7$, FabsRecno&)
'
'    MitNNEk = 0
'    SQLStr$ = "SELECT TOP(5)* FROM Lieferungen WHERE PZN = " + pzn
'    SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
'    LieferungenRec.Open SQLStr, Artikel.ActiveConn
'    For j% = 1 To 5
'        If (LieferungenRec.EOF) Then
'            Exit For
'        End If
'
'        ass.lldat(j - 1) = Date2OpDatum(LieferungenRec!BelegDatum)
'        ass.llief(j - 1) = LieferungenRec!LiefNr
'        ass.llrm(j - 1) = LieferungenRec!rm
'        ass.llnm(j - 1) = LieferungenRec!nr
'
'        nnek.BelegDat(j - 1) = Date2OpDatum(LieferungenRec!BelegDatum)
'        nnek.LiefNr(j - 1) = LieferungenRec!LiefNr
'        nnek.lm(j - 1) = LieferungenRec!lm
'        nnek.rm(j - 1) = LieferungenRec!rm
'        nnek.RetMenge(j - 1) = LieferungenRec!RetMenge
'        nnek.art(j - 1) = LieferungenRec!art
'        nnek.NNAEP(j - 1) = LieferungenRec!NNAEP
'        nnek.Beleg(j - 1) = CheckNullStr(LieferungenRec!Beleg)
'        MitNNEk = True
'
'        LieferungenRec.MoveNext
'    Next j
'    LieferungenRec.Close
'
'    SQLStr$ = "SELECT * FROM Abgaben WHERE PZN = " + pzn
'    SQLStr = SQLStr + " ORDER BY Datum DESC"
'    AbgabenRec.Open SQLStr, Artikel.ActiveConn
'    For j% = 1 To 10
'        If (AbgabenRec.EOF) Then
'            Exit For
'        End If
'
'        ass.vkdat(10 - j) = Date2OpDatum(AbgabenRec!datum)
'        ass.vkmng(10 - j) = AbgabenRec!AbgabeMenge
'
'        AbgabenRec.MoveNext
'    Next j
'    AbgabenRec.Close
'
'    ast.pzn = pzn7
'    ass.pzn = pzn7
'    nnek.pzn = pzn7
'
'    ast.PutRecord (ssatz + 1)
'    ass.PutRecord (ssatz + 1)
'
'    If (MitNNEk) Then
'        nnek.PutRecord (nsatz + 1)
'        nsatz = nsatz + 1
'    End If
'
'    If (ssatz Mod 100& = 0&) Then
'        prozent = (ssatz / sMax) * 100
'        With frmArt2Fabs.picProgress
'            frmArt2Fabs.picProgress.Line (0, 0)-((prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
'            DoEvents
'
'            If (ArtikelKonvAbbruch% = True) Then
'                Exit For
'            End If
'        End With
'    End If
'
'    ArtikelAdoRec.MoveNext
'Next ssatz
'
'ast.erstmax = sMax
'ast.PutRecord (1)
'ast.CloseDatei
''ast.Reorg
'
'ass.erstmax = sMax
'ass.PutRecord (1)
'ass.CloseDatei
''ass.Reorg
'
'Art2Fabs = 99

Call DefErrPop
End Function
'


Function InsertDosArtikel%(pzn$, LagerKz%, Optional AssDa% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertDosArtikel%")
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
Dim j%, k%, m%, val2%, wg%, x%, iMenge%
Dim i&, AltRecno&, lRecs&, StdMenge&
Dim h$, h2$, Key$, txt$, AltKey$, SortierName$, Komprimiert$, sKurz$, NGrösse$, Zuzahlung$
Dim ArtName$, ArtMenge$, ArtMeh$

On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr
    
SortierName = ""
Komprimiert = ""
ArtName$ = ast.kurz
ArtMenge$ = ast.meng
ArtMeh$ = ast.meh

SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
If (TaxeRec.EOF = False) Then
    ArtName$ = CheckNullStr(TaxeRec!Name)
    ArtMenge$ = CheckNullStr(TaxeRec!menge)
    ArtMeh$ = CheckNullStr(TaxeRec!einheit)
    SortierName = CheckNullStr(TaxeRec!SortierName)
    Komprimiert = CheckNullStr(TaxeRec!Komprimiert)
    StdMenge = CheckNullLong(TaxeRec!StdMenge)
    NGrösse = CheckNullStr(TaxeRec!NGrösse)
    Zuzahlung = CheckNullStr(TaxeRec!Zuzahlung)
End If
TaxeRec.Close

If (SortierName = "") Then
    StdMenge = Val(ast.meng)
    NGrösse = "  "
    Zuzahlung = "       "
    
    sKurz$ = ast.kurz + Format(StdMenge, "00000")
    Komprimiert = MatchArt.MakeMatchCode(sKurz$, 2)
    SortierName = MakeSortierName(Komprimiert)
End If

SQLStr = "INSERT INTO Artikel (Pzn)"
SQLStr = SQLStr + " VALUES (" + pzn$
SQLStr = SQLStr + ")"
Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

SQLStr = "UPDATE Artikel SET"
SQLStr = SQLStr + " LagerKz=" + CStr(LagerKz)
SQLStr = SQLStr + ", SortierName='" + SortierName + "'"
'SQLStr = SQLStr + ", Name='" + SqlString(Trim(ast.kurz)) + "'"
'SQLStr = SQLStr + ", Menge='" + Trim(ast.meng) + "'"
'SQLStr = SQLStr + ", Einheit='" + ast.meh + "'"
SQLStr = SQLStr + ", Name='" + SqlString(Trim(ArtName)) + "'"
SQLStr = SQLStr + ", Menge='" + Trim(ArtMenge) + "'"
SQLStr = SQLStr + ", Einheit='" + ArtMeh + "'"
SQLStr = SQLStr + ", Komprimiert='" + Komprimiert + "'"
SQLStr = SQLStr + ", EK=" + uFormat(ast.aep, "0.00")
SQLStr = SQLStr + ", VK=" + uFormat(ast.avp, "0.00")
SQLStr = SQLStr + ", KP=" + uFormat(ast.kp, "0.00")
SQLStr = SQLStr + ", MWST='" + SqlString(ast.mw) + "'"
SQLStr = SQLStr + ", KzAufschlag='" + CStr(Val(ast.ka)) + "'"
SQLStr = SQLStr + ", WG=" + CStr(Val(ast.wg))
SQLStr = SQLStr + ", WG1='" + SqlString(ast.wg1) + "'"
SQLStr = SQLStr + ", WG2='" + SqlString(ast.wg2) + "'"
SQLStr = SQLStr + ", HerstellerKB='" + SqlString(Trim(ast.herst)) + "'"
SQLStr = SQLStr + ", NGrösse='" + NGrösse + "'"
SQLStr = SQLStr + ", StdMenge=" + CStr(StdMenge)
SQLStr = SQLStr + ", Zuzahlung='" + Zuzahlung + "'"
SQLStr = SQLStr + ", Lic='" + SqlString(ast.lic) + "'"
SQLStr = SQLStr + ", VC='" + SqlString(ast.vc) + "'"
SQLStr = SQLStr + ", GC='" + SqlString(ast.gc) + "'"
SQLStr = SQLStr + ", Lac='" + SqlString(ast.Lac) + "'"
SQLStr = SQLStr + ", Rez='" + SqlString(ast.rez) + "'"
SQLStr = SQLStr + ", Kas='" + SqlString(ast.kas) + "'"
SQLStr = SQLStr + ", Kasz='" + SqlString(ast.kasz) + "'"
SQLStr = SQLStr + ", Zuza=" + CStr(ast.zuza)
SQLStr = SQLStr + ", VNr='" + SqlString(ast.Vnr) + "'"
SQLStr = SQLStr + ", Kz='" + SqlString(ast.kz) + "'"
SQLStr = SQLStr + ", Abl='" + SqlString(ast.abl) + "'"
If (para.Land = "A") Then
    SQLStr = SQLStr + ", ArtGruppe=" + CStr(ast.ArtGruppe)
    If (Left(ast.wg, 1) = "3") Then
        SQLStr = SQLStr + ", PZN2=" + CStr(Val(ast.pzn2))
        SQLStr = SQLStr + ", Menge2='" + ast.meng2 + "'"
    End If
End If

If (AssDa) Then
    SQLStr = SQLStr + ", Poslag=" + CStr(ass.poslag)
    SQLStr = SQLStr + ", OptBM=" + uFormat(ass.opt, "0.0")
    SQLStr = SQLStr + ", Lief=" + CStr(ass.lief)
    SQLStr = SQLStr + ", BM=" + CStr(ass.bm)
    SQLStr = SQLStr + ", MM=" + CStr(ass.mm)
    SQLStr = SQLStr + ", vBM=" + CStr(ass.vbm)
    SQLStr = SQLStr + ", vMM=" + CStr(ass.vmm)
    SQLStr = SQLStr + ", halt='" + SqlString(ass.halt) + "'"
            
'    h = sDate(ass.lld)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.lld)
    SQLStr = SQLStr + ", LetztLieferDatum='" + h + "'"
    
    SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(ass.llm)
    
'    h = sDate(ass.abl1)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.abl1)
    SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
    
'    h = sDate(ass.abl2)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.abl2)
    SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
    
    SQLStr = SQLStr + ", Lag=" + CStr(ass.lag)
    SQLStr = SQLStr + ", pp='" + SqlString(ass.pp) + "'"
    SQLStr = SQLStr + ", Ean='" + SqlString(ass.ean) + "'"

 '   h = sDate(ass.anlage)
 '   If (h = "") Then
 '       h = "01.01.1980"
 '   Else
 '       h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
 '   End If
    h = OpDatum2String(ass.anlage)
    SQLStr = SQLStr + ", AnlageDatum='" + h + "'"

    SQLStr = SQLStr + ", TaraPlatz=" + CStr(ass.tplatz)
    SQLStr = SQLStr + ", TaraLager=" + CStr(ass.tlager)
    SQLStr = SQLStr + ", TaraMM=" + CStr(ass.tmm)
    SQLStr = SQLStr + ", FilialePlatz=" + CStr(ass.fplatz)
    SQLStr = SQLStr + ", FilialeLager=" + CStr(ass.flager)
    SQLStr = SQLStr + ", FilialeMM=" + CStr(ass.fmm)
    SQLStr = SQLStr + ", Pk=" + CStr(ass.pk)
    SQLStr = SQLStr + ", LagerBew='" + SqlString(ass.lagbew) + "'"
    SQLStr = SQLStr + ", Lac2='" + SqlString(ass.lac2) + "'"
    SQLStr = SQLStr + ", RowaÜberlagerKz='" + SqlString(ass.RowaUeberLagerKz) + "'"

    For i = 1 To 4
        SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "=" + CStr(ass.Max(i - 1))
        SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "=" + CStr(ass.akt(i - 1))
        SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "=" + CStr(ass.Min(i - 1))
    Next i
End If

SQLStr = SQLStr + " WHERE Pzn=" + pzn$
Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)


If (AssDa) Then
    For j% = 1 To 10
        iMenge% = ass.vkmng(j% - 1)
        If (iMenge% <> 0) Then
'            h = sDate(ass.vkdat(j% - 1))
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
            h = OpDatum2String(ass.vkdat(j% - 1))
            SQLStr = "INSERT INTO Abgaben (Pzn,Datum,AbgabeMenge)"
            SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(iMenge)
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Next j%

    For j% = 18 To 1 Step -1
        iMenge% = ass.vkmmng(j% - 1)
        If (iMenge% <> 0) Then
'            h = sDate(ass.vkmon(j% - 1))
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
            h = OpDatum2String(ass.vkmon(j% - 1))
            SQLStr = "INSERT INTO Abgaben (Pzn,Datum,AbgabeMenge)"
            SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(iMenge)
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Next j

    For j% = 1 To 5
        x% = ass.lldat(j% - 1)
        If (x <> 0) Then
'            h = sDate(X)
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
            h = OpDatum2String(x)
            SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR)"
            SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(ass.llief(j - 1))
            SQLStr = SQLStr + "," + CStr(ass.llrm(j - 1) + ass.llnm(j - 1))
            SQLStr = SQLStr + "," + CStr(ass.llrm(j - 1)) + "," + CStr(ass.llnm(j - 1))
            SQLStr = SQLStr + ")"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Next j%
End If

Call DefErrPop
End Function

Function InsertDosMerkzettel%(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertDosMerkzettel%")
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
Dim j%, k%, iSum%, iDt%, iLm%, iLief%, menge%, iAnz%, ind%, iLlDat%, iLLM%, iMenge%
Dim LetztLiefDat%, LetztLM%
Dim lRecs&, lVal&(4)
Dim dBm!, dVal#
Dim h$, h2$
                    
iSum% = 0
iDt% = 0
iLm% = 0
iLief% = 0
menge% = 0

For j = 1 To 2
    With frmFabs2Art.flxStammdaten4(j)
        .Rows = .FixedRows
        .AddItem ""
    End With
Next j

With frmFabs2Art.lstMerkzettel
    iAnz% = .ListCount
    If (iAnz = 0) Then
        Call DefErrPop: Exit Function
    End If
    
    For k = 1 To .ListCount
        h$ = .List(k - 1)
        For j% = 1 To 6
            ind% = InStr(h$, vbTab)
            If (j = 6) Then
                dVal = xVal(Left$(h$, ind% - 1))
            Else
                lVal(j% - 1) = Val(Left$(h$, ind% - 1))
            End If
            h$ = Mid$(h$, ind% + 1)
        Next j%
        
        iLm% = lVal(2)
        If (iLm% = 0) Then
            With frmFabs2Art.flxStammdaten4(1)
                h$ = sDate((lVal(1)))
                h$ = h$ + vbTab + Format(lVal(3), "0")
                h$ = h$ + vbTab + Format(lVal(2), "0")
                .AddItem h$, 1
            End With
        Else
            With frmFabs2Art.flxStammdaten4(1)
                If (iDt% = lVal(1)) And (iLief% = lVal(3)) And (Val(.TextMatrix(1, 2)) <> 0) Then
                    iLm% = iLm% + Val(.TextMatrix(1, 2))
                    .TextMatrix(1, 2) = Format(iLm%, "0")
                Else
                    h$ = sDate((lVal(1)))
                    h$ = h$ + vbTab + Format(lVal(3), "0")
                    h$ = h$ + vbTab + Format(lVal(2), "0")
                    .AddItem h$, 1
                End If
            End With
            
            With frmFabs2Art.flxStammdaten4(2)
                If (iDt% = lVal(1)) And (iLief% = lVal(3)) Then
                    iLm% = iLm% + Val(.TextMatrix(1, 2))
                    .TextMatrix(1, 2) = Format(iLm%, "0")
                    .TextMatrix(1, 5) = CStr(dVal)
                Else
                    h2$ = ""
                    If (LieferantenDbOk) Then
                        h = ""
                        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(lVal(3))
                        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
                        If (LieferantenRec.RecordCount <> 0) Then
                            h$ = CheckNullStr(LieferantenRec!kurz)
                        End If
                        LieferantenRec.Close
                    Else
                        Call lif.GetRecord(lVal(3) + 1)
                        h$ = lif.kurz
                    End If
                    h$ = Trim$(h$)
'                                        If (h$ <> "") Then
'                                            If (Asc(Left$(h$, 1)) >= 32) Then
                            h$ = h$ + " (" + Mid$(Str$(lVal(3)), 2) + ")"
                            h2$ = h$
'                                            End If
'                                        End If
                    
                    h$ = sDate((lVal(1)))
                    h$ = h$ + vbTab + h2$
                    h$ = h$ + vbTab + Format(lVal(2), "0") + vbTab + "0"
                    h$ = h$ + vbTab + CStr(lVal(4))
                    h$ = h$ + vbTab + CStr(dVal)
'                                        .RemoveItem (.Rows - 1)
                    .AddItem h$, 1
                End If
            End With
            
            iDt% = lVal(1)
            iLm% = lVal(2)
            iLief% = lVal(3)
            menge% = menge% + iLm%
            iSum% = iSum% + iLm%
        End If
    Next k

    With frmFabs2Art.flxStammdaten4(1)
        For j% = 1 To (.Rows - 1)
            iLlDat% = iDate(.TextMatrix(j, 0))
            If (iLlDat <> 0) Then
                iMenge% = xVal(.TextMatrix(j%, 2))
''                If (iMenge% <> 0) Then
'                    h = sDate(iDate(.TextMatrix(j%, 0)))
'                    h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
                    h = OpDatum2String(iDate(.TextMatrix(j%, 0)))
                    SQLStr = "INSERT INTO Abgaben (Pzn,Datum,AbgabeMenge,Link)"
                    SQLStr = SQLStr + " VALUES (" + pzn + "," + "'" + h + "'" + "," + CStr(iMenge)
                    SQLStr = SQLStr + "," + CStr(xVal(.TextMatrix(j%, 1)))
                    SQLStr = SQLStr + ")"
                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
''                End If
            End If
        Next j%
    End With
    
    With frmFabs2Art.flxStammdaten4(2)
        LetztLiefDat% = 0
        LetztLM% = 0
        For j% = 1 To (.Rows - 1)
            iLlDat% = iDate(.TextMatrix(j, 0))
            
            iLief% = 0
            h$ = .TextMatrix(j, 1)
            ind% = InStr(h$, "(")
            If (ind% > 0) Then
                h$ = Mid$(h$, ind% + 1)
                h$ = Left$(h$, Len(h$) - 1)
                iLief% = Val(h$)
            End If
            
            iLLM% = xVal(.TextMatrix(j%, 2)) + xVal(.TextMatrix(j%, 3))
            If (iLLM% > 0) Then
                If (iLlDat% > LetztLiefDat%) Then
                    LetztLiefDat% = iLlDat%
                    LetztLM% = iLLM%
                End If
            End If
        
            If (iLlDat <> 0) Then
'                h = sDate(iLlDat)
'                h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
                h = OpDatum2String(iLlDat)
                SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR,KuNr,NNAEP)"
                SQLStr = SQLStr + " VALUES (" + pzn + "," + "'" + h + "'" + "," + CStr(iLief)
                SQLStr = SQLStr + "," + CStr(xVal(.TextMatrix(j%, 2)) + xVal(.TextMatrix(j%, 3)))
                SQLStr = SQLStr + "," + CStr(xVal(.TextMatrix(j%, 2))) + "," + CStr(xVal(.TextMatrix(j%, 3)))
                SQLStr = SQLStr + "," + CStr(xVal(.TextMatrix(j%, 4)))
                SQLStr = SQLStr + "," + uFormat(xVal(.TextMatrix(j%, 5)), "0.00")
                SQLStr = SQLStr + ")"
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
        Next j
        
        If (LetztLiefDat% > 0) Then
'            h = sDate(LetztLiefDat%)
'            If (h = "") Then
'                h = "01.01.1980"
'            Else
'                h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'            End If
            h = OpDatum2String(LetztLiefDat%)
            
            SQLStr = "UPDATE Artikel SET"
            SQLStr = SQLStr + " LetztLieferDatum='" + h + "'"
            SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(LetztLM%)
            SQLStr = SQLStr + " WHERE Pzn=" + pzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    End With

    If (iSum% > 0) Then
        'Ermitteln einer Bestellstaffel
        dBm! = iSum% / .ListCount
        ind% = 1
        For j% = 1 To 9
            If (dBm! >= para.bbm(j%)) And (dBm! <= para.bbm(j% + 1)) Then
                ind% = j%
                Exit For
            End If
        Next j%
    
        SQLStr = "UPDATE Artikel SET"
        SQLStr = SQLStr + " BM=" + CStr(para.bbm(ind%))
        SQLStr = SQLStr + ", MM=" + CStr(para.mm(ind%))
        SQLStr = SQLStr + " WHERE Pzn=" + pzn
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
End With

Call DefErrPop
End Function

Function InsertDosHilfstaxe%(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertDosHilfstaxe%")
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
Dim j%, k%, m%, val2%, wg%, x%, iMenge%
Dim i&, AltRecno&, lRecs&
Dim h$, h2$, Key$, txt$, AltKey$, SortierName$, Komprimiert$, sKurz$
Dim ArtName$, ArtMenge$, ArtMeh$

On Error Resume Next
TaxeRec.Close
Err.Clear
On Error GoTo DefErr
    
SortierName = ""
Komprimiert = ""
ArtName$ = SqlString(hTaxe.kurz)
ArtMenge$ = SqlString(hTaxe.meng)
ArtMeh$ = SqlString(hTaxe.meh)

SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
If (TaxeRec.EOF = False) Then
    ArtName$ = CheckNullStr(TaxeRec!Name)
    ArtMenge$ = CheckNullStr(TaxeRec!menge)
    ArtMeh$ = CheckNullStr(TaxeRec!einheit)
    SortierName = CheckNullStr(TaxeRec!SortierName)
    Komprimiert = CheckNullStr(TaxeRec!Komprimiert)
End If
TaxeRec.Close

If (SortierName = "") Then
    sKurz$ = ArtName + Format(xVal(ArtMenge), "00000")
    Komprimiert = MatchHilfsTaxe.MakeMatchCode(sKurz$)
    SortierName = MakeSortierName(Komprimiert)
''    sKurz$ = hTaxe.kurz + hTaxe.meng + hTaxe.meh
'    sKurz$ = ArtName + ArtMenge + ArtMeh
'    sKurz$ = MatchHilfsTaxe.MakeMatchCode(sKurz$)
''        SortierName = Left(sKurz, 10) + Mid(sKurz, 14)
'    SortierName = sKurz
'    Komprimiert = SortierName
End If

SQLStr = "INSERT INTO Artikel (Pzn,SortierName)"
SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + SortierName + "'"
SQLStr = SQLStr + ")"
Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

SQLStr = "UPDATE Artikel SET"
'SQLStr = SQLStr + " LagerKz=" + CStr(LagerKz)
'SQLStr = SQLStr + " SortierName='" + SortierName + "'"
SQLStr = SQLStr + " Name='" + SqlString(Trim(ArtName)) + "'"
SQLStr = SQLStr + ", Menge='" + Trim(ArtMenge) + "'"
SQLStr = SQLStr + ", Einheit='" + ArtMeh + "'"
SQLStr = SQLStr + ", Komprimiert='" + Komprimiert + "'"
SQLStr = SQLStr + ", EK=" + uFormat(hTaxe.aep, "0.00")
SQLStr = SQLStr + ", VK=" + uFormat(hTaxe.avp, "0.00")
SQLStr = SQLStr + ", KP=" + uFormat(hTaxe.kp, "0.00")
'SQLStr = SQLStr + ", GSTUFE=" + SqlString(hTaxe.Gstufe)
SQLStr = SQLStr + ", GSTUFE='" + Right$(Space$(Len(hTaxe.Gstufe)) + uFormat(xVal(hTaxe.Gstufe), "0.000"), Len(hTaxe.Gstufe)) + "'"


'SQLStr = SQLStr + ", MWST='" + SqlString(ast.mw) + "'"
'SQLStr = SQLStr + ", KzAufschlag='" + CStr(Val(ast.ka)) + "'"
'SQLStr = SQLStr + ", WG=" + CStr(Val(ast.wg))
'SQLStr = SQLStr + ", Herst='" + SqlString(ast.herst) + "'"
'SQLStr = SQLStr + ", Lic='" + SqlString(ast.lic) + "'"
'SQLStr = SQLStr + ", VC='" + SqlString(ast.vc) + "'"
'SQLStr = SQLStr + ", GC='" + SqlString(ast.gc) + "'"
'SQLStr = SQLStr + ", Lac='" + SqlString(ast.Lac) + "'"
'SQLStr = SQLStr + ", Rez='" + SqlString(ast.rez) + "'"
'SQLStr = SQLStr + ", Kas='" + SqlString(ast.kas) + "'"
'SQLStr = SQLStr + ", Kasz='" + SqlString(ast.kasz) + "'"
'SQLStr = SQLStr + ", Zuza=" + CStr(ast.zuza)
'SQLStr = SQLStr + ", VNr='" + SqlString(ast.Vnr) + "'"
'SQLStr = SQLStr + ", Kz='" + SqlString(ast.kz) + "'"
'SQLStr = SQLStr + ", Abl='" + SqlString(ast.abl) + "'"

If (xVal(pzn) = 0) Then
    SQLStr = SQLStr + " WHERE Sortiername='" + SortierName + "'"
Else
    SQLStr = SQLStr + " WHERE Pzn=" + pzn$
End If
Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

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
Dim j%, ret%, DbNeu%, Max%, OpenErg%, ErrNumber%, HatWinWawi%
Dim i&, l&, DateiMax&
Dim DBname$, h$, s$
Dim Td As TableDef
Dim Idx As Index
Dim Fld As Field
Dim IxFld As Field

ret% = True
DbNeu% = False

'HatWinWawi% = False
'h$ = Space(255)
'j% = GetPrivateProfileString("Allgemein", "WinWawi", "", h$, 255, "\USER\DP.INI")
'If (j% > 0) Then
'    HatWinWawi% = (Val(Left(h$, j%)) <> 0)
'End If


DBname$ = Merkzettel.DateiName
On Error Resume Next
Err.Clear
Set MerkzettelDB = OpenDatabase(DBname$, False, False)
ErrNumber% = Err.Number
On Error GoTo DefErr
If (ErrNumber% > 0) Then
    s$ = "ACHTUNG:" + vbCrLf + vbCrLf
    s$ = s$ + "MERKZETTEL-Datenbank NICHT vorhanden!" + vbCrLf + vbCrLf
    s$ = s$ + " Falls Sie die Windows-Stammdaten erstmalig starten, bestätigen Sie bitte mit JA." + vbCrLf + vbCrLf
    s$ = s$ + " Ansonsten bestätigen Sie bitte mit NEIN und kontaktieren Sie bitte UMGEHEND die Hotline der Firma OPTIPHARM"
    If (MessageBox(s$, vbYesNo Or vbCritical Or vbDefaultButton2) = vbNo) Then
        Call DefErrPop: Exit Function
    End If

    DbNeu% = True
    If Dir(DBname$) <> "" Then Kill DBname$
    Set MerkzettelDB = CreateDatabase(DBname$, dbLangGeneral)

'Tabelle Merkzettel
    Set Td = MerkzettelDB.CreateTableDef("Merkzettel")

    Set Fld = Td.CreateField("Pzn", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 7
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Txt", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 36
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("BestellDatum", dbDate)
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("LieferDatum", dbDate)
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Lief", dbInteger)
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Lm", dbInteger)
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Loesch", dbByte)
    Td.Fields.Append Fld

    ' Indizes für Merkzettel
    Set Idx = Td.CreateIndex()
    Idx.Name = "Pzn"
    Idx.Primary = False
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Pzn")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx

    Set Idx = Td.CreateIndex()
    Idx.Name = "Txt"
    Idx.Primary = False
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Txt")
    Idx.Fields.Append IxFld
    Set IxFld = Idx.CreateField("Pzn")
    Idx.Fields.Append IxFld
    Set IxFld = Idx.CreateField("BestellDatum")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx

    MerkzettelDB.TableDefs.Append Td


'Tabelle Parameter
    Set Td = MerkzettelDB.CreateTableDef("Parameter")

    Set Fld = Td.CreateField("Name", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 30
    Td.Fields.Append Fld

    Set Fld = Td.CreateField("Wert", dbInteger)
    Td.Fields.Append Fld

    ' Indizes für Parameter
    Set Idx = Td.CreateIndex()
    Idx.Name = "Name"
    Idx.Primary = True
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Name")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx

    MerkzettelDB.TableDefs.Append Td
End If
MerkzettelDB.Close
On Error GoTo DefErr

OpenErg% = Merkzettel.OpenDatenbank("", False, False, MerkzettelDB)
Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
Set MerkzettelParaRec = MerkzettelDB.OpenRecordset("Parameter", dbOpenTable)
MerkzettelParaRec.Index = "Name"

On Error Resume Next
l& = MerkzettelDAORec!KuNr
If (Err.Number = 3265) Then
    MerkzettelDAORec.Close
    Err.Clear
    Set Td = MerkzettelDB.TableDefs("Merkzettel")
    Set Fld = Td.CreateField("KuNr", dbLong)
    Td.Fields.Append Fld
    Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
End If
Err.Clear
On Error GoTo DefErr

'If (DbNeu%) Or (HatWinWawi% = 0) Then
'    BESORGT.OpenDatei
'
'    DateiMax& = (BESORGT.DateiLen / BESORGT.RecordLen) - 1
'    For i& = 1 To DateiMax&
'        BESORGT.GetRecord (i& + 1)
'        If (InStr("* ", BESORGT.flag) > 0) And (BESORGT.dat > 0) Then
'            MerkzettelDAORec.AddNew
'
'            MerkzettelDAORec!pzn = BESORGT.pzn
'            MerkzettelDAORec!txt = BESORGT.Text
'            MerkzettelDAORec!BestellDatum = MakeDateStr$(BESORGT.dat)
'
'            If (BESORGT.dt > 0) Then
'                MerkzettelDAORec!LieferDatum = MakeDateStr$(BESORGT.dt)
'            Else
'                MerkzettelDAORec!LieferDatum = "01.01.1980"
'            End If
'
'            MerkzettelDAORec!lief = BESORGT.lief
'            MerkzettelDAORec!lm = BESORGT.lm
'
'            MerkzettelDAORec!loesch = 0
'
'            MerkzettelDAORec.Update
'
'            BESORGT.flag = "#"
'            BESORGT.PutRecord (i& + 1)
'        End If
'    Next i&
'
'    BESORGT.CloseDatei
'End If

OpenCreateMerkzettelDB% = ret%

Call DefErrPop
End Function

Function MakeSortierName$(sKomprimiert$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MakeSortierName$")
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
    
ret = sKomprimiert
    
SQLStr$ = "SELECT TOP 1 * FROM TAXE WHERE Komprimiert<'" + sKomprimiert + "'"
SQLStr = SQLStr + " ORDER BY Komprimiert DESC, SortierName DESC"
TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
If Not (TaxeRec.EOF) Then
    ret = TaxeRec!SortierName + "01"
End If
TaxeRec.Close

MakeSortierName = ret

Call DefErrPop
End Function

