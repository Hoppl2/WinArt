Attribute VB_Name = "modArt2Fabs"
'1.0.1      130308  AE  Einbau der 18-monats-werte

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
    
Public SQLStr$
Public lRecs&

Public ArtikelKonvAbbruch%

Private Const DefErrModul = "Art2Fabs.bas"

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

'UserSection$ = "Computer" + Format(Val(para.user) Mod 10)
UserSection$ = "Computer" + Format(Val(para.User))

'Call wpara.HoleWindowsParameter
'Call wpara.HoleGlobalIniWerte(UserSection$, INI_DATEI, "WinPfleg")

'ast.OpenDatei
'ass.OpenDatei
'arttext.OpenDatei
'nnek.OpenDatei
'erg% = OpenCreateMerkzettelDB%
ArtikelDbOk = 0
If (Artikel.DBvorhanden) Then
    If (Trim(Command) = "") Then
        s$ = "Sollen die SQL-Artikeldaten in die DOS-FABS-Dateien umkopiert werden?" + vbCrLf + vbCrLf
        If (MessageBox(s$, vbYesNo Or vbCritical Or vbDefaultButton2) = vbNo) Then
            End
        End If
    End If

    ArtikelDbOk = Artikel.OpenDB
End If
If (ArtikelDbOk% = 0) Then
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

Call Art2Fabs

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


If (ArtikelDbOk%) Then
    Artikel.CloseDB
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

Function Art2Fabs%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Art2Fabs%")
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
Dim i%, j%, k%, ret%, StammKeyLen%, MitNNEk%, iMonat%
Dim ssatz&, nsatz&, ErrNumber&, lRecs&, sMax&, FabsRecno2&
Dim prozent!
Dim Wert!(50)
Dim h$, h2$, s$, DBname$, pzn$, pzn7$, sKurz$, NewAlpha$
Dim MatchArt As clsMatchArtikel

ret% = True

Load frmArt2Fabs
frmArt2Fabs.Show
frmArt2Fabs.picStatus.Cls

With frmArt2Fabs.picStatus
    .CurrentY = .CurrentY + 150
    h = "Erzeugen der DOS-FABS-Artikeldaten"
    .CurrentX = 450
    frmArt2Fabs.picStatus.Print h;
    DoEvents
End With

With frmArt2Fabs.picProgress
    .Width = 3000
    .Height = frmArt2Fabs.picStatus.TextHeight("Äg") + 30
    .Left = frmArt2Fabs.picStatus.CurrentX + 300
    .Top = frmArt2Fabs.picStatus.CurrentY
    .Cls
    .Visible = True
End With

On Error Resume Next
Kill "artikel.tax"
Kill "artikel1.idx"
Kill "artikel2.idx"
Kill "artikel3.idx"
Kill "astatis.tax"
Kill "astatis.idx"
Kill "astatis2.idx"
Kill "nnaep.dat"
Kill "nnaep.idx"
On Error GoTo DefErr

'If (para.Land = "D") Then
'    StammKeyLen% = 38
'Else
'    StammKeyLen% = 35   '10
'End If
'FabsErrf% = ast.IndexCreate%(0, 7)
'If (FabsErrf% = 0) Then
'    FabsErrf% = ast.IndexCreate%(1, StammKeyLen%)
'End If
''If (FabsErrf% = 0) And (Para1.Land = "A") Then
''    FabsErrf% = IndexCreate%(2, 9)
''End If
'
'FabsErrf% = ass.IndexCreate%(0, 7)
'If (FabsErrf% = 0) Then
'    FabsErrf% = ass.IndexCreate%(1, 13)
'End If
'
'FabsErrf% = nnek.IndexCreate%(0, 7)

ast.OpenDatei
ass.OpenDatei
nnek.OpenDatei
nsatz = 1

Set MatchArt = New clsMatchArtikel
Call MatchArt.InitMatch
    
Dim sRec As New ADODB.Recordset
sMax = 0
SQLStr = "SELECT COUNT(*) AS Anz FROM Artikel WHERE LagerKz<>0"
sRec.Open SQLStr, Artikel.ActiveConn
If (sRec.RecordCount <> 0) Then
    sMax& = sRec!anz
End If
sRec.Close

SQLStr$ = "SELECT * FROM Artikel WHERE LagerKz<>0"
SQLStr = SQLStr + " ORDER BY SortierName"
FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SQLStr, 0)
For ssatz = 1 To sMax
    If (ArtikelAdoRec.EOF) Then
        Exit For
    End If
    
    Call ast.DeleteRecord(1, "0000000", False)
    Call ass.DeleteRecord(1, "0000000")
    Call nnek.DeleteRecord(1, "0000000")
    
    Call Artikel.DB2DOS(ArtikelAdoRec)
    pzn = PznString(ArtikelAdoRec!pzn)
    pzn7 = Mid(pzn, 2)
    
                    
    FabsErrf% = ast.IndexInsert(0, pzn7$, FabsRecno&)
    If (FabsErrf% = 0) Then
        sKurz$ = ast.kurz + ast.meng + ast.meh
        If (para.Land = "D") Then
            sKurz$ = sKurz$ + vbTab + ast.Vnr
        End If
        NewAlpha$ = MatchArt.MakeMatchCode(sKurz$, 2)
        h2$ = Mid$(NewAlpha$, 11, 3)
        Call CharToOem(NewAlpha$, NewAlpha$)
        If (para.Land = "D") Then
            Mid$(NewAlpha$, 11, 3) = h2$
        End If
        
        FabsErrf% = ast.IndexInsert(1, NewAlpha$, FabsRecno2&)
    End If
    
    FabsErrf% = ass.IndexInsert(0, pzn7$, FabsRecno&)
    If (FabsErrf% = 0) Then
        FabsErrf% = ass.IndexInsert(1, ass.ean, FabsRecno&)
    End If
    
    FabsErrf% = nnek.IndexInsert(0, pzn7$, FabsRecno&)
    
    MitNNEk = 0
    SQLStr$ = "SELECT TOP(5)* FROM Lieferungen WHERE PZN = " + pzn
    SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
    LieferungenRec.Open SQLStr, Artikel.ActiveConn
    For j% = 1 To 5
        If (LieferungenRec.EOF) Then
            Exit For
        End If
        
        ass.lldat(j - 1) = Date2OpDatum(LieferungenRec!BelegDatum)
        ass.llief(j - 1) = LieferungenRec!LiefNr
        ass.llrm(j - 1) = LieferungenRec!rm
        ass.llnm(j - 1) = LieferungenRec!nr
        
        nnek.BelegDat(j - 1) = Date2OpDatum(LieferungenRec!BelegDatum)
        nnek.LiefNr(j - 1) = LieferungenRec!LiefNr
        nnek.lm(j - 1) = LieferungenRec!lm
        nnek.rm(j - 1) = LieferungenRec!rm
        nnek.RetMenge(j - 1) = LieferungenRec!RetMenge
        nnek.art(j - 1) = LieferungenRec!art
        nnek.NNAEP(j - 1) = LieferungenRec!NNAEP
        nnek.Beleg(j - 1) = CheckNullStr(LieferungenRec!Beleg)
        MitNNEk = True
        
        LieferungenRec.MoveNext
    Next j
    LieferungenRec.Close
    
    For j% = 0 To 50
        Wert!(j%) = 0
    Next j%
    
    If (Val(pzn) = 225443) Then
        Beep
    End If
    
    SQLStr$ = "SELECT * FROM Abgaben WHERE PZN = " + pzn
    SQLStr = SQLStr + " ORDER BY Datum DESC"
    AbgabenRec.Open SQLStr, Artikel.ActiveConn
    For j% = 1 To 10
        If (AbgabenRec.EOF) Then
            Exit For
        End If
        
        ass.vkdat(10 - j) = Date2OpDatum(AbgabenRec!datum)
        ass.vkmng(10 - j) = AbgabenRec!AbgabeMenge
        
        AbgabenRec.MoveNext
    Next j
    Do
        If (AbgabenRec.EOF) Then
            Exit Do
        End If
        
        iMonat = DateDiff("m", AbgabenRec!datum, Now) + 1
        If (iMonat <= 50) Then
            Wert(iMonat) = Wert(iMonat) + AbgabenRec!AbgabeMenge
        End If
        
        AbgabenRec.MoveNext
    Loop
    AbgabenRec.Close
    
    k = 0
    For j% = 0 To 50
        If (Wert!(j%) > 0) Then
            ass.vkmon(17 - k) = iDate("01" + Format(DateAdd("m", -j + 1, Now), "MMYY"))
            ass.vkmmng(17 - k) = Wert(j)
            k = k + 1
            If (k >= 18) Then
                Exit For
            End If
        End If
    Next j%
    
    ast.pzn = pzn7
    ass.pzn = pzn7
    nnek.pzn = pzn7
    
    ast.PutRecord (ssatz + 1)
    ass.PutRecord (ssatz + 1)
    
    If (MitNNEk) Then
        nnek.PutRecord (nsatz + 1)
        nsatz = nsatz + 1
    End If
    
    If (ssatz Mod 100& = 0&) Then
        prozent = (ssatz / sMax) * 100
        With frmArt2Fabs.picProgress
            frmArt2Fabs.picProgress.Line (0, 0)-((prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
            DoEvents
            
            If (ArtikelKonvAbbruch% = True) Then
                Exit For
            End If
        End With
    End If
    
    ArtikelAdoRec.MoveNext
Next ssatz

ast.erstmax = sMax
ast.PutRecord (1)
ast.CloseDatei
'ast.Reorg

ass.erstmax = sMax
ass.PutRecord (1)
ass.CloseDatei
'ass.Reorg

Art2Fabs = 99

Call DefErrPop
End Function
'


