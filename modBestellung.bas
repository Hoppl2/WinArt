Attribute VB_Name = "modBestellung"
Option Explicit

Private Const DefErrModul = "Bestellung.bas"

Sub Bestellung()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Bestellung")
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
Dim h$

h$ = Trim(MyInputBox("Bestellmenge (1 - 9999):", "Artikel in Bestellung aufnehmen", "1", EDIT_GANZ))
If (h$ <> "") Then
    Call SpeicherBestellung(h$)
End If

Call DefErrPop
End Sub

Sub SpeicherBestellung(sBm$)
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

bMenge% = Val(sBm)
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
Dim i%, j%, km%, bkMax%, erg%, x1%, xheute%, ind%, WINWAWI%, ErrNumber%
Dim ManuellAsatz&, ManuellSsatz&
Dim Aep#, avp#
Dim txt$, xpzn$, AbCode$, wg$, X$, h$, sHerst$, sMeng$
Dim PreisFaktor
Dim ArtName$, ArtMenge$, ArtMeh$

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
    With frmAction
        ArtName$ = Trim(.txtHeader(1).text)
        ArtMenge$ = Trim(.txtHeader(2).text)
        ArtMeh$ = Trim(.txtHeader(3).text)
    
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
    sHerst$ = Left$(Trim(frmAction.txtStammdaten(11).text) + Space$(50), Len(ast.herst))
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


X$ = txt$
X$ = LTrim$(X$)
X$ = RTrim$(X$)
txt$ = Left$(X$ + Space$(35), 35)


km% = Abs(ManuellBm%)
ww.pzn = ManuellPzn$
ww.txt = txt$
ww.Lief = 0
If (ManuellSsatz& > 0) Then
    ww.Lief = ass.Lief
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

''''''''''''
Dim lBekLaufNr&
If (WawiDBok%) Then
    lBekLaufNr& = CalcLaufNr&(ManuellPzn)
    
    Aep# = ww.Aep
'    Call DxToIEEEd(Aep#)
    
    avp# = ww.avp
'    Call DxToIEEEd(avp#)
    
'    SQLStr = "INSERT INTO WawiDat (BekLaufNr) VALUES (" + CStr(lBekLaufNr) + ")"
    SQLStr = "INSERT INTO WawiDat (Pzn) VALUES (" + ManuellPzn + ")"
    Call WawiDB.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    
    SQLStr = "SELECT SCOPE_IDENTITY() AS NewID"
    WawiRec.Open SQLStr$, WawiDB.ActiveConn
    If Not (WawiRec.EOF) Then
        lBekLaufNr& = CheckNullLong(WawiRec!NewId)
        
        SQLStr = "UPDATE WawiDat SET Pzn=" + ManuellPzn$
        SQLStr$ = SQLStr$ + ", " + "Txt='" + SqlString(txt$) + "'"
        SQLStr$ = SQLStr$ + ", " + "Lief=" + CStr(ww.Lief)
        SQLStr$ = SQLStr$ + ", " + "Bm=" + CStr(ww.bm)
        SQLStr$ = SQLStr$ + ", " + "nm=" + CStr(ww.nm)
        SQLStr$ = SQLStr$ + ", " + "km=" + CStr(ww.km)
        SQLStr$ = SQLStr$ + ", " + "asatz=" + CStr(ManuellAsatz)
        SQLStr$ = SQLStr$ + ", " + "ssatz=" + CStr(ManuellSsatz)
        SQLStr$ = SQLStr$ + ", " + "best='" + " " + "'"
        SQLStr$ = SQLStr$ + ", " + "aep=" + uFormat(Aep#, "0.00")
        SQLStr$ = SQLStr$ + ", " + "avp=" + uFormat(avp#, "0.00")
        SQLStr$ = SQLStr$ + ", " + "abl='" + AbCode$ + "'"
        SQLStr$ = SQLStr$ + ", " + "wg='" + wg$ + "'"
        SQLStr$ = SQLStr$ + ", " + "absage=" + "0"
        SQLStr$ = SQLStr$ + ", " + "angebot=" + "0"
        SQLStr$ = SQLStr$ + ", " + "auto='" + " " + "'"
        SQLStr$ = SQLStr$ + ", " + "alt='" + " " + "'"
        SQLStr$ = SQLStr$ + ", " + "nnart=" + "0"
        SQLStr$ = SQLStr$ + ", " + "nnaep=" + "0"
        SQLStr$ = SQLStr$ + ", " + "besorger='" + " " + "'"
        SQLStr$ = SQLStr$ + ", " + "AbholNr=" + "0"
        SQLStr$ = SQLStr$ + ", " + "aktivlief=" + "0"
        SQLStr$ = SQLStr$ + ", " + "aktivind=" + "0"
        SQLStr$ = SQLStr$ + ", " + "zugeordnet='" + "N" + "'"
        SQLStr$ = SQLStr$ + ", " + "zukontrollieren='" + "0" + "'"
        SQLStr$ = SQLStr$ + ", " + "fixiert='" + "0" + "'"
        SQLStr$ = SQLStr$ + ", " + "direkttyp=" + "0"
            
        For j% = 0 To 5
            SQLStr$ = SQLStr$ + ", " + "ActKontrolle" + CStr(j%) + "=" + "111"
        Next j%
        
        SQLStr$ = SQLStr$ + ", " + "actzuordnung=" + "111"
        SQLStr$ = SQLStr$ + ", " + "poslag=" + "0"
        SQLStr$ = SQLStr$ + ", " + "tplatz=" + "0"
        SQLStr$ = SQLStr$ + ", " + "tlager=" + "0"
        SQLStr$ = SQLStr$ + ", " + "herst='" + ww.herst + "'"
        SQLStr$ = SQLStr$ + ", " + "loesch=" + "0"
        SQLStr$ = SQLStr$ + ", " + "status=" + "1"
        SQLStr$ = SQLStr$ + ", " + "IstAltlast=" + "0"
        SQLStr$ = SQLStr$ + ", " + "WuStatus=" + "0"
        SQLStr$ = SQLStr$ + ", " + "LmStatus=" + "0"
        SQLStr$ = SQLStr$ + ", " + "RmStatus=" + "0"
        SQLStr$ = SQLStr$ + ", " + "LmAnzGebucht=" + "0"
        SQLStr$ = SQLStr$ + ", " + "RmAnzGebucht=" + "0"
        SQLStr$ = SQLStr$ + ", " + "IstSchwellArtikel=" + "0"
        SQLStr$ = SQLStr$ + ", " + "OrgZeit=" + "0"
        SQLStr$ = SQLStr$ + ", " + "zr=" + uFormat(-123.45, "0.00")
        SQLStr$ = SQLStr$ + ", " + "ArtikelKz=" + "0"
        SQLStr$ = SQLStr$ + ", " + "ArtikelKz2=" + "0"
        
        SQLStr = SQLStr + ", Name='" + SqlString(ArtName) + "'"
        SQLStr = SQLStr + ", Menge='" + SqlString(ArtMenge) + "'"
        SQLStr = SQLStr + ", Einheit='" + SqlString(ArtMeh) + "'"
        
        SQLStr = SQLStr + " WHERE BekLaufNr=" + CStr(lBekLaufNr)
        Call WawiDB.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
        
        Call ErhoeheCounter
    End If
    WawiRec.Close
        
    Call DefErrPop: Exit Sub
End If
''''''''''''''''''''''''

'If (Dir(WAWI_DB) <> "") Then
'    Set WawiRec = WawiDB.OpenRecordset("WawiDat", dbOpenTable)
'    WawiRec.AddNew
'
''    WawiRec!pzn = Val(ww.pzn)
'    WawiRec!pzn = Val(ManuellPzn)
'    WawiRec!txt = ww.txt
'    WawiRec!Lief = ww.Lief
'
'    WawiRec!bm = ww.bm
'    WawiRec!nm = ww.nm
'    WawiRec!Asatz = ww.Asatz
'    WawiRec!Ssatz = ww.Ssatz
'
'    WawiRec!best = ww.best
'    WawiRec!Aep = ww.Aep
'    WawiRec!avp = ww.avp
'    WawiRec!abl = ww.abl
'    WawiRec!wg = ww.wg
'    WawiRec!km = ww.km
'    WawiRec!absage = ww.absage
'    WawiRec!angebot = ww.angebot
'    WawiRec!auto = ww.auto
'
'    WawiRec!alt = ww.alt
'
'    WawiRec!nnart = ww.nnart
'    WawiRec!NNAEP = ww.NNAEP
'    WawiRec!besorger = ww.besorger
'    WawiRec!AbholNr = ww.AbholNr
'
'    WawiRec!aktivlief = ww.aktivlief
'    WawiRec!aktivind = ww.aktivind
'
'    WawiRec!beklaufnr = ww.beklaufnr
'
'    WawiRec!zugeordnet = ww.zugeordnet
'    WawiRec!zukontrollieren = ww.zukontrollieren
'    WawiRec!fixiert = ww.fixiert
'    WawiRec!DirektTyp = ww.DirektTyp
'
'    For i% = 0 To 5
'        WawiRec.Fields("ActKontrolle" + CStr(i%)) = 111
'    Next i%
'
'    WawiRec!actzuordnung = ww.actzuordnung
'    WawiRec!poslag = ww.poslag
'
'    WawiRec!herst = ww.herst
'
'    WawiRec!loesch = ww.loesch
'    WawiRec!Status = ww.Status
'
'    WawiRec!IstAltLast = ww.IstAltLast
'    WawiRec!WuStatus = ww.WuStatus
'    WawiRec!LmStatus = ww.LmStatus
'    WawiRec!RmStatus = ww.RmStatus
'    WawiRec!LmAnzGebucht = ww.LmAnzGebucht
'    WawiRec!RmAnzGebucht = ww.RmAnzGebucht
'
'    WawiRec!IstSchwellArtikel = ww.IstSchwellArtikel
'    WawiRec!OrgZeit = ww.OrgZeit
'
'    WawiRec!zr = -123.45!
'
'    WawiRec.Update
'
'    Set WawiParaRec = WawiDB.OpenRecordset("Parameter", dbOpenTable)
'    WawiParaRec.index = "Name"
'    Call ErhoeheCounter
'Else
'    ww.SatzLock (1)
'    ww.GetFirstRecord
'    bkMax% = ww.ErstMax + 1
'    ww.ErstMax = bkMax%
'    ww.PutRecord (1)
'    ww.PutRecord (bkMax% + 1)
'    ww.SatzUnLock (1)
'End If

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
Dim WawiParaAdoRec As New ADODB.Recordset

ret% = 0
'With WawiParaRec
'    .Seek "=", ParaName$
'    If (.NoMatch) Then
'        .AddNew
'        WawiParaRec!Name = ParaName$
'        WawiParaRec!Wert = 0
'        .Update
'    Else
'        ret% = WawiParaRec!Wert
'    End If
'End With

On Error Resume Next
WawiParaAdoRec.Close
Err.Clear
On Error GoTo DefErr
SQLStr$ = "SELECT * FROM Parameter WHERE Name='" + ParaName$ + "'"
WawiParaAdoRec.Open SQLStr, WawiDB.ActiveConn
If Not (WawiParaAdoRec.EOF) Then
    ret = CheckNullLong(WawiParaAdoRec!Wert)
End If
WawiParaAdoRec.Close
    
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

'With WawiParaRec
'    .Seek "=", ParaName$
'    If (.NoMatch) Then
'        .AddNew
'        WawiParaRec!Name = ParaName$
'    Else
'        .Edit
'    End If
'    WawiParaRec!Wert = ParaWert%
'    .Update
'End With

On Error Resume Next
lRecs = 0
SQLStr$ = "UPDATE Parameter SET Wert=" + CStr(ParaWert)
SQLStr = SQLStr + " WHERE Name='" + ParaName + "'"
Call WawiDB.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
If (lRecs = 0) Then
    SQLStr = "INSERT INTO Parameter (Name,Wert)"
    SQLStr = SQLStr + " VALUES ('" + ParaName + "'" + "," + CStr(ParaWert)
    SQLStr = SQLStr + ")"
    Call WawiDB.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
End If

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

'CalcLaufNr& = Val(Format(iLaufNr%, "000") + Left$(pzn$, 6))
CalcLaufNr& = Val(Format(iLaufNr%, "000") + Mid(pzn$, 2, 6))

Call DefErrPop
End Function


