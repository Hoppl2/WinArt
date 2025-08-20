Attribute VB_Name = "modFirstArt"
Option Explicit

Public Const WINWAWI_INI = "\USER\WINWAWI.INI"
Public Const WAWI_DB = "wawidat.mdb"

Public MerkzettelDB As Database
Public MerkzettelDAORec As Recordset
Public MerkzettelParaRec As Recordset

Public FabsErrf%
Public FabsRecno&

Public DruckSeite%
Public UserSection$
Public ActBenutzer%

Public ast As clsStamm
Public ass As clsStatistik
Public arttext As clsArttext
'Public taxe As clsTaxe
'Public lif As clsLieferanten
'Public lifzus As clsLiefZusatz
Public BESORGT As clsBesorgt
Public Merkzettel As clsMerkzettel
Public lager As clsLager
'Public lieftext As clsLieftext
Public para As clsOpPara
Public wpara As clsWinPara
Public RabTab As clsRabattTabellen
Public artstat As clsArtStatistik
Public MatchArt As clsMatchArtikelADO
Public MatchHilfsTaxe As clsMatchHilfsTaxeADO

Public ww As clsWawiDat
Public WawiMdb As clsWawiMdb
Public nnek As clsNNEK
Public hTaxe As clsHilfsTaxe

Public sqlop As clsSqlTools

'Public TaxeDB As Database
'Public TaxeRec As Recordset
Public taxeAdoDB As clsTaxeAdoDB
Public TaxeRec As New ADODB.Recordset
Public TaxeAdoDBok%

Public Artikel As clsArtikelDB
Public ArtikelRec As New ADODB.Recordset
Public ArtikelInfoRec As New ADODB.Recordset
Public AbgabenRec As New ADODB.Recordset
Public LieferungenRec As New ADODB.Recordset
Public MerkzettelRec As New ADODB.Recordset
Public MerkzettelRec2 As New ADODB.Recordset
Public SonderPrRec As New ADODB.Recordset
'Public LieferantenzusatzRec As New ADODB.Recordset
'Public AusnahmenRec As New ADODB.Recordset
'Public RabattTabelleRec As New ADODB.Recordset
'Public BmEkTabelleRec As New ADODB.Recordset
Public ArtikelDbOk%
    
Public Hilfstaxe As clsHilfstaxeDB
Public HilfstaxeRec As New ADODB.Recordset

Public INI_DATEI As String

Public SQLStr$
Public lRecs&

Public Asatz&, Ssatz&, Tsatz&, Nsatz&, Hsatz&
Public ArtikelAusMerkzettel%

Public KeinRowColChange%

Public FortschrittAbbruch%
Public FortschrittModus%

Public TaxeDir$, VorabTaxeDir$


Public OrgFontName$
Public ArtikelKonvAbbruch%

Public MerkzettelAktiv%

Dim sVal$(8), ArtikelKonvStr$


Private Const DefErrModul = "FirstArt.bas"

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
Dim i%, erg%, tmp%, ind%, t%, m%, j%, c%, sMax%, stInd%, CheckAufruf%, dHandle%
Dim h$, SQLStr$, DirRet$, FuDate$, CdInfoVer$, s$, pzn$, txt$, sErg$, Uebergabe$


If (Dir$("fistam.dat") = "") Then ChDir "\user"
INI_DATEI = CurDir + "\winop.ini"

Set para = New clsOpPara
Set wpara = New clsWinPara
'Load frmEndeDll
Call wpara.HoleWindowsParameter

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

Set ast = New clsStamm
Set ass = New clsStatistik
Set arttext = New clsArttext
Set Artikel = New clsArtikelDB
'Set taxe = New clsTaxe
Set taxeAdoDB = New clsTaxeAdoDB

Set BESORGT = New clsBesorgt
Set Merkzettel = New clsMerkzettel
Set lager = New clsLager
'Set wpara = New clsWinPara
Set RabTab = New clsRabattTabellen
Set artstat = New clsArtStatistik

Set ww = New clsWawiDat
Set WawiMdb = New clsWawiMdb
Set nnek = New clsNNEK
Set hTaxe = New clsHilfsTaxe
Set Hilfstaxe = New clsHilfstaxeDB

'UserSection$ = "Computer" + Format(Val(para.user) Mod 10)
UserSection$ = "Computer" + Format(Val(para.User))

erg% = 0
    
TaxeAdoDBok = 0
If (taxeAdoDB.DBvorhanden) Then
    TaxeAdoDBok = taxeAdoDB.OpenDB
End If
If (TaxeAdoDBok = 0) Then
    End
End If

If (UCase(Command) = "D") Then
    Call DeleteXlsArtikel("z:\user\firstart\Defekte.csv")
Else
    InsertSichtwahlArtikel
'    ArtikelDbOk = 0
'    If (Artikel.DBvorhanden) Then
'        Call MsgBox("SQL-Artikel bereits vorhanden!")
'Else
'        erg = CreateArtikelDB
'    End If
End If

End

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

Unload frmEndeDll

wpara.ExitEndSub

'TaxeDB.Close
taxeAdoDB.CloseDB


If (ArtikelDbOk%) Then
    Artikel.CloseDB
Else
    ast.CloseDatei
    ass.CloseDatei
    arttext.CloseDatei
    nnek.CloseDatei
    hTaxe.CloseDatei

    On Error Resume Next
    MerkzettelDB.Close
    On Error GoTo DefErr
End If


ast.FreeClass
ass.FreeClass
BESORGT.FreeClass
arttext.FreeClass
RabTab.FreeClass

ww.FreeClass
nnek.FreeClass
hTaxe.FreeClass

Set ast = Nothing
Set ass = Nothing
'Set taxe = Nothing
Set BESORGT = Nothing
Set Merkzettel = Nothing
Set lager = Nothing
Set arttext = Nothing
Set para = Nothing
Set wpara = Nothing
Set RabTab = Nothing
Set artstat = Nothing

Set ww = Nothing
Set WawiMdb = Nothing
Set nnek = Nothing
Set hTaxe = Nothing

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

Sub Ast2String(s$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Ast2String")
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

s$ = ast.abl + MKD(ast.aep) + Chr$(ast.ArtGruppe) + MKD(ast.avp) + ast.gc + ast.herst + ast.ka + ast.kas + ast.kasz + MKD(ast.kp) + ast.kurz + ast.kz + ast.Lac
s$ = s$ + ast.lic + ast.meh + ast.meng + ast.meng2 + ast.mw + ast.pzn + ast.pzn2 + ast.rez + ast.vc + ast.Vnr + ast.wg + CStr(ast.zuza)

Call DefErrPop
End Sub
Sub Ass2String(s$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Ass2String")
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

s$ = MKI(ass.abl1) + MKI(ass.abl2)
For i% = 0 To 3
    s$ = s$ + Chr$(Abs(ass.akt(i%))) + Chr$(Abs(ass.Max(i%))) + Chr$(Abs(ass.Min(i%))) + MKI(ass.quart(i%))
Next i%
s$ = s$ + MKI(ass.anlage) + MKI(ass.bm) + ass.ean + MKI(ass.flager) + MKI(ass.fmm) + MKI(ass.fplatz)
s$ = s$ + ass.halt + ass.lac2 + MKI(ass.lag) + ass.lagbew + Chr(ass.lief) + MKD(ass.lld)
For i% = 0 To 4
    s$ = s$ + MKI(ass.lldat(i%)) + MKI(ass.llief(i%)) + MKI(ass.llnm(i%)) + MKI(ass.llrm(i%))
Next i%
s$ = s$ + MKI(ass.llm) + MKI(ass.mm) + MKD(ass.opt) + MKI(ass.pk) + MKI(ass.poslag) + ass.pp + ass.pzn
s$ = s$ + MKI(ass.quarttag) + ass.rest + MKI(ass.tlager) + MKI(ass.tmm) + MKI(ass.tplatz) + MKI(ass.vbm)
For i% = 0 To 9
    s$ = s$ + MKI(ass.vkdat(i%)) + MKI(ass.vkmng(i%))
Next i%
For i% = 0 To 17
    s$ = s$ + MKI(ass.vkmmng(i%)) + MKI(ass.vkmon(i%))
Next i%
s$ = s$ + MKI(ass.vmm)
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

Function CreateArtikelDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CreateArtikelDB%")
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
Dim i%, ret%, DbOk%, KonvertAusDOS%
Dim ErrNumber&, lRecs&
Dim h$, h2$, s$, DBname$

Dim DB As Database
Dim Td As TableDef
Dim Idx As Index
Dim Fld As Field
Dim IxFld As Field
Dim lRec2 As New ADODB.Recordset

ret% = True

Load frmArtikelKonv
frmArtikelKonv.Caption = "Erstbelegung SQL-Artikel"
frmArtikelKonv.Show
frmArtikelKonv.picStatus.Cls

If (Artikel.SqlServerDB) Then
    With frmArtikelKonv.picStatus
        .CurrentY = .CurrentY + 150
        ArtikelKonvStr = "Erzeugen der SQL-Datenbank"
        .CurrentX = 450
        frmArtikelKonv.picStatus.Print ArtikelKonvStr;
        DoEvents
    End With
    
    'Call SqlCreateDatabase(ArtikelConn, ArtikelComm, DBname, DBname, "u:\user")
    Artikel.CreateDB
    
    'Tabelle Artikel
    ''''''''''
    SQLStr = "CREATE TABLE Artikel ("

    SQLStr = SQLStr + "LagerKz TinyInt"
    
    SQLStr = SQLStr + ", PZN  int  PRIMARY KEY"
    SQLStr = SQLStr + ", Name  VarChar(48)"
    SQLStr = SQLStr + ", Menge  VarChar(7)"
    SQLStr = SQLStr + ", Einheit  VarChar(2)"
    SQLStr = SQLStr + ", EK  decimal(10,2)"
    SQLStr = SQLStr + ", KP  decimal(10,2)"
    SQLStr = SQLStr + ", VK  decimal(10,2)"
    SQLStr = SQLStr + ", MWST  char(1)"
    SQLStr = SQLStr + ", KzAufschlag char(1)"
    
    SQLStr = SQLStr + ", SortierName  VarChar(48)"
    SQLStr = SQLStr + ", Komprimiert  VarChar(48)"
    
    SQLStr = SQLStr + ", HerstellerKB  VarChar(5)"
    SQLStr = SQLStr + ", Lic  char(1)"
    SQLStr = SQLStr + ", VC  char(1)"
    SQLStr = SQLStr + ", GC  VarChar(2)"
    SQLStr = SQLStr + ", Lac  char(1)"
    SQLStr = SQLStr + ", Rez  VarChar(2)"
    SQLStr = SQLStr + ", Kas  VarChar(3)"
    SQLStr = SQLStr + ", Kasz  VarChar(2)"
    SQLStr = SQLStr + ", VNr  VarChar(10)"
    SQLStr = SQLStr + ", Kz  char(1)"
    SQLStr = SQLStr + ", Abl  char(1)"
    SQLStr = SQLStr + ", WG  int"
    SQLStr = SQLStr + ", Zuza  int"
    
    SQLStr = SQLStr + ", Poslag  int"
    SQLStr = SQLStr + ", OptBM  decimal(10,1)"
    SQLStr = SQLStr + ", Lief  int"    'SmallInt"
    SQLStr = SQLStr + ", BM  int"
    SQLStr = SQLStr + ", MM  int"
    SQLStr = SQLStr + ", vBM  int"
    SQLStr = SQLStr + ", vMM  int"
    SQLStr = SQLStr + ", halt char(1)"
    SQLStr = SQLStr + ", LetztLieferDatum  datetime"
    SQLStr = SQLStr + ", LetztLieferMenge  int"
    SQLStr = SQLStr + ", AblaufDatum1  datetime"
    SQLStr = SQLStr + ", AblaufDatum2  datetime"
    SQLStr = SQLStr + ", Lag  int"
    SQLStr = SQLStr + ", pp char(1)"
    SQLStr = SQLStr + ", Ean  char(13)"
    SQLStr = SQLStr + ", AnlageDatum  datetime"
    SQLStr = SQLStr + ", TaraPlatz  int"
    SQLStr = SQLStr + ", TaraLager  int"
    SQLStr = SQLStr + ", TaraMM  int"
    SQLStr = SQLStr + ", FilialePlatz  int"
    SQLStr = SQLStr + ", FilialeLager  int"
    SQLStr = SQLStr + ", FilialeMM  int"
    SQLStr = SQLStr + ", Pk  int"
    SQLStr = SQLStr + ", LagerBew char(1)"
    SQLStr = SQLStr + ", Lac2  char(1)"
    SQLStr = SQLStr + ", RowaÜberlagerKz char(1)"
    
    For i = 1 To 4
        SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "  int"
        SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "  int"
        SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "  int"
    Next i
    
    SQLStr = SQLStr + ", ArtGruppe  SmallInt"
    SQLStr = SQLStr + ", PZN2  int"
    SQLStr = SQLStr + ", Menge2  VarChar(5)"
    SQLStr = SQLStr + ", Kontrolle char(2)"

    SQLStr = SQLStr + ", NGrösse  VarChar(2)"
    SQLStr = SQLStr + ", StdMenge  int"
    SQLStr = SQLStr + ", Zuzahlung  VarChar(7)"
    
    SQLStr = SQLStr + ", WG1  char(1)"
    SQLStr = SQLStr + ", WG2  char(1)"
    SQLStr = SQLStr + ", Lief2  int"    'SmallInt"
    
    SQLStr = SQLStr + ")"
'    ArtikelComm.CommandText = SQLStr$
'    ArtikelComm.CommandTimeout = 120
'    ArtikelComm.Execute
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

    For i = 1 To 4
        Select Case i
            Case 1
                SQLStr$ = "CREATE INDEX KOMPRIMIERT ON Artikel(Komprimiert,SortierName)"
            Case 2
                SQLStr$ = "CREATE INDEX NAME ON Artikel(SortierName)"
            Case 3
'                SQLStr$ = "CREATE INDEX MATCHCODE ON Artikel(MatchCode,Menge,HerstellerKB)"
                SQLStr$ = "CREATE INDEX HERSTELLER ON Artikel(HerstellerKB)"
            Case 4
                SQLStr$ = "CREATE INDEX BARCODE ON Artikel(Ean)"
        End Select
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    Next i

    
    SQLStr = "CREATE TABLE Abgaben ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", Datum  datetime"
    SQLStr = SQLStr + ", AbgabeMenge  int"
    SQLStr = SQLStr + ", Link  int"
    SQLStr = SQLStr + ", LöschKz  TinyInt"
    SQLStr = SQLStr + ")"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    SQLStr$ = "CREATE INDEX Pzn ON Abgaben(PZN,Datum)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)


    SQLStr = "CREATE TABLE Lieferungen ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", BelegDatum  datetime"
    SQLStr = SQLStr + ", LiefNr int"
    SQLStr = SQLStr + ", LM  int"
    SQLStr = SQLStr + ", RM  int"
    SQLStr = SQLStr + ", NR  int"
    SQLStr = SQLStr + ", RetMenge  int"
    SQLStr = SQLStr + ", Art  SmallInt"
    SQLStr = SQLStr + ", NNAEP  decimal(10,2)"
    SQLStr = SQLStr + ", Beleg  VarChar(10)"
    SQLStr = SQLStr + ", KuNr int"
    SQLStr = SQLStr + ")"
    
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    SQLStr$ = "CREATE INDEX Pzn ON Lieferungen(PZN,BelegDatum)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    
    'Tabelle ArtikelInfo
    ''''''''''
    SQLStr = "CREATE TABLE ArtikelInfo ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", Pzn int NOT NULL"
    SQLStr = SQLStr + ", LaufNr int NOT NULL"
    SQLStr = SQLStr + ", TextZeile char(60) NOT NULL"
    SQLStr = SQLStr + ")"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

'    SQLStr = "ALTER TABLE LieferantenInfo ADD PRIMARY KEY (Id);"
''    SQLStr = "CREATE INDEX Id on LieferantenInfo (Id)"
'    LieferantenDB.Execute (SQLStr)
'    DBEngine.Idle dbRefreshCache

    SQLStr = "CREATE INDEX Pzn on ArtikelInfo (Pzn, LaufNr)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    
    SQLStr = "CREATE TABLE SonderPreise ("
    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", GültigAb  datetime"
    SQLStr = SQLStr + ", GültigBis  datetime"
    SQLStr = SQLStr + ", AuswahlKz  VarChar(20)"
    SQLStr = SQLStr + ", SonderPreis  decimal(10,2)"
    SQLStr = SQLStr + ", LöschKz  TinyInt"
    SQLStr = SQLStr + ")"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    SQLStr$ = "CREATE INDEX Pzn ON SonderPreise(PZN,GültigAb)"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)


    
    On Error Resume Next
    SQLStr = "SELECT * FROM sys.tables"
    ArtikelRec.Open SQLStr, Artikel.ActiveConn
    Do
        If (ArtikelRec.EOF) Then
            Exit Do
        End If
    
        SQLStr = "SELECT c.name AS column_name"
    '    SQLStr = SQLStr + "    ,c.column_id"
    '    SQLStr = SQLStr + "    ,SCHEMA_NAME(t.schema_id) AS type_schema"
        SQLStr = SQLStr + "    ,t.name AS type_name"
    '    SQLStr = SQLStr + "    ,t.is_user_defined"
    '    SQLStr = SQLStr + "    ,t.is_assembly_type"
    '    SQLStr = SQLStr + "    ,c.max_length"
    '    SQLStr = SQLStr + "    ,c.precision"
    '    SQLStr = SQLStr + "    ,c.scale"
        SQLStr = SQLStr + " FROM sys.columns AS c"
        SQLStr = SQLStr + " JOIN sys.types AS t ON c.user_type_id=t.user_type_id"
        SQLStr = SQLStr + " WHERE c.object_id = OBJECT_ID('" + ArtikelRec!Name + "')"
        SQLStr = SQLStr + " ORDER BY c.column_id;"
        lRec2.Open SQLStr, Artikel.ActiveConn
        Do
            If (lRec2.EOF) Then
                Exit Do
            End If
    
            h2 = UCase(lRec2!type_name)
            If (h2 = "CHAR") Or (h2 = "VARCHAR") Then
                SQLStr = "ALTER TABLE " + ArtikelRec!Name + " ADD  DEFAULT '' FOR [" + lRec2!column_name + "]"
            Else
                SQLStr = "ALTER TABLE " + ArtikelRec!Name + " ADD  DEFAULT ((0)) FOR [" + lRec2!column_name + "]"
    '            ArtikelComm.CommandText = SQLStr$
    '            ArtikelComm.CommandTimeout = 120
    '            ArtikelComm.Execute
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
    
    '        h = h + LieferantenRec!column_name + "   " + LieferantenRec!type_name + vbCrLf
    
            lRec2.MoveNext
        Loop
        lRec2.Close
    '    MsgBox (h)
    
    '    h = h + LieferantenRec!Name + vbCrLf
    
        ArtikelRec.MoveNext
    Loop
    ArtikelRec.Close
    Err.Clear
    On Error GoTo DefErr
    'MsgBox (h)
    
    
    Hilfstaxe.CreateDB
    
    'Tabelle Artikel
    ''''''''''
    SQLStr = "CREATE TABLE Artikel ("

    SQLStr = SQLStr + "Id int IDENTITY PRIMARY KEY"
    SQLStr = SQLStr + ", PZN  int"
    SQLStr = SQLStr + ", Name  VarChar(48)"
    SQLStr = SQLStr + ", Menge  VarChar(7)"
    SQLStr = SQLStr + ", Einheit  VarChar(2)"
    SQLStr = SQLStr + ", EK  decimal(10,2)"
    SQLStr = SQLStr + ", KP  decimal(10,2)"
    SQLStr = SQLStr + ", VK  decimal(10,2)"
    SQLStr = SQLStr + ", Gstufe  VarChar(8)"
    
    SQLStr = SQLStr + ", MWST  VarChar(1)"
    SQLStr = SQLStr + ", ArzneiBuch  VarChar(2)"
    SQLStr = SQLStr + ", MinAns      VarChar(1)"
    SQLStr = SQLStr + ", wg          VarChar(1)"
    SQLStr = SQLStr + ", vc          VarChar(1)"
    SQLStr = SQLStr + ", vDatum      VarChar(4)"
    SQLStr = SQLStr + ", lichts      VarChar(1)"
    SQLStr = SQLStr + ", SepVen      VarChar(1)"
    SQLStr = SQLStr + ", cave        VarChar(1)"
    SQLStr = SQLStr + ", aufbew      VarChar(2)"
    SQLStr = SQLStr + ", sucht       VarChar(1)"
    SQLStr = SQLStr + ", vet         VarChar(1)"
    SQLStr = SQLStr + ", rez         VarChar(2)"
    SQLStr = SQLStr + ", gal         VarChar(1)"
    SQLStr = SQLStr + ", Status      VarChar(1)"
    SQLStr = SQLStr + ", lager1      VarChar(1)"
    SQLStr = SQLStr + ", lager2      VarChar(1)"
    SQLStr = SQLStr + ", alkohol     VarChar(1)"
    SQLStr = SQLStr + ", TextSatz    Float"
    SQLStr = SQLStr + ", Abgrenz     VarChar(2)"
    SQLStr = SQLStr + ", kas         VarChar(3)"
    SQLStr = SQLStr + ", Gruppe      VarChar(1)"
    
    SQLStr = SQLStr + ", SortierName  VarChar(48)"
    SQLStr = SQLStr + ", Komprimiert  VarChar(48)"
    
    SQLStr = SQLStr + ")"
    Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

    For i = 1 To 3
        Select Case i
            Case 1
                SQLStr$ = "CREATE INDEX KOMPRIMIERT ON Artikel(Komprimiert,SortierName)"
            Case 2
                SQLStr$ = "CREATE INDEX NAME ON Artikel(SortierName)"
            Case 3
                SQLStr$ = "CREATE INDEX PZN ON Artikel(PZN)"
        End Select
        Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    Next i
End If

With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents

Call InsertXlsArtikel("z:\user\firstart\Freiwahl.csv", "F", 7)
Call InsertXlsArtikel("z:\user\firstart\General.csv", "G")
Call InsertXlsArtikel("z:\user\firstart\Sicht.csv", "s")
Call InsertXlsArtikel("z:\user\firstart\Notfall.csv", "D")
Call InsertXlsArtikel("z:\user\firstart\Verband.csv", "V", 4)
Call InsertXlsArtikel("z:\user\firstart\Labor.csv")
Call InsertXlsArtikel("z:\user\firstart\Kühl.csv")

Call MessageBox("Erstbefüllung der SQL-Artikel ABGESCHLOSSEN !", vbInformation)

CreateArtikelDB = 99

Call DefErrPop
End Function
'

Function InsertSichtwahlArtikel%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertSichtbarArtikel%")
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
'Dim j%, k%, l%, m%, val2%, wg%, X%, iMenge%, erg%, xAktiv%, SchonDa%, Prozent%, iLm%, iAnz%, iVal%(4)
'Dim iSum%, iDt%, iLief%, menge%, ind%
'Dim LetztLiefDat%, LetztLM%, iLlDat%, iLLM%
'Dim i&, AltRecno&, lRecs&, MaxDS&, AktPzn&
'Dim dBm!
'Dim h$, h2$, Key$, txt$, AltKey$, pzn$, SortierName$, Komprimiert$, sKurz$, bText$

Dim j%, l%, erg%, Prozent%, SchonDa%, xAktiv%, iLm%, CSV_ID%, DATEI_ID%, gef%, x%, ind%, iWg%
Dim i&, MaxDS&, AltRecno&, lRecs&, AktPzn&, ErrNumber&
Dim AltKey$, pzn$, bText$, h$, h2$, CsvDatei$, sLac$

CsvDatei = "z:\user\firstart\Sicht.csv"
sLac = "s"
iWg = 0

Load frmArtikelKonv
frmArtikelKonv.Caption = "Erstbelegung SQL-Artikel"
frmArtikelKonv.Show
frmArtikelKonv.picStatus.Cls

Artikel.OpenDB

With frmArtikelKonv.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Import: " + CsvDatei
    .CurrentX = 450
    frmArtikelKonv.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

Set MatchArt = New clsMatchArtikelADO
Call MatchArt.InitMatch

If (Dir$(CsvDatei) <> "") Then
    CSV_ID% = FreeFile
    Open CsvDatei For Input As #CSV_ID%
    Do
        If (EOF(CSV_ID%)) Then
            Exit Do
        End If
        
        Line Input #CSV_ID%, h$
        
        h = h + ";"
        For i = 1 To 8
            ind = InStr(h, ";")
            If (ind > 0) Then
                sVal(i) = Trim(Left(h, ind - 1))
                h = Mid(h, ind + 1)
            End If
        Next i
        
        pzn = sVal(8)
        If (Val(pzn) > 0) Then
'            If (Val(pzn) = 1921682) Then
'                Beep
'            End If
            
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(pzn$)
            ArtikelRec.Open SQLStr, Artikel.ActiveConn
            SchonDa = (ArtikelRec.EOF = False)
            ArtikelRec.Close
            
            If Not (SchonDa) Then
                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
                If (TaxeRec.EOF = False) Then
                    Call Taxe2ast(pzn$)
                    If (sLac <> "") Then
                        ast.Lac = sLac
                    End If
                    If (iWg > 0) Then
                        ast.wg = iWg
                    End If
                    Call InsertArtikel
                Else
                    TaxeRec.Close
                End If
            End If
        End If
    Loop
    Close #CSV_ID%
End If


With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents

Artikel.CloseDB

'If (MerkzettelDAORec.RecordCount > 0) Then
'    MaxDS = MerkzettelDAORec!anz
'
'    AktPzn = -1
'    i = 0
'    Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'    MerkzettelDAORec.Index = "Pzn"
'    Do
'        If (MerkzettelDAORec.EOF) Then
'            Exit Do
'        End If
'
'        pzn$ = MerkzettelDAORec!pzn
'        If (pzn = "7233776") Then
'            Beep
'        End If
'
'        If (Val(pzn) <> AktPzn) Then
'            If (AktPzn >= 0) Then
'                erg = InsertDosMerkzettel(PznString(AktPzn))
'                frmArtikelKonv.lstMerkzettel.Clear
'            End If
'            AktPzn = Val(pzn)
'
'            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(pzn$)
'            ArtikelRec.Open SQLStr, Artikel.ActiveConn
'            SchonDa = (ArtikelRec.EOF = False)
'            ArtikelRec.Close
'
'            If Not (SchonDa) Then
'                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
'                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'                If (TaxeRec.EOF = False) Then
'                    Call Taxe2ast(pzn$)
'                Else
'                    Call ast.DeleteRecord(0, pzn, 0)
'
'                    bText$ = MerkzettelDAORec!txt
'                    If (pzn$ = "9999999") Then
'                        h$ = RTrim(bText)
'                        Call OemToChar(h$, h$)
'                        ast.kurz = h$
'                        ast.meng = ""
'                        ast.meh = ""
'                    Else
'                        h$ = RTrim(Left$(bText, 34))
'                        Call OemToChar(h$, h$)
'                        l% = Len(h$)
'                        xAktiv% = False
'                        For j% = l% To 2 Step -1
'                            h2$ = Mid$(h$, j%, 1)
'                            If (h2$ = " ") Then Exit For
'                            If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
'                            If (InStr("xX", h2$) > 0) Then xAktiv% = True
'                        Next j%
'                        If (j% > 2) Then
'                            ast.kurz = Left$(h$, j%)
'                            ast.meng = Mid$(h$, j% + 1)
'                        Else
'                            ast.kurz = h$
'                            ast.meng = ""
'                        End If
'                        ast.meh = Mid$(bText$, 35)
'                    End If
'                End If
'                TaxeRec.Close
'
'                erg = InsertDosArtikel(pzn, 0, 0)
'            End If
'        End If
'
'        If (SchonDa) Then
'    '        Beep
'        Else
'            iLm% = MerkzettelDAORec!lm
'            h2$ = Format(MerkzettelDAORec!LieferDatum, "DDMMYY")
''            h$ = "1" + vbTab + Format(iDate(h2$), "00000")
'            h$ = CStr(Abs(iLm <> 0)) + vbTab + Format(iDate(h2$), "00000")
'            h$ = h$ + vbTab + Format(iLm%, "0") + vbTab + Format(MerkzettelDAORec!lief, "0")
'            h$ = h$ + vbTab + Format(MerkzettelDAORec!KuNr, "0")
'            h$ = h$ + vbTab + Format(MerkzettelDAORec!Ek, "0.00") + vbTab
'            frmArtikelKonv.lstMerkzettel.AddItem h$
'        End If
'
'        i = i + 1
'        If (i Mod 10& = 0&) Then
'            Prozent = (i / MaxDS) * 100
'            With frmArtikelKonv.picProgress
'                frmArtikelKonv.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
'                DoEvents
'
'                If (ArtikelKonvAbbruch% = True) Then
'                    Exit Do
'                End If
'            End With
'        End If
'
'        MerkzettelDAORec.MoveNext
'    Loop
'End If
'If (frmArtikelKonv.lstMerkzettel.ListCount > 0) Then
'    erg = InsertDosMerkzettel(PznString(AktPzn))
'End If
'MerkzettelDB.Close
'
'With frmArtikelKonv.picProgress
'    .Visible = False
'End With
'
'With frmArtikelKonv.picStatus
'    .CurrentX = 90
'    .FontName = "Symbol"
'    frmArtikelKonv.picStatus.Print Chr$(214)
'    .FontName = OrgFontName
'End With
DoEvents


Call DefErrPop
End Function

Function InsertXlsArtikel%(CsvDatei$, Optional sLac$ = "", Optional iWg = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertXlsArtikel%")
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
'Dim j%, k%, l%, m%, val2%, wg%, X%, iMenge%, erg%, xAktiv%, SchonDa%, Prozent%, iLm%, iAnz%, iVal%(4)
'Dim iSum%, iDt%, iLief%, menge%, ind%
'Dim LetztLiefDat%, LetztLM%, iLlDat%, iLLM%
'Dim i&, AltRecno&, lRecs&, MaxDS&, AktPzn&
'Dim dBm!
'Dim h$, h2$, Key$, txt$, AltKey$, pzn$, SortierName$, Komprimiert$, sKurz$, bText$

Dim j%, l%, erg%, Prozent%, SchonDa%, xAktiv%, iLm%, CSV_ID%, DATEI_ID%, gef%, x%, ind%
Dim i&, MaxDS&, AltRecno&, lRecs&, AktPzn&, ErrNumber&
Dim AltKey$, pzn$, bText$, h$, h2$

With frmArtikelKonv.picStatus
    .CurrentY = .CurrentY + 150
    ArtikelKonvStr = "Import: " + CsvDatei
    .CurrentX = 450
    frmArtikelKonv.picStatus.Print ArtikelKonvStr;
    DoEvents
End With

Set MatchArt = New clsMatchArtikelADO
Call MatchArt.InitMatch

If (Dir$(CsvDatei) <> "") Then
    CSV_ID% = FreeFile
    Open CsvDatei For Input As #CSV_ID%
    Do
        If (EOF(CSV_ID%)) Then
            Exit Do
        End If
        
        Line Input #CSV_ID%, h$
        
        h = h + ";"
        For i = 1 To 8
            ind = InStr(h, ";")
            If (ind > 0) Then
                sVal(i) = Trim(Left(h, ind - 1))
                h = Mid(h, ind + 1)
            End If
        Next i
        
        pzn = sVal(8)
        If (Val(pzn) > 0) Then
            If (Val(pzn) = 1921682) Then
                Beep
            End If
            
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(pzn$)
            ArtikelRec.Open SQLStr, Artikel.ActiveConn
            SchonDa = (ArtikelRec.EOF = False)
            ArtikelRec.Close
            
            If Not (SchonDa) Then
                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
                If (TaxeRec.EOF = False) Then
                    Call Taxe2ast(pzn$)
                    If (sLac <> "") Then
                        ast.Lac = sLac
                    End If
                    If (iWg > 0) Then
                        ast.wg = iWg
                    End If
                    Call InsertArtikel
                Else
                    TaxeRec.Close
                End If
            End If
        End If
    Loop
    Close #CSV_ID%
End If


With frmArtikelKonv.picStatus
    .CurrentX = 90
    .FontName = "Symbol"
    frmArtikelKonv.picStatus.Print Chr$(214)
    .FontName = OrgFontName
End With
DoEvents

'If (MerkzettelDAORec.RecordCount > 0) Then
'    MaxDS = MerkzettelDAORec!anz
'
'    AktPzn = -1
'    i = 0
'    Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'    MerkzettelDAORec.Index = "Pzn"
'    Do
'        If (MerkzettelDAORec.EOF) Then
'            Exit Do
'        End If
'
'        pzn$ = MerkzettelDAORec!pzn
'        If (pzn = "7233776") Then
'            Beep
'        End If
'
'        If (Val(pzn) <> AktPzn) Then
'            If (AktPzn >= 0) Then
'                erg = InsertDosMerkzettel(PznString(AktPzn))
'                frmArtikelKonv.lstMerkzettel.Clear
'            End If
'            AktPzn = Val(pzn)
'
'            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(pzn$)
'            ArtikelRec.Open SQLStr, Artikel.ActiveConn
'            SchonDa = (ArtikelRec.EOF = False)
'            ArtikelRec.Close
'
'            If Not (SchonDa) Then
'                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
'                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'                If (TaxeRec.EOF = False) Then
'                    Call Taxe2ast(pzn$)
'                Else
'                    Call ast.DeleteRecord(0, pzn, 0)
'
'                    bText$ = MerkzettelDAORec!txt
'                    If (pzn$ = "9999999") Then
'                        h$ = RTrim(bText)
'                        Call OemToChar(h$, h$)
'                        ast.kurz = h$
'                        ast.meng = ""
'                        ast.meh = ""
'                    Else
'                        h$ = RTrim(Left$(bText, 34))
'                        Call OemToChar(h$, h$)
'                        l% = Len(h$)
'                        xAktiv% = False
'                        For j% = l% To 2 Step -1
'                            h2$ = Mid$(h$, j%, 1)
'                            If (h2$ = " ") Then Exit For
'                            If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
'                            If (InStr("xX", h2$) > 0) Then xAktiv% = True
'                        Next j%
'                        If (j% > 2) Then
'                            ast.kurz = Left$(h$, j%)
'                            ast.meng = Mid$(h$, j% + 1)
'                        Else
'                            ast.kurz = h$
'                            ast.meng = ""
'                        End If
'                        ast.meh = Mid$(bText$, 35)
'                    End If
'                End If
'                TaxeRec.Close
'
'                erg = InsertDosArtikel(pzn, 0, 0)
'            End If
'        End If
'
'        If (SchonDa) Then
'    '        Beep
'        Else
'            iLm% = MerkzettelDAORec!lm
'            h2$ = Format(MerkzettelDAORec!LieferDatum, "DDMMYY")
''            h$ = "1" + vbTab + Format(iDate(h2$), "00000")
'            h$ = CStr(Abs(iLm <> 0)) + vbTab + Format(iDate(h2$), "00000")
'            h$ = h$ + vbTab + Format(iLm%, "0") + vbTab + Format(MerkzettelDAORec!lief, "0")
'            h$ = h$ + vbTab + Format(MerkzettelDAORec!KuNr, "0")
'            h$ = h$ + vbTab + Format(MerkzettelDAORec!Ek, "0.00") + vbTab
'            frmArtikelKonv.lstMerkzettel.AddItem h$
'        End If
'
'        i = i + 1
'        If (i Mod 10& = 0&) Then
'            Prozent = (i / MaxDS) * 100
'            With frmArtikelKonv.picProgress
'                frmArtikelKonv.picProgress.Line (0, 0)-((Prozent * .ScaleWidth) \ 100, .ScaleHeight), vbBlack&, BF
'                DoEvents
'
'                If (ArtikelKonvAbbruch% = True) Then
'                    Exit Do
'                End If
'            End With
'        End If
'
'        MerkzettelDAORec.MoveNext
'    Loop
'End If
'If (frmArtikelKonv.lstMerkzettel.ListCount > 0) Then
'    erg = InsertDosMerkzettel(PznString(AktPzn))
'End If
'MerkzettelDB.Close
'
'With frmArtikelKonv.picProgress
'    .Visible = False
'End With
'
'With frmArtikelKonv.picStatus
'    .CurrentX = 90
'    .FontName = "Symbol"
'    frmArtikelKonv.picStatus.Print Chr$(214)
'    .FontName = OrgFontName
'End With
DoEvents



On Error Resume Next
Kill "menglist.dat"
Kill "haltbar.dat"
Kill "haltbarv.dat"
Kill "rowahalt.dat"
Kill "rowalist.dat"
Kill "rowafakt.dat"
Kill "menglxxx.dat"
Kill "rowainv.dat"
Kill CurDir + "\rowa\*.*"

h$ = "lageranf.dat"
If (Dir(h$) <> "") Then
    DATEI_ID = FileOpen(h$, "RW")
    h = Chr$(0) + Chr$(0)
    Put #DATEI_ID, , h
    Close #DATEI_ID
End If

h$ = "message.dat"
If (Dir(h$) <> "") Then
    DATEI_ID = FileOpen(h$, "RW")
    h = Chr$(0) + Chr$(0)
    Put #DATEI_ID, , h
    Close #DATEI_ID
End If
On Error GoTo DefErr

Call DefErrPop
End Function

Function InsertArtikel%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertArtikel%")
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
Dim j%, k%, m%, val2%, wg%, x%, iMenge%, iPoslag%
Dim i&, AltRecno&, lRecs&, StdMenge&
Dim h$, h2$, Key$, txt$, AltKey$, SortierName$, Komprimiert$, sKurz$, NGrösse$, Zuzahlung$, pzn$
Dim ArtName$, ArtMenge$, ArtMeh$

pzn = sVal(8)
iPoslag = Val(sVal(3))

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
SQLStr = SQLStr + " LagerKz=" + CStr(1)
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

SQLStr = SQLStr + ", Poslag=" + CStr(iPoslag)
SQLStr = SQLStr + ", BM=" + "1"
SQLStr = SQLStr + ", Ean='" + SqlString(ass.ean) + "'"
        
h = sVal(1) 'OpDatum2String(ass.lld)
SQLStr = SQLStr + ", LetztLieferDatum='" + h + "'"

SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(iPoslag)
'
h = Format(Now, "DD.MM.YYYY") ' OpDatum2String(ass.anlage)
SQLStr = SQLStr + ", AnlageDatum='" + h + "'"

SQLStr = SQLStr + " WHERE Pzn=" + pzn$
Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

            
SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR,Art,NNAEP,Beleg,KuNr)"
SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + sVal(1) + "'" + "," + CStr(1)
SQLStr = SQLStr + "," + CStr(iPoslag) + "," + CStr(iPoslag) + "," + "0"
SQLStr = SQLStr + "," + CStr(9) + "," + uFormat(ast.aep, "0.00") + "," + "'" + sVal(2) + "'" + "," + "0"
SQLStr = SQLStr + ")"
Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        

'If (AssDa) Then
'    For j% = 1 To 5
'        x% = ass.lldat(j% - 1)
'        If (x <> 0) Then
''            h = sDate(X)
''            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'            h = OpDatum2String(x)
'            SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR)"
'            SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + h + "'" + "," + CStr(ass.llief(j - 1))
'            SQLStr = SQLStr + "," + CStr(ass.llrm(j - 1) + ass.llnm(j - 1))
'            SQLStr = SQLStr + "," + CStr(ass.llrm(j - 1)) + "," + CStr(ass.llnm(j - 1))
'            SQLStr = SQLStr + ")"
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'        End If
'    Next j%
'End If

Call DefErrPop
End Function

Function DeleteXlsArtikel%(CsvDatei$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DeleteXlsArtikel%")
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
'Dim j%, k%, l%, m%, val2%, wg%, X%, iMenge%, erg%, xAktiv%, SchonDa%, Prozent%, iLm%, iAnz%, iVal%(4)
'Dim iSum%, iDt%, iLief%, menge%, ind%
'Dim LetztLiefDat%, LetztLM%, iLlDat%, iLLM%
'Dim i&, AltRecno&, lRecs&, MaxDS&, AktPzn&
'Dim dBm!
'Dim h$, h2$, Key$, txt$, AltKey$, pzn$, SortierName$, Komprimiert$, sKurz$, bText$

Dim j%, l%, erg%, Prozent%, SchonDa%, xAktiv%, iLm%, CSV_ID%, DATEI_ID%, gef%, x%, ind%
Dim i&, MaxDS&, AltRecno&, lRecs&, AktPzn&, ErrNumber&
Dim AltKey$, pzn$, bText$, h$, h2$

If (Dir$(CsvDatei) <> "") Then
    Artikel.OpenDB
    
    CSV_ID% = FreeFile
    Open CsvDatei For Input As #CSV_ID%
    Do
        If (EOF(CSV_ID%)) Then
            Exit Do
        End If
        
        Line Input #CSV_ID%, h$
        
        h = h + ";"
        For i = 1 To 8
            ind = InStr(h, ";")
            If (ind > 0) Then
                sVal(i) = Trim(Left(h, ind - 1))
                h = Mid(h, ind + 1)
            End If
        Next i
        
        pzn = sVal(7)
        If (Val(pzn) > 0) Then
            SQLStr$ = "DELETE ARTIKEL WHERE Pzn=" + pzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE ABGABEN WHERE Pzn=" + pzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
            SQLStr$ = "DELETE Lieferungen WHERE Pzn=" + pzn
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
        End If
    Loop
    Close #CSV_ID%
    
    Artikel.CloseDB
End If

Call MessageBox("Löschen der defekten SQL-Artikel ABGESCHLOSSEN !", vbInformation)

Call DefErrPop
End Function

Function Artikelgruppe$(ag%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Artikelgruppe$")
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
Dim i%, ARTGRUPPEN_ID%, x%
Dim h$, z$, AgNeu$, ret$

ret$ = ""

h$ = "ARTGRP.DAT"
If (Dir$(h$) <> "") Then
    ARTGRUPPEN_ID% = FreeFile
    Open h$ For Input As #ARTGRUPPEN_ID%
    Do
        If (EOF(ARTGRUPPEN_ID%)) Then
            Exit Do
        End If
        Line Input #ARTGRUPPEN_ID%, z$
        If (ag% < 0) Then
            ret$ = ret$ + Left$(z$, 2) + "@" + Mid$(z$, 4) + "@" + vbCr
        ElseIf (Val(Left$(z$, 2)) = ag%) Then
            ret$ = Mid$(z$, 4)
            Exit Do
        End If
    Loop
    Close #ARTGRUPPEN_ID%
End If

Artikelgruppe$ = ret$

Call DefErrPop
End Function

Function GetMindestAnsatz!(MinCode$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetMindestAnsatz!")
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
Dim ret!

If MinCode$ = "1" Then
    '1 Code nur für Wasser
    ret! = 5
Else
    'alle anderen
    ret! = 30
End If

GetMindestAnsatz! = ret!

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

