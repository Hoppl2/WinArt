VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsArtikelDB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim dKurz$
Dim dBezeichnung$
Dim dName$
Dim dZugriff$
Dim dAnzFields%, dAnzFieldsDOS%

Dim fKurz$()
Dim fBezeichnung$()

Dim iSqlServerAktiv%

Dim iConn As New ADODB.Connection
'Dim iComm As New ADODB.Command

Private Const DefErrModul = "ARTIKELDB.CLS"

Private Sub Class_Initialize()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Class_Initialize")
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

dKurz$ = "ART"
dBezeichnung$ = "Artikel"
dName$ = "Artikel.mdb"
dZugriff$ = ""

dAnzFieldsDOS% = 62

ReDim fKurz$(dAnzFieldsDOS% - 1)

''''''
fKurz$(0) = "PZN"
fKurz$(1) = "KURZ"
fKurz$(2) = "MENG"
fKurz$(3) = "MEH"
fKurz$(4) = "AEP"
fKurz$(5) = "KP"
fKurz$(6) = "AVP"
fKurz$(7) = "MW"
fKurz$(8) = "KA"
fKurz$(9) = "WG1"
fKurz$(10) = "WG2"
fKurz$(11) = "HERST"
fKurz$(12) = "LIC"
fKurz$(13) = "VC"
fKurz$(14) = "GC"
fKurz$(15) = "LAC"
fKurz$(16) = "REZ"
fKurz$(17) = "KAS"
fKurz$(18) = "KASZ"
fKurz$(19) = "VNR"
fKurz$(20) = "KZ"
fKurz$(21) = "ABL"
fKurz$(22) = "MWP"
fKurz$(23) = "ZUZA"

fKurz$(24) = "POSLAG"
fKurz$(25) = "OPT"
fKurz$(26) = "LIEF"
fKurz$(27) = "BM"
fKurz$(28) = "MM"
fKurz$(29) = "VBM"
fKurz$(30) = "VMM"
fKurz$(31) = "HALT"
fKurz$(32) = "LLD"
fKurz$(33) = "LLM"
fKurz$(34) = "ABL1"
fKurz$(35) = "ABL2"
fKurz$(36) = "LAG"
fKurz$(37) = "PP"
fKurz$(38) = "EAN"
fKurz$(39) = "ANLAGE"

fKurz$(40) = "TPLATZ"
fKurz$(41) = "TLAGER"
fKurz$(42) = "TMM"
fKurz$(43) = "FPLATZ"
fKurz$(44) = "FLAGER"
fKurz$(45) = "FMM"

fKurz$(46) = "PK"
fKurz$(47) = "LAGBEW"
fKurz$(48) = "LAC2"
fKurz$(49) = "ROWA‹BER"

For i = 0 To 3
    fKurz$(50 + i * 3) = "MAX(" + CStr(i) + ")"
    fKurz$(51 + i * 3) = "AKT(" + CStr(i) + ")"
    fKurz$(52 + i * 3) = "MIN(" + CStr(i) + ")"
Next i
    
'Set ArtikelDB1 = Me

Call DefErrPop
End Sub

Function SqlServerDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlServerDB%")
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

SqlServerDB = iSqlServerAktiv

Call DefErrPop
End Function

Function DBvorhanden%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DBvorhanden%")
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

'SqlServerAktiv = sqlop1.IstSqlServerDB(dBezeichnung)
iSqlServerAktiv = SqlServerAktiv(SQL_ARTIKEL)
If (iSqlServerAktiv) Then
'    ret = (Dir(NetworkDataPath + "\" + dBezeichnung + ".mdf") <> "")
    ret = SqlCheckDatabase(dBezeichnung)
Else
    ret = (Dir(dName) <> "")
End If

DBvorhanden = ret

Call DefErrPop
End Function

Function OpenDB%(Optional MitFeldern% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenDB%")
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
Dim i%, j%, iAnz%, erg%, ErrNumber%
Dim h$

'SqlServerAktiv = sqlop1.IstSqlServerDB(dBezeichnung)
iSqlServerAktiv = SqlServerAktiv(SQL_ARTIKEL)
If (iSqlServerAktiv) Then
    h = SqlConnectionString(iSqlServerAktiv)
    iConn.ConnectionString = Left(h, Len(h) - 1) + dBezeichnung + "; Data Source=" + SqlServers(iSqlServerAktiv)
Else
    iConn.ConnectionString = SqlConnectionString(0) + "Data Source=" + dName
End If

iConn.CursorLocation = adUseClient
iConn.CommandTimeout = 300
On Error Resume Next
Err.Clear
iConn.Open
ErrNumber = Err.Number

On Error GoTo DefErr
If (MitFeldern) Then
    If (ErrNumber% = 0) Then
        ArtikelDBok = True
        
        ArtikelRec.Open "SELECT * FROM Artikel", iConn
        dAnzFields% = ArtikelRec.Fields.Count '+ 1
        ReDim fBezeichnung$(dAnzFields% + 1)
    '    fBezeichnung$(0) = "ImportKz"
        For i% = 0 To (dAnzFields% - 1)
            fBezeichnung$(i%) = ArtikelRec.Fields(i%).Name
        Next i%
        ArtikelRec.Close
    
'        LieferantenRec.Open "SELECT * FROM LieferantenZusatz", iConn
'        iAnz% = LieferantenRec.Fields.Count '+ 1
'        ReDim Preserve fBezeichnung$(dAnzFields% + iAnz + 1)
'        For i% = 1 To (iAnz% - 1)
'            fBezeichnung$(dAnzFields) = LieferantenRec.Fields(i%).Name
'            dAnzFields = dAnzFields + 1
'        Next i%
'        LieferantenRec.Close
    End If
End If

OpenDB = (ErrNumber = 0)

Call DefErrPop
End Function

'Function CreateDB%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("CreateDB%")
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
'ret = sqlop1.SqlCreateDatabase(dBezeichnung, dBezeichnung)
'If (ret) Then
'    ret = OpenDB(False)
'End If
'
'CreateDB = ret
'
'Call DefErrPop
'End Function

Function CloseDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CloseDB%")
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

iConn.Close
Set iConn = Nothing

Call DefErrPop
End Function

Function ActiveConn() As ADODB.Connection
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ActiveConn")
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

Set ActiveConn = iConn

Call DefErrPop
End Function

Function FeldBezeichnung$(iFeld As Variant)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FeldBezeichnung$")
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
Dim ind%
Dim ret$

ret$ = ""

If (VarType(iFeld) = vbString) Then
'    ind% = SucheFeldInd%(iFeld)
Else
    ind% = iFeld
End If
If (ind% >= 0) Then
    ret$ = fBezeichnung$(ind%)
End If

FeldBezeichnung$ = ret$

Call DefErrPop
End Function
'
Function FeldKurz$(iFeld As Variant)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FeldKurz$")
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
Dim ind%
Dim ret$

ret$ = ""

If (VarType(iFeld) = vbString) Then
'    ind% = SucheFeldInd%(iFeld)
Else
    ind% = iFeld
End If
If (ind% >= 0) Then
    ret$ = fBezeichnung$(ind%)
End If

FeldKurz$ = ret$

Call DefErrPop
End Function
'
Function FeldWert$(FeldName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FeldWert$")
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
Dim ret$, h$, iFeldName$
Dim fldRecordset As ADODB.Field

ret$ = ""

For i = 1 To dAnzFieldsDOS
    If (fKurz(i - 1) = FeldName) Then
        FeldName = ArtikelRec.Fields(i).Name
        Exit For
    End If
Next i

If (UCase(FeldName) = "WG1") Then
    ret$ = Left(Format(CheckNullLong(ArtikelRec!wg), "00"), 1)
ElseIf (UCase(FeldName) = "WG2") Then
    ret$ = Right(Format(CheckNullLong(ArtikelRec!wg), "00"), 1)
Else
    Set fldRecordset = ArtikelRec.Fields(FeldName$)
    If (IsNull(fldRecordset)) Then
        ret$ = ""
    ElseIf (fldRecordset.Type = dbDate) Then
        ret$ = Format(CheckNullDouble(fldRecordset.Value), "DD.MM.YYYY")
    ElseIf (fldRecordset.Type = dbDouble) Or (fldRecordset.Type = dbFloat) Then
        ret$ = Format(CheckNullDouble(fldRecordset.Value), "0.00")
    Else
        ret$ = LTrim$(CheckNullStr(fldRecordset.Value))
    End If
End If

FeldWert$ = " " + ret$

'For i% = 0 To (recTaxe.Fields.Count - 1)
'    Set fldRecordset = recTaxe.Fields(i%)
'    Debug.Print fldRecordset.Name; fldRecordset.Size; fldRecordset.Type; fldRecordset.Value
''    Call FieldOutput("Recordsrt", fldRecordset)
'Next i%

Call DefErrPop
End Function
'
Public Property Get DateiBezeichnung$()
DateiBezeichnung$ = dBezeichnung$
End Property

Public Property Get DateiKurz$()
DateiKurz$ = dKurz$
End Property

Public Property Get DateiName$()
DateiName$ = dName$
End Property

Public Property Get AnzFelder%()
AnzFelder% = dAnzFields%
End Property

Public Property Get AnzRec&()
Dim ret&
Dim sRec As New ADODB.Recordset

ret& = 0
sRec.Open "SELECT COUNT(*) AS Anz FROM " + "Artikel", iConn
If (sRec.RecordCount <> 0) Then
    ret& = sRec!anz
End If
sRec.Close

AnzRec& = ret&
End Property

'Public Sub ZusatzBefuellen(pzn$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ZusatzBefuellen")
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
'Dim i%
'Dim FabsRecno&
'Dim txt$, SQLStr$
'Dim lInfoRec As New ADODB.Recordset
'
'With frmZusatz.flxZusatz
'    '* einlesen der Infozeilen
''        .Rows = .FixedRows
'
'    SQLStr$ = "SELECT * FROM ArtikelInfo WHERE Pzn = " + pzn$
'    SQLStr$ = SQLStr$ + " ORDER BY LaufNr"
''        Set lInfoRec = LieferantenDB.OpenRecordset(SQLStr$)
'    lInfoRec.Open SQLStr, iConn   ' LieferantenConn
'    For i% = 0 To (ZusatzAnzTxt% - 1)    '99
'        If (lInfoRec.EOF) Then
'            Exit For
'        End If
'
'        txt$ = lInfoRec!TEXTZEILE
'        .TextMatrix(i% + 1, 0) = txt$
'
'        lInfoRec.MoveNext
'    Next i
'    lInfoRec.Close
'
'    If (.Rows = .FixedRows) Then
'        .AddItem " "
'    End If
'
'    .row = 1
'    .col = 0
'    .ColSel = .cols - 1
'End With
'
'Call DefErrPop
'End Sub
'
'Public Sub ZusatzSpeichern(pzn$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ZusatzSpeichern")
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
'Dim i%, j%, Leer%
'Dim FabsRecno&, lRecs&
'Dim txt$, SQLStr$
'
'If (SqlServerAktiv) Then
'    SQLStr$ = "DELETE ArtikelInfo WHERE Pzn = " + pzn
'Else
'    SQLStr$ = "DELETE * FROM ArtikelInfo WHERE Pzn = " + pzn
'End If
''ArtikelDB1.ActiveConn.CommandTimeout = 120
'Call iConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'
'With frmZusatz.flxZusatz
'    j% = 1
'    For i% = .FixedRows To (.Rows - 1)
'        txt$ = Trim$(.TextMatrix(i%, 0))
'        If (txt$ <> "") Then
'            SQLStr = "INSERT INTO ArtikelInfo (Pzn,LaufNr,TextZeile)"
'            SQLStr = SQLStr + " VALUES (" + pzn + "," + CStr(j) + "," + "'" + clsOpTool.SqlString(txt$) + "'"
'            SQLStr = SQLStr + ")"
''            ArtikelDB1.ActiveConn.CommandTimeout = 120
'            Call iConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'
'            j = j + 1
'        End If
'    Next i%
'End With
'
'Call DefErrPop
'End Sub

Sub DB2DOS(ArtRec As ADODB.Recordset)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DB2DOS")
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

With ast
    .pzn = Format(ArtRec!pzn, "0000000")
    .kurz = Left$(Trim(ArtRec!Name) + Space$(Len(.kurz)), Len(.kurz))
    .meng = Right(Space(Len(.meng)) + Trim(ArtRec!menge), Len(.meng))
    .meh = Left(Trim(ArtRec!einheit) + Space(Len(.meh)), Len(.meh))
    .aep = ArtRec!EK
    .kp = ArtRec!kp
    .AVP = ArtRec!vk
    .mw = ArtRec!mwst
    .ka = ArtRec!KzAufschlag
'    .wg = Right(Space(Len(.wg)) + CStr(ArtRec!wg), Len(.wg))
    .wg = Left(CStr(ArtRec!wg) + Space(Len(.wg)), Len(.wg))
    .herst = Left$(Trim(ArtRec!HerstellerKB) + Space$(Len(.herst)), Len(.herst))
    .lic = Left(Trim(ArtRec!lic) + Space(Len(.lic)), Len(.lic))
    .vc = Left(Trim(ArtRec!vc) + Space(Len(.vc)), Len(.vc))
    .gc = Left(Trim(ArtRec!gc) + Space(Len(.gc)), Len(.gc))
    .Lac = Left(Trim(ArtRec!Lac) + Space(Len(.Lac)), Len(.Lac))
    .rez = Left(Trim(ArtRec!rez) + Space(Len(.rez)), Len(.rez))
    .kas = Left(Trim(ArtRec!kas) + Space(Len(.kas)), Len(.kas))
    .kasz = Left(Trim(ArtRec!kasz) + Space(Len(.kasz)), Len(.kasz))
'    .zuza = ArtRec!zuza
    .Vnr = Left(Trim(ArtRec!Vnr) + Space(Len(.Vnr)), Len(.Vnr))
    .kz = Left(Trim(ArtRec!kz) + Space(Len(.kz)), Len(.kz))
    .abl = Left(Trim(ArtRec!abl) + Space(Len(.abl)), Len(.abl))
End With

'If (para.Land = "A") Then
'    SQLStr = SQLStr + ", ArtGruppe=" + CStr(ast.ArtGruppe)
'    If (Left(ast.wg, 1) = "3") Then
'        SQLStr = SQLStr + ", PZN2=" + CStr(Val(ast.pzn2))
'        SQLStr = SQLStr + ", Menge2='" + ast.meng2 + "'"
'    End If
'End If


With ass
    .pzn = Format(ArtRec!pzn, "0000000")
    .poslag = ArtRec!poslag
    .opt = ArtRec!OptBM
    .lief = ArtRec!lief
    .bm = ArtRec!bm
    .mm = ArtRec!mm
    .vbm = ArtRec!vbm
    .vmm = ArtRec!vmm
    .halt = Left(Trim(CheckNullStr(ArtRec!halt)) + Space(Len(.halt)), Len(.halt))
    
    .lld = iDate(Format(ArtRec!LetztLieferDatum, "DDMMYY"))
    .llm = ArtRec!LetztLieferMenge
    
    .abl1 = iDate(Format(ArtRec!AblaufDatum1, "DDMMYY"))
    .abl2 = iDate(Format(ArtRec!AblaufDatum2, "DDMMYY"))
    
    .anlage = iDate(Format(ArtRec!AnlageDatum, "DDMMYY"))
    
    .lag = ArtRec!lag
'    .pp = Left(Trim(CheckNullStr(ArtRec!pp)) + Space(Len(.pp)), Len(.pp))
    .pp = Val(CheckNullStr(ArtRec!pp))
    .EAN = Left(Trim(CheckNullStr(ArtRec!EAN)) + Space(Len(.EAN)), Len(.EAN))
    
    .tplatz = ArtRec!TaraPlatz
    .tlager = ArtRec!TaraLager
    .tmm = ArtRec!TaraMM
    
    .fplatz = ArtRec!FilialePlatz
    .flager = ArtRec!FilialeLager
    .fmm = ArtRec!FilialeMM
    
    .pk = ArtRec!pk
'    .lagbew = Left(Trim(CheckNullStr(ArtRec!LagerBew)) + Space(Len(.lagbew)), Len(.lagbew))
    .lagbew = Val(CheckNullStr(ArtRec!LagerBew))
    .lac2 = Left(Trim(CheckNullStr(ArtRec!lac2)) + Space(Len(.lac2)), Len(.lac2))
    .RowaUeberLagerKz = Left(Trim(CheckNullStr(ArtRec!Rowa‹berlagerKz)) + Space(Len(.RowaUeberLagerKz)), Len(.RowaUeberLagerKz))

'    For i = 1 To 4
'        .Max(i - 1) = ArtRec.Fields("TaraEinzelPlatz" + CStr(i))
'        .akt(i - 1) = ArtRec.Fields("TaraEinzelLager" + CStr(i))
'        .min(i - 1) = ArtRec.Fields("TaraEinzelMM" + CStr(i))
'    Next i

End With
        
'With flxStammdaten6(0)
'    For i% = 0 To 3
'        h$ = h$ + vbTab + Format(ass.max(i%), "0")
'    Next i%
'    For i% = 0 To 3
'        h$ = h$ + vbTab + Format(ass.min(i%), "0")
'    Next i%
'    h$ = "Ist"
'    For i% = 0 To 3
'        h$ = h$ + vbTab + Format(ass.akt(i%), "0")
'    Next i%
'End With


Call DefErrPop
End Sub

Function OpenRecordset%(ArtRec As ADODB.Recordset, SqlCommand$, Optional DosStruktur% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenRecordset%")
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
'Dim ret%

On Error Resume Next
ArtRec.Close
Err.Clear
On Error GoTo DefErr
ArtRec.Open SqlCommand, iConn
FabsErrf = Abs(ArtRec.EOF)
If (FabsErrf = 0) Then
    If (DosStruktur) Then
        Call DB2DOS(ArtRec)
    End If
End If

OpenRecordset = FabsErrf

Call DefErrPop
End Function

