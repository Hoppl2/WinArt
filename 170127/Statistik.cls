VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsStatistik"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Const SATZLEN = 256

Private Type StatistikErstSatz
    erstmax As Integer
    erstrest As String * 254
End Type
Private Type Stat1
    datum As String * 2
    menge As Integer
End Type
Private Type llief1
    lief As Integer
    datum As String * 2
    lm As Integer
    nr As Integer
End Type
Private Type Verk1
    datum As String * 2 'Integer
    menge As Integer
End Type
Private Type Teinzel1
    teplatz As Byte
    telager As Byte
    temm As Byte
End Type
Private Type StatistikStruct
    pzn As String * 7
    lief As Byte
    halt As String * 1
    lld As String * 2
    llm As Integer
    abl1 As String * 2
    abl2 As String * 2
    vbm As Integer
    bm As Integer
    mm As Integer
    lag As Integer
    opt As Integer
    stat(17) As Stat1
    pp As String * 1
    poslag As Integer
    tplatz As Integer
    tlager As Integer
    tmm As Integer
    EAN As String * 13
    quart(3) As Integer
    llief(4) As llief1
    verk(9) As Verk1
    quarttag As String * 2
    lagbew As String * 1
    fplatz As Integer
    flager As Integer
    fmm As Integer
    vmm As Integer
    teinzel(3) As Teinzel1
    anlage As String * 2
    pk As Integer   'String * 2
    RowaUeberLagerKz As String * 1
    Kontrolle As String * 2
    lac2 As String * 1
    rest2 As String * 16
End Type
Dim assErst As StatistikErstSatz
Dim ass As StatistikStruct
Dim assLeer As StatistikStruct


Dim iName$(2)
Dim iHandle%(2)
Dim iAnzIndex%

Dim dKurz$
Dim dBezeichnung$
Dim dName$
Dim dZugriff$
Dim dModus$
Dim dSatzLen%
Dim dHandle%
Dim dAnzFields%

Dim FabsErrf%
Dim iFabsRecno&

Private Const DefErrModul = "OPSTATISTIK.CLS"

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

dKurz$ = "ASS"
dBezeichnung$ = "Statistik"
dName$ = "astatis.tax"
dZugriff$ = "R"
dModus$ = "R"
dSatzLen% = SATZLEN 'Len(ass)

iAnzIndex% = 1
iName$(0) = "astatis.idx"
iName$(1) = "astatis2.idx"

'Set Ass1 = Me

Call DefErrPop
End Sub

Sub FreeClass()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FreeClass")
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

'Set Ass1 = Nothing

Call DefErrPop
End Sub

Function OpenDatei%(Optional DateiZugriff$ = "")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenDatei%")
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
Dim iZugriff$

iZugriff$ = RTrim$(DateiZugriff$)
If (iZugriff$ = "") Then
    iZugriff$ = RTrim$(dZugriff$)
End If

If (RTrim$(dName$) <> "") Then
    dHandle% = FileOpen(RTrim$(dName$), iZugriff$, dModus$, dSatzLen%)
    If (dHandle% = 0) Then
        OpenDatei% = 1
        Call DefErrPop: Exit Function
    End If
End If
For i% = 0 To (iAnzIndex% - 1)
     FabsErrf% = IndexOpen(iName$(i%), iHandle%(i%))
     If (FabsErrf%) Then
        OpenDatei% = 1
        Call DefErrPop: Exit Function
    End If
Next i%

OpenDatei% = 0

Call DefErrPop
End Function

Sub CloseDatei()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CloseDatei")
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

If (dHandle% > 0) Then
    Close #dHandle%
End If
For i% = 0 To (iAnzIndex% - 1)
     FabsErrf% = IndexClose(iHandle%(i%))
Next i%

Call DefErrPop
End Sub

Sub DeleteRecord(recno&, Optional SollPzn$ = "0000000")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DeleteRecord")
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
Dim temp$

temp$ = String(SATZLEN, 0)
CopyMemory ass, ByVal temp$, SATZLEN
ass.pzn = SollPzn$

Call PutRecord(recno&)

Call DefErrPop
End Sub

Sub GetFirstRecord()
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetFirstRecord")
Call DefErrMod(DefErrModul)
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

Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  LockTime = 0
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Get #dHandle%, 1, assErst

Call DefErrPop
End Sub

Sub GetRecord(Optional recno& = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetRecord")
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
If (recno& > 0) Then
    Seek #dHandle%, recno&
End If
If (recno& = 1) Then
'    Get #dHandle%, , assErst
    Call GetFirstRecord
Else
    Get #dHandle%, , ass
End If
Call DefErrPop
End Sub

Sub PutRecord(Optional recno& = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PutRecord")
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
If (recno& > 0) Then
    Seek #dHandle%, recno&
End If
If (recno& = 1) Then
    Put #dHandle%, , assErst
Else
    Put #dHandle%, , ass
End If
Call DefErrPop
End Sub

Function IndexSearch%(ind%, key$, recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexSearch%")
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
FabsErrf% = IndexSearch1%(iHandle%(ind%), key$, recno&)
iFabsRecno& = recno&
IndexSearch% = FabsErrf%
Call DefErrPop
End Function

Public Property Get DateiBezeichnung$()
DateiBezeichnung$ = dBezeichnung$
End Property

Public Property Get DateiKurz$()
DateiKurz$ = dKurz$
End Property

Public Property Get AnzFelder%()
AnzFelder% = dAnzFields%
End Property

Public Property Get DateiLen&()
DateiLen& = LOF(dHandle%)
End Property

Public Property Get RecordLen%()
RecordLen% = dSatzLen%
End Property


Public Property Get erstmax%()
erstmax% = assErst.erstmax
End Property
Public Property Let erstmax(ByVal vNewValue%)
assErst.erstmax = vNewValue%
End Property

Public Property Get erstrest$()
erstrest$ = assErst.erstrest
End Property
Public Property Let erstrest(ByVal vNewValue$)
assErst.erstrest = vNewValue$
End Property


Public Property Get pzn$()
pzn$ = ass.pzn
End Property
Public Property Let pzn(ByVal vNewValue$)
ass.pzn = vNewValue$
End Property

Public Property Get lief() As Byte
lief = ass.lief
End Property
Public Property Let lief(ByVal vNewValue As Byte)
ass.lief = vNewValue
End Property

Public Property Get halt$()
halt$ = ass.halt
End Property
Public Property Let halt(ByVal vNewValue$)
ass.halt = vNewValue$
End Property

Public Property Get lld%()
lld% = CVDat(ass.lld)
End Property
Public Property Let lld(ByVal vNewValue%)
ass.lld = MKDate(vNewValue%)
End Property

Public Property Get llm%()
llm% = ass.llm
End Property
Public Property Let llm(ByVal vNewValue%)
ass.llm = vNewValue%
End Property

Public Property Get abl1%()
abl1% = CVDat(ass.abl1)
End Property
Public Property Let abl1(ByVal vNewValue%)
ass.abl1 = MKDate(vNewValue%)
End Property

Public Property Get abl2%()
abl2% = CVDat(ass.abl2)
End Property
Public Property Let abl2(ByVal vNewValue%)
ass.abl2 = MKDate(vNewValue%)
End Property

Public Property Get vbm%()
vbm% = ass.vbm
End Property
Public Property Let vbm(ByVal vNewValue%)
ass.vbm = vNewValue%
End Property

Public Property Get bm%()
bm% = ass.bm
End Property
Public Property Let bm(ByVal vNewValue%)
ass.bm = vNewValue%
End Property

Public Property Get mm%()
mm% = ass.mm
End Property
Public Property Let mm(ByVal vNewValue%)
ass.mm = vNewValue%
End Property

Public Property Get lag%()
lag% = ass.lag
End Property
Public Property Let lag(ByVal vNewValue%)
ass.lag = vNewValue%
End Property

Public Property Get opt#()
opt# = ass.opt / 10#
End Property
Public Property Let opt(ByVal vNewValue#)
ass.opt = CInt(vNewValue# * 10)
End Property

Public Property Get vkmon%(ByVal ind%)
vkmon% = CVDat(ass.stat(ind%).datum)
End Property
Public Property Let vkmon(ByVal ind%, ByVal vNewValue%)
ass.stat(ind%).datum = MKDate(vNewValue%)
End Property

Public Property Get vkmmng%(ByVal ind%)
vkmmng% = ass.stat(ind%).menge
End Property
Public Property Let vkmmng(ByVal ind%, ByVal vNewValue%)
ass.stat(ind%).menge = vNewValue%
End Property

Public Property Get pp$()
pp$ = ass.pp
End Property
Public Property Let pp(ByVal vNewValue$)
ass.pp = vNewValue$
End Property

Public Property Get poslag%()
poslag% = ass.poslag
End Property
Public Property Let poslag(ByVal vNewValue%)
ass.poslag = vNewValue%
End Property

Public Property Get tplatz%()
tplatz% = ass.tplatz
End Property
Public Property Let tplatz(ByVal vNewValue%)
ass.tplatz = vNewValue%
End Property

Public Property Get tlager%()
tlager% = ass.tlager
End Property
Public Property Let tlager(ByVal vNewValue%)
ass.tlager = vNewValue%
End Property

Public Property Get tmm%()
tmm% = ass.tmm
End Property
Public Property Let tmm(ByVal vNewValue%)
ass.tmm = vNewValue%
End Property

Public Property Get EAN$()
EAN$ = ass.EAN
End Property
Public Property Let EAN(ByVal vNewValue$)
ass.EAN = vNewValue$
End Property

Public Property Get quart%(ByVal ind%)
quart% = ass.quart(ind%)
End Property
Public Property Let quart(ByVal ind%, ByVal vNewValue%)
ass.quart(ind%) = vNewValue%
End Property

Public Property Get llief%(ByVal ind%)
llief% = ass.llief(ind%).lief
End Property
Public Property Let llief(ByVal ind%, ByVal vNewValue%)
ass.llief(ind%).lief = vNewValue%
End Property

Public Property Get lldat%(ByVal ind%)
lldat% = CVDat(ass.llief(ind%).datum)
End Property
Public Property Let lldat(ByVal ind%, ByVal vNewValue%)
ass.llief(ind%).datum = MKDate(vNewValue%)
End Property

Public Property Get llrm%(ByVal ind%)
llrm% = ass.llief(ind%).lm
End Property
Public Property Let llrm(ByVal ind%, ByVal vNewValue%)
ass.llief(ind%).lm = vNewValue%
End Property

Public Property Get llnm%(ByVal ind%)
llnm% = ass.llief(ind%).nr
End Property
Public Property Let llnm(ByVal ind%, ByVal vNewValue%)
ass.llief(ind%).nr = vNewValue%
End Property

Public Property Get vkdat%(ByVal ind%)
vkdat% = CVDat(ass.verk(ind%).datum)
End Property
Public Property Let vkdat(ByVal ind%, ByVal vNewValue%)
ass.verk(ind%).datum = MKDate(vNewValue%)
End Property

Public Property Get vkmng%(ByVal ind%)
vkmng% = ass.verk(ind%).menge
End Property
Public Property Let vkmng(ByVal ind%, ByVal vNewValue%)
ass.verk(ind%).menge = vNewValue%
End Property

Public Property Get quarttag%()
quarttag% = CVDat(ass.quarttag)
End Property
Public Property Let quarttag(ByVal vNewValue%)
ass.quarttag = MKDate(vNewValue%)
End Property

Public Property Get lagbew$()
lagbew$ = ass.lagbew
End Property
Public Property Let lagbew(ByVal vNewValue$)
ass.lagbew = vNewValue$
End Property

Public Property Get fplatz%()
fplatz% = ass.fplatz
End Property
Public Property Let fplatz(ByVal vNewValue%)
ass.fplatz = vNewValue%
End Property

Public Property Get flager%()
flager% = ass.flager
End Property
Public Property Let flager(ByVal vNewValue%)
ass.flager = vNewValue%
End Property

Public Property Get fmm%()
fmm% = ass.fmm
End Property
Public Property Let fmm(ByVal vNewValue%)
ass.fmm = vNewValue%
End Property

Public Property Get vmm%()
vmm% = ass.vmm
End Property
Public Property Let vmm(ByVal vNewValue%)
ass.vmm = vNewValue%
End Property

Public Property Get max(ByVal ind%) As Byte
max = ass.teinzel(ind%).teplatz
End Property
Public Property Let max(ByVal ind%, ByVal vNewValue As Byte)
ass.teinzel(ind%).teplatz = vNewValue
End Property

Public Property Get akt(ByVal ind%) As Byte
akt = ass.teinzel(ind%).telager
End Property
Public Property Let akt(ByVal ind%, ByVal vNewValue As Byte)
ass.teinzel(ind%).telager = vNewValue
End Property

Public Property Get min(ByVal ind%) As Byte
min = ass.teinzel(ind%).temm
End Property
Public Property Let min(ByVal ind%, ByVal vNewValue As Byte)
ass.teinzel(ind%).temm = vNewValue
End Property

Public Property Get anlage%()
anlage% = CVDat(ass.anlage)
End Property
Public Property Let anlage(ByVal vNewValue%)
ass.anlage = MKDate(vNewValue%)
End Property

Public Property Get pk%()
pk% = ass.pk
End Property
Public Property Let pk(ByVal vNewValue%)
ass.pk = vNewValue%
End Property

Public Property Get RowaUeberLagerKz$()
RowaUeberLagerKz$ = ass.RowaUeberLagerKz
If (Asc(RowaUeberLagerKz$) < 32) Then
    RowaUeberLagerKz$ = " "
End If
End Property
Public Property Let RowaUeberLagerKz(ByVal vNewValue$)
ass.RowaUeberLagerKz = vNewValue$
End Property

Public Property Get lac2$()
lac2$ = ass.lac2
If (Asc(lac2$) < 32) Then
    lac2$ = " "
End If
End Property
Public Property Let lac2(ByVal vNewValue$)
ass.lac2 = vNewValue$
End Property

Public Property Get rest$()
rest$ = ass.rest2
End Property
Public Property Let rest(ByVal vNewValue$)
ass.rest2 = vNewValue$
End Property

Sub PrintFile(Handle%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PrintFile")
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
Put #Handle%, , ass
Call DefErrPop
End Sub

Sub InitStruct()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitStruct")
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
ass = assLeer
Call DefErrPop
End Sub


