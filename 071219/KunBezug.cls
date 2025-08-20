VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsKunBezug"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Const SATZLEN = 192

Private Type BezugErstSatz
    erstmax As Single
    erstrest As String * 188
End Type
Private Type BezugStruct
    RezNr       As Integer
    EndeT       As Byte
    pzn         As String * 7
    text        As String * 36
    preis       As String * 9
    mw          As String * 1
    bs          As Byte
    datum       As String * 2
    user        As Integer
    LaufNr      As Integer
    Gebuehren   As Byte
    wegmark     As String * 1
    avp         As Byte
    Zeit        As Integer
    bon         As String * 1
    wg          As String * 2
    Knr         As Integer
    gebsumme    As String * 8 'Double
    pFlag       As Byte
    PersCode    As Byte
    Angefordert As Byte
    FremdGeld   As Byte
    FremdBetrag As Double
    TxtTyp      As String * 1
    RezEan      As String * 13
    KKNr        As String * 9
    kkTyp       As Byte
    ZuzaFlag    As Byte
    Zustellung  As Byte
    RezeptArt   As Byte
    Storno      As Byte
    rest        As String * 6
    multi       As Byte
    KnrIdx      As String * 5
    DatIdx      As String * 8
    BelegIdx    As String * 10
    LfdIdx      As String * 3
    FaktAnz     As Single
    ZahlKnr     As Integer
    AbgleichKZ  As String * 1
    PhCare      As Byte
    Absender    As Byte
    GesendetAn  As Byte
    rest2       As String * 28
End Type
Dim bezErst As BezugErstSatz
Dim bez As BezugStruct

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

Dim fKurz$()
Dim fBezeichnung$()
Dim fStart%()
Dim fLaenge%()
Dim fTyp$()
Dim fKonv%()

Dim FabsErrf%
Dim iFabsRecno&

Dim AktData As String * SATZLEN

Dim KompBits%(8)


Private Const DefErrModul = "KUNBEZUG.CLS"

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

dKurz$ = "BEZ"
dBezeichnung$ = "Kunden-Bezüge"
dName$ = "KUNBEZUG.DAT"
dZugriff$ = "RW"
dModus$ = "R"
dSatzLen% = SATZLEN

iAnzIndex% = 1
iName$(0) = "KUNBEZUG.IDX"

'Set bez1 = Me

KompBits%(7) = &H80
KompBits%(6) = &H40
KompBits%(5) = &H20
KompBits%(4) = &H10
KompBits%(3) = &H8
KompBits%(2) = &H4
KompBits%(1) = &H2
KompBits%(0) = &H1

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

'Set bez1 = Nothing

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

'If (Para1.Land = "A") Then
'    iName$(1) = "artikel3.idx"
'End If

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

Sub SatzLock(recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SatzLock")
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

Call iLock(dHandle%, recno&)

Call DefErrPop
End Sub

Sub SatzUnLock(recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SatzUnLock")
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

Call iUnLock(dHandle%, recno&)

Call DefErrPop
End Sub

Sub DeleteRecord(Optional recno& = 0)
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
CopyMemory bez, ByVal temp$, SATZLEN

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

Get #dHandle%, 1, bezErst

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
    Get #dHandle%, , bez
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
    Put #dHandle%, , bezErst
Else
    Put #dHandle%, , bez
End If
Call DefErrPop
End Sub

Sub GetInfoRecord(Optional recno& = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetInfoRecord")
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
Get #dHandle%, , AktData
Call DefErrPop
End Sub

Sub InitRecord()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitRecord")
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
CopyMemory bez, ByVal temp$, SATZLEN

Call DefErrPop
End Sub

Function IndexCreate%(ind%, iKeyLen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexCreate%")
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

'FabsErrf% = clsDat.IndexCreate(iName$(ind%), iHandle%(ind%), iKeyLen%)
'IndexCreate% = FabsErrf%

Call DefErrPop
End Function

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

Function IndexGeneric%(ind%, key$, recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexGeneric%")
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

FabsErrf% = IndexGeneric1%(iHandle%(ind%), key$, recno&)
iFabsRecno& = recno&
IndexGeneric% = FabsErrf%

Call DefErrPop
End Function

Function IndexFirst%(ind%, recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexFirst%")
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

FabsErrf% = IndexFirst1%(iHandle%(ind%), recno&)
iFabsRecno& = recno&
IndexFirst% = FabsErrf%

Call DefErrPop
End Function

Function IndexNext%(ind%, AltRecno&, key$, recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexNext%")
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

FabsErrf% = IndexNext1%(iHandle%(ind%), AltRecno&, key$, recno&)
iFabsRecno& = recno&
IndexNext% = FabsErrf%

Call DefErrPop
End Function

Function IndexPrevious%(ind%, AltRecno&, key$, recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexPrevious%")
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

'FabsErrf% = clsDat.IndexPrevious%(iHandle%(ind%), AltRecno&, key$, recno&)
'iFabsRecno& = recno&
'IndexPrevious% = FabsErrf%

Call DefErrPop
End Function

Function IndexInsert%(ind%, key$, recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexInsert%")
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

'FabsErrf% = clsDat.IndexInsert%(iHandle%(ind%), key$, recno&)
'iFabsRecno& = recno&
'IndexInsert% = FabsErrf%

Call DefErrPop
End Function

Function IndexDelete%(ind%, AltRecno&, key$, recno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexDelete%")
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

'FabsErrf% = clsDat.IndexDelete%(iHandle%(ind%), AltRecno&, key$, recno&)
'iFabsRecno& = recno&
'IndexDelete% = FabsErrf%

Call DefErrPop
End Function

Public Property Get DateiName$()
DateiName$ = dName$
End Property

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


Public Property Get erstmax!()
Dim a!
a! = bezErst.erstmax
Call DxToIEEEs(a!)
erstmax! = a!
End Property
Public Property Let erstmax(ByVal vNewValue!)
Dim a!
a! = vNewValue!
Call DxToMBFs(a!)
bezErst.erstmax = a!
End Property

Public Property Get erstrest$()
erstrest$ = bezErst.erstrest
End Property
Public Property Let erstrest(ByVal vNewValue$)
bezErst.erstrest = vNewValue$
End Property



Public Property Get RezNr%()
RezNr% = bez.RezNr
End Property
Public Property Let RezNr(ByVal vNewValue%)
bez.RezNr = vNewValue%
End Property

Public Property Get EndeT() As Byte
EndeT = bez.EndeT
End Property
Public Property Let EndeT(ByVal vNewValue As Byte)
bez.EndeT = vNewValue
End Property

Public Property Get pzn$()
pzn$ = bez.pzn
End Property
Public Property Let pzn(ByVal vNewValue$)
bez.pzn = vNewValue$
End Property

Public Property Get text$()
Dim h$
h$ = bez.text
Call OemToChar(h$, h$)
text$ = h$
End Property
Public Property Let text(ByVal vNewValue$)
Dim h$
h$ = vNewValue$
Call CharToOem(h$, h$)
bez.text = h$
End Property

Public Property Get preis$()
preis$ = bez.preis
End Property
Public Property Let preis(ByVal vNewValue$)
bez.preis = vNewValue$
End Property

Public Property Get mw$()
mw$ = bez.mw
End Property
Public Property Let mw(ByVal vNewValue$)
bez.mw = vNewValue$
End Property

Public Property Get bs() As Byte
bs = bez.bs
End Property
Public Property Let bs(ByVal vNewValue As Byte)
bez.bs = vNewValue
End Property

Public Property Get datum%()
datum% = CVDat(bez.datum)
End Property
Public Property Let datum(ByVal vNewValue%)
bez.datum = MKDate(vNewValue%)
End Property

Public Property Get user%()
user% = bez.user
End Property
Public Property Let user(ByVal vNewValue%)
bez.user = vNewValue%
End Property

Public Property Get LaufNr%()
LaufNr% = bez.LaufNr
End Property
Public Property Let LaufNr(ByVal vNewValue%)
bez.LaufNr = vNewValue%
End Property

Public Property Get Gebuehren() As Byte
Gebuehren = bez.Gebuehren
End Property
Public Property Let Gebuehren(ByVal vNewValue As Byte)
bez.Gebuehren = vNewValue
End Property

Public Property Get wegmark$()
wegmark$ = bez.wegmark
End Property
Public Property Let wegmark(ByVal vNewValue$)
bez.wegmark = vNewValue$
End Property

Public Property Get avp() As Byte
avp = bez.avp
End Property
Public Property Let avp(ByVal vNewValue As Byte)
bez.avp = vNewValue
End Property

Public Property Get Zeit%()
Zeit% = bez.Zeit
End Property
Public Property Let Zeit(ByVal vNewValue%)
bez.Zeit = vNewValue%
End Property

Public Property Get bon$()
bon$ = bez.bon
End Property
Public Property Let bon(ByVal vNewValue$)
bez.bon = vNewValue$
End Property

Public Property Get wg$()
wg$ = bez.wg
End Property
Public Property Let wg(ByVal vNewValue$)
bez.wg = vNewValue$
End Property

Public Property Get Knr%()
Knr% = bez.Knr
End Property
Public Property Let Knr(ByVal vNewValue%)
bez.Knr = vNewValue%
End Property

'Public Property Get gebsumme#()
'Dim a#
'a# = bez.gebsumme
'Call DxToIEEEd(a#)
'gebsumme# = a#
'End Property
'Public Property Let gebsumme(ByVal vNewValue#)
'Dim a#
'a# = vNewValue#
'Call DxToMBFd(a#)
'bez.gebsumme = a#
'End Property

Public Property Get gebsumme#()
Dim a$
a$ = bez.gebsumme
gebsumme# = CVD(a$)
End Property
Public Property Let gebsumme(ByVal vNewValue#)
Dim a#
a# = vNewValue#
bez.gebsumme = MKD(a#)
End Property

Public Property Get pFlag() As Byte
pFlag = bez.pFlag
End Property
Public Property Let pFlag(ByVal vNewValue As Byte)
bez.pFlag = vNewValue
End Property

Public Property Get PersCode() As Byte
PersCode = bez.PersCode
End Property
Public Property Let PersCode(ByVal vNewValue As Byte)
bez.PersCode = vNewValue
End Property

Public Property Get Angefordert() As Byte
Angefordert = bez.Angefordert
End Property
Public Property Let Angefordert(ByVal vNewValue As Byte)
bez.Angefordert = vNewValue
End Property

Public Property Get FremdGeld() As Byte
FremdGeld = bez.FremdGeld
End Property
Public Property Let FremdGeld(ByVal vNewValue As Byte)
bez.FremdGeld = vNewValue
End Property

Public Property Get FremdBetrag#()
Dim a#
a# = bez.FremdBetrag
Call DxToIEEEd(a#)
FremdBetrag# = a#
End Property
Public Property Let FremdBetrag(ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
bez.FremdBetrag = a#
End Property

Public Property Get TxtTyp$()
TxtTyp$ = bez.TxtTyp
End Property
Public Property Let TxtTyp(ByVal vNewValue$)
bez.TxtTyp = vNewValue$
End Property

Public Property Get RezEan$()
RezEan$ = bez.RezEan
End Property
Public Property Let RezEan(ByVal vNewValue$)
bez.RezEan = vNewValue$
End Property

Public Property Get KKNr$()
KKNr$ = bez.KKNr
End Property
Public Property Let KKNr(ByVal vNewValue$)
bez.KKNr = vNewValue$
End Property

Public Property Get kkTyp() As Byte
kkTyp = bez.kkTyp
End Property
Public Property Let kkTyp(ByVal vNewValue As Byte)
bez.kkTyp = vNewValue
End Property

Public Property Get ZuzaFlag() As Byte
ZuzaFlag = bez.ZuzaFlag
End Property
Public Property Let ZuzaFlag(ByVal vNewValue As Byte)
bez.ZuzaFlag = vNewValue
End Property

Public Property Get Zustellung() As Byte
Zustellung = bez.Zustellung
End Property
Public Property Let Zustellung(ByVal vNewValue As Byte)
bez.Zustellung = vNewValue
End Property

Public Property Get RezeptArt() As Byte
RezeptArt = bez.RezeptArt
End Property
Public Property Let RezeptArt(ByVal vNewValue As Byte)
bez.RezeptArt = vNewValue
End Property

Public Property Get Storno() As Byte
Storno = bez.Storno
End Property
Public Property Let Storno(ByVal vNewValue As Byte)
bez.Storno = vNewValue
End Property


Public Property Get rest$()
rest$ = bez.rest
End Property
Public Property Let rest(ByVal vNewValue$)
bez.rest = vNewValue$
End Property

Public Property Get multi() As Byte
multi = bez.multi
End Property
Public Property Let multi(ByVal vNewValue As Byte)
bez.multi = vNewValue
End Property


Public Property Get KnrIdx$()
KnrIdx$ = bez.KnrIdx
End Property
Public Property Let KnrIdx(ByVal vNewValue$)
bez.KnrIdx = vNewValue$
End Property

Public Property Get DatIdx$()
DatIdx$ = bez.DatIdx
End Property
Public Property Let DatIdx(ByVal vNewValue$)
bez.DatIdx = vNewValue$
End Property

Public Property Get BelegIdx$()
BelegIdx$ = bez.BelegIdx
End Property
Public Property Let BelegIdx(ByVal vNewValue$)
bez.BelegIdx = vNewValue$
End Property

Public Property Get LfdIdx$()
LfdIdx$ = bez.LfdIdx
End Property
Public Property Let LfdIdx(ByVal vNewValue$)
bez.LfdIdx = vNewValue$
End Property

Public Property Get FaktAnz!()
Dim a!
a! = bez.FaktAnz
Call DxToIEEEs(a!)
FaktAnz! = a!
End Property
Public Property Let FaktAnz(ByVal vNewValue!)
Dim a!
a! = vNewValue!
Call DxToMBFs(a!)
bez.FaktAnz = a!
End Property

Public Property Get ZahlKnr%()
ZahlKnr% = bez.ZahlKnr
End Property
Public Property Let ZahlKnr(ByVal vNewValue%)
bez.ZahlKnr = vNewValue%
End Property

Public Property Get AbgleichKZ$()
AbgleichKZ$ = bez.AbgleichKZ
End Property
Public Property Let AbgleichKZ(ByVal vNewValue$)
bez.AbgleichKZ = vNewValue$
End Property

Public Property Get PhCare() As Byte
PhCare = bez.PhCare
End Property
Public Property Let PhCare(ByVal vNewValue As Byte)
bez.PhCare = vNewValue
End Property

Public Property Get Absender() As Byte
Absender = bez.Absender
End Property
Public Property Let Absender(ByVal vNewValue As Byte)
bez.Absender = vNewValue
End Property

Public Property Get GesendetAn() As Byte
GesendetAn = bez.GesendetAn
End Property
Public Property Let GesendetAn(ByVal vNewValue As Byte)
bez.GesendetAn = vNewValue
End Property

Public Property Get rest2$()
rest2$ = bez.rest2
End Property
Public Property Let rest2(ByVal vNewValue$)
bez.rest2 = vNewValue$
End Property


Public Property Get FabsRecno&()
FabsRecno& = iFabsRecno&
End Property

'Public Property Get RawData$()
'Dim i%
'Dim temp$, ret$
'Dim b() As Byte
'
''temp$ = String(SATZLEN, 0)
''CopyMemory ByVal temp$, bez, SATZLEN
''RawData$ = temp$
'
'ReDim b(LenB(bez) - 1) ' 0 based.
'Call CopyMemory(b(0), bez, LenB(bez))
'
'ret$ = ""
'For i% = 0 To (LenB(bez) - 1)
'    ret$ = ret$ + Chr$(b(i%))
'Next i%
'
'RawData$ = ret$
'
'End Property

'Sub Copy2Struct(BezugsStr$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("Copy2Struct")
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
'CopyMemory bez, ByVal BezugsStr$, SATZLEN
'
'Call DefErrPop
'End Sub

'Sub PrintFile(Handle%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("PrintFile")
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
'Put #Handle%, , bez
'
'Call DefErrPop
'End Sub
