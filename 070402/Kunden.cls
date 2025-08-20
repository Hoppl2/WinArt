VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsKunden"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Const SATZLEN = 255


Private Type KundenErstSatz
    erstmax As Integer
    erstrest As String * 98
End Type


Private Type Kun1
    Name            As String * 30
End Type
Private Type Kun2
    ZahlungBis      As Integer
    Skonto          As Single
End Type
Private Type KundenStruct
    kName(3)          As Kun1
    kurz              As String * 6
    KuPr              As String * 1
    Prozente          As Single
    Rabatt            As Single
    kopien            As Integer
    ausdruck          As String * 1
    Zahlung(2)        As Kun2
    SkontoVorschlag   As Single
    KtoVor            As String * 6     'Konto Vorschlag
    UmsatzIst         As Double
    OffenePosten      As Double
    leRecDat          As String * 6     'letzte Rechnung Datum
    Beleg             As String * 13    'Belegnummer
    EndBetrag         As Double
    Auswahl           As String * 20
    geburt            As String * 6
    ProzentGruppe     As String * 1
    UmsList           As String * 1     'Umsatzliste ("J"/"N")
    SammKnr           As Integer        'Sammelkundennummer
    Offen             As Double
    AutoMahn          As String * 1
    PhCare            As String * 1
    Profil            As Integer
    BezLink           As Integer
    link              As Integer
End Type
Dim Kun As KundenStruct
Dim kunErst As KundenErstSatz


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


Private Const DefErrModul = "KUNDEN.CLS"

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

dKurz$ = "KUNDEN"
dBezeichnung$ = "Kunden"
dName$ = "kdatei.dat"
dZugriff$ = "RW"
dModus$ = "R"
dSatzLen% = SATZLEN 'Len(KundenRec)

iAnzIndex% = 1
iName$(0) = "KDATEI.IDX"
'iName$(1) = "KUVNR.IDX"
'
'If (Para1.KuEan) Then
'    iAnzIndex% = 3
'    iName$(2) = "KUEAN.IDX"
'End If
'
'Set Kun1 = Me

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

'Set Kun1 = Nothing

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

iZugriff$ = ""
If (iZugriff$ = "") Then
    iZugriff$ = RTrim$(dZugriff$)
End If

If (RTrim$(dName$) <> "") Then
    dHandle% = FileOpen(RTrim$(dName$), RTrim$(iZugriff$), dModus$, dSatzLen%)
End If
For i% = 0 To (iAnzIndex% - 1)
    FabsErrf% = IndexOpen(iName$(i%), iHandle%(i%), True)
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
    dHandle% = 0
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
Dim i%
Dim temp$

temp$ = String(SATZLEN, 0)
CopyMemory Kun, ByVal temp$, SATZLEN
Kun.kurz = Space$(Len(Kun.kurz))
For i% = 0 To 3
    Kun.kName(i%).Name = Space$(Len(Kun.kName(i%).Name))
Next i%
Kun.KuPr = "3"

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

Get #dHandle%, 1, kunErst

Call DefErrPop
End Sub

Sub GetRecord(recno&)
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

Seek #dHandle%, recno&
If (recno& = 1) Then
    Call GetFirstRecord
Else
    Get #dHandle%, , Kun
    Seek #dHandle%, recno&
    Get #dHandle%, , AktData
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
    Put #dHandle%, , kunErst
Else
    Put #dHandle%, , Kun
End If

Call DefErrPop
End Sub

'Function IndexCreate%(ind%, iKeyLen%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexCreate%")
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
'FabsErrf% = clsDat.IndexCreate(iName$(ind%), iHandle%(ind%), iKeyLen%)
'IndexCreate% = FabsErrf%
'
'Call DefErrPop
'End Function
'
'Function IndexSearch%(ind%, key$, recno&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexSearch%")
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
'FabsErrf% = clsDat.IndexSearch%(iHandle%(ind%), key$, recno&)
'iFabsRecno& = recno&
'IndexSearch% = FabsErrf%
'Call DefErrPop
'End Function
'
'Function IndexGeneric%(ind%, key$, recno&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexGeneric%")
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
'FabsErrf% = clsDat.IndexGeneric%(iHandle%(ind%), key$, recno&)
'iFabsRecno& = recno&
'If (FabsErrf% = 12) Or (FabsErrf% = 13) Or (FabsErrf% = 15) Then
'    FabsErrf% = 0
'End If
'IndexGeneric% = FabsErrf%
'
'Call DefErrPop
'End Function
'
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

'Function IndexLast%(ind%, recno&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexLast%")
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
'FabsErrf% = clsDat.IndexLast%(iHandle%(ind%), recno&)
'iFabsRecno& = recno&
'IndexLast% = FabsErrf%
'Call DefErrPop
'End Function
'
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

'Function IndexPrevious%(ind%, AltRecno&, key$, recno&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexPrevious%")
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
'FabsErrf% = clsDat.IndexPrevious%(iHandle%(ind%), AltRecno&, key$, recno&)
'iFabsRecno& = recno&
'IndexPrevious% = FabsErrf%
'Call DefErrPop
'End Function
'
'Function IndexInsert%(ind%, key$, recno&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexInsert%")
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
'FabsErrf% = clsDat.IndexInsert%(iHandle%(ind%), key$, recno&)
'iFabsRecno& = recno&
'IndexInsert% = FabsErrf%
'Call DefErrPop
'End Function
'
'Function IndexDelete%(ind%, AltRecno&, key$, recno&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexDelete%")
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
'FabsErrf% = clsDat.IndexDelete%(iHandle%(ind%), AltRecno&, key$, recno&)
'iFabsRecno& = recno&
'IndexDelete% = FabsErrf%
'Call DefErrPop
'End Function
'
'Function IndexReplace%(ind%, AltRecno&, AltKey$, key$, recno&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexReplace%")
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
'FabsErrf% = clsDat.IndexReplace%(iHandle%(ind%), AltRecno&, AltKey$, key$, recno&)
'iFabsRecno& = recno&
'IndexReplace% = FabsErrf%
'Call DefErrPop
'End Function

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

Public Property Get FabsRecno&()
FabsRecno& = iFabsRecno&
End Property



Public Property Get erstmax%()
erstmax% = kunErst.erstmax
End Property
Public Property Let erstmax(ByVal vNewValue%)
kunErst.erstmax = vNewValue%
End Property

Public Property Get erstrest$()
erstrest$ = kunErst.erstrest
End Property
Public Property Let erstrest(ByVal vNewValue$)
kunErst.erstrest = vNewValue$
End Property



Public Property Get Name$(ByVal ind%)
Dim h$
h$ = Kun.kName(ind%).Name
Call OemToChar(h$, h$)
Name$ = h$
End Property
Public Property Let Name(ByVal ind%, ByVal vNewValue$)
Dim h$
h$ = vNewValue$
Call CharToOem(h$, h$)
Kun.kName(ind%).Name = h$
End Property

Public Property Get kurz$()
Dim h$
h$ = Kun.kurz
Call OemToChar(h$, h$)
kurz$ = h$
End Property
Public Property Let kurz(ByVal vNewValue$)
Dim h$
h$ = vNewValue$
Call CharToOem(h$, h$)
Kun.kurz = h$
End Property

Public Property Get KuPr$()
KuPr$ = Kun.KuPr
End Property
Public Property Let KuPr(ByVal vNewValue$)
Kun.KuPr = vNewValue$
End Property

Public Property Get Prozente!()
Dim a!
a! = Kun.Prozente
Call DxToIEEEs(a!)
Prozente! = a!
End Property
Public Property Let Prozente(ByVal vNewValue!)
Dim a!
a! = vNewValue!
Call DxToMBFs(a!)
Kun.Prozente = a!
End Property

Public Property Get Rabatt!()
Dim a!
a! = Kun.Rabatt
Call DxToIEEEs(a!)
Rabatt! = a!
End Property
Public Property Let Rabatt(ByVal vNewValue!)
Dim a!
a! = vNewValue!
Call DxToMBFs(a!)
Kun.Rabatt = a!
End Property

Public Property Get kopien%()
kopien% = Kun.kopien
End Property
Public Property Let kopien(ByVal vNewValue%)
Kun.kopien = vNewValue%
End Property

Public Property Get ausdruck$()
ausdruck$ = Kun.ausdruck
End Property
Public Property Let ausdruck(ByVal vNewValue$)
Kun.ausdruck = vNewValue$
End Property

Public Property Get ZahlungBis%(ByVal ind%)
ZahlungBis% = Kun.Zahlung(ind%).ZahlungBis
End Property
Public Property Let ZahlungBis(ByVal ind%, ByVal vNewValue%)
Kun.Zahlung(ind%).ZahlungBis = vNewValue%
End Property

Public Property Get ZahlungSkonto!(ByVal ind%)
Dim a!
a! = Kun.Zahlung(ind%).Skonto
Call DxToIEEEs(a!)
ZahlungSkonto! = a!
End Property
Public Property Let ZahlungSkonto(ByVal ind%, ByVal vNewValue!)
Dim a!
a! = vNewValue!
Call DxToMBFs(a!)
Kun.Zahlung(ind%).Skonto = a!
End Property

Public Property Get SkontoVorschlag!()
Dim a!
a! = Kun.SkontoVorschlag
Call DxToIEEEs(a!)
SkontoVorschlag! = a!
End Property
Public Property Let SkontoVorschlag(ByVal vNewValue!)
Dim a!
a! = vNewValue!
Call DxToMBFs(a!)
Kun.SkontoVorschlag = a!
End Property

Public Property Get KtoVor$()
KtoVor$ = Kun.KtoVor
End Property
Public Property Let KtoVor(ByVal vNewValue$)
Kun.KtoVor = vNewValue$
End Property

Public Property Get UmsatzIst#()
Dim a#
a# = Kun.UmsatzIst
Call DxToIEEEd(a#)
UmsatzIst# = a#
End Property
Public Property Let UmsatzIst(ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
Kun.UmsatzIst = a#
End Property

Public Property Get OffenePosten#()
Dim a#
a# = Kun.OffenePosten
Call DxToIEEEd(a#)
OffenePosten# = a#
End Property
Public Property Let OffenePosten(ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
Kun.OffenePosten = a#
End Property

Public Property Get leRecDat$()
leRecDat$ = Kun.leRecDat
End Property
Public Property Let leRecDat(ByVal vNewValue$)
Kun.leRecDat = vNewValue$
End Property

Public Property Get Beleg$()
Beleg$ = Kun.Beleg
End Property
Public Property Let Beleg(ByVal vNewValue$)
Kun.Beleg = vNewValue$
End Property

Public Property Get EndBetrag#()
Dim a#
a# = Kun.EndBetrag
Call DxToIEEEd(a#)
EndBetrag# = a#
End Property
Public Property Let EndBetrag(ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
Kun.EndBetrag = a#
End Property

Public Property Get Auswahl$()
Dim h$
h$ = Kun.Auswahl
Call OemToChar(h$, h$)
Auswahl$ = h$
End Property
Public Property Let Auswahl(ByVal vNewValue$)
Dim h$
h$ = vNewValue$
Call CharToOem(h$, h$)
Kun.Auswahl = h$
End Property

Public Property Get geburt$()
geburt$ = Kun.geburt
End Property
Public Property Let geburt(ByVal vNewValue$)
Kun.geburt = vNewValue$
End Property

Public Property Get ProzentGruppe$()
ProzentGruppe$ = Kun.ProzentGruppe
End Property
Public Property Let ProzentGruppe(ByVal vNewValue$)
Kun.ProzentGruppe = vNewValue$
End Property

Public Property Get UmsatzListe() As Byte
UmsatzListe = Abs(UCase(Kun.UmsList) = "J")
End Property
Public Property Let UmsatzListe(ByVal vNewValue As Byte)
If (vNewValue) Then
    Kun.UmsList = "J"
Else
    Kun.UmsList = "N"
End If
End Property

Public Property Get SammelKnr%()
SammelKnr% = Kun.SammKnr
End Property
Public Property Let SammelKnr(ByVal vNewValue%)
Kun.SammKnr = vNewValue%
End Property

Public Property Get Offen#()
Dim a#
a# = Kun.Offen
Call DxToIEEEd(a#)
Offen# = a#
End Property
Public Property Let Offen(ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
Kun.Offen = a#
End Property

Public Property Get AutoMahn() As Byte
AutoMahn = Abs(UCase(Kun.AutoMahn) = "J")
End Property
Public Property Let AutoMahn(ByVal vNewValue As Byte)
If (vNewValue) Then
    Kun.AutoMahn = "J"
Else
    Kun.AutoMahn = "N"
End If
End Property

Public Property Get PhCare() As Byte
PhCare = Abs(UCase(Kun.PhCare) = "J")
End Property
Public Property Let PhCare(ByVal vNewValue As Byte)
If (vNewValue) Then
    Kun.PhCare = "J"
Else
    Kun.PhCare = "N"
End If
End Property

Public Property Get Profil%()
Profil% = Kun.Profil
End Property
Public Property Let Profil(ByVal vNewValue%)
Kun.Profil = vNewValue%
End Property

Public Property Get BezLink%()
BezLink% = Kun.BezLink
End Property
Public Property Let BezLink(ByVal vNewValue%)
Kun.BezLink = vNewValue%
End Property

Public Property Get link&()
link& = uInt(Kun.link)
End Property
Public Property Let link(ByVal vNewValue&)
Kun.link = fnInt(vNewValue&)
End Property

Public Property Get RawData$()
Dim temp$

temp$ = String(SATZLEN, 0)
CopyMemory ByVal temp$, Kun, SATZLEN
RawData$ = temp$

End Property

Sub Copy2Struct(kunStr$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Copy2Struct")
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

CopyMemory Kun, ByVal kunStr$, SATZLEN

Call DefErrPop
End Sub

Function IstFrei%(pos%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IstFrei%")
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
Dim i%, frei%, ret%
Dim h$, ch$

ret% = True

Call GetRecord(pos% + 1)

h$ = Kun.kurz
ch$ = Left$(h$, 1)
If (ch$ <> " ") And (ch$ <> "0") Then
    h$ = UCase(Trim$(h$))
    If (h$ <> "") Then
        If (Asc(Left$(h$, 1)) >= 32) Then
            ret% = 0
        End If
    End If

    If (ret%) Then
        h$ = Kun.kName(1).Name
        h$ = UCase(Trim$(h$))
        If (h$ <> "") Then
            If (Asc(Left$(h$, 1)) >= 32) Then
                ret% = 0
            End If
        End If
    End If
End If

IstFrei% = ret%

Call DefErrPop
End Function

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

Put #Handle%, , Kun

Call DefErrPop
End Sub

Sub InputFile(Handle%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InputFile")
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

Get #Handle%, , Kun

Call DefErrPop
End Sub
