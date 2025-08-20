VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsNNEK"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Const SATZLEN = 200

Private Type NNEKErstSatz
    erstmax As Integer
    erstrest As String * 198
End Type

Private Type NNEKStruct1
    BelegDat As String * 2
    NNAEP As Double
    art As Integer
End Type

Private Type NNEKStruct
    pzn As String * 7
    lieferung(4) As NNEKStruct1
    Beleg(4) As String * 10
    lm(4) As Integer
    rm(4) As Integer
    LiefNr(4) As Byte
    GhNr(4) As Byte
    RetMenge(4) As Integer
    rest As String * 43
End Type
Dim NNEK As NNEKStruct
Dim nnekErst As NNEKErstSatz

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

Dim AnzRec&



Private Const DefErrModul = "NNEK.CLS"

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

dKurz$ = "NNEK"
dBezeichnung$ = "Netto-Netto-EK"
dName$ = "nnaep.dat"
dZugriff$ = "RW"
dModus$ = "R"
dSatzLen% = SATZLEN 'Len(lif)

iAnzIndex% = 1
iName$(0) = "nnaep.idx"

'Set nnek1 = Me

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

'Set nnek1 = Nothing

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
Dim i%, j%, iFabsErrf%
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
    iFabsErrf% = IndexOpen(iName$(i%), iHandle%(i%), True)
    If (iFabsErrf% <> 0) Then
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

Get #dHandle%, 1, nnekErst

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
    Call GetFirstRecord
Else
    Get #dHandle%, , NNEK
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
    Put #dHandle%, , nnekErst
Else
    Put #dHandle%, , NNEK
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


Public Property Get erstmax&()
erstmax& = CLng(nnekErst.erstmax) - (nnekErst.erstmax < 0) * 65536
End Property
Public Property Let erstmax(ByVal vNewValue&)
nnekErst.erstmax = Int(vNewValue& + (vNewValue& > 32767) * 65536)
End Property

Public Property Get erstrest$()
erstrest$ = nnekErst.erstrest
End Property
Public Property Let erstrest(ByVal vNewValue$)
nnekErst.erstrest = vNewValue$
End Property



Public Property Get pzn$()
pzn$ = NNEK.pzn
End Property
Public Property Let pzn(ByVal vNewValue$)
NNEK.pzn = vNewValue$
End Property

Public Property Get BelegDat%(ByVal ind%)
BelegDat% = CVDat(NNEK.lieferung(ind%).BelegDat)
End Property
Public Property Let BelegDat(ByVal ind%, ByVal vNewValue%)
NNEK.lieferung(ind%).BelegDat = MKDate(vNewValue%)
End Property

Public Property Get NNAEP#(ByVal ind%)
Dim a#
a# = NNEK.lieferung(ind%).NNAEP
Call DxToIEEEd(a#)
NNAEP# = a#
End Property
Public Property Let NNAEP(ByVal ind%, ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
NNEK.lieferung(ind%).NNAEP = a#
End Property

Public Property Get art%(ByVal ind%)
art% = NNEK.lieferung(ind%).art
End Property
Public Property Let art(ByVal ind%, ByVal vNewValue%)
NNEK.lieferung(ind%).art = vNewValue%
End Property

Public Property Get Beleg$(ByVal ind%)
Beleg$ = NNEK.Beleg(ind%)
End Property
Public Property Let Beleg(ByVal ind%, ByVal vNewValue$)
NNEK.Beleg(ind%) = vNewValue$
End Property

Public Property Get lm%(ByVal ind%)
lm% = NNEK.lm(ind%)
End Property
Public Property Let lm(ByVal ind%, ByVal vNewValue%)
NNEK.lm(ind%) = vNewValue%
End Property

Public Property Get rm%(ByVal ind%)
rm% = NNEK.rm(ind%)
End Property
Public Property Let rm(ByVal ind%, ByVal vNewValue%)
NNEK.rm(ind%) = vNewValue%
End Property

Public Property Get LiefNr(ByVal ind%) As Byte
LiefNr = NNEK.LiefNr(ind%)
End Property
Public Property Let LiefNr(ByVal ind%, ByVal vNewValue As Byte)
NNEK.LiefNr(ind%) = vNewValue
End Property

Public Property Get GhNr(ByVal ind%) As Byte
GhNr = NNEK.GhNr(ind%)
End Property
Public Property Let GhNr(ByVal ind%, ByVal vNewValue As Byte)
NNEK.GhNr(ind%) = vNewValue
End Property

Public Property Get RetMenge%(ByVal ind%)
Dim ret%

ret = 0
If (NNEK.RetMenge(ind) >= 1000) And (NNEK.RetMenge(ind) <= 2000) Then
    ret = NNEK.RetMenge(ind) - 1000
End If

RetMenge = ret
End Property
Public Property Let RetMenge(ByVal ind%, ByVal vNewValue%)
NNEK.RetMenge(ind) = vNewValue + 1000
End Property

Public Property Get rest$()
rest$ = NNEK.rest
End Property
Public Property Let rest(ByVal vNewValue$)
NNEK.rest = vNewValue$
End Property
