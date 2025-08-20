VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsStamm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Const SATZLEN = 100

Private Type StammErstSatz
    erstmax As Integer
    erstrest As String * 98
End Type
Private Type StammStruct
    pzn         As String * 7
    kurz        As String * 28
    meng        As String * 5
    meh         As String * 2
    aep         As Double
    kp          As Double
    AVP         As Double
    mw          As String * 1
    ka          As String * 1
    wg          As String * 2
    herst       As String * 5
    lic         As String * 1
    vc          As String * 1
    gc          As String * 2
    Lac         As String * 1
    rez         As String * 2
    kas         As String * 3
    kasz        As String * 2
    zuza        As Integer
    Vnr         As String * 8
    kz          As String * 1
    abl         As String * 1
    ArtGruppe   As Byte
End Type
Dim astErst As StammErstSatz
Dim ast As StammStruct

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

Dim iPzn8$, iKurzNeu$, iMengNeu$

Private Const DefErrModul = "STAMM.CLS"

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

dKurz$ = "AST"
dBezeichnung$ = "Lagerartikel"
dName$ = "artikel.tax"
dZugriff$ = "RW"
dModus$ = "R"
dSatzLen% = SATZLEN 'Len(ast)

iAnzIndex% = 2
iName$(0) = "artikel1.idx"
iName$(1) = "artikel2.idx"

'Set ast1 = Me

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

'Set ast1 = Nothing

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

If (Land$ = "A") Then
    iName$(1) = "artikel3.idx"
    iName$(2) = "artikel2.idx"
    iAnzIndex% = 3
End If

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

Sub DeleteRecord(recno&, Optional SollPzn$ = "0000000", Optional MitSpeichern% = True)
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
CopyMemory ast, ByVal temp$, SATZLEN
ast.pzn = SollPzn$
ast.kurz = "A" + Space$(Len(ast.kurz) - 1)
ast.meng = Space$(Len(ast.meng))
ast.meh = Space$(Len(ast.meh))

If (MitSpeichern%) Then
    Call PutRecord(recno&)
End If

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

Get #dHandle%, 1, astErst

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
    Get #dHandle%, , ast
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
    Put #dHandle%, , astErst
Else
    Put #dHandle%, , ast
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

'Function IndexNext%(ind%, AltRecno&, Key$, recno&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("IndexNext%")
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
'FabsErrf% = IndexNext1%(iHandle%(ind%), AltRecno&, Key$, recno&)
'iFabsRecno& = recno&
'IndexNext% = FabsErrf%
'Call DefErrPop
'End Function

'Function IndexInsert%(ind%, Key$, recno&)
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
'FabsErrf% = IndexInsert1%(iHandle%(ind%), Key$, recno&)
'iFabsRecno& = recno&
'IndexInsert% = FabsErrf%
'Call DefErrPop
'End Function

'Function IndexDelete%(ind%, AltRecno&, Key$, recno&)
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
'FabsErrf% = IndexDelete1%(iHandle%(ind%), AltRecno&, Key$, recno&)
'iFabsRecno& = recno&
'IndexDelete% = FabsErrf%
'Call DefErrPop
'End Function

'Function IndexReplace%(ind%, AltRecno&, AltKey$, Key$, recno&)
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
'FabsErrf% = IndexReplace1%(iHandle%(ind%), AltRecno&, AltKey$, Key$, recno&)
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



Public Property Get erstmax%()
erstmax% = astErst.erstmax
End Property
Public Property Let erstmax(ByVal vNewValue%)
astErst.erstmax = vNewValue%
End Property

Public Property Get erstrest$()
erstrest$ = astErst.erstrest
End Property
Public Property Let erstrest(ByVal vNewValue$)
astErst.erstrest = vNewValue$
End Property


Public Property Get pzn$()
'pzn$ = ast.pzn
pzn = iPzn8
End Property
Public Property Let pzn(ByVal vNewValue$)
'ast.pzn = vNewValue$
ast.pzn = Right(vNewValue$, 7)
iPzn8 = vNewValue
End Property


Public Property Get pzn2$()
pzn2$ = ast.rez + ast.kas + ast.kasz
End Property
Public Property Let pzn2(ByVal vNewValue$)
Dim h$

h$ = Trim(vNewValue$)
If (Len(h$) <> 7) Then
    h$ = Space$(7)
End If
ast.rez = Left$(h$, 2)
ast.kas = Mid$(h$, 3, 3)
ast.kasz = Mid$(h$, 6, 2)
End Property

Public Property Get kurz$()
Dim h$
h$ = ast.kurz
Call OemToChar(h$, h$)
kurz$ = h$
End Property
Public Property Let kurz(ByVal vNewValue$)
Dim h$
h$ = vNewValue$
Call CharToOem(h$, h$)
ast.kurz = h$
End Property

Public Property Get meng$()
meng$ = ast.meng
End Property
Public Property Let meng(ByVal vNewValue$)
ast.meng = vNewValue$
End Property

Public Property Get meng2$()
meng2$ = ast.herst
End Property
Public Property Let meng2(ByVal vNewValue$)
ast.herst = vNewValue$
End Property

Public Property Get meh$()
meh$ = ast.meh
End Property
Public Property Let meh(ByVal vNewValue$)
ast.meh = vNewValue$
End Property

Public Property Get aep#()
Dim a#
a# = ast.aep
Call DxToIEEEd(a#)
aep# = a#
End Property
Public Property Let aep(ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
ast.aep = a#
End Property

Public Property Get kp#()
Dim a#
a# = ast.kp
Call DxToIEEEd(a#)
kp# = a#
End Property
Public Property Let kp(ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
ast.kp = a#
End Property

Public Property Get AVP#()
Dim a#
a# = ast.AVP
Call DxToIEEEd(a#)
AVP# = a#
End Property
Public Property Let AVP(ByVal vNewValue#)
Dim a#
a# = vNewValue#
Call DxToMBFd(a#)
ast.AVP = a#
End Property

Public Property Get mw$()
mw$ = ast.mw
End Property
Public Property Let mw(ByVal vNewValue$)
ast.mw = vNewValue$
End Property

Public Property Get ka$()
ka$ = ast.ka
End Property
Public Property Let ka(ByVal vNewValue$)
ast.ka = vNewValue$
End Property

Public Property Get wg$()
wg$ = ast.wg
End Property
Public Property Let wg(ByVal vNewValue$)
ast.wg = vNewValue$
End Property

Public Property Get wg1$()
wg1$ = Left$(ast.wg, 1)
End Property
Public Property Let wg1(ByVal vNewValue$)
Mid$(ast.wg, 1, 1) = vNewValue$
End Property

Public Property Get wg2$()
wg2$ = Mid$(ast.wg, 2, 1)
End Property
Public Property Let wg2(ByVal vNewValue$)
Mid$(ast.wg, 2, 1) = vNewValue$
End Property

Public Property Get herst$()
herst$ = ast.herst
End Property
Public Property Let herst(ByVal vNewValue$)
ast.herst = vNewValue$
End Property

Public Property Get lic$()
lic$ = ast.lic
End Property
Public Property Let lic(ByVal vNewValue$)
ast.lic = vNewValue$
End Property

Public Property Get vc$()
vc$ = ast.vc
End Property
Public Property Let vc(ByVal vNewValue$)
ast.vc = vNewValue$
End Property

Public Property Get gc$()
gc$ = ast.gc
End Property
Public Property Let gc(ByVal vNewValue$)
ast.gc = vNewValue$
End Property

Public Property Get Lac$()
Lac$ = ast.Lac
End Property
Public Property Let Lac(ByVal vNewValue$)
ast.Lac = vNewValue$
End Property

Public Property Get rez$()
rez$ = ast.rez
End Property
Public Property Let rez(ByVal vNewValue$)
ast.rez = vNewValue$
End Property

Public Property Get kas$()
kas$ = ast.kas
End Property
Public Property Let kas(ByVal vNewValue$)
ast.kas = vNewValue$
End Property

Public Property Get kasz$()
kasz$ = ast.kasz
End Property
Public Property Let kasz(ByVal vNewValue$)
ast.kasz = vNewValue$
End Property

Public Property Get zuza&()
zuza& = CLng(ast.zuza) - (ast.zuza < 0) * 65536
End Property
Public Property Let zuza(ByVal vNewValue&)
ast.zuza = Int(vNewValue& + (vNewValue& > 32767) * 65536)
End Property

Public Property Get Vnr$()
If (Land$ = "A") Then
    Vnr$ = MKI(ast.zuza) + ast.Vnr
Else
    Vnr$ = ast.Vnr
End If
End Property
Public Property Let Vnr(ByVal vNewValue$)
If (Land$ = "A") Then
    ast.zuza = CVI(vNewValue$)
    ast.Vnr = Mid$(vNewValue$, 3)
Else
    ast.Vnr = vNewValue$
End If
End Property

Public Property Get kz$()
kz$ = ast.kz
End Property
Public Property Let kz(ByVal vNewValue$)
ast.kz = vNewValue$
End Property

Public Property Get abl$()
abl$ = ast.abl
End Property
Public Property Let abl(ByVal vNewValue$)
ast.abl = vNewValue$
End Property

Public Property Get ArtGruppe() As Byte
ArtGruppe = ast.ArtGruppe
End Property
Public Property Let ArtGruppe(ByVal vNewValue As Byte)
ast.ArtGruppe = vNewValue
End Property

Public Property Get FabsRecno&()
FabsRecno& = iFabsRecno&
End Property

