Attribute VB_Name = "modCdInfo"
Option Explicit

Type TxfStruct
    Handle As Integer
    len As Long
    Size As Long
End Type

Dim CodeText$

Private Const DefErrModul = "CdInfo.bas"

Function HoleCodeZeilen$(Kuerzel$, Code$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleCodeZeilen$")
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
Dim i%, ind%, CodePTR%, CodeDAT%
Dim lptr&
Dim ch$, h$, h2$
Dim CTTXF As TxfStruct

CodeText$ = ""

h$ = RTrim(Code$)
ind% = InStr(h$, ",")
If (ind% > 0) Then
    h$ = Left$(h$, ind% - 1)
End If
If (h$ = "") Then
    HoleCodeZeilen$ = ""
    Call DefErrPop: Exit Function
End If

h2$ = para.CdLw + ":\cdinfo\F\Fct_" + Kuerzel$ + ".txf"
If (Dir(h2$) <> "") Then
    Call OpenTXF(CTTXF, h2$)
    h2$ = para.CdLw + ":\cdinfo\F\Fc__" + Kuerzel$ + ".ptr"
    CodePTR% = FileOpen(h2$, "R")
    h2$ = para.CdLw + ":\cdinfo\F\Fc__" + Kuerzel$ + ".dat"
    CodeDAT% = FileOpen(h2$, "R")
Else
    h$ = ""
End If

lptr& = SearchBinRec&(CTTXF.Handle, h$, CTTXF.Size, CTTXF.len, Len(h$))
If (lptr& >= 0&) Then
    Seek #CodePTR%, lptr& * 4 + 1
    Get #CodePTR%, , lptr&
    Call HolAlleCdZeilen(CodeDAT%, lptr&)
End If

Close #CTTXF.Handle
Call iClose(CodePTR%)
Call iClose(CodeDAT%)

HoleCodeZeilen$ = CodeText$

Call DefErrPop
End Function

Sub OpenTXF(Txf As TxfStruct, DateiName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenTXF")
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
Dim Id%, s$, ind%, lTxf&, sTxf&

Id% = FileOpen%(DateiName$, "R")
s$ = Space$(128)
Get #Id%, , s$
ind% = InStr(s$, "SIZ=")
lTxf& = Val(Mid$(s$, 5, ind% - 6))
sTxf& = Val(Mid$(s$, ind% + 4))
Txf.Handle = Id%
Txf.len = lTxf&
Txf.Size = sTxf&

Call DefErrPop
End Sub

Sub iClose(Handle%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("iClose")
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

If (Handle% > 0) Then
    Close #Handle%
    Handle% = 0
End If

Call DefErrPop
End Sub

Function SearchBinRec&(Handle%, Such$, AnzDS&, satzlen&, CompLen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SearchBinRec&")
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
Dim von&, bis&, index&
Dim s$, buf$

SearchBinRec& = -1&

von& = 0&
bis& = AnzDS& - 1
buf$ = Space$(satzlen&)

Do While (von& <= bis&)
'    Debug.Print von&, bis&,
    index& = (von& + bis&) \ 2
    Seek #Handle%, 128& + index& * satzlen& + 1
    Get #Handle%, , buf$
    s$ = Left$(buf$, CompLen%)
'    Debug.Print s$
    If (Such$ = s$) Then
        SearchBinRec& = index&
        Exit Do
    ElseIf (Such$ < s$) Then
        bis& = index& - 1
    Else
        von& = index& + 1
    End If
Loop

Call DefErrPop
End Function

Sub HolAlleCdZeilen(Handle%, lptr&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HolAlleCdZeilen")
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
Dim i%, ErstFlag%, erg%, LetztZuviel$, h$

Seek #Handle%, lptr& + 1
i% = 0
ErstFlag% = True
Do
    erg% = HolCdZeile(Handle%, i%, ErstFlag%)
    If (erg% = False) Then
        Exit Do
    End If
Loop

Do While (Len(LetztZuviel$) > 0)
    h$ = Space$(80)
    Call SpeicherCdZeile(h$, i%)
    i% = i% + 1
Loop

Call DefErrPop
End Sub

Function HolCdZeile%(Handle%, i%, ErstFlag%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HolCdZeile%")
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

HolCdZeile% = False
Call HolZeile(Handle%, -1&, h$, 200)
    
If (ErstFlag%) Then
    ErstFlag% = False
    HolCdZeile% = True
ElseIf (Len(h$) > 0) Then
    Call SpeicherCdZeile(h$, i%)
    i% = i% + 1
    HolCdZeile% = True
End If

Call DefErrPop
End Function

Sub HolZeile(Handle%, lptr&, s$, AnzLesen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HolZeile")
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
Dim s2$, lPos&, i%, s2i%

s$ = ""
s2$ = ""
If (lptr& <> -1) Then
    Seek Handle%, lptr&
End If
lPos& = Seek(Handle%)

If (AnzLesen% = -1) Then
    AnzLesen% = 200
End If

s2$ = Space$(AnzLesen%)
Get #Handle%, , s2$

i% = InStr(s2$, Chr$(10))
If (i% > 0) Then s$ = Left$(s2$, i% - 2)

If (AnzLesen% = 200) Then
    Seek Handle%, lPos& + i%
End If

s$ = Trim$(s$)
Call OemToChar(s$, s$)

Call DefErrPop
End Sub

Sub SpeicherCdZeile(h$, row%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherCdZeile")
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

ind% = InStr(h$, " ")
If (ind% > 0) Then
    If (Mid$(h$, ind% + 1, 2) = "00") Then
        ind% = ind% + 3
    End If
    h$ = Left$(h$, ind% - 1) + "@" + Mid$(h$, ind% + 1)
End If
CodeText$ = CodeText$ + h$ + "@" + vbCr

Call DefErrPop
End Sub

Function HoleNormZeilen$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleNormZeilen$")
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
Dim h$, ret$

ret$ = ""

If (para.Land = "D") Then
'    ret$ = ret$ + "0" + "@" + "keine Angabe" + "@" + vbCr
'    ret$ = ret$ + "1" + "@" + "nicht betroffen" + "@" + vbCr
'    ret$ = ret$ + "3" + "@" + "Packungsgröße N1" + "@" + vbCr
'    ret$ = ret$ + "5" + "@" + "Packungsgröße N2" + "@" + vbCr
'    ret$ = ret$ + "6" + "@" + "Packungsgröße N3" + "@" + vbCr
    
    ret$ = ret$ + "N1" + "@" + "Normgröße 1" + "@" + vbCr
    ret$ = ret$ + "N2" + "@" + "Normgröße 2" + "@" + vbCr
    ret$ = ret$ + "N3" + "@" + "Normgröße 3" + "@" + vbCr
End If

HoleNormZeilen$ = ret$

Call DefErrPop
End Function

Function HoleLagerCodeZeilen$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleLagerCodeZeilen$")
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
Dim h$, ret$

ret$ = ""

For i% = 1 To AnzFixLagercodes%
    With FixLagercodes(i% - 1)
        ret$ = ret$ + .Code + "@" + Trim(.Bezeichnung) + "@" + vbCr
    End With
Next i%
For i% = 1 To AnzLagercodes%
    With Lagercodes(i% - 1)
        ret$ = ret$ + .Code + "@" + Trim(.Bezeichnung) + "@" + vbCr
    End With
Next i%

'If (para.Land = "A") Then
'    ret$ = ret$ + "E" + "@" + "Kühlschrank (2° bis 8°C)" + "@" + vbCr
'    ret$ = ret$ + "K" + "@" + "Kühl lagern (8° bis 15°C)" + "@" + vbCr
'    ret$ = ret$ + "T" + "@" + "Tiefkühl (-15° bis 0°C)" + "@" + vbCr
'Else
'    ret$ = ret$ + "0" + "@" + "Keine Lagervorschrift" + "@" + vbCr
'    ret$ = ret$ + "1" + "@" + "Lagerung bis 8°C" + "@" + vbCr
'    ret$ = ret$ + "2" + "@" + "Lagerung bis 20°C" + "@" + vbCr
'    ret$ = ret$ + "3" + "@" + "Lagerung bis 25°C" + "@" + vbCr
'    ret$ = ret$ + "4" + "@" + "Kühlkette" + "@" + vbCr
'End If

HoleLagerCodeZeilen$ = ret$

Call DefErrPop
End Function

Function HoleWarengruppenZeilen$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleWarengruppenZeilen$")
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
Dim h$, ret$

ret$ = ""

If (para.Land = "D") Then
    ret$ = ret$ + "1" + "@" + "Arzneimittel" + "@" + vbCr
    ret$ = ret$ + "17" + "@" + "Lifestyle-Präparat" + "@" + vbCr
    ret$ = ret$ + "18" + "@" + "Dokumentationspflicht gem. Transfusionsgesetz" + "@" + vbCr
    ret$ = ret$ + "19" + "@" + "Medizinprodukt" + "@" + vbCr
    ret$ = ret$ + "2" + "@" + "Anthroposophie, Homöopathie, Phytotherapie (Graue Liste)" + "@" + vbCr
    ret$ = ret$ + "3" + "@" + "Drogen, Chemikalien" + "@" + vbCr
    ret$ = ret$ + "38" + "@" + "Gefässe" + "@" + vbCr
    ret$ = ret$ + "39" + "@" + "Substanzen der Hilfstaxe" + "@" + vbCr
    ret$ = ret$ + "4" + "@" + "Verbandstoffe, Krankenpflege- und Hygieneartikel" + "@" + vbCr
    ret$ = ret$ + "48" + "@" + "Hilfsmittel" + "@" + vbCr
    ret$ = ret$ + "49" + "@" + "Hilfsmittel zum Verbrauch" + "@" + vbCr
    ret$ = ret$ + "7" + "@" + "Nichtarzneimittel" + "@" + vbCr
End If

HoleWarengruppenZeilen$ = ret$

Call DefErrPop
End Function

Function HoleIndikBereicheZeilen$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIndikBereicheZeilen$")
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
Dim i%, l%, MaxWidth%
Dim h$, ret$, iLeft$
'Dim AutIdemRec2 As Recordset
Dim AutIdemRec2 As New ADODB.Recordset

ret$ = ""

With frmAction
    MaxWidth% = .flxStammdaten(0).Width
End With

SQLStr$ = "SELECT * FROM PZNINDIK WHERE PZN = " + StammdatenPzn$
'Set AutIdemRec = AutIdemDB.OpenRecordset(SQLStr$)
AutIdemRec.Open SQLStr, AutIdemDB.ActiveConn
While Not (AutIdemRec.EOF)
    SQLStr$ = "SELECT * FROM INDIKNAMEN WHERE INDIKBEREICHNR = " + Str$(AutIdemRec!IndikbereichNr)
'    Set AutIdemRec2 = AutIdemDB.OpenRecordset(SQLStr$)
    AutIdemRec2.Open SQLStr, AutIdemDB.ActiveConn
    
    h$ = Trim(AutIdemRec2!Beschreibung)
    iLeft$ = Str$(AutIdemRec!IndikbereichNr)
    AutIdemRec2.Close
    
    Do
        l% = Len(h$)
        i% = l%
        Do
            If (frmAction.TextWidth(Left$(h$, i%)) < MaxWidth%) Then
                Exit Do
            End If
            i% = i% - 1
            Do
                If (Mid$(h$, i%, 1) = " ") Then
                    Exit Do
                End If
                i% = i% - 1
            Loop
        Loop
        
        ret$ = ret$ + iLeft$ + "@"
        ret$ = ret$ + Left$(h$, i%) + "@"
        ret$ = ret$ + vbCr
        
        iLeft$ = ""
        h$ = Mid$(h$, i% + 1)
        
        If (h$ = "") Then
            Exit Do
        End If
    Loop
    
    AutIdemRec.MoveNext
Wend
AutIdemRec.Close

HoleIndikBereicheZeilen$ = ret$

Call DefErrPop
End Function

Function HoleAltePreise$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleAltePreise$")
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
Dim i%, l%, MaxWidth%
Dim h$, ret$, iLeft$
'Dim AutIdemRec2 As Recordset
Dim AutIdemRec2 As New ADODB.Recordset

ret$ = ""

h$ = CurDir + "\EkVkHist.mdb"
If (Dir(h$) <> "") Then
    Dim HistoryDB As Database
    Dim HistoryRec As Recordset
    
    Set HistoryDB = OpenDatabase(h$, False, True)

    SQLStr$ = "SELECT * FROM History WHERE Pzn=" + StammdatenPzn
    SQLStr$ = SQLStr$ + " ORDER BY AenderDat DESC"
    Set HistoryRec = HistoryDB.OpenRecordset(SQLStr$)
    Do
        If (HistoryRec.EOF) Then
            Exit Do
        End If
        
        ret$ = ret$ + Format(HistoryRec!AenderDat, "DD.MM.YY") + "@"
        ret$ = ret$ + Format(CheckNullLong(HistoryRec!Ek) / 100#, "0.00") + "@"
        ret$ = ret$ + Format(CheckNullLong(HistoryRec!VK) / 100#, "0.00") + "@"
        ret$ = ret$ + vbCr
        
        HistoryRec.MoveNext
    Loop
    HistoryDB.Close
End If

HoleAltePreise$ = ret$

Call DefErrPop
End Function

