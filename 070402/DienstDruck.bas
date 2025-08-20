Attribute VB_Name = "modMain"
Option Explicit

Public Const SATZLEN& = 7168&
Public Const DATEN_POSITION& = 700&
Public Const MAX_ANSPR% = 20

Public Const FEIERTAGE_SECTION = "Feiertage"
Public Const MAX_FEIERTAGE = 20
Type FeiertageStruct
    Name As String * 25
    KalenderTag As String * 10
    Aktiv As String * 1
End Type
Public Feiertage(MAX_FEIERTAGE) As FeiertageStruct
Public AnzFeiertage%


Type ANSPRÜCHE
    DatumZahl As Long
    Anspr As Single
End Type
Type PERSON
    Rang As String * 1
    Name As String * 25
    filler1 As String * 1
    Titel As String * 20
    filler2 As String * 1
    VorName As String * 25
    filler3 As String * 1
    Adresse As String * 50
    filler4 As String * 1
    PLZ As String * 50
    filler5 As String * 1
    SvNr As String * 4
    filler6 As String * 1
    GebDatum As String * 6
    filler7 As String * 1
    Geschlecht As String * 1
    Konfess As Byte
    Stand As String * 1
    Kinder As String * 2
    filler8 As String * 1
    PersNr As String * 2
    filler9 As String * 1
    GehaltsKassa As String * 8
    filler10 As String * 1
    Beruf As Byte
    GehaltsStufe As String * 3
    filler11 As String * 1
    DienstAusmass As String * 2
    filler12 As String * 1
    Zusaetze As String * 1
    BankLeitZahl As String * 10
    filler13 As String * 1
    KontoNr As String * 10
    filler14 As String * 1
    Eintritt As String * 6
    filler15 As String * 1
    Austritt As String * 6
    filler16 As String * 1
    UrlaubsJahr As String * 6
    filler17 As String * 1
    AbUrlaub As String * 6
    filler18 As String * 1
    ActUrlaub As String * 6
    filler19 As String * 1
    UrlaubsAnspruch As String * 6
    filler20 As String * 1
    AbAnspruch As String * 6
    filler21 As String * 1
    Bereitschaft As Byte
    Nacht As Byte
    TurnusWochen As String * 1
    filler22 As String * 1
    Stunden As String * 140
    filler23 As String * 1
    StartTag As String * 6
    filler24 As String * 1
    AddDienstAusmass As String * 2
    filler25 As String * 1
    AbDienstzeit As String * 6
    filler26 As String * 1
    MinusFlag As Byte
    AnzAnspr As Byte
    UrlAnspr(MAX_ANSPR - 1) As ANSPRÜCHE
    McpNr As Integer
End Type
Public pers As PERSON

Type TAG_ZERLEGT
    SollVo As Double
    SollNa As Double
    IstVo As Double
    IstNa As Double
    UrlVo As Double
    UrlNa As Double
    Bereit As Byte
    Nacht As Byte
    Urlaub As Byte
    Krank As Byte
End Type
Public PersTag As TAG_ZERLEGT


Public hDienstAusmass As String * 5
Public hAnspruch As String * 6
Public hAbAnspruch As String * 6
Public hAbDienstzeit As String * 6

Public fAusmassStr$(21)

Public AbDatum As Date, BisDatum As Date

Public PPLAN%

Public Beruf$(6)
Public Konfession$(2)
Public MonatsNamen$(11)

Private Const DefErrModul = "DIENSTDRUCK.BAS"

Sub HoleIniWerte()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniWerte")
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
Dim l&
Dim iBildFaktor!
Dim h$, h2$
    
' Verhältnis der Bildschirmauflösungen
iBildFaktor! = Screen.Width / 12000
LINKSX% = 150 * iBildFaktor!
TITELY% = 150 * iBildFaktor!
BUTTONX% = 1200 * iBildFaktor!
BUTTONY% = 390 * iBildFaktor!


h$ = Space$(20)
h2$ = Left$("Comic Sans MS" + Space$(20), 20)
l& = GetPrivateProfileString(UserSection$, "Fontname", h2$, h$, 21, WININFO_INI)
fName$ = RTrim$(h$)

h$ = "8"
l& = GetPrivateProfileString(UserSection$, "Fontsize", "8", h$, 3, WININFO_INI)
fSize% = Val(h$)

Call DefErrPop
End Sub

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
Dim i%, ErrNumber%
Dim TaxeDbName$

If (Dir$("fistam.dat") = "") Then ChDir "\user"

user$ = Environ$("USER")
UserSection$ = "Computer" + Format(Val(user$))

Call InitMisc
Call HoleIniWerte
    
INI_DATEI = CurDir + "\winop.ini"

frmAction.Show 1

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

End

Call DefErrPop
End Sub

Sub InitMisc()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitMisc")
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

Beruf$(0) = "Hilfskraft     "
Beruf$(1) = "Anlernling     "
Beruf$(2) = "APO-Helfer     "
Beruf$(3) = "P T A          "
Beruf$(4) = "Aspirant       "
Beruf$(5) = "ang.Apotheker  "
Beruf$(6) = "Apothekenleiter"

Konfession$(0) = "röm.-kath. "
Konfession$(1) = "evangelisch"
Konfession$(2) = "andere     "

MonatsNamen$(0) = "Jänner"
MonatsNamen$(1) = "Februar"
MonatsNamen$(2) = "März"
MonatsNamen$(3) = "April"
MonatsNamen$(4) = "Mai"
MonatsNamen$(5) = "Juni"
MonatsNamen$(6) = "Juli"
MonatsNamen$(7) = "August"
MonatsNamen$(8) = "September"
MonatsNamen$(9) = "Oktober"
MonatsNamen$(10) = "November"
MonatsNamen$(11) = "Dezember"

Call DefErrPop
End Sub

Sub HoleDaten()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleDaten")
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
Dim i%, PPLAN%
Dim h$
Dim iDat As Date

If (Dir("pplan.dat") = "") Then
    Call MsgBox("Keine Pplan.dat gefunden!", vbCritical)
    Call DefErrPop: Exit Sub
End If

PPLAN% = FileOpen("pplan.dat", "R", "B")

h$ = Space$(6)
Get #PPLAN%, 2, h$
AbDatum = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Mid$(h$, 5, 2)
Get #PPLAN%, 8, h$
BisDatum = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + ".20" + Mid$(h$, 5, 2)
With frmAction.cboAction(1)
    .Clear
    iDat = AbDatum
    For i% = 1 To 3
        h$ = Format(Year(iDat), "0000")
        .AddItem h$
        iDat = DateAdd("yyyy", 1, iDat)
    Next i%
    .ListIndex = 0
End With

With frmAction.cboAction(0)
    .Clear
    For i% = 1 To 100
        Seek #PPLAN%, SATZLEN * i% + 1
        Get #PPLAN%, , pers
        
        If (pers.Rang = "*") Then
            Exit For
        End If
        
        h$ = Trim(pers.Name) + ", " + Trim(pers.VorName) + Space$(100) + Str$(i%)
        Call OemToChar(h$, h$)
        .AddItem h$
    Next i%
    .ListIndex = 0
End With

With frmAction.cboAction(2)
    .Clear
    .AddItem "IST-Anwesenheit"
    .AddItem "SOLL-Anwesenheit"
    .ListIndex = 0
End With

Close #PPLAN%

Call DefErrPop
End Sub

Sub KommaAnzeige(sKomma$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KommaAnzeige")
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
Dim pos%, iNachKomma%
Dim sNachKomma$

pos% = Len(sKomma$) - 2
iNachKomma% = Val(Mid$(sKomma$, pos%))
sKomma$ = Left$(sKomma$, pos% - 1)

If (iNachKomma% < 25) Then
    sNachKomma$ = "   "
ElseIf (iNachKomma% < 50) Then
    sNachKomma$ = ".25"
ElseIf (iNachKomma% < 75) Then
    sNachKomma$ = ".50"
Else
    sNachKomma$ = ".75"
End If
sKomma$ = sKomma$ + sNachKomma$

Call DefErrPop
End Sub

Function TagKommaDruck$(dWert#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TagKommaDruck$")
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
Dim pos%, iNachKomma%
Dim sKomma$, sNachKomma$

sKomma$ = ""
If (dWert# <> 0) Then
    sKomma$ = Format(dWert#, "0.00")
    pos% = InStr(sKomma$, ".")
    If (pos% = 0) Then
        pos% = InStr(sKomma$, ",")
    End If
    iNachKomma% = Val(Mid$(sKomma$, pos% + 1))
    sKomma$ = Left$(sKomma$, pos% - 1)
    If (sKomma$ = "0") Then
        sKomma$ = ""
    End If
    
    If (iNachKomma% < 25) Then
        sNachKomma$ = ""
    ElseIf (iNachKomma% < 50) Then
        sNachKomma$ = "¼"
    ElseIf (iNachKomma% < 75) Then
        sNachKomma$ = "½"
    Else
        sNachKomma$ = "¾"
    End If
    sKomma$ = sKomma$ + sNachKomma$
End If
TagKommaDruck$ = sKomma$

Call DefErrPop
End Function

Function FNX#(wert#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FNX#")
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

FNX# = Sgn(wert#) * CDbl(Int(Abs(wert#) * 100# + 0.501) / 100#)

Call DefErrPop
End Function

Function MachKommaGanz#(dWert#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachKommaGanz#")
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

MachKommaGanz# = Sgn(dWert#) * CDbl(Int(Abs(dWert#) + 0.501))

Call DefErrPop
End Function

Sub HolePersDaten(PersInd&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HolePersDaten")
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
Dim lZahl&
Dim f_zw#
Dim h$

PPLAN% = FileOpen("pplan.dat", "R", "B")
Seek #PPLAN%, SATZLEN * PersInd& + 1
Get #PPLAN%, , pers
Close #PPLAN%
        
If (Left$(pers.AddDienstAusmass, 1) = Chr$(0)) Then
    pers.AddDienstAusmass = "  "
End If

hDienstAusmass = pers.DienstAusmass + "." + pers.AddDienstAusmass
f_zw = xVal(hDienstAusmass) * 4#
f_zw = FNX(f_zw)
hDienstAusmass = Format(f_zw, "#0.00")
Call KommaAnzeige(hDienstAusmass)

f_zw = xVal(pers.UrlaubsAnspruch) * 8#
f_zw = FNX(f_zw)
hAnspruch = Format(f_zw, "##0.00")
Call KommaAnzeige(hAnspruch)

If (pers.AnzAnspr = 0) Then
    pers.UrlAnspr(0).DatumZahl = 0
    pers.UrlAnspr(0).Anspr = f_zw
    pers.UrlAnspr(0).DatumZahl = 60000
    pers.UrlAnspr(0).Anspr = 0#
    pers.AnzAnspr = 2
End If

f_zw = xVal(pers.AbAnspruch) * 8#
f_zw = MachKommaGanz(f_zw)
If (pers.MinusFlag And &H80) Then
    f_zw = -f_zw
End If
hAbAnspruch = Format(f_zw, "##0.00")
Call KommaAnzeige(hAbAnspruch)

f_zw = xVal(pers.AbDienstzeit) * 8#
f_zw = MachKommaGanz(f_zw)
If (pers.MinusFlag And &H80) Then
    f_zw = -f_zw
End If
hAbDienstzeit = Format(f_zw, "##0.00")
Call KommaAnzeige(hAbDienstzeit)

For i = 0 To (MAX_ANSPR - 1)
    fAusmassStr$(i%) = "              "
Next i%
        
For i = 0 To (pers.AnzAnspr - 1)
    lZahl = pers.UrlAnspr(i).DatumZahl
    If (lZahl > 0&) And (lZahl < 60000) Then
        h$ = sDate(lZahl&)
        fAusmassStr(i) = h$ + " " + Format(pers.UrlAnspr(i).Anspr, "##0.00")
    End If
Next i%

Call DefErrPop
End Sub

Sub ZerlegeTag(sTag$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZerlegeTag")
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
Dim i%, iAsc%(4)
Dim zw#

For i% = 0 To 4
    iAsc%(i%) = Asc(Mid$(sTag$, i% + 1, 1))
Next i%

zw# = (iAsc%(0) And &HE0) / 32
zw = zw + ((iAsc%(0) And &H18) / 8) * 0.25
PersTag.IstVo = zw

zw# = (iAsc%(1) And &HE0) / 32
zw = zw + ((iAsc%(1) And &H18) / 8) * 0.25
PersTag.IstNa = zw

zw# = (iAsc%(2) And &HE0) / 32
zw = zw + ((iAsc%(2) And &H18) / 8) * 0.25
PersTag.SollVo = zw

zw# = (iAsc%(3) And &HE0) / 32
zw = zw + ((iAsc%(3) And &H18) / 8) * 0.25
PersTag.SollNa = zw

  
PersTag.Urlaub = (iAsc%(1) And &H1)
PersTag.Krank = (iAsc%(3) And &H1)

zw# = (iAsc%(0) And &H7)
zw = zw + ((iAsc%(1) And &H6) / 2) * 0.25
PersTag.UrlVo = zw

zw# = (iAsc%(2) And &H7)
zw = zw + ((iAsc%(3) And &H6) / 2) * 0.25
PersTag.UrlNa = zw

PersTag.Bereit = ((iAsc%(4) And &HF0) / 16)
PersTag.Nacht = (iAsc%(4) And &HF)

Call DefErrPop
End Sub

Sub HoleIniFeiertage(gDatum As Date)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniFeiertage")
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
Dim i%, j%, ind%
Dim l&
Dim wert1$, h$, key$, Aktiv$, mond$, jahr$
Dim OsterSonntag As Date, advent1 As Date, BetTag As Date

j% = 0
For i% = 1 To MAX_FEIERTAGE
    h$ = Space$(100)
    key$ = "Feiertag" + Format(i%, "00")
    l& = GetPrivateProfileString(FEIERTAGE_SECTION$, key$, " ", h$, 101, INI_DATEI = CurDir + "\winop.ini")
    h$ = Trim$(Left$(h$, l&))
    If (Len(h$) <= 1) Then Exit For
    
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        wert1$ = RTrim$(Left$(h$, ind% - 1))
        Call OemToChar(wert1$, wert1$)
        Aktiv$ = Mid$(h$, ind% + 1)
        If (wert1$ <> "") Then
            Feiertage(j%).Name = wert1$
            Feiertage(j%).Aktiv = Aktiv$
            j% = j% + 1
        End If
    End If
Next i%
AnzFeiertage% = j%

If (AnzFeiertage% = 0) Then
    Feiertage(0).Name = "Neujahr"
    Feiertage(1).Name = "Heilige 3 Könige"
    Feiertage(2).Name = "Karfreitag"
    Feiertage(3).Name = "Ostermontag"
    Feiertage(4).Name = "Tag der Arbeit"
    Feiertage(5).Name = "Christi Himmelfahrt"
    Feiertage(6).Name = "Pfingstmontag"
    Feiertage(7).Name = "Fronleichnam"
    Feiertage(8).Name = "Maria Himmelfahrt"
    Feiertage(9).Name = "Nationalfeiertag"
    Feiertage(10).Name = "Reformationstag"
    Feiertage(11).Name = "Allerheiligen"
    Feiertage(12).Name = "Mariä Empfängnis"
    Feiertage(13).Name = "1. Weihnachtsfeiertag"
    Feiertage(14).Name = "2. Weihnachtsfeiertag"
    For i% = 0 To 14
        Feiertage(i%).Aktiv = "J"
    Next i%
    AnzFeiertage% = 15
End If


jahr$ = Format(gDatum, "YYYY")

Select Case Val(jahr$) Mod 19
    Case 0
        mond$ = "15.04."
    Case 1
        mond$ = "03.04."
    Case 2
        mond$ = "23.03."
    Case 3
        mond$ = "11.04."
    Case 4
        mond$ = "31.03."
    Case 5
        mond$ = "18.04."
    Case 6
        mond$ = "08.04."
    Case 7
        mond$ = "28.03."
    Case 8
        mond$ = "16.04."
    Case 9
        mond$ = "05.04."
    Case 10
        mond$ = "25.03."
    Case 11
        mond$ = "13.04."
    Case 12
        mond$ = "02.04."
    Case 13
        mond$ = "22.03."
    Case 14
        mond$ = "10.04."
    Case 15
        mond$ = "30.03."
    Case 16
        mond$ = "17.04."
    Case 17
        mond$ = "07.04."
    Case 18
        mond$ = "27.03."
End Select
mond$ = mond$ + jahr$
  
OsterSonntag = CDate(mond$) + 7 - (WeekDay(mond$) - 1)

advent1 = "04.12." + jahr$
While (WeekDay(advent1) <> vbSunday)
    advent1 = advent1 - 1
Wend
BetTag = advent1 - 7 - 4

Feiertage(0).KalenderTag = "01.01." + jahr$
Feiertage(1).KalenderTag = "06.01." + jahr$
Feiertage(2).KalenderTag = Format(OsterSonntag - 2, "DD.MM.YYYY")
Feiertage(3).KalenderTag = Format(OsterSonntag + 1, "DD.MM.YYYY")
Feiertage(4).KalenderTag = "01.05." + jahr$
Feiertage(5).KalenderTag = Format(OsterSonntag + 39, "DD.MM.YYYY")
Feiertage(6).KalenderTag = Format(OsterSonntag + 50, "DD.MM.YYYY")
Feiertage(7).KalenderTag = Format(OsterSonntag + 60, "DD.MM.YYYY")
Feiertage(8).KalenderTag = "15.08." + jahr$
Feiertage(9).KalenderTag = "26.10." + jahr$
Feiertage(10).KalenderTag = "31.10." + jahr$
Feiertage(11).KalenderTag = "01.11." + jahr$
Feiertage(12).KalenderTag = "08.12." + jahr$
Feiertage(13).KalenderTag = "25.12." + jahr$
Feiertage(14).KalenderTag = "26.12." + jahr$

Call DefErrPop
End Sub

Function IstFeiertag%(SuchTag$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IstFeiertag%")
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
Dim i%, ret%

ret% = False

For i% = 0 To (AnzFeiertage% - 1)
    If (Feiertage(i%).Aktiv = "J") Then
        If (Feiertage(i%).KalenderTag = SuchTag$) Then
            ret% = True
            Exit For
        End If
    End If
Next i%

IstFeiertag% = ret%

Call DefErrPop
End Function


