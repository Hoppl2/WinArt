Attribute VB_Name = "modAnalyse"
Option Explicit

Public Const MAXINDEX = 150

'Anzahl von uns gefertigter Funktionen

Public Const FERTIGEMAKROS% = 38

'Kennungen f¸År Operatoren etc.
Public Const KLAMMERAUF% = 1
Public Const KLAMMERZU% = 2

Public Const MAKRO% = 5
Public Const FELD% = 6
Public Const WERT% = 7
Public Const BOOL% = 8
Public Const VARWERT% = 9
Public Const VFELD% = 10

Public Const MAL% = 13
Public Const DIV% = 14
Public Const PLUS% = 17
Public Const MINUS% = 18

Public Const GLEICH% = 31
Public Const GROESSER% = 32
Public Const KLEINER% = 33
Public Const UNGLEICH% = 34
Public Const KLEINERGLEICH% = 35
Public Const GROESSERGLEICH% = 36
Public Const ENTHAELT% = 37
Public Const ENTHAELTNICHT% = 38
Public Const ENTSPRICHT = 39

Public Const UND% = 52
Public Const ODER% = 53

Public Const STD% = 54
Public Const SUM% = 55
Public Const AVG% = 56

'Werte f¸År Feldtypen
Public Const NUMERISCH% = 0
Public Const ALPHA% = 1
Public Const DATUM% = 3
Public Const N8V2% = 10
Public Const N5V0% = 11
Public Const N3V0% = 12
Public Const N3V2% = 13
Public Const N3V4% = 14

Public Const HatAusgabe% = 4
Public Const HatFunktion% = 1
Public Const HatMakro% = 2

Public Const AUSGABE% = 1
Public Const BEDINGUNG% = 0

'Werte f¸År Summen und Sortierung
Public Const KEINE% = 0
Public Const Summe_1% = 1
Public Const DURCHSCHNITT% = 2
Public Const AUFST% = 1
Public Const ABST% = 2

Public Const TYP_CHAR% = 0
Public Const TYP_GANZ% = 1
Public Const TYP_KOMMA% = 2
Public Const TYP_DATUM% = 3


Public MenuEbene%()
Public MenuName$()
Public MenuFeld$()
Public MenuLink$()
Public AnzMenu%

Public FeldName$()
Public FeldTyp%()
Public FeldAuswahl$()
Public FeldAnzeige$()
Public FeldLen%()
Public AnzFelder%

Public AnalyseParaId%(1, 100)
Public AnalyseParaName$(1, 100)
Public AnalyseParaKey$(1, 100)
Public AnzAnalysePara%(1)

Public MaxAnalyseNr%(1)
Public AktAnalyseName$(1)
Public AktAnalyseNr%(1)

Public AusgabeParaInd%(20, 1)
Public AusgabeParaAggregate%(20)
Public AusgabeParaHeader$(20)
Public AnzAusgabePara%

'Public MaxAusgabeNr%

'Public AusgabeParaId$(20)
'Public AusgabeParaSum%(20)
'Public AnzAusgabePara%
'Public AktAusgabeName$
'Public AktAusgabeNr%

'Public ArtDSok%, TaxeDSok%, AbgabenDSok%, LieferungenDSok%, AbgabenStatistikOk%, HerstDSok%, LifDSok%, KunDSok%, VkDSok%, VkKunDSok%
Public AuswertungsModus%

Public AktKey$(12)
Public DSok%(12)
Public Const IND_Art% = 0
Public Const IND_Taxe% = 1
Public Const IND_Abgaben% = 2
Public Const IND_AbgabenStatistik% = 3
Public Const IND_Lieferungen% = 4
Public Const IND_Herst% = 5
Public Const IND_Vk% = 6
Public Const IND_VkKun% = 7
Public Const IND_Lif% = 8
Public Const IND_Kun% = 9
Public Const IND_Kun2% = 10
Public Const IND_Art2% = 11
Public Const IND_Lager% = 12

Public DosFeldName$(42)
Public DbFeldName$(42)

Public sArtPflegeParaEdit$

Public PrgAction As Byte
Public Const VK_TAGESKONTROLLE = 0
Public Const VK_MONATSSTATISTIK As Byte = 1
Public Const VK_TAGESLOSUNG = 2
Public Const VK_JOURNALSTREIFEN = 3
Public Const VK_LOESCHEN = 4
Public Const VK_SUCHEN = 5
Public Const VK_REZSUCHEN = 6
Public Const VK_UMS20PROZENT = 7

Public Const REZEPTART_KASSE = 1
Public Const REZEPTART_ZUZAFREI = 2
Public Const REZEPTART_BTM = 3
Public Const REZEPTART_BTM_ZUZAFREI = 4
Public Const REZEPTART_PRIVAT = 5
Public Const REZEPTART_GR‹N = 6
Public Const REZEPTART_IVF = 7
Public Const REZEPTART_SPRECHSTUNDENBEDARF = 8

Global Const TXTTYP_LIEFERUNG As Byte = 1
Global Const TXTTYP_KUNDE As Byte = 2
Global Const TXTTYP_ZUSTELLUNG As Byte = 3
Global Const TXTTYP_ZAHLUNG As Byte = 5
Global Const TXTTYP_AUFTRAG As Byte = 6
Global Const TXTTYP_FAKTURAZAHLUNG = 7

Global Const ZUZA_MIN As Double = 5
Global Const ZUZA_MAX As Double = 10
Global Const MAX_HMVERBRAUCHPROMONAT = 10

Public FremdBetrag() As Double
Public FremdBez(5) As String
Public FremdEinh(5) As String
Public FremdKurs(5) As Double
Public EuroFaktor As Double
Public PrivRezAnz As Long
Public PrivRezSum As Double
Public Gr¸nRezSum As Double
Public Gr¸nRezAnz As Long
Public PrivRezSumLS As Double
Public WillkAEPErtrag As Double
Public RabattErtrag As Double
Public LSErstellt As Double
Public LSbezahlt As Double
Public iFrmScrollHeight&
Public AnzKontroll As Double
Public FakturenErlˆs As Double

Public ERezAbrechnung As Double
Public Nachlass As Double

Public Geraete(101) As Boolean   '19
Public LSAuch As Byte
Public ZuzaGesFeldda As Boolean

Public TLecEinzel As Boolean
Public TLFwEinzel As Boolean
Public TLKunRezAnz As Boolean

Public GesANSGAnz As Long

Public WGSumme() As Double
Public Const IND_RABATT2 = 10
Public Const IND_RABATT1 = 16
Public Const IND_REZRAUS = 11
Public Const IND_MW1 = 12
Public Const IND_MW2 = 13
Public Const IND_MWREZRAUS1 = 14
Public Const IND_MWREZRAUS2 = 15

Public Bez¸geAktiv%, LagerKzAktiv%

Dim ok As Boolean
Dim GiltNicht As Boolean, Summe As Double, PrivUst As Double, RezAnz As Integer, GebBetSum As Double, GebSum As Integer, E7Pr As Double, ERez As Double
Dim GesSumme As Double, GesGeb As Double, TagSumme As Double, TagGeb As Double, TagPrivUst As Double, TE7Pr As Double
Dim TERez As Double, TEGes As Double, GesE7Pr As Double, GesERez As Double, GesEGes As Double
Dim GesRez As Long, GesKunden As Long, TagRez As Long, TagKunden As Long
Dim MinusKd As Boolean
Dim LaufNrAlt As Long

Dim letztDatum As Date, Tag As Date
Dim GesPrivRezAnz As Long, GesPrivRez As Double, TagPrivRezAnz As Long, TagPrivRez As Double, TagPrivRezLS As Double, GesPrivRezLS As Double
Dim BarErtrag As Double, PRezErtrag As Double, RezErtrag As Double, Gr¸nRezErtrag As Double
Dim TagBarErtrag As Double, TagBar20Ertrag As Double, TagPRezErtrag As Double, TagPRez20Ertrag As Double, TagRezErtrag As Double, TagErtrag As Double, TagGr¸nRezErtrag As Double
Dim GesBarErtrag As Double, GesBar20Ertrag  As Double, GesPRezErtrag As Double, GesPRez20Ertrag As Double, GesRezErtrag As Double, GesErtrag As Double, GesGr¸nRezErtrag As Double
Dim TagGr¸nRezSumme As Double, GesGr¸nRezSumme As Double
Dim BarSumme As Double, TagBarSumme As Double, GesBarSumme As Double, TagGr¸nRezAnz As Long, GesGr¸nRezAnz As Long
Dim TagBarUmw2 As Double, GesBarUmw2 As Double
Dim TagWillkAEPErtrag As Double
Dim GesWillkAEPErtrag As Double
Dim TagRabattErtrag As Double
Dim GesRabattErtrag As Double
Dim TagLSerstellt As Double
Dim GesLSerstellt As Double
Dim TagLSbezahlt As Double
Dim GesLSbezahlt As Double
Dim TagAnzKontroll As Double
Dim GesAnzKontroll As Double
Dim TagERezAbrechnung As Double
Dim GesERezAbrechnung As Double
Dim ANSGAnz As Long, TagANSGAnz As Long 'GesANSGAnz As Long wird public definiert und beim Druck abgefragt

Dim TagBarAmEK As Double, TagBarAMVK As Double
Dim TagBarnAmEK As Double, TagBarnAMVK As Double
Dim TagRezEK As Double, TagRezKP As Double
Dim RezRausVK As Double, RezRausGeb As Double
Dim TagRezRausVK As Double, TagRezRausGeb As Double
Dim GesRezRausVK As Double, GesRezRausGeb As Double

Dim GesBarAmEK As Double, GesBarAMVK As Double
Dim GesBarnAmEK As Double, GesBarnAMVK As Double
Dim GesRezEK As Double, GesRezKP As Double
Dim Umw1 As Double, Umw2 As Double, TagUmw1 As Double, TagUmw2 As Double, GesUmw1 As Double, GesUmw2 As Double


Dim Umsx As Double
Dim ErtragX As Double

Dim AllesNeu As Boolean
Dim TwNeu As Boolean
Dim LastTag As Date
Dim AnzGiltNicht As Long
Dim AktPersonalId%

Dim ApoVKId As Integer, ApoKdID As Integer
Dim SQL As String, SqlStr As String, Betriebsausgabe As Byte


Dim BarAMEK As Double
Dim BarnAMEK As Double
Dim BarnApoAMEK As Double
Dim RezEK As Double
Dim RezKP As Double
Dim BarAMVK As Double
Dim BarnAMVK As Double
Dim BarnApoAMVK As Double
Dim BarUmw2 As Double
Dim Bar20Ertrag As Double, PRez20Ertrag As Double
Dim KdGer‰tOk As Boolean

Dim AE_PersCode%
Dim AE_BONRE$
Dim AE_ECCR$
Dim AE_FREMD$
Dim AE_FREMDKZ%
Dim AE_FREMDBET#
Dim AE_ANZZUS%
Dim AE_SUMZUS#
Dim AE_ZUSOK%

Dim Packungen() As Long
'Dim ApoCWerte() As Double

Const P_GES = 0
Const P_BAR = 1
Const P_PRIV = 2
Const P_REZ = 3
Const P_REZPFLAM = 4
Const P_NONRXAM = 5
Const P_NAM = 6
Const P_GR‹N = 7
Const P_NAPOAM = 8
Const P_RXAMmitLS = 9
Const P_OTCaufRezmitLS = 10
Const P_RXAMohneLS = 11
Const P_OTCaufRezohneLS = 12
Const U_Packungen = 12

Dim cSpanne() As Double
Dim cUmsatz() As Double
Const U_REZPFLAM = 1
Const U_NONRXAM = 2
Const U_NAM = 3
Const U_REZ = 4
Const U_NAPOAM = 5

Dim cErtrag() As Double
Const E_REZPFLAM = 1
Const E_NONRXAM = 2
Const E_NAM = 3
Const E_NAPOAM = 4

Dim cKunden() As Long
Const K_BAR = 1
Const K_PRIV = 2
Const K_REZ = 3
Const K_GRUEN = 4

Dim nUmsatz() As Double
Const nU_GES = 0
Const nU_BAR = 1
Const nU_PRIV = 2
Const nU_REZ = 3
Const nU_REZPFLAM = 4
Const nU_NONRXAM = 5
Const nU_NAM = 6
Const nU_NAPOAM = 7
Const nU_GRUEN = 8

Dim ApoCWerte() As Double

Private Const DefErrModul = "ANALYSE.BAS"

Sub FelderMen¸(SollMenuName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FelderMen¸")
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
Dim i%, j%, ind%, fInd%, MENUHANDLE%, ok%, AktMenuEbene%, AktFeldTyp%, AktFeldLen%
Dim l&
Dim s$, s2$, AktMenuName$, AktMenuFeld$, AktMenuLink$, sKey$
Dim AktFeldName$, AktFeldAuswahl$, AktFeldAnzeige$

'i = -1
'ok = 0
'MENUHANDLE% = FileOpen("ananeu.dat", "I")
'Do While Not EOF(MENUHANDLE%)
'    Line Input #MENUHANDLE%, s$
'    AktMenuEbene = Val(Left(s, 1))
'    AktMenuName = Trim(Mid(s, 2, 38))
'    AktMenuFeld = Trim(Mid(s, 40, 15))
'    AktMenuLink = Trim(Mid(s, 59))
'    If (ok) Then
'        If (AktMenuEbene = 0) Then
'            Exit Do
'        Else
'            i = i + 1
'            ReDim Preserve MenuEbene(i)
'            ReDim Preserve MenuName(i)
'            ReDim Preserve MenuFeld(i)
'            ReDim Preserve MenuLink(i)
'            MenuEbene(i) = AktMenuEbene
'            MenuName(i) = AktMenuName
'            MenuFeld(i) = AktMenuFeld
'            MenuLink(i) = AktMenuLink
'        End If
'    ElseIf (UCase(SollMenuName) = UCase(AktMenuName)) Then
'        ok = True
'    End If
'Loop
'Close #MENUHANDLE%
'
'AnzMenu = i + 1

i = -1
j = -1
ok = 0
MENUHANDLE% = FileOpen("WinPfleg.op", "I")
Do While Not EOF(MENUHANDLE%)
    Line Input #MENUHANDLE%, s$
'    Call OemToChar(s, s)

    s = Trim(s)
    If (s <> "") Then
        If (UCase(s) = "[AUSWAHL]") Then
            ok = 1
        ElseIf (UCase(s) = "[FELDER]") Then
            ok = 2
        ElseIf (ok = 1) Then
            If (InStr("012345", Left(s, 1)) > 0) Then
                AktMenuEbene = Val(Left(s, 1))
                AktMenuName = Trim(Mid(s, 2, 38))
                AktMenuFeld = UCase(Trim(Mid(s, 40, 25)))
                AktMenuLink = UCase(Trim(Mid(s, 71)))
                If (Left(AktMenuLink, 3) = "-->") Then
                    AktMenuLink = Mid(AktMenuLink, 4)
                End If
                        
                i = i + 1
                ReDim Preserve MenuEbene(i)
                ReDim Preserve MenuName(i)
                ReDim Preserve MenuFeld(i)
                ReDim Preserve MenuLink(i)
                MenuEbene(i) = AktMenuEbene
                MenuName(i) = AktMenuName
                MenuFeld(i) = AktMenuFeld
                MenuLink(i) = AktMenuLink
                
                If (UCase(AktMenuName) = "SELBSTANGELEGTE LAGER") Then
                    If (LagerOk) Then
                        Dim k%
                        Dim lLagerId&
                        Dim h$
                        Dim LagerRec2 As Recordset
                        Dim LagerRec3 As Recordset
                            
                        i = i + 1
                        ReDim Preserve MenuEbene(i)
                        ReDim Preserve MenuName(i)
                        ReDim Preserve MenuFeld(i)
                        ReDim Preserve MenuLink(i)
                        MenuEbene(i) = 3
                        MenuName(i) = "Summen"
                        MenuFeld(i) = ""
                        MenuLink(i) = ""
                        i = i + 1
                        ReDim Preserve MenuEbene(i)
                        ReDim Preserve MenuName(i)
                        ReDim Preserve MenuFeld(i)
                        ReDim Preserve MenuLink(i)
                        MenuEbene(i) = 4
                        MenuName(i) = "Summe der Maximalen Lagerst‰nde"
                        MenuFeld(i) = "LAG." + "PL" + CStr(0)
                        MenuLink(i) = ""
                        i = i + 1
                        ReDim Preserve MenuEbene(i)
                        ReDim Preserve MenuName(i)
                        ReDim Preserve MenuFeld(i)
                        ReDim Preserve MenuLink(i)
                        MenuEbene(i) = 4
                        MenuName(i) = "Summe der Aktuellen Lagerst‰nde"
                        MenuFeld(i) = "LAG." + "LA" + CStr(0)
                        MenuLink(i) = ""
                        i = i + 1
                        ReDim Preserve MenuEbene(i)
                        ReDim Preserve MenuName(i)
                        ReDim Preserve MenuFeld(i)
                        ReDim Preserve MenuLink(i)
                        MenuEbene(i) = 4
                        MenuName(i) = "Summe der Mindestlagerst‰nde"
                        MenuFeld(i) = "LAG." + "MM" + CStr(0)
                        MenuLink(i) = ""
                        
                        SqlStr = "SELECT * FROM Lager WHERE ParentId=0"
                        SqlStr = SqlStr + " AND NOT(LˆschKz)"
                        SqlStr = SqlStr + " ORDER BY Bezeichnung"
                        Set LagerRec = LagerDB.OpenRecordset(SqlStr)
                        Do
                            If (LagerRec.EOF) Then
                                Exit Do
                            End If
                            
                            lLagerId = LagerRec!Id
                            h = CheckNullStr(LagerRec!Bezeichnung)
                                
                            i = i + 1
                            ReDim Preserve MenuEbene(i)
                            ReDim Preserve MenuName(i)
                            ReDim Preserve MenuFeld(i)
                            ReDim Preserve MenuLink(i)
                            MenuEbene(i) = 3
                            MenuName(i) = h
                            MenuFeld(i) = ""    '"LAG." + CStr(lLagerId)
                            MenuLink(i) = ""
                            
                            SqlStr = "SELECT * FROM Lager WHERE ParentId=" + CStr(lLagerId)
                            SqlStr = SqlStr + " AND NOT(LˆschKz)"
                            SqlStr = SqlStr + " ORDER BY Bezeichnung"
                            Set LagerRec2 = LagerDB.OpenRecordset(SqlStr)
                            If (LagerRec2.EOF) Then
                                i = i + 1
                                ReDim Preserve MenuEbene(i)
                                ReDim Preserve MenuName(i)
                                ReDim Preserve MenuFeld(i)
                                ReDim Preserve MenuLink(i)
                                MenuEbene(i) = 4
                                MenuName(i) = "Maximaler Lagerstand"
                                MenuFeld(i) = "LAG." + "PL" + CStr(lLagerId)
                                MenuLink(i) = ""
                                i = i + 1
                                ReDim Preserve MenuEbene(i)
                                ReDim Preserve MenuName(i)
                                ReDim Preserve MenuFeld(i)
                                ReDim Preserve MenuLink(i)
                                MenuEbene(i) = 4
                                MenuName(i) = "Aktueller Lagerstand"
                                MenuFeld(i) = "LAG." + "LA" + CStr(lLagerId)
                                MenuLink(i) = ""
                                i = i + 1
                                ReDim Preserve MenuEbene(i)
                                ReDim Preserve MenuName(i)
                                ReDim Preserve MenuFeld(i)
                                ReDim Preserve MenuLink(i)
                                MenuEbene(i) = 4
                                MenuName(i) = "Mindestlagerstand"
                                MenuFeld(i) = "LAG." + "MM" + CStr(lLagerId)
                                MenuLink(i) = ""
                            End If
                            Do
                                If (LagerRec2.EOF) Then
                                    Exit Do
                                End If
                                
                                lLagerId = LagerRec2!Id
                                h = CheckNullStr(LagerRec2!Bezeichnung)
                                
                                i = i + 1
                                ReDim Preserve MenuEbene(i)
                                ReDim Preserve MenuName(i)
                                ReDim Preserve MenuFeld(i)
                                ReDim Preserve MenuLink(i)
                                MenuEbene(i) = 4
                                MenuName(i) = h
                                MenuFeld(i) = ""
                                MenuLink(i) = ""
                            
                                
                                SqlStr = "SELECT * FROM Lager WHERE ParentId=" + CStr(lLagerId)
                                SqlStr = SqlStr + " AND NOT(LˆschKz)"
                                SqlStr = SqlStr + " ORDER BY Bezeichnung"
                                Set LagerRec3 = LagerDB.OpenRecordset(SqlStr)
                                If (LagerRec3.EOF) Then
                                    i = i + 1
                                    ReDim Preserve MenuEbene(i)
                                    ReDim Preserve MenuName(i)
                                    ReDim Preserve MenuFeld(i)
                                    ReDim Preserve MenuLink(i)
                                    MenuEbene(i) = 5
                                    MenuName(i) = "Maximaler Lagerstand"
                                    MenuFeld(i) = "LAG." + "PL" + CStr(lLagerId)
                                    MenuLink(i) = ""
                                    i = i + 1
                                    ReDim Preserve MenuEbene(i)
                                    ReDim Preserve MenuName(i)
                                    ReDim Preserve MenuFeld(i)
                                    ReDim Preserve MenuLink(i)
                                    MenuEbene(i) = 5
                                    MenuName(i) = "Aktueller Lagerstand"
                                    MenuFeld(i) = "LAG." + "LA" + CStr(lLagerId)
                                    MenuLink(i) = ""
                                    i = i + 1
                                    ReDim Preserve MenuEbene(i)
                                    ReDim Preserve MenuName(i)
                                    ReDim Preserve MenuFeld(i)
                                    ReDim Preserve MenuLink(i)
                                    MenuEbene(i) = 5
                                    MenuName(i) = "Mindestlagerstand"
                                    MenuFeld(i) = "LAG." + "MM" + CStr(lLagerId)
                                    MenuLink(i) = ""
                                End If
                                Do
                                    If (LagerRec3.EOF) Then
                                        Exit Do
                                    End If
                                    
                                    lLagerId = LagerRec3!Id
                                    h = CheckNullStr(LagerRec3!Bezeichnung)
                                
                                    i = i + 1
                                    ReDim Preserve MenuEbene(i)
                                    ReDim Preserve MenuName(i)
                                    ReDim Preserve MenuFeld(i)
                                    ReDim Preserve MenuLink(i)
                                    MenuEbene(i) = 4
                                    MenuName(i) = h
                                    MenuFeld(i) = ""
                                    MenuLink(i) = ""
                            
                                    i = i + 1
                                    ReDim Preserve MenuEbene(i)
                                    ReDim Preserve MenuName(i)
                                    ReDim Preserve MenuFeld(i)
                                    ReDim Preserve MenuLink(i)
                                    MenuEbene(i) = 5
                                    MenuName(i) = "Maximaler Lagerstand"
                                    MenuFeld(i) = "LAG." + "PL" + CStr(lLagerId)
                                    MenuLink(i) = ""
                                    i = i + 1
                                    ReDim Preserve MenuEbene(i)
                                    ReDim Preserve MenuName(i)
                                    ReDim Preserve MenuFeld(i)
                                    ReDim Preserve MenuLink(i)
                                    MenuEbene(i) = 5
                                    MenuName(i) = "Aktueller Lagerstand"
                                    MenuFeld(i) = "LAG." + "LA" + CStr(lLagerId)
                                    MenuLink(i) = ""
                                    i = i + 1
                                    ReDim Preserve MenuEbene(i)
                                    ReDim Preserve MenuName(i)
                                    ReDim Preserve MenuFeld(i)
                                    ReDim Preserve MenuLink(i)
                                    MenuEbene(i) = 5
                                    MenuName(i) = "Mindestlagerstand"
                                    MenuFeld(i) = "LAG." + "MM" + CStr(lLagerId)
                                    MenuLink(i) = ""
                                    
                                    LagerRec3.MoveNext
                                Loop
                                
                                LagerRec2.MoveNext
                            Loop
                            
                            LagerRec.MoveNext
                        Loop
                    End If
                End If
            End If
        ElseIf (ok = 2) Then
            If (Left(s, 1) = "[") Then
                Exit Do
            End If
            
'            If (Left(UCase(s), 4) = "FELD") Then
'                s = s + ",,,,"
'                ind = InStr(s, "=")
'                If (ind > 0) Then
'                    fInd = Val(Mid(s, 5, 3))
'                    If (fInd = 573) Then
'                        Beep
'                    End If
'                    s = Mid(s, ind + 1)
'                End If
                
            If (Left(UCase(s), 4) = "FELD") Then
                s = Mid(s, 9)
            End If
            ind = InStr(s, ".")
            If ((ind > 0) And (ind <= 7)) Or (Left(s, 5) = "MAKRO") Then
                s = s + ",,,,"
                
                ind = InStr(s, ",")
                If (ind > 0) Then
                    AktFeldName = UCase(Trim(Left(s, ind - 1)))
                    s = Mid(s, ind + 1)
                    ind = InStr(AktFeldName, ".")
                    If (ind > 0) Then
                        s2 = Mid(AktFeldName, ind + 1)
                    End If
                    ind = InStr(s, ",")
                End If
                If (ind > 0) Then
                    AktFeldTyp = Val(Trim(Left(s, ind - 1)))
                    s = Mid(s, ind + 1)
                    ind = InStr(s, ",")
                End If
                If (ind > 0) Then
                    AktFeldAuswahl = Trim(Left(s, ind - 1))
                    If (AktFeldAuswahl = "") Then
                        AktFeldAuswahl = s2
                    End If
                    s = Mid(s, ind + 1)
                    ind = InStr(s, ",")
                End If
                If (ind > 0) Then
                    AktFeldAnzeige = Trim(Left(s, ind - 1))
                    If (AktFeldAnzeige = "") Then
                        AktFeldAnzeige = AktFeldAuswahl
                    End If
                    s = Mid(s, ind + 1)
                    ind = InStr(s, ",")
                End If
                If (ind > 0) Then
                    AktFeldLen = Val(Trim(Left(s, ind - 1)))
                    If (AktFeldTyp = TYP_DATUM) Then
                        AktFeldLen = 10
                    End If
                End If
            
'                sKey$ = "Feld" + Format(fInd, "000")
'                s2 = Space(100)
'                l& = GetPrivateProfileString("Felder", sKey$, s2$, s2$, 101, CurDir + "\winpfleg.apo")
'                s2 = Trim(Left(s2, l))
'                If (s2 <> "") Then
'                    ind = InStr(s2, ",")
'                    If (ind > 0) Then
'                        s2 = Mid(s2, ind + 1)
'                    End If
'                    AktFeldAnzeige = s2
'                End If
'                If (AktFeldLen = 0) Then
'                    AktFeldLen = Len(AktFeldAnzeige)
'                End If
                
                j = j + 1
'                j = fInd
                ReDim Preserve FeldName(j)
                ReDim Preserve FeldTyp(j)
                ReDim Preserve FeldAuswahl(j)
                ReDim Preserve FeldAnzeige(j)
                ReDim Preserve FeldLen(j)
                FeldName(j) = AktFeldName
                FeldTyp(j) = AktFeldTyp
                FeldAuswahl(j) = AktFeldAuswahl
                FeldAnzeige(j) = AktFeldAnzeige
                FeldLen(j) = AktFeldLen
            End If
        End If
    End If
Loop
Close #MENUHANDLE%

If (LagerOk) Then
'    Dim k%
'    Dim lLagerId&
'    Dim h$
'    Dim LagerRec2 As Recordset
'    Dim LagerRec3 As Recordset
        
    AktFeldTyp = 1
    AktFeldLen = 0
    
    j = j + 1
    ReDim Preserve FeldName(j)
    ReDim Preserve FeldTyp(j)
    ReDim Preserve FeldAuswahl(j)
    ReDim Preserve FeldAnzeige(j)
    ReDim Preserve FeldLen(j)
    FeldName(j) = "LAG." + "PL" + CStr(0)
    FeldTyp(j) = AktFeldTyp
    FeldAuswahl(j) = "Summe der Maximalen Lagerst‰nde"
    FeldAnzeige(j) = "Summe Max.LS"
    FeldLen(j) = AktFeldLen
    j = j + 1
    ReDim Preserve FeldName(j)
    ReDim Preserve FeldTyp(j)
    ReDim Preserve FeldAuswahl(j)
    ReDim Preserve FeldAnzeige(j)
    ReDim Preserve FeldLen(j)
    FeldName(j) = "LAG." + "LA" + CStr(0)
    FeldTyp(j) = AktFeldTyp
    FeldAuswahl(j) = "Summe der Aktuellen Lagerst‰nde"
    FeldAnzeige(j) = "Summe Akt.LS"
    FeldLen(j) = AktFeldLen
    j = j + 1
    ReDim Preserve FeldName(j)
    ReDim Preserve FeldTyp(j)
    ReDim Preserve FeldAuswahl(j)
    ReDim Preserve FeldAnzeige(j)
    ReDim Preserve FeldLen(j)
    FeldName(j) = "LAG." + "MM" + CStr(0)
    FeldTyp(j) = AktFeldTyp
    FeldAuswahl(j) = "Summe der Minimalen Lagerst‰nde"
    FeldAnzeige(j) = "Summe Min.LS"
    FeldLen(j) = AktFeldLen
    
    
    SqlStr = "SELECT * FROM Lager WHERE ParentId=0"
    SqlStr = SqlStr + " AND NOT(LˆschKz)"
    SqlStr = SqlStr + " ORDER BY Bezeichnung"
    Set LagerRec = LagerDB.OpenRecordset(SqlStr)
    Do
        If (LagerRec.EOF) Then
            Exit Do
        End If
        
        lLagerId = LagerRec!Id
        h = CheckNullStr(LagerRec!Bezeichnung)
            
'        i = i + 1
'        ReDim Preserve MenuEbene(i)
'        ReDim Preserve MenuName(i)
'        ReDim Preserve MenuFeld(i)
'        ReDim Preserve MenuLink(i)
'        MenuEbene(i) = 3
'        MenuName(i) = h
'        MenuFeld(i) = ""    '"LAG." + CStr(lLagerId)
'        MenuLink(i) = ""
        
        SqlStr = "SELECT * FROM Lager WHERE ParentId=" + CStr(lLagerId)
        SqlStr = SqlStr + " AND NOT(LˆschKz)"
        SqlStr = SqlStr + " ORDER BY Bezeichnung"
        Set LagerRec2 = LagerDB.OpenRecordset(SqlStr)
        If (LagerRec2.EOF) Then
            j = j + 1
            ReDim Preserve FeldName(j)
            ReDim Preserve FeldTyp(j)
            ReDim Preserve FeldAuswahl(j)
            ReDim Preserve FeldAnzeige(j)
            ReDim Preserve FeldLen(j)
            FeldName(j) = "LAG." + "PL" + CStr(lLagerId)
            FeldTyp(j) = AktFeldTyp
            FeldAuswahl(j) = "Lager " + h + ": Max. Lagerstand"
'            FeldAnzeige(j) = "PL" + CStr(lLagerId)
            FeldAnzeige(j) = "Max " + h
            FeldLen(j) = AktFeldLen
            j = j + 1
            ReDim Preserve FeldName(j)
            ReDim Preserve FeldTyp(j)
            ReDim Preserve FeldAuswahl(j)
            ReDim Preserve FeldAnzeige(j)
            ReDim Preserve FeldLen(j)
            FeldName(j) = "LAG." + "LA" + CStr(lLagerId)
            FeldTyp(j) = AktFeldTyp
            FeldAuswahl(j) = "Lager " + h + ": Akt. Lagerstand"
'            FeldAnzeige(j) = "LA" + CStr(lLagerId)
            FeldAnzeige(j) = "Akt " + h
            FeldLen(j) = AktFeldLen
            j = j + 1
            ReDim Preserve FeldName(j)
            ReDim Preserve FeldTyp(j)
            ReDim Preserve FeldAuswahl(j)
            ReDim Preserve FeldAnzeige(j)
            ReDim Preserve FeldLen(j)
            FeldName(j) = "LAG." + "MM" + CStr(lLagerId)
            FeldTyp(j) = AktFeldTyp
            FeldAuswahl(j) = "Lager " + h + ": Min. Lagerstand"
'            FeldAnzeige(j) = "MM" + CStr(lLagerId)
            FeldAnzeige(j) = "Min " + h
            FeldLen(j) = AktFeldLen
        End If
        Do
            If (LagerRec2.EOF) Then
                Exit Do
            End If
            
            lLagerId = LagerRec2!Id
            h = CheckNullStr(LagerRec2!Bezeichnung)
            
'            i = i + 1
'            ReDim Preserve MenuEbene(i)
'            ReDim Preserve MenuName(i)
'            ReDim Preserve MenuFeld(i)
'            ReDim Preserve MenuLink(i)
'            MenuEbene(i) = 4
'            MenuName(i) = h
'            MenuFeld(i) = ""
'            MenuLink(i) = ""
            
            SqlStr = "SELECT * FROM Lager WHERE ParentId=" + CStr(lLagerId)
            SqlStr = SqlStr + " AND NOT(LˆschKz)"
            SqlStr = SqlStr + " ORDER BY Bezeichnung"
            Set LagerRec3 = LagerDB.OpenRecordset(SqlStr)
            If (LagerRec3.EOF) Then
                j = j + 1
                ReDim Preserve FeldName(j)
                ReDim Preserve FeldTyp(j)
                ReDim Preserve FeldAuswahl(j)
                ReDim Preserve FeldAnzeige(j)
                ReDim Preserve FeldLen(j)
                FeldName(j) = "LAG." + "PL" + CStr(lLagerId)
                FeldTyp(j) = AktFeldTyp
                FeldAuswahl(j) = "Lager " + h + ": Max. Lagerstand"
'                FeldAnzeige(j) = "PL" + CStr(lLagerId)
                FeldAnzeige(j) = "Max " + h
                FeldLen(j) = AktFeldLen
                j = j + 1
                ReDim Preserve FeldName(j)
                ReDim Preserve FeldTyp(j)
                ReDim Preserve FeldAuswahl(j)
                ReDim Preserve FeldAnzeige(j)
                ReDim Preserve FeldLen(j)
                FeldName(j) = "LAG." + "LA" + CStr(lLagerId)
                FeldTyp(j) = AktFeldTyp
                FeldAuswahl(j) = "Lager " + h + ": Akt. Lagerstand"
'                FeldAnzeige(j) = "LA" + CStr(lLagerId)
                FeldAnzeige(j) = "Akt " + h
                FeldLen(j) = AktFeldLen
                j = j + 1
                ReDim Preserve FeldName(j)
                ReDim Preserve FeldTyp(j)
                ReDim Preserve FeldAuswahl(j)
                ReDim Preserve FeldAnzeige(j)
                ReDim Preserve FeldLen(j)
                FeldName(j) = "LAG." + "MM" + CStr(lLagerId)
                FeldTyp(j) = AktFeldTyp
                FeldAuswahl(j) = "Lager " + h + ": Min. Lagerstand"
'                FeldAnzeige(j) = "MM" + CStr(lLagerId)
                FeldAnzeige(j) = "Min " + h
                FeldLen(j) = AktFeldLen
            End If
            Do
                If (LagerRec3.EOF) Then
                    Exit Do
                End If
                
                lLagerId = LagerRec3!Id
                h = CheckNullStr(LagerRec3!Bezeichnung)
            
                j = j + 1
                ReDim Preserve FeldName(j)
                ReDim Preserve FeldTyp(j)
                ReDim Preserve FeldAuswahl(j)
                ReDim Preserve FeldAnzeige(j)
                ReDim Preserve FeldLen(j)
                FeldName(j) = "LAG." + "PL" + CStr(lLagerId)
                FeldTyp(j) = AktFeldTyp
                FeldAuswahl(j) = "Lager " + h + ": Max. Lagerstand"
'                FeldAnzeige(j) = "PL" + CStr(lLagerId)
                FeldAnzeige(j) = "Max " + h
                FeldLen(j) = AktFeldLen
                j = j + 1
                ReDim Preserve FeldName(j)
                ReDim Preserve FeldTyp(j)
                ReDim Preserve FeldAuswahl(j)
                ReDim Preserve FeldAnzeige(j)
                ReDim Preserve FeldLen(j)
                FeldName(j) = "LAG." + "LA" + CStr(lLagerId)
                FeldTyp(j) = AktFeldTyp
                FeldAuswahl(j) = "Lager " + h + ": Akt. Lagerstand"
'                FeldAnzeige(j) = "LA" + CStr(lLagerId)
                FeldAnzeige(j) = "Akt " + h
                FeldLen(j) = AktFeldLen
                j = j + 1
                ReDim Preserve FeldName(j)
                ReDim Preserve FeldTyp(j)
                ReDim Preserve FeldAuswahl(j)
                ReDim Preserve FeldAnzeige(j)
                ReDim Preserve FeldLen(j)
                FeldName(j) = "LAG." + "MM" + CStr(lLagerId)
                FeldTyp(j) = AktFeldTyp
                FeldAuswahl(j) = "Lager " + h + ": Min. Lagerstand"
'                FeldAnzeige(j) = "MM" + CStr(lLagerId)
                FeldAnzeige(j) = "Min " + h
                FeldLen(j) = AktFeldLen
                
                LagerRec3.MoveNext
            Loop
            
            LagerRec2.MoveNext
        Loop
        
        LagerRec.MoveNext
    Loop
End If

AnzMenu = i + 1
AnzFelder = j + 1


If (Dir("WinPfleg.apo") <> "") Then
    ok = 0
    MENUHANDLE% = FileOpen("WinPfleg.apo", "I")
    Do While Not EOF(MENUHANDLE%)
        Line Input #MENUHANDLE%, s$
    '    Call OemToChar(s, s)
    
        s = Trim(s)
        If (s <> "") Then
            If (UCase(s) = "[FELDER]") Then
                ok = 2
            ElseIf (ok = 2) Then
                If (Left(s, 1) = "[") Then
                    Exit Do
                End If
                
                s = s + ",,"
                
                ind = InStr(s, ",")
                If (ind > 0) Then
                    AktFeldName = UCase(Trim(Left(s, ind - 1)))
                    s = Mid(s, ind + 1)
                    ind = InStr(s, ",")
                End If
                If (ind > 0) Then
                    AktFeldAnzeige = Trim(Left(s, ind - 1))
                    
                    ind = InStr(AktFeldName, "=")
                    If (ind > 0) Then
                        AktFeldName = Mid(AktFeldName, ind + 1)
                    End If
            
                    For i = 0 To (AnzFelder - 1)
                        If (FeldName(i) = AktFeldName) Then
                            FeldAnzeige(i) = AktFeldAnzeige
                            Exit For
                        End If
                    Next i
                End If
            End If
        End If
    Loop
    Close #MENUHANDLE%
End If

Call DefErrPop
End Sub

Function AnzeigeParaName$(ParaName$, Optional iModus% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FelderMen¸")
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
Dim i%, ind%
Dim s$, ret$, ret2$, h$, h2$, sParaName$

sParaName = ParaName + ";"
Do
    ind = InStr(sParaName, ";")
    If (ind = 0) Then
        Exit Do
    End If
    
    h = Left(sParaName, ind - 1)
    ret2 = h
    sParaName = Mid(sParaName, ind + 1)
    If (Trim(h) <> "") Then
        For i = 0 To (AnzMenu - 1)
            If (MenuFeld(i) = h) Then
                ret2 = MenuName(i)
                Exit For
            End If
        Next i
        For i = 0 To (AnzFelder - 1)
            If (FeldName(i) = h) Then
                If (iModus = 0) Then
                    ret2 = FeldAuswahl(i)
                Else
                    ret2 = FeldAnzeige(i)
                End If
                Exit For
            End If
        Next i
    End If
    
    ind = InStr(h, ".")
    If (ind > 0) And (ind <= 6) Then
        h2 = "," + Left(h, ind) + ","
        If (InStr(ActProgram.BasisDateien, h2) = 0) Then
            ret2 = ret2 + "(" + Left(h, ind - 1) + ")"
        End If
    End If
    
    If (ret <> "") Then
        ret = ret + "/"
    End If
    ret = ret + ret2
Loop

AnzeigeParaName = ret

Call DefErrPop
End Function

Function HoleAnalyseDefinition%(index%, Optional VarWerte% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleAnalyseDefinition%")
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
Dim i%, j%, ind%, iVal%, iListenNr%, ParaId%, ab%
Dim l&
Dim h$, h2$, sKey$, sSection$, IniName$, s$

HoleAnalyseDefinition = True

iListenNr = AktAnalyseNr(index)
    
'iListenNr% = ListenNr%
If (iListenNr% <= 100) Then
    IniName$ = WINPFLEG_OP
Else
    IniName$ = WINPFLEG_APO
    iListenNr% = iListenNr% - 300
End If

sSection = Format(iListenNr%, "000")
If (index = 1) Then
    sSection = "A" + sSection
End If

h$ = Space$(100)
l& = GetPrivateProfileString(sSection$, "Name", h$, h$, 101, IniName$)
h$ = Trim$(Left$(h$, l&))
AktAnalyseName$(index) = h$

AnzAnalysePara(index) = 0
For i% = 1 To 100
    h$ = Space$(100)
    sKey$ = "Feld" + Format(i%, "00")
    l& = GetPrivateProfileString(sSection$, sKey$, h$, h$, 101, IniName$)
    If (Trim(h$) = "") Then
        Exit For
    End If

    ind% = InStr(h$, ";")
    If (ind% = 0) Then
        Exit For
    End If
    
    AnalyseParaId(index, i - 1) = Val(Left(h, ind - 1))
    AnalyseParaKey(index, i - 1) = ""
    h = Trim(Mid(h, ind + 1))
    If (Right(h, 1) = Chr(0)) Then
        h = Left(h, Len(h) - 1)
    End If
    ind% = InStr(h$, ";")
    If (ind% = 0) Then
        AnalyseParaName(index, i - 1) = h
    Else
        AnalyseParaName(index, i - 1) = Trim(Left(h, ind - 1))
        AnalyseParaKey(index, i - 1) = Trim(Mid(h, ind + 1))
    End If
    
    AnzAnalysePara(index) = i
Next i%

If (VarWerte) Then
    For i = 0 To (AnzAnalysePara(index) - 1)
        ParaId = AnalyseParaId(index, i)
        If (ParaId = VARWERT) Then
            s$ = Trim(MyInputBox("Eingabe von " + AnalyseParaName(index, i) + vbCrLf + "(Text,Zahl,Datum TTMMYYYY)", "Eingabe des Variablen Wertes", ""))
            If (s = "") Then
                HoleAnalyseDefinition = 0
                Call DefErrPop: Exit Function
            End If
            AnalyseParaId(index, i) = WERT
            AnalyseParaName(index, i) = Trim(s)
        End If
    Next i
End If

If (index = 1) Then
    AnzAusgabePara = 0
    j = 0
    ab = 0
    If (AnzAnalysePara(1) > 0) Then
        For i = 0 To (AnzAnalysePara(1) - 1)
            ParaId = AnalyseParaId(1, i)
            If (ParaId = STD) Or (ParaId = SUM) Or (ParaId = AVG) Then
                If (ab > 0) Then
                    AusgabeParaInd(j, 0) = ab
                    AusgabeParaInd(j, 1) = i - 1
                    j = j + 1
                End If
                AusgabeParaAggregate(j) = ParaId
                ab = i + 1
            End If
        Next i
        If (ab > 0) Then
            AusgabeParaInd(j, 0) = ab
            AusgabeParaInd(j, 1) = i - 1
            j = j + 1
        End If
    End If
    AnzAusgabePara = j
    
    For j = 0 To (AnzAusgabePara - 1)
        h$ = Space$(100)
        sKey$ = "Spalte" + Format(j% + 1, "00")
        l& = GetPrivateProfileString(sSection$, sKey$, h$, h$, 101, IniName$)
        AusgabeParaHeader(j) = Trim(Left(h, l))
    Next j
End If

If (ProgrammTyp = 0) Then
    If (index = 0) Then
        For i = 0 To (AnzAnalysePara(index) - 1)
            ParaId = AnalyseParaId(index, i)
            If (ParaId = FELD) Then
                If (InStr(AnalyseParaName(index, i), ".LAGERKZ") > 0) Then
                    LagerKzAktiv = True
                    Exit For
                End If
            End If
            If (InStr(AnalyseParaKey(index, i), ".LAGERKZ") > 0) Then
                LagerKzAktiv = True
                Exit For
            End If
        Next i
    End If
ElseIf (ProgrammTyp = 1) Then
    For i = 0 To (AnzAnalysePara(index) - 1)
        ParaId = AnalyseParaId(index, i)
        If (ParaId = FELD) Then
            If (InStr(AnalyseParaName(index, i), "KBEZ.") > 0) Then
                Bez¸geAktiv = True
                Exit For
            End If
            If (InStr(AnalyseParaKey(index, i), "KBEZ.") > 0) Then
                Bez¸geAktiv = True
                Exit For
            End If
        End If
    Next i
End If

Call DefErrPop
End Function

'Sub HoleAbh‰ngigeDS()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("HoleAbh‰ngigeDS")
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
'Dim i%, j%
'Dim h$
'
'TaxeDSok = 99
'AbgabenDSok = 99
'AbgabenStatistikOk = 99
'LieferungenDSok = 99
'HerstDSok = 99
'
'For k = 0 To 1
'    For j = 0 To (AnzAnalysePara(k) - 1)
'        If (AnalyseParaId(k, j) = FELD) Then
'            h = AnalyseParaName(k, j)
'            If ((Left(h, 5) = "TAXE.") Or (h = "MAKRO26") Or (h = "MAKRO27") Or (h = "MAKRO28") Or (h = "MAKRO29") Or (h = "MAKRO30") Or (h = "MAKRO31") Or (h = "MAKRO33")) And (TaxeDSok = 99) Then
'                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(ast.pzn)
'                On Error Resume Next
'                TaxeRec.Close
'                Err.Clear
'                On Error GoTo DefErr
'                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'                TaxeDSok = Not (TaxeRec.EOF)
'            ElseIf (Left(h, 6) = "ASSVK.") And (AbgabenDSok = 99) Then
'                AbgabenDSok = True
'
'                For i% = 0 To 9
'                    ass.vkdat(i) = 0
'                    ass.vkmmng(i) = 0
'                Next i
'
'                SQLStr = "SELECT TOP (10)* FROM Abgaben "
'                SQLStr = SQLStr + " WHERE pzn = " + SqlPzn(ast.pzn)
'                SQLStr = SQLStr + " ORDER BY Datum DESC"
'                AbgabenRec.Open SQLStr, Artikel.ActiveConn
'                For i = 0 To 9
'                    If (AbgabenRec.EOF) Then
'                        Exit For
'                    End If
'
'                    ass.vkdat(i) = Date2OpDatum(AbgabenRec!DATUM)
'                    ass.vkmng(i) = CheckNullLong(AbgabenRec!AbgabeMenge)
'
'                    AbgabenRec.MoveNext
'                Next i
'                AbgabenRec.Close
'            ElseIf ((Left(h, 6) = "NNAEP.") Or (Left(h, 7) = "ASSLIF.")) Or (h = "MAKRO34") Then
'                If (LieferungenDSok = 99) Then
'                    LieferungenDSok = True
'
'                    For i = 0 To 4
'                        ass.llief(i) = 0
'                        ass.lldat(i) = 0
'                        ass.llrm(i) = 0
'                        ass.llnm(i) = 0
'
'                        nnek.Art(i) = 0
'                        nnek.Beleg(i) = ""
'                        nnek.BelegDat(i) = 0
'                        nnek.GhNr(i) = 0
'                        nnek.LiefNr(i) = 0
'                        nnek.lm(i) = 0
'                        nnek.NNAEP(i) = 0
'                        nnek.RetMenge(i) = 0
'                        nnek.rm(i) = 0
'                    Next i
'
'                    SQLStr = "SELECT TOP (5)* FROM Lieferungen "
'                    SQLStr = SQLStr + " WHERE pzn = " + SqlPzn(ast.pzn)
'                    SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
'                    LieferungenRec.Open SQLStr, Artikel.ActiveConn
'                    For i = 0 To 4
'                        If (LieferungenRec.EOF) Then
'                            Exit For
'                        End If
'
'                        ass.llief(4 - i) = CheckNullLong(LieferungenRec!LiefNr)
'                        ass.lldat(4 - i) = Date2OpDatum(LieferungenRec!BelegDatum)
'                        ass.llrm(4 - i) = CheckNullLong(LieferungenRec!rm)
'                        ass.llnm(4 - i) = CheckNullLong(LieferungenRec!NR)
'
'                        nnek.Art(i) = CheckNullLong(LieferungenRec!Art)
'                        nnek.Beleg(i) = CheckNullStr(LieferungenRec!Beleg)
'                        nnek.BelegDat(i) = Date2OpDatum(LieferungenRec!BelegDatum)
'                        nnek.GhNr(i) = 0
'                        nnek.LiefNr(i) = CheckNullLong(LieferungenRec!LiefNr)
'                        nnek.lm(i) = CheckNullLong(LieferungenRec!lm)
'                        nnek.NNAEP(i) = CheckNullDouble(LieferungenRec!NNAEP)
'                        nnek.RetMenge(i) = CheckNullLong(LieferungenRec!RetMenge)
'                        nnek.rm(i) = CheckNullLong(LieferungenRec!rm)
'
'                        LieferungenRec.MoveNext
'                    Next i
'                    LieferungenRec.Close
'                End If
'            ElseIf (Left(h, 6) = "HERST.") And (HerstDSok = 99) Then
'                SQLStr$ = "SELECT TOP(1) Hersteller.*,Herst_Adr.Strasse,Herst_Adr.PLZ,Herst_Adr.Ort,Herst_Tel.TelefonNr FROM Hersteller LEFT JOIN Herst_Adr ON Hersteller.Nummer=Herst_Adr.Nr"
'                SQLStr$ = SQLStr + " LEFT JOIN Herst_Tel ON Hersteller.Nummer=Herst_Tel.Nr"
'                SQLStr = SQLStr + " WHERE Hersteller.Kurz = '" + ast.herst + "'"
'                SQLStr = SQLStr + " AND (Herst_Tel.TelefonTyp=1)"
'                SQLStr = SQLStr + " AND (Herst_Adr.SortNr=0)"
'                On Error Resume Next
'                HerstellerRec.Close
'                Err.Clear
'                On Error GoTo DefErr
'                HerstellerRec.Open SQLStr, HerstellerDB.ActiveConn
'                HerstDSok = Not (HerstellerRec.EOF)
''            ElseIf (Left(h, 4) = "BAB.") And (absagenDSok = 99) Then
''
''    SQLStr$ = "SELECT * FROM Absagen WHERE Pzn=" + pzn$
''    SQLStr = SQLStr + " ORDER BY Datum" ' DESC"
''    absagenRec.Open SQLStr, absagenDB.ActiveConn
''
''    Do
''        If (absagenRec.EOF) Then
''            Exit Do
''        End If
''
''        h$ = Format(absagenRec!DATUM, "DD.MM.YY") + "@"
''
''        If (LieferantenDbOk) Then
''            h2 = ""
''            SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(absagenRec!Lief)
''            LieferantenRec.Open SQLStr, Lieferanten.ActiveConn  'LieferantenConn
''            If (LieferantenRec.RecordCount <> 0) Then
''                h2$ = Trim(CheckNullStr(LieferantenRec!kurz))
''            End If
''            LieferantenRec.Close
''        Else
''            lif.GetRecord (absagenRec!Lief + 1)
''            h2$ = lif.kurz
''        End If
''
''        h2$ = h2$ + " (" + Mid$(Str$(absagenRec!Lief), 2) + ")"
''
''        h$ = h$ + h2$ + "@"
''        h$ = h$ + Str$(absagenRec!menge) + "@"
''        h2$ = absagenRec!Info
''        ind% = InStr(h2$, Chr$(0))
''        If (ind% > 0) Then h2$ = Left$(h2$, ind% - 1)
''        h$ = h$ + h2$ + "@" + Chr$(13)
''        ret$ = h$ + ret$
''
''        absagenRec.MoveNext
''
''
'            End If
'        End If
'    Next j
'Next k
'
'Call DefErrPop
'End Sub

Function MachAuswertung%(ab%, bis%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachAuswertung%")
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
Dim i%, j%, k%, FeldInd%, FeldTyp%, OpInd%, VglInd%, BoolInd%, ZeilenOk%, ret%
Dim lWert&(2)
Dim dWert#(2)
Dim sWert$(2)
Dim DatumWert(1) As Date
Dim vWert(2) As Variant

ret% = 0

AuswertungsModus = TYP_GANZ
For i = ab To bis
    If (AnalyseParaId(ParaModus, i) = FELD) Then
        AuswertungsModus = FeldType(i)
'        lWert(0) = FeldType(i)
'        If (lWert(0) = adChar) Or (lWert(0) = adVarChar) Then
'            AuswertungsModus = TYP_CHAR
'        ElseIf (lWert(0) = adDBDate) Or (lWert(0) = adDBTimeStamp) Then
'            AuswertungsModus = TYP_DATUM
'        End If
        Exit For
    End If
Next i

For i = ab To bis
    If (AnalyseParaId(ParaModus, i) >= GLEICH) And (AnalyseParaId(ParaModus, i) <= ENTSPRICHT) Then
        vWert(0) = MachBerechnung(ab, i - 1)
        vWert(1) = MachBerechnung(i + 1, bis)
        If (AuswertungsModus = TYP_DATUM) Then
            If (vWert(0) = "") Or (vWert(1) = "") Then
                ret = False
            ElseIf (AnalyseParaId(ParaModus, i) = KLEINER) Then
                ret = (DateDiff("d", vWert(0), vWert(1)) > 0)
            ElseIf (AnalyseParaId(ParaModus, i) = KLEINERGLEICH) Then
                ret = (DateDiff("d", vWert(0), vWert(1)) >= 0)
            ElseIf (AnalyseParaId(ParaModus, i) = GLEICH) Then
                ret = (DateDiff("d", vWert(0), vWert(1)) = 0)
            ElseIf (AnalyseParaId(ParaModus, i) = GROESSERGLEICH) Then
                ret = (DateDiff("d", vWert(0), vWert(1)) <= 0)
            ElseIf (AnalyseParaId(ParaModus, i) = GROESSER) Then
                ret = (DateDiff("d", vWert(0), vWert(1)) < 0)
            End If
        ElseIf (AnalyseParaId(ParaModus, i) = KLEINER) Then
            ret = (vWert(0) < vWert(1))
        ElseIf (AnalyseParaId(ParaModus, i) = KLEINERGLEICH) Then
            ret = (vWert(0) <= vWert(1))
        ElseIf (AnalyseParaId(ParaModus, i) = GLEICH) Then
            ret = (vWert(0) = vWert(1))
        ElseIf (AnalyseParaId(ParaModus, i) = UNGLEICH) Then
            ret = (vWert(0) <> vWert(1))
        ElseIf (AnalyseParaId(ParaModus, i) = GROESSERGLEICH) Then
            ret = (vWert(0) >= vWert(1))
        ElseIf (AnalyseParaId(ParaModus, i) = GROESSER) Then
            ret = (vWert(0) > vWert(1))
        ElseIf (AnalyseParaId(ParaModus, i) = ENTHAELT) Then
            ret = (InStr(vWert(0), vWert(1)) > 0)
        ElseIf (AnalyseParaId(ParaModus, i) = ENTHAELTNICHT) Then
            ret = (InStr(vWert(0), vWert(1)) <= 0)
        ElseIf (AnalyseParaId(ParaModus, i) = ENTSPRICHT) Then
            ret = (vWert(0) = vWert(1))
        End If
        Exit For
    End If
Next i

MachAuswertung = ret
   
Call DefErrPop
End Function

Function MachBerechnung(ab%, bis%) As Variant
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachBerechnung as Variant")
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
Dim i%, j%, k%, FeldInd%, FeldTyp%, OpInd%, VglInd%, BoolInd%, ZeilenOk%
Dim lWert&(2)
Dim dWert#(2)
Dim sWert$(2), h$
Dim DatumWert(1) As Date
Dim ret As Variant

If (ParaModus = 1) Then
    AuswertungsModus = TYP_GANZ
    For i = ab To bis
        If (AnalyseParaId(ParaModus, i) = FELD) Then
            AuswertungsModus = FeldType(i)
            If (AuswertungsModus <> TYP_GANZ) Then
                Exit For
            End If
'            lWert(0) = FeldType(i)
'            If (lWert(0) = adChar) Or (lWert(0) = adVarChar) Then
'                AuswertungsModus = TYP_CHAR
'            ElseIf (lWert(0) = adDBDate) Or (lWert(0) = adDBTimeStamp) Then
'                AuswertungsModus = TYP_DATUM
'            ElseIf (lWert(0) = adNumeric) Then
'                AuswertungsModus = TYP_KOMMA
'            End If
'            Exit For
        End If
    Next i
End If


If (AuswertungsModus = TYP_CHAR) Or (AuswertungsModus = TYP_DATUM) Then
    ret = ""
Else
    ret = 0
End If

OpInd = PLUS
For i = ab To bis
    If (AnalyseParaId(ParaModus, i) = KLAMMERAUF) Then
        k = 1
        For j = i + 1 To bis
            If (AnalyseParaId(ParaModus, j) = KLAMMERAUF) Then
                k = k + 1
            ElseIf (AnalyseParaId(ParaModus, j) = KLAMMERZU) Then
                k = k - 1
                If (k = 0) Then
                    sWert(0) = MachBerechnung(i + 1, j - 1)
        
                    If (AuswertungsModus = TYP_DATUM) Then
                        If (sWert(0) = "") Then
                            ret = ""
                        ElseIf (i = ab) Then
                            ret = sWert(0)
                        ElseIf (ret <> "") Then
                            DatumWert(0) = ret
                            If (OpInd% = PARA_PlusTage) Then
                                DatumWert(0) = DateAdd("d", xVal(sWert$(0)), DatumWert(0))
                            ElseIf (OpInd% = PARA_PlusMonate) Then
                                DatumWert(0) = DateAdd("m", xVal(sWert$(0)), DatumWert(0))
                            ElseIf (OpInd% = PARA_PlusJahre) Then
                                DatumWert(0) = DateAdd("yyyy", xVal(sWert$(0)), DatumWert(0))
                            ElseIf (OpInd% = PARA_MinusTage) Then
                                DatumWert(0) = DateAdd("d", -xVal(sWert$(0)), DatumWert(0))
                            ElseIf (OpInd% = PARA_MinusMonate) Then
                                DatumWert(0) = DateAdd("m", -xVal(sWert$(0)), DatumWert(0))
                            ElseIf (OpInd% = PARA_MinusJahre) Then
                                DatumWert(0) = DateAdd("yyyy", -xVal(sWert$(0)), DatumWert(0))
                            End If
                            ret = Format(DatumWert(0), "DD.MM.YYYY")
                        End If
                    ElseIf (AuswertungsModus > TYP_CHAR) Then
                        dWert(0) = xVal(sWert(0))
                        If (OpInd% = PLUS) Then
                            ret = ret + dWert(0)
                        ElseIf (OpInd% = MINUS) Then
                            ret = ret - dWert(0)
                        ElseIf (OpInd% = MAL) Then
                            ret = ret * dWert(0)
                        Else
                            ret = ret / dWert(0)
                        End If
                    Else
                        ret = sWert(0)
                    End If
                    
                    i = j
                    Exit For
                End If
            End If
        Next j
    ElseIf (AnalyseParaId(ParaModus, i) = FELD) Or (AnalyseParaId(ParaModus, i) = WERT) Then
        If (AnalyseParaId(ParaModus, i) = FELD) Then
            sWert(0) = FeldWert(i)
        Else
            sWert(0) = AnalyseParaName(ParaModus, i)
            If (AuswertungsModus = TYP_DATUM) Then
                h = sWert(0)
                If (Len(h) = 6) Then
'                    sWert(0) = CStr(iDate(h))
                    sWert(0) = Left(h, 2) + "." + Mid(h, 3, 2) + ".20" + Mid(h, 5)
                ElseIf (Len(h) = 8) Then
'                    sWert(0) = CStr(iDate(Left(h, 4) + Mid(h, 7)))
                    sWert(0) = Left(h, 2) + "." + Mid(h, 3, 2) + "." + Mid(h, 5)
                End If
            End If
        End If
        If (AuswertungsModus = TYP_DATUM) Then
            If (sWert(0) = "") Then
                ret = ""
            ElseIf (i = ab) Then
                ret = sWert(0)
            ElseIf (ret <> "") Then
                DatumWert(0) = ret
                If (OpInd% = PARA_PlusTage) Then
                    DatumWert(0) = DateAdd("d", xVal(sWert$(0)), DatumWert(0))
                ElseIf (OpInd% = PARA_PlusMonate) Then
                    DatumWert(0) = DateAdd("m", xVal(sWert$(0)), DatumWert(0))
                ElseIf (OpInd% = PARA_PlusJahre) Then
                    DatumWert(0) = DateAdd("yyyy", xVal(sWert$(0)), DatumWert(0))
                ElseIf (OpInd% = PARA_MinusTage) Then
                    DatumWert(0) = DateAdd("d", -xVal(sWert$(0)), DatumWert(0))
                ElseIf (OpInd% = PARA_MinusMonate) Then
                    DatumWert(0) = DateAdd("m", -xVal(sWert$(0)), DatumWert(0))
                ElseIf (OpInd% = PARA_MinusJahre) Then
                    DatumWert(0) = DateAdd("yyyy", -xVal(sWert$(0)), DatumWert(0))
                End If
                ret = Format(DatumWert(0), "DD.MM.YYYY")
            End If
        ElseIf (AuswertungsModus > TYP_CHAR) Then
            dWert(0) = xVal(sWert(0))
            If (OpInd% = PLUS) Then
                ret = ret + dWert(0)
            ElseIf (OpInd% = MINUS) Then
                ret = ret - dWert(0)
            ElseIf (OpInd% = MAL) Then
                ret = ret * dWert(0)
            Else
                ret = ret / dWert(0)
            End If
        Else
            ret = sWert(0)
        End If
    ElseIf (AnalyseParaId(ParaModus, i) >= MAL) And (AnalyseParaId(ParaModus, i) <= MINUS) Or ((AnalyseParaId(ParaModus, i) >= PARA_PlusTage) And (AnalyseParaId(ParaModus, i) <= PARA_MinusJahre)) Then
        OpInd = AnalyseParaId(ParaModus, i)
    End If
Next i

If (AuswertungsModus = TYP_CHAR) Then
    ret = UCase(ret)
End If

MachBerechnung = ret
   
Call DefErrPop
End Function

Function FeldWert$(AuswahlInd%)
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
Dim i%, j%, ind%
Dim ret$, h$, h2$, iDateiName$, iFeldName$, sFelderKette$, sParaName$
'Dim fldRecordset As adodb.Field
'Dim fldRecordsetDAO As Field

ret$ = ""

sFelderKette = AnalyseParaName(ParaModus, AuswahlInd) + ";"
h = AnalyseParaKey(ParaModus, AuswahlInd)
If (h <> "") Then
    sFelderKette = h + ";" + sFelderKette
End If

j = 0
Do
    ind = InStr(sFelderKette, ";")
    If (ind > 0) Then
        sParaName = Left(sFelderKette, ind - 1)
        sFelderKette = Mid(sFelderKette, ind + 1)
    Else
        Exit Do
    End If

    iDateiName = ""
    iFeldName = UCase(sParaName)
    
    ind = InStr(iFeldName, ".")
    If (ind > 0) Then
        iDateiName = Left(iFeldName, ind - 1)
        iFeldName = Mid(iFeldName, ind + 1)
    End If
    
    If (iDateiName = "ART") Then
        If (ProgrammTyp = 0) And (j = 0) Then
        Else
            h2 = ""
            If (ProgrammTyp = 3) And (j = 0) Then
                If (CheckNullLong(VkAdoRec!pzn) <> Val(AktKey(IND_Art2))) Then
                    h2 = PznString(CheckNullLong(VkAdoRec!pzn))
                End If
            ElseIf (Val(ret) <> Val(AktKey(IND_Art2))) Then
                h2 = ret
            End If
            
'            If (Val(ret) <> Val(AktKey(IND_Art2))) Then
            If (h2 <> "") Then
                SqlStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(h2)
                On Error Resume Next
                ArtikelAdoRec2.Close
                Err.Clear
                On Error GoTo DefErr
                ArtikelAdoRec2.Open SqlStr, Artikel.ActiveConn
                DSok(IND_Art2) = Not (ArtikelAdoRec2.EOF)
                AktKey(IND_Art2) = ret
                sParaName = "ART2." + iFeldName
                If (DSok(IND_Art2) = 0) Then
                    ret = ""
                    Exit Do
                End If
            End If
        End If
    ElseIf ((iDateiName = "TAXE") Or (iFeldName = "MAKRO26") Or (iFeldName = "MAKRO27") Or (iFeldName = "MAKRO28") Or (iFeldName = "MAKRO29") Or (iFeldName = "MAKRO30") Or (iFeldName = "MAKRO31") Or (iFeldName = "MAKRO33")) Then
        h2 = ""
        If (ProgrammTyp = 0) Then
            If (Val(ast.pzn) <> Val(AktKey(IND_Taxe))) Then
                h2 = ast.pzn
            End If
        Else
            If (ProgrammTyp = 3) And (j = 0) Then
                If (CheckNullLong(VkAdoRec!pzn) <> Val(AktKey(IND_Taxe))) Then
                    h2 = PznString(CheckNullLong(VkAdoRec!pzn))
                End If
            ElseIf (Val(ret) <> Val(AktKey(IND_Taxe))) Then
                h2 = ret
            End If
        End If
        If (h2 <> "") Then
            On Error Resume Next
            TaxeRec.Close
            Err.Clear
            On Error GoTo DefErr
            SqlStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(h2)
            TaxeRec.Open SqlStr, taxeAdoDB.ActiveConn
            DSok(IND_Taxe) = Not (TaxeRec.EOF)
            AktKey(IND_Taxe) = h2
        End If
        If (DSok(IND_Taxe) = 0) Then
            ret = ""
            Exit Do
        End If
    ElseIf (iDateiName = "ASSVK") Then
        h2 = ""
        If (ProgrammTyp = 0) Then
            If (Val(ast.pzn) <> Val(AktKey(IND_Abgaben))) Then
                h2 = ast.pzn
            End If
        Else
            If (Val(ret) <> Val(AktKey(IND_Abgaben))) Then
                h2 = ret
            End If
        End If
        If (h2 <> "") Then
            DSok(IND_Abgaben) = True
            AktKey(IND_Abgaben) = h2
            
            For i% = 0 To 9
                ass.vkdat(i) = 0
                ass.vkmmng(i) = 0
            Next i
            
            SqlStr = "SELECT TOP (10)* FROM Abgaben "
            SqlStr = SqlStr + " WHERE pzn = " + SqlPzn(ast.pzn)
            SqlStr = SqlStr + " ORDER BY Datum DESC"
            AbgabenRec.Open SqlStr, Artikel.ActiveConn
            For i = 0 To 9
                If (AbgabenRec.EOF) Then
                    Exit For
                End If
                
                ass.vkdat(i) = Date2OpDatum(AbgabenRec!DATUM)
                ass.vkmng(i) = CheckNullLong(AbgabenRec!AbgabeMenge)
                
                AbgabenRec.MoveNext
            Next i
            AbgabenRec.Close
        End If
    ElseIf ((iDateiName = "NNAEP") Or (iDateiName = "ASSLIF")) Or (iFeldName = "MAKRO34") Then
        h2 = ""
        If (ProgrammTyp = 0) Then
            If (Val(ast.pzn) <> Val(AktKey(IND_Lieferungen))) Then
                h2 = ast.pzn
            End If
        Else
            If (Val(ret) <> Val(AktKey(IND_Lieferungen))) Then
                h2 = ret
            End If
        End If
        If (h2 <> "") Then
            DSok(IND_Lieferungen) = True
            AktKey(IND_Lieferungen) = h2
            
            For i = 0 To 4
                ass.llief(i) = 0
                ass.lldat(i) = 0
                ass.llrm(i) = 0
                ass.llnm(i) = 0
                
                nnek.Art(i) = 0
                nnek.Beleg(i) = ""
                nnek.BelegDat(i) = 0
                nnek.GhNr(i) = 0
                nnek.LiefNr(i) = 0
                nnek.lm(i) = 0
                nnek.NNAEP(i) = 0
                nnek.RetMenge(i) = 0
                nnek.rm(i) = 0
            Next i
            
            SqlStr = "SELECT TOP (5)* FROM Lieferungen "
            SqlStr = SqlStr + " WHERE pzn = " + SqlPzn(ast.pzn)
            SqlStr = SqlStr + " ORDER BY BelegDatum DESC"
            LieferungenRec.Open SqlStr, Artikel.ActiveConn
            For i = 0 To 4
                If (LieferungenRec.EOF) Then
                    Exit For
                End If
                
                ass.llief(4 - i) = CheckNullLong(LieferungenRec!LiefNr)
                ass.lldat(4 - i) = Date2OpDatum(LieferungenRec!BelegDatum)
                ass.llrm(4 - i) = CheckNullLong(LieferungenRec!rm)
                ass.llnm(4 - i) = CheckNullLong(LieferungenRec!NR)
                
                nnek.Art(i) = CheckNullLong(LieferungenRec!Art)
                nnek.Beleg(i) = CheckNullStr(LieferungenRec!Beleg)
                nnek.BelegDat(i) = Date2OpDatum(LieferungenRec!BelegDatum)
                nnek.GhNr(i) = 0
                nnek.LiefNr(i) = CheckNullLong(LieferungenRec!LiefNr)
                nnek.lm(i) = CheckNullLong(LieferungenRec!lm)
                nnek.NNAEP(i) = CheckNullDouble(LieferungenRec!NNAEP)
                nnek.RetMenge(i) = CheckNullLong(LieferungenRec!RetMenge)
                nnek.rm(i) = CheckNullLong(LieferungenRec!rm)
                
                LieferungenRec.MoveNext
            Next i
            LieferungenRec.Close
        End If
    ElseIf (iDateiName = "HERST") Then
        If (ret <> AktKey(IND_Herst)) Then
            SqlStr$ = "SELECT TOP(1) Hersteller.*,Herst_Adr.Strasse,Herst_Adr.PLZ,Herst_Adr.Ort,Herst_Tel.TelefonNr FROM Hersteller LEFT JOIN Herst_Adr ON Hersteller.Nummer=Herst_Adr.Nr"
            SqlStr$ = SqlStr + " LEFT JOIN Herst_Tel ON Hersteller.Nummer=Herst_Tel.Nr"
            SqlStr = SqlStr + " WHERE Hersteller.Kurz = '" + ret + "'"
            SqlStr = SqlStr + " AND (Herst_Tel.TelefonTyp=1)"
            SqlStr = SqlStr + " AND (Herst_Adr.SortNr=0)"
            On Error Resume Next
            HerstellerRec.Close
            Err.Clear
            On Error GoTo DefErr
            HerstellerRec.Open SqlStr, HerstellerDB.ActiveConn
            DSok(IND_Herst) = Not (HerstellerRec.EOF)
            AktKey(IND_Herst) = ret
        End If
        If (DSok(IND_Herst) = 0) Then
            ret = ""
            Exit Do
        End If
    ElseIf (iDateiName = "LIF") Then
        If (Val(ret) <> Val(AktKey(IND_Lieferungen))) Then
            SqlStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(ret)
            On Error Resume Next
            LieferantenRec.Close
            Err.Clear
            On Error GoTo DefErr
            LieferantenRec.Open SqlStr, Lieferanten.ActiveConn
            DSok(IND_Lif) = Not (LieferantenRec.EOF)
            AktKey(IND_Lif) = ret
        End If
        If (DSok(IND_Lif) = 0) Then
            ret = ""
            Exit Do
        End If
    ElseIf (iDateiName = "KUN") Then
        If (ProgrammTyp = 1) And (j = 0) Then
        Else
            If (Val(ret) <> Val(AktKey(IND_Kun2))) Then
                SqlStr$ = "SELECT * FROM Kunden WHERE KundenNr =" + Str$(ret)
                If (KundenSQL) Then
                    On Error Resume Next
                    KundenAdoRec2.Close
                    Err.Clear
                    On Error GoTo DefErr
                    KundenAdoRec2.Open SqlStr, KundenAdoDB.ActiveConn
                    DSok(IND_Kun2) = Not (KundenAdoRec2.EOF)
                Else
                    Set KundenRec2 = KundenDB.OpenRecordset(SqlStr)
                    DSok(IND_Kun2) = Not (KundenRec2.EOF)
                End If
                AktKey(IND_Kun2) = ret
            End If
            sParaName = "KUN2." + iFeldName
            If (DSok(IND_Kun2) = 0) Then
                ret = ""
                Exit Do
            End If
        End If
    ElseIf (iDateiName = "PWD") Then
        AktPersonalId = Val(ret)
    ElseIf (iDateiName = "VKKUN") Then
        If (VkAdoRec!Id <> Val(AktKey(IND_VkKun))) Then
            Call GetKundeNeu(VkAdoRec!Id, 0, GiltNicht, Summe, PrivUst, RezAnz, GebBetSum, GebSum, E7Pr, ERez, BarErtrag, PRezErtrag, RezErtrag, BarSumme, RezRausVK, RezRausGeb, "", ok, MinusKd, Betriebsausgabe, 0, Gr¸nRezErtrag, Umw1, Umw2, ANSGAnz)
            If (KundenSQL) Then
                DSok(IND_VkKun) = Not (KundenAdoRec.EOF)
            Else
                DSok(IND_VkKun) = Not (KundenRec.EOF)
            End If
            AktKey(IND_VkKun) = CStr(VkAdoRec!Id)
        End If
    ElseIf (iDateiName = "LAG") Then
        h2 = ""
        If (ProgrammTyp = 0) Then
'            If (Val(ast.pzn) <> Val(AktKey(IND_Abgaben))) Then
                h2 = ast.pzn
'            End If
        Else
'            If (Val(ret) <> Val(AktKey(IND_Abgaben))) Then
                h2 = ret
'            End If
        End If
        If (h2 <> "") Then
            DSok(IND_Lager) = True
            AktKey(IND_Lager) = h2
            
            SqlStr = "SELECT * FROM LagerEinteilung"
            SqlStr = SqlStr + " WHERE (pzn=" + SqlPzn(ast.pzn) + ") AND (LagerId=" + Mid(iFeldName, 3) + ")"
            Set LagerRec = LagerDB.OpenRecordset(SqlStr)
            DSok(IND_Lager) = Not (LagerRec.EOF)
            
'            For i% = 0 To 9
'                ass.vkdat(i) = 0
'                ass.vkmmng(i) = 0
'            Next i
'
'            SQLStr = "SELECT TOP (10)* FROM Abgaben "
'            SQLStr = SQLStr + " WHERE pzn = " + SqlPzn(ast.pzn)
'            SQLStr = SQLStr + " ORDER BY Datum DESC"
'            AbgabenRec.Open SQLStr, Artikel.ActiveConn
'            For i = 0 To 9
'                If (AbgabenRec.EOF) Then
'                    Exit For
'                End If
'
'                ass.vkdat(i) = Date2OpDatum(AbgabenRec!DATUM)
'                ass.vkmng(i) = CheckNullLong(AbgabenRec!AbgabeMenge)
'
'                AbgabenRec.MoveNext
'            Next i
'            AbgabenRec.Close
        End If
    End If
    
    ret = FeldWert2(sParaName)
    If (ret = "") Or (ret = "0") Then
        ret = ""
        Exit Do
    End If
    
    j = j + 1
Loop


FeldWert$ = ret$

Call DefErrPop
End Function

Function FeldWert2$(sParaName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FeldWert2$")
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
Dim i%, ind%
Dim ret$, h$, h2$, iDateiName$, iFeldName$
Dim kRec As Recordset
Dim fldRecordset As adodb.Field
Dim fldRecordsetDAO As Field
Dim kAdoRec As New adodb.Recordset

ret$ = ""

iFeldName = sParaName
For i = 0 To (UBound(DosFeldName))
    If (UCase(DosFeldName(i)) = UCase(iFeldName)) Then
        iFeldName = DbFeldName(i)
        Exit For
    End If
Next i
iFeldName = UCase(iFeldName)

ind = InStr(iFeldName, ".")
If (ind > 0) Then
    iDateiName = Left(iFeldName, ind - 1)
    iFeldName = Mid(iFeldName, ind + 1)
End If

If (iDateiName = "") And (Left(iFeldName, 5) = "MAKRO") Then
    ret = MakroWert(Val(Mid(iFeldName, 6)))
ElseIf (iDateiName = "TAXE") And (DSok(IND_Taxe)) Then
    iFeldName$ = UCase(iFeldName$)
    If (iFeldName$ = "IMPORTKZ") Then
        If (TaxeRec!OriginalPZN > 0) Then
            If (TaxeRec!OriginalPZN = TaxeRec!pzn) Then
                ret$ = "i"
            Else
                ret$ = "I"
            End If
        End If
    Else
        Set fldRecordset = TaxeRec.Fields(iFeldName$)
        If (IsNull(fldRecordset)) Then
            ret$ = ""
        Else
            If (fldRecordset.Type = dbDate) Then
'                ret$ = Format(CheckNullDouble(fldRecordset.Value), "DD.MM.YYYY")
                ret = CStr(Date2OpDatum(fldRecordset.Value))
            ElseIf (fldRecordset.Type = dbDouble) Or (fldRecordset.Type = dbFloat) Then
                ret$ = Format(CheckNullDouble(fldRecordset.Value), "0.00")
            Else
                ret$ = LTrim$(CheckNullStr(fldRecordset.Value))
            End If
            
            Select Case iFeldName$
                Case "PZN"
                    ret$ = PznString(fldRecordset.Value)
                Case "EK", "VK", "FESTBETRAG", "KVA", "VK", "VKALT", "HAP"
                    ret$ = Format(fldRecordset.Value / 100#, "0.00")
                    If (ret$ = "0.00") Or (ret$ = "0,00") Then
                        ret$ = "0"
                    End If
                Case "HAPSPANNE"
                    ret$ = Format(fldRecordset.Value / 10#, "0.0")
                    If (ret$ = "0.0") Or (ret$ = "0,0") Then
                        ret$ = "0"
                    End If
                Case "ZUZAHLUNG"
'                    ret$ = MachTaxeAuswahlZuzahlung$(TaxeRec)
                Case "GUELTIG", "LPREISAENDERUNG"
                    If (iFeldName$ = "GUELTIG") Then
                        h$ = LTrim$(fldRecordset.Value)
                    Else
                        h$ = Right$(String(6, "0") + Format(fldRecordset.Value, "0"), 6)
                    End If
                    ret$ = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "."
                    If (Val(Right$(h$, 2)) < 50) Then
                        ret$ = ret$ + "20"
                    Else
                        ret$ = ret$ + "19"
                    End If
                    ret$ = ret$ + Right$(h$, 2)
                Case Else
                    ret$ = LTrim$(fldRecordset.Value)
            End Select
        End If
    End If
'ElseIf (iDateiName = "AST") Or (iDateiName = "ASS") Then
ElseIf (iDateiName = "ART") Or (iDateiName = "ART2") Then
    If (iDateiName = "ART") Then
        Set fldRecordset = ArtikelAdoRec.Fields(iFeldName$)
    Else
        Set fldRecordset = ArtikelAdoRec2.Fields(iFeldName$)
    End If
    
    If (IsNull(fldRecordset)) Then
        ret$ = ""
    ElseIf (fldRecordset.Type = adDBTimeStamp) Then
'        If (ParaModus = 0) Then
'            ret = CStr(Date2OpDatum(fldRecordset.Value))
'        Else
        If (Year(fldRecordset.Value) >= 1950) Then
            ret = Format(fldRecordset.Value, "DD.MM.YYYY")
        End If
'    ElseIf (fldRecordset.Type = dbDouble) Or (fldRecordset.Type = dbFloat) Then
    ElseIf (fldRecordset.Type = adNumeric) Then
        ret$ = Format(CheckNullDouble(fldRecordset.Value), "0.00")
    Else
        ret$ = LTrim$(CheckNullStr(fldRecordset.Value))
    End If
ElseIf (iDateiName = "ASSVK") And (DSok(IND_Abgaben)) Then
    ind = Val(Mid(iFeldName, Len(iFeldName), 1)) - 1
    iFeldName = Left(iFeldName, Len(iFeldName) - 1)
    If (iFeldName = "VKDAT") Then
'        If (ParaModus = 0) Then
'            ret = CStr(ass.vkdat(ind))
'        Else
            ret = DecodOpDatum(sDate(ass.vkdat(ind)), True)
'        End If
    ElseIf (iFeldName = "VKMNG") Then
        ret$ = CStr(ass.vkmng(ind))
    End If
ElseIf ((iDateiName = "NNAEP") Or (iDateiName = "ASSLIF")) And (DSok(IND_Lieferungen)) Then
    ind = Val(Mid(iFeldName, Len(iFeldName), 1)) - 1
    iFeldName = Left(iFeldName, Len(iFeldName) - 1)
    If (iDateiName = "NNAEP") Then
        If (iFeldName = "NNAEP") Then
            ret$ = Format(nnek.NNAEP(ind), "0.00")
        ElseIf (iFeldName = "LD") Then
'            If (ParaModus = 0) Then
'                ret = CStr(nnek.BelegDat(ind))
'            Else
                ret = DecodOpDatum(nnek.BelegDat(ind), True)
'            End If
        ElseIf (iFeldName = "BEL") Then
            ret = nnek.Beleg(ind)
        ElseIf (iFeldName = "ART") Then
            ret = nnek.Art(ind)
        End If
    Else
        If (iFeldName = "LLIEF") Then
            ret$ = CStr(ass.llief(ind))
        ElseIf (iFeldName = "LLDAT") Then
'            If (ParaModus = 0) Then
'                ret = CStr(ass.lldat(ind))
'            Else
                ret = DecodOpDatum(sDate(ass.lldat(ind)), True)
'            End If
        ElseIf (iFeldName = "LLRM") Then
            ret$ = CStr(ass.llrm(ind))
        ElseIf (iFeldName = "LLNM") Then
            ret$ = CStr(ass.llnm(ind))
        End If
    End If
ElseIf (iDateiName = "HERST") And (DSok(IND_Herst)) Then
    Set fldRecordset = HerstellerRec.Fields(iFeldName$)
    If (IsNull(fldRecordset)) Then
        ret$ = ""
    ElseIf (fldRecordset.Type = adDBTimeStamp) Then
'        If (ParaModus = 0) Then
'            ret = CStr(Date2OpDatum(fldRecordset.Value))
'        Else
            ret = Format(fldRecordset.Value, "DD.MM.YYYY")
'        End If
'    ElseIf (fldRecordset.Type = dbDouble) Or (fldRecordset.Type = dbFloat) Then
    ElseIf (fldRecordset.Type = adNumeric) Then
        ret$ = Format(CheckNullDouble(fldRecordset.Value), "0.00")
    Else
        ret$ = LTrim$(CheckNullStr(fldRecordset.Value))
    End If
ElseIf (iDateiName = "LIF") Then
'    h = AnalyseParaKey(ParaModus, AuswahlInd)
'    If (h <> "") Then
'        h2 = FeldWert(-1, h)
'        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(Val(h2))
'        On Error Resume Next
'        LieferantenRec.Close
'        Err.Clear
'        On Error GoTo DefErr
'        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'        If (LieferantenRec.EOF = False) Then
            Set fldRecordset = LieferantenRec.Fields(iFeldName$)
            If (IsNull(fldRecordset)) Then
                ret$ = ""
            ElseIf (fldRecordset.Type = adDBTimeStamp) Then
'                If (ParaModus = 0) Then
'                    ret = CStr(Date2OpDatum(fldRecordset.Value))
'                Else
                    ret = Format(fldRecordset.Value, "DD.MM.YYYY")
'                End If
        '    ElseIf (fldRecordset.Type = dbDouble) Or (fldRecordset.Type = dbFloat) Then
            ElseIf (fldRecordset.Type = adNumeric) Then
                ret$ = Format(CheckNullDouble(fldRecordset.Value), "0.00")
            Else
                ret$ = LTrim$(CheckNullStr(fldRecordset.Value))
            End If
'        End If
'        LieferantenRec.Close
'    End If


ElseIf (iDateiName = "LAG") Then    'And (DSok(IND_Lager)) Then
    ind = Val(Mid(iFeldName, 3))
    iFeldName = Left(iFeldName, 2)
    If (ind = 0) Then
        ret = 0
        If (LagerOk) Then
            Dim LagerRec99 As Recordset
            If (iFeldName = "PL") Then
                SqlStr = "SELECT SUM(Max) as iAnz FROM LagerEinteilung"
            ElseIf (iFeldName = "LA") Then
                SqlStr = "SELECT SUM(Ist) as iAnz FROM LagerEinteilung"
            ElseIf (iFeldName = "MM") Then
                SqlStr = "SELECT SUM(Min) as iAnz FROM LagerEinteilung"
            End If
            SqlStr = SqlStr + " WHERE (pzn=" + SqlPzn(ast.pzn) + ")"
            Set LagerRec99 = LagerDB.OpenRecordset(SqlStr)
            If (Not (LagerRec99.EOF)) Then
                ret = CStr(CheckNullLong(LagerRec99!iAnz))
            End If
        End If
    ElseIf (DSok(IND_Lager)) Then
        If (iFeldName = "PL") Then
            ret = CStr(CheckNullLong(LagerRec!Max))
        ElseIf (iFeldName = "LA") Then
            ret = CStr(CheckNullLong(LagerRec!Ist))
        ElseIf (iFeldName = "MM") Then
            ret = CStr(CheckNullLong(LagerRec!min))
        End If
    End If
ElseIf (iDateiName = "KUN") Or (iDateiName = "KUN2") Then
    If (KundenSQL) Then
        If (iDateiName = "KUN") Then
            Set kAdoRec = KundenAdoRec
        Else
            Set kAdoRec = KundenAdoRec2
        End If
        iFeldName$ = UCase(iFeldName$)
        
        If (iFeldName$ = "ANREDE/TITEL") Then
            ret$ = Trim(CheckNullStr(KundenAdoRec!Anrede))
            ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenAdoRec!Titel)))
        ElseIf (iFeldName$ = "VORNAME/NAME") Then
            ret$ = Trim(CheckNullStr(KundenAdoRec!Vorname))
            ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenAdoRec!Name)))
        ElseIf (iFeldName$ = "STRASSE/HAUSNR") Then
            ret$ = Trim(CheckNullStr(KundenAdoRec!Strasse))
            ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenAdoRec!HausNr)))
        ElseIf (iFeldName$ = "PLZ/ORT") Then
            ret$ = Trim(CheckNullStr(KundenAdoRec!PLZ))
            ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenAdoRec!Ort)))
        ElseIf (iFeldName$ = "LETZTERBEZUGAM") Then
     '       If (ParaModus = 0) Then
     '           ret$ = CStr(iDate(ActProgram.LetzterBezugAm))
     '       Else
                ret$ = DecodOpDatum(ActProgram.LetzterBezugAm)
    '        End If
        ElseIf (iFeldName$ = "KEINBEZUG") Then
            ret$ = Format(ActProgram.KeinBezug, "0")
        ElseIf (iFeldName$ = "PREISGRUNDLAGENAME") Then
            If (CheckNullLong(KundenAdoRec!Preisgrundlage) >= 0) Then
                ret = ActProgram.PreisGrundlageName$(CheckNullLong(KundenAdoRec!Preisgrundlage) + 1)
            End If
        ElseIf (iFeldName$ = "GEB‹HRENBEFREIT") Then
            ret$ = "0"
            If (IsNull(kAdoRec!BefreiungBis) = False) Then
                ret$ = Format(Abs(Now <= kAdoRec!BefreiungBis), "0")
            End If
        ElseIf (iFeldName$ = "PREISGRUNDLAGE") Then
            ret$ = Format(CheckNullLong(kAdoRec!Preisgrundlage) + 1, "0")
        ElseIf (iFeldName$ = UCase("RabattTyp")) Then
            ind% = CheckNullLong(kAdoRec!RabattTyp) + 1
            ret$ = Mid$("ES", ind%, 1)
        ElseIf (iFeldName$ = UCase("AusdruckTyp")) Then
            ind% = CheckNullLong(kAdoRec!AusdruckTyp) + 1
            ret$ = Mid$("BNTEI", ind%, 1)
        ElseIf (iFeldName$ = UCase("SammelQuittung")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!SammelQuittung)), "0")
        ElseIf (iFeldName$ = UCase("PharmCare")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!PharmCare)), "0")
        ElseIf (iFeldName$ = UCase("PayBack")) Then
            If (para.Land = "D") Then
                ret$ = Format(Abs(Trim(CheckNullStr(kAdoRec!PayBackNr)) <> ""), "0")
            Else
                ret$ = Format(Abs(CheckNullLong(kAdoRec!ApoPlus)), "0")
            End If
        ElseIf (iFeldName$ = UCase("HappyDigits")) Then
            ret$ = Format(Abs(Trim(CheckNullStr(kAdoRec!HappyDigitsNr)) <> ""), "0")
        ElseIf (iFeldName$ = UCase("UmsatzListe")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!UmsatzListe)), "0")
        ElseIf (iFeldName$ = UCase("AutomatischMahnen")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!AutomatischMahnen)), "0")
        ElseIf (iFeldName$ = UCase("LieferscheinOhnePreis")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!LieferscheinOhnePreis)), "0")
        ElseIf (iFeldName$ = UCase("MischKunde")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!MischKunde)), "0")
        ElseIf (iFeldName$ = UCase("StatistikBuchen")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!StatistikBuchen)), "0")
    '    ElseIf (ParaIndex% = 57) Then
    '        ret$ = DecodOpDatum(Format(Now, "DDMMYY"))
        ElseIf (iFeldName$ = UCase("LieferAdresseKz")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!LieferAdresseKz)), "0")
        ElseIf (iFeldName$ = UCase("RechnungsAdresseKz")) Then
            ret$ = Format(Abs(CheckNullLong(kAdoRec!RechnungsAdresseKz)), "0")
        ElseIf (iFeldName$ = UCase("HausArzt")) Then
            If (CheckNullLong(kAdoRec!HausArztKundenNr) > 0) Then
                Dim KundenAdoRec99 As New adodb.Recordset
                Dim SqlStr98$
                SqlStr98$ = "SELECT * FROM Kunden WHERE KundenNr =" + Str$(kAdoRec!HausArztKundenNr)
                KundenAdoRec99.Open SqlStr98, KundenAdoDB.ActiveConn
                If Not (KundenAdoRec99.EOF) Then
                    ret = Trim(CheckNullStr(KundenAdoRec99!Name))
                End If
            End If
        Else
            Set fldRecordset = kAdoRec.Fields(iFeldName$)
            ret$ = ""
            If (IsNull(fldRecordset)) Then
                ret$ = ""
            Else
                Dim FldTyp%
                FldTyp% = fldRecordset.Type
                If (FldTyp = adChar) Or (FldTyp = adVarChar) Then
                    ret$ = Trim(CheckNullStr(fldRecordset))
                ElseIf (FldTyp = adDBTimeStamp) Then
                    If (IsNull(fldRecordset)) Then
                    Else
'                ret$ = Format(CheckNullDouble(fldRecordset.Value), "DD.MM.YYYY")
                            ret = CStr(Date2OpDatum(fldRecordset.Value))
                    End If
                ElseIf (FldTyp = adNumeric) Or (FldTyp = adDecimal) Or (FldTyp = adDouble) Then
                    ret$ = Format(CheckNullDouble(fldRecordset), "0.00")
            '    ElseIf (FldTyp = adInteger) Or (FldTyp = adTinyInt) Or (FldTyp = adSmallInt) Or (FldTyp = adUnsignedTinyInt) Then
                Else
                    ret$ = Format(CheckNullLong(fldRecordset), "0")
                End If
            End If
        End If
    Else
        If (iDateiName = "KUN") Then
            Set kRec = KundenRec
        Else
            Set kRec = KundenRec2
        End If
        iFeldName$ = UCase(iFeldName$)
        
        If (iFeldName$ = "ANREDE/TITEL") Then
            ret$ = Trim(CheckNullStr(KundenRec!Anrede))
            ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenRec!Titel)))
        ElseIf (iFeldName$ = "VORNAME/NAME") Then
            ret$ = Trim(CheckNullStr(KundenRec!Vorname))
            ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenRec!Name)))
        ElseIf (iFeldName$ = "STRASSE/HAUSNR") Then
            ret$ = Trim(CheckNullStr(KundenRec!Strasse))
            ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenRec!HausNr)))
        ElseIf (iFeldName$ = "PLZ/ORT") Then
            ret$ = Trim(CheckNullStr(KundenRec!PLZ))
            ret$ = Trim(ret$ + " " + Trim(CheckNullStr(KundenRec!Ort)))
        ElseIf (iFeldName$ = "LETZTERBEZUGAM") Then
     '       If (ParaModus = 0) Then
     '           ret$ = CStr(iDate(ActProgram.LetzterBezugAm))
     '       Else
                ret$ = DecodOpDatum(ActProgram.LetzterBezugAm)
    '        End If
        ElseIf (iFeldName$ = "KEINBEZUG") Then
            ret$ = Format(ActProgram.KeinBezug, "0")
        ElseIf (iFeldName$ = "PREISGRUNDLAGENAME") Then
            If (CheckNullLong(KundenRec!Preisgrundlage) >= 0) Then
                ret = ActProgram.PreisGrundlageName$(CheckNullLong(KundenRec!Preisgrundlage) + 1)
            End If
        ElseIf (iFeldName$ = "GEB‹HRENBEFREIT") Then
            ret$ = "0"
            If (IsNull(kRec!BefreiungBis) = False) Then
                ret$ = Format(Abs(Now <= kRec!BefreiungBis), "0")
            End If
        ElseIf (iFeldName$ = "PREISGRUNDLAGE") Then
            ret$ = Format(CheckNullLong(kRec!Preisgrundlage) + 1, "0")
        ElseIf (iFeldName$ = UCase("RabattTyp")) Then
            ind% = CheckNullLong(kRec!RabattTyp) + 1
            ret$ = Mid$("ES", ind%, 1)
        ElseIf (iFeldName$ = UCase("AusdruckTyp")) Then
            ind% = CheckNullLong(kRec!AusdruckTyp) + 1
            ret$ = Mid$("BNTEI", ind%, 1)
        ElseIf (iFeldName$ = UCase("SammelQuittung")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!SammelQuittung)), "0")
        ElseIf (iFeldName$ = UCase("PharmCare")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!PharmCare)), "0")
        ElseIf (iFeldName$ = UCase("PayBack")) Then
            If (para.Land = "D") Then
                ret$ = Format(Abs(Trim(CheckNullStr(kRec!PayBackNr)) <> ""), "0")
            Else
                ret$ = Format(Abs(CheckNullLong(kRec!ApoPlus)), "0")
            End If
        ElseIf (iFeldName$ = UCase("HappyDigits")) Then
            ret$ = Format(Abs(Trim(CheckNullStr(kRec!HappyDigitsNr)) <> ""), "0")
        ElseIf (iFeldName$ = UCase("UmsatzListe")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!UmsatzListe)), "0")
        ElseIf (iFeldName$ = UCase("AutomatischMahnen")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!AutomatischMahnen)), "0")
        ElseIf (iFeldName$ = UCase("LieferscheinOhnePreis")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!LieferscheinOhnePreis)), "0")
        ElseIf (iFeldName$ = UCase("MischKunde")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!MischKunde)), "0")
        ElseIf (iFeldName$ = UCase("StatistikBuchen")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!StatistikBuchen)), "0")
    '    ElseIf (ParaIndex% = 57) Then
    '        ret$ = DecodOpDatum(Format(Now, "DDMMYY"))
        ElseIf (iFeldName$ = UCase("LieferAdresseKz")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!LieferAdresseKz)), "0")
        ElseIf (iFeldName$ = UCase("RechnungsAdresseKz")) Then
            ret$ = Format(Abs(CheckNullLong(kRec!RechnungsAdresseKz)), "0")
        ElseIf (iFeldName$ = UCase("HausArzt")) Then
            If (CheckNullLong(kRec!HausArztKundenNr) > 0) Then
                Dim KundenRec99 As Recordset
                Dim SqlStr99$
                SqlStr99$ = "SELECT * FROM Kunden WHERE KundenNr =" + Str$(kRec!HausArztKundenNr)
                Set KundenRec99 = KundenDB.OpenRecordset(SqlStr99$)
                If Not (KundenRec99.EOF) Then
                    ret = Trim(CheckNullStr(KundenRec99!Name))
                End If
            End If
        Else
            Set fldRecordsetDAO = kRec.Fields(iFeldName$)
            If (IsNull(fldRecordsetDAO)) Then
                ret$ = ""
            ElseIf (fldRecordsetDAO.Type = dbDate) Then
    '            If (ParaModus = 0) Then
    '                ret = CStr(Date2OpDatum(fldRecordsetDAO.Value))
    '            Else
                    ret = Format(fldRecordsetDAO.Value, "DD.MM.YYYY")
    '            End If
        '    ElseIf (fldRecordsetDAO.Type = adNumeric) Then
            ElseIf (fldRecordsetDAO.Type = dbDouble) Or (fldRecordsetDAO.Type = dbFloat) Then
                ret$ = Format(CheckNullDouble(fldRecordsetDAO.Value), "0.00")
            ElseIf (fldRecordsetDAO.Type = dbBoolean) Then
                ret$ = Format(Abs(CheckNullLong(fldRecordsetDAO.Value)), "0")
            Else
                ret$ = LTrim$(CheckNullStr(fldRecordsetDAO.Value))
            End If
        End If
    End If
ElseIf (iDateiName = "KBEZ") Then
    If (KunBezugSQL) Then
        If (iFeldName$ = UCase("REZEPTENDE")) Then
            ret$ = Format(Abs((CheckNullLong(KunBezugAdoRec!EndeT) And 1) > 0), "0")
        ElseIf (iFeldName$ = UCase("KUNDENENDE")) Then
            ret$ = Format(Abs((CheckNullLong(KunBezugAdoRec!EndeT) And 4) > 0), "0")
        Else
            Set fldRecordset = KunBezugAdoRec.Fields(iFeldName$)
            If (IsNull(fldRecordset)) Then
                ret$ = ""
            ElseIf (fldRecordset.Type = adDBTimeStamp) Then
        '        If (ParaModus = 0) Then
        '            ret = CStr(Date2OpDatum(fldRecordset.Value))
        '        Else
                If (Year(fldRecordset.Value) >= 1950) Then
                    ret = Format(fldRecordset.Value, "DD.MM.YYYY")
                End If
        '    ElseIf (fldRecordset.Type = dbDouble) Or (fldRecordset.Type = dbFloat) Then
            ElseIf (fldRecordset.Type = adNumeric) Then
                ret$ = Format(CheckNullDouble(fldRecordset.Value), "0.00")
            ElseIf (fldRecordset.Type = adChar) Or (fldRecordset.Type = adVarChar) Then
                ret$ = LTrim$(CheckNullStr(fldRecordset.Value))
            Else
                ret$ = Format(CheckNullDouble(fldRecordset.Value), "0")
            End If
        End If
    Else
        If (iFeldName$ = UCase("REZEPTENDE")) Then
            ret$ = Format(Abs((CheckNullLong(KunBezugRec!EndeT) And 1) > 0), "0")
        ElseIf (iFeldName$ = UCase("KUNDENENDE")) Then
            ret$ = Format(Abs((CheckNullLong(KunBezugRec!EndeT) And 4) > 0), "0")
        Else
            Set fldRecordsetDAO = KunBezugRec.Fields(iFeldName$)
            If (IsNull(fldRecordsetDAO)) Then
                ret$ = ""
            ElseIf (fldRecordsetDAO.Type = dbDate) Then
    '            If (ParaModus = 0) Then
    '                ret = CStr(Date2OpDatum(fldRecordsetDAO.Value))
    '            Else
                    ret = Format(fldRecordsetDAO.Value, "DD.MM.YYYY")
    '            End If
        '    ElseIf (fldRecordsetDAO.Type = adNumeric) Then
            ElseIf (fldRecordsetDAO.Type = dbDouble) Or (fldRecordsetDAO.Type = dbFloat) Then
                ret$ = Format(CheckNullDouble(fldRecordsetDAO.Value), "0.00")
            ElseIf (fldRecordsetDAO.Type = dbBoolean) Then
                ret$ = Format(Abs(CheckNullLong(fldRecordsetDAO.Value)), "0")
            Else
                ret$ = LTrim$(CheckNullStr(fldRecordsetDAO.Value))
            End If
        End If
    End If
ElseIf (iDateiName = "PWD") Then
    If (iFeldName = "NAME") Then
        ret = para.Personal(AktPersonalId)
    ElseIf (iFeldName = "PERSC") Then
        ret = para.Passwort(AktPersonalId)
    End If
ElseIf (iDateiName = "VK") Then
    Set fldRecordset = VkAdoRec.Fields(iFeldName$)
    If (IsNull(fldRecordset)) Then
        ret$ = ""
    ElseIf (fldRecordset.Type = adDBTimeStamp) Then
        ret = Format(fldRecordset.Value, "DD.MM.YYYY")
'    ElseIf (fldRecordset.Type = adNumeric) Then
'        ret$ = Format(CheckNullDouble(fldRecordset.Value), "0.00")
    ElseIf (fldRecordset.Type = adChar) Or (fldRecordset.Type = adVarChar) Then
        ret$ = LTrim$(CheckNullStr(fldRecordset.Value))
    Else
        ret$ = Format(CheckNullDouble(fldRecordset.Value), "0.00")
    End If
ElseIf (iDateiName = "VKKUN") Then
    If (iFeldName = "GESSUM") Then      'Kundenendsumme
        ret = Format(Summe, "0.00")
    ElseIf (iFeldName = "ANZZUS") Then      'Anzahl Zusatzverk‰ufe
        ret = Format(AE_ANZZUS, "0")
    ElseIf (iFeldName = "PERSCODE") Then    'Personalcode bei Kundenende
        ret = Format(AE_PersCode, "0")
    ElseIf (iFeldName = "BONRE") Then       'Belegdruck-Kennzeichen
        ret = AE_BONRE
    ElseIf (iFeldName = "ECCR") Then        'Zahlung mit ec/cr-Karte
        ret = AE_ECCR
    ElseIf (iFeldName = "FREMD") Then       'Zahlung mit Fremdw‰hrung
        ret = AE_FREMD
    ElseIf (iFeldName = "FREMDKZ") Then     'Fremdw‰hrungskennzeichen
        ret = Format(AE_FREMDKZ, "0")
    ElseIf (iFeldName = "FREMDBET") Then    'Fremdw‰hrungsbetrag
        ret = Format(AE_FREMDBET, "0.00")
    ElseIf (iFeldName = "REZANZ") Then      'Anzahl Rezepte
''        10=RezAnz;Anzahl Rezepte;24;2;N;5
''        RezAnz (Anzahl Kassenrezepte)
''        Ich w¸rde aber auf jeden Fall auch anbieten: Anzahl
''        Privatrezepte(PrivRezAnz-Gr¸nRezAnz) und Anzahl Gr¸ne Rezepte (Gr¸nRezAnz)
'        ret = Format(RezAnz, "0")
    ElseIf (iFeldName = "REZSUM") Then      'Summe Rezepte
'        11=RezSum;Summe Rezepte;26;8;N;2
'        Das war die Summe aller Taxbetr‰ge (wenn null, dann summe der Zuzahlungen)
'        plus Summe Mehrkosten; haben wir so in der Form nicht fertig ...
    ElseIf (iFeldName = "PATSUM") Then      'Summe Patientenanteile
'        12=PatSum;Summe Patientenanteile;34;8;N;2
        ret = Format(GebBetSum, "0.00")
    ElseIf (iFeldName = "ANZZUZA") Then     'Anzahl Zuzahlungen
'        13=AnzZuza;Anzahl Zuzahlungen;42;2;N;5
'        GebSum; in D gibt es keine Artikel mehr, die aus dem Rezept gestellt werden,
'        darum gleich wie #15
        ret = Format(GebSum, "0")
    ElseIf (iFeldName = "SUMZUZA") Then     'Summe Zuzahlungen
'        14=SumZuZa;Summe Zuzahlungen;44;8;N;2
'        Haben wir nicht einzeln; GebBetSum = Summe zuzahlungen + Summe Mehrkosten
        ret = Format(GebBetSum, "0.00")
    ElseIf (iFeldName = "ANZZUZA1") Then    'Anzahl Zuza. (inkl. AVP < Zuza)
'        15=AnzZuza1;Anzahl Zuza. (inkl. AVP < Zuza);118;2;N;5
        ret = Format(GebSum, "0")
    ElseIf (iFeldName = "SUMZUZA1") Then    'Summe Zuza. (inkl. AVP < Zuza)
'        16=SumZuZa1;Summe Zuza. (inkl. AVP < Zuza);120;8;N;2
'        Haben wir nicht einzeln; GebBetSum = Summe zuzahlungen + Summe Mehrkosten;
'        aus dem Rezept gestellte Artikel gibt's aber in D nicht, insofern gleich wie
'        #14
        ret = Format(GebBetSum, "0.00")
    ElseIf (iFeldName = "ANZAUFZA") Then    'Anzahl Aufzahlungen
'        17=AnzAufza;Anzahl Aufzahlungen;52;2;N;5
'        Haben wir nicht, m¸sste man neu programmieren
    ElseIf (iFeldName = "SUMAUFZA") Then    'Summe Aufzahlungen
'        18=SumAufZa;Summe Aufzahlungen;54;8;N;2
'        Haben wir nicht einzeln; GebBetSum = Summe zuzahlungen + Summe Mehrkosten
    ElseIf (iFeldName = "ANZTAXBET") Then   'Anzahl Taxbetr‰ge
'        19=AnzTaxbet;Anzahl TaxbetrÑge;62;2;N;5
'        Haben wir so nicht fertig ...
'        If Val(VK!Rezeptnummer) > 0 And VK!Preis <> 0 Then
'            AnzTaxBet = AnzTaxBet + VK!anzahl
'        End If
    ElseIf (iFeldName = "SUMTAXBET") Then   'Summe Taxbetr‰ge
'        20=SumTaxbet;Summe TaxbetrÑge;64;8;N;2
'        Haben wir so nicht fertig ...
'        If Val(VK!Rezeptnummer) > 0 And VK!Preis <> 0 Then
'            SumTaxBet = SumTaxBet + (VK!anzahl * VK!Preis)
'        End If
    ElseIf (iFeldName = "ANZPREZ") Then     'Anzahl Privatrezepte
'        21=AnzPRez;Anzahl Privatrezepte;72;2;N;5
'        PrivRezAnz (eigentlich PrivrezAnz - Gr¸nRezAnz)
    ElseIf (iFeldName = "SUMPREZ") Then     'Summe Privatrezepte
'        22=SumPRez;Summe Privatrezepte;74;8;N;2
'        PrivRezSum (eigentlich PrivRezSum - Gr¸nRezSum)
    ElseIf (iFeldName = "ANZBAR") Then      'Anzahl Barverk‰ufe
'        23=AnzBar;Anzahl BarverkÑufe;82;2;N;5
'        Haben wir so nicht ...
'        War fr¸her die Anzahl Abgaben im Barverkauf ohne Multiplikator
'        If VK!RezeptArt = 0 And VK!Preis <> 0 Then Anzbar = Anzbar + Sgn(VK!anzahl)
    ElseIf (iFeldName = "SUMBAR") Then      'Summe Barverk‰ufe
'        24=SumBar;Summe BarverkÑufe;84;8;N;2
'        BarSumme
        ret = Format(BarSumme, "0.00")
    ElseIf (iFeldName = "ANZLS") Then       'Anzahl Lieferscheine
'        25=AnzLS;Anzahl Lieferscheine;92;2;N;5
'        Haben wir so nicht ...
'        Wenn IRGENDWO in einem Datensatz vk!Typ = 1 then AnzLS = AnzLS + 1
'        Achtung: es kann nur einen Lieferschein pro Vorgang geben. Der kann aber bei
'        unterschiedlichen MwSt-Codes auf mehrere Datens‰tze aufgeteilt sein!
    ElseIf (iFeldName = "SUMLS") Then       'Summe Lieferscheine
'        26=SumLS;Summe Lieferscheine;94;8;N;2
'        Gibt es so noch nicht
'        If VK!Typ = 1 Then SumLS = SumLS - VK!anzahl * VK!Preis
    ElseIf (iFeldName = "SUMZUS") Then      'Summe Zusatzverk‰ufe
        ret = Format(AE_SUMZUS, "0.00")
    ElseIf (iFeldName = "GESSUML") Then     'Kundenendsumme inkl. Lieferscheine
'        28=GesSumL;Kundenendsumme inkl. Lieferscheine;110;8;N;2
'        Gibt es so noch nicht
'        GesSumL= Summe + #26(SummeLieferscheine) - #29(Summe bezahlter
'        Lieferscheine)
    ElseIf (iFeldName = "SUMBLS") Then      'Summe bezahlte Lieferscheine
'        29=SumBLS;Summe bezahlte Lieferscheine;128;8;N;2
'        If VK!Typ = 5 Then SumBLS = SumBLS + VK!Preis


    ElseIf (iFeldName = "GESPACKUNGEN") Then
        ret = Format(ApoCWerte(31), "0")
    ElseIf (iFeldName = "GESSUM") Then
        ret = Format(ApoCWerte(32), "0.00")
    ElseIf (iFeldName = "GESSUM7%") Then
        ret = Format(ApoCWerte(124), "0")
    ElseIf (iFeldName = "GESERTRAG") Then
        ret = Format(ApoCWerte(33), "0.00")
    
    ElseIf (iFeldName = "RZ_UMSATZ(4)") Then
        ret = Format(ApoCWerte(34), "0.00")
    ElseIf (iFeldName = "RZ_UMSATZ%(4)") Then
        ret = Format(ApoCWerte(99), "0.00")
    ElseIf (iFeldName = "RZ_PACKUNGEN(4)") Then
        ret = Format(ApoCWerte(35), "0")
    ElseIf (iFeldName = "RZ_PACKUNGEN%(4)") Then
        ret = Format(ApoCWerte(100), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG(4)") Then
        ret = Format(ApoCWerte(36), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG%(4)") Then
        ret = Format(ApoCWerte(101), "0.00")
    
    ElseIf (iFeldName = "RZ_UMSATZ(1)") Then
        ret = Format(ApoCWerte(37), "0.00")
    ElseIf (iFeldName = "RZ_UMSATZ%(1)") Then
        ret = Format(ApoCWerte(93), "0.00")
    ElseIf (iFeldName = "RZ_ANZAHL(1)") Then
        ret = Format(ApoCWerte(145), "0")
    ElseIf (iFeldName = "RZ_PACKUNGEN(1)") Then
        ret = Format(ApoCWerte(38), "0")
    ElseIf (iFeldName = "RZ_PACKUNGEN%(1)") Then
        ret = Format(ApoCWerte(94), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG(1)") Then
        ret = Format(ApoCWerte(39), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG%(1)") Then
        ret = Format(ApoCWerte(95), "0.00")
    
    ElseIf (iFeldName = "RZ_UMSATZ(2)") Then
        ret = Format(ApoCWerte(52), "0.00")
    ElseIf (iFeldName = "RZ_UMSATZ%(2)") Then
        ret = Format(ApoCWerte(96), "0.00")
    ElseIf (iFeldName = "RZ_ANZAHL(2)") Then
        ret = Format(ApoCWerte(146), "0")
    ElseIf (iFeldName = "RZ_PACKUNGEN(2)") Then
        ret = Format(ApoCWerte(53), "0")
    ElseIf (iFeldName = "RZ_PACKUNGEN%(2)") Then
        ret = Format(ApoCWerte(97), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG(2)") Then
        ret = Format(ApoCWerte(54), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG%(2)") Then
        ret = Format(ApoCWerte(98), "0.00")
    
    ElseIf (iFeldName = "RZ_UMSATZ(3)") Then
        ret = Format(ApoCWerte(132), "0.00")
    ElseIf (iFeldName = "RZ_UMSATZ%(3)") Then
        ret = Format(ApoCWerte(133), "0.00")
    ElseIf (iFeldName = "RZ_ANZAHL(3)") Then
        ret = Format(ApoCWerte(147), "0")
    ElseIf (iFeldName = "RZ_PACKUNGEN(3)") Then
        ret = Format(ApoCWerte(134), "0.00")
    ElseIf (iFeldName = "RZ_PACKUNGEN%(3)") Then
        ret = Format(ApoCWerte(135), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG(3)") Then
        ret = Format(ApoCWerte(136), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG%(3)") Then
        ret = Format(ApoCWerte(137), "0.00")
    
    ElseIf (iFeldName = "RZ_UMSATZ(0)") Then
        ret = Format(ApoCWerte(40), "0.00")
    ElseIf (iFeldName = "RZ_UMSATZ%(0)") Then
        ret = Format(ApoCWerte(90), "0.00")
    ElseIf (iFeldName = "RZ_PACKUNGEN(0)") Then
        ret = Format(ApoCWerte(41), "0")
    ElseIf (iFeldName = "RZ_PACKUNGEN%(0)") Then
        ret = Format(ApoCWerte(91), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG(0)") Then
        ret = Format(ApoCWerte(42), "0.00")
    ElseIf (iFeldName = "RZ_ERTRAG%(0)") Then
        ret = Format(ApoCWerte(92), "0.00")
    ElseIf (iFeldName = "RZ_ANZAHL(0)") Then
        ret = Format(ApoCWerte(144), "0")
        
    ElseIf (iFeldName = "AM_UMSATZ(0)") Then
        ret = Format(ApoCWerte(43), "0.00")
    ElseIf (iFeldName = "AM_UMSATZ%(0)") Then
        ret = Format(ApoCWerte(102), "0.00")
    ElseIf (iFeldName = "AM_PACKUNGEN(0)") Then
        ret = Format(ApoCWerte(49), "0")
    ElseIf (iFeldName = "AM_PACKUNGEN%(0)") Then
        ret = Format(ApoCWerte(103), "0")
    ElseIf (iFeldName = "AM_ERTRAG(0)") Then
        ret = Format(ApoCWerte(46), "0.00")
    ElseIf (iFeldName = "AM_ERTRAG%(0)") Then
        ret = Format(ApoCWerte(104), "0.00")
    ElseIf (iFeldName = "AM_SPANNE(0)") Then
        ret = Format(ApoCWerte(105), "0.00")
        
    ElseIf (iFeldName = "AM_UMSATZ(1)") Then
        ret = Format(ApoCWerte(44), "0.00")
    ElseIf (iFeldName = "AM_UMSATZ%(1)") Then
        ret = Format(ApoCWerte(106), "0.00")
    ElseIf (iFeldName = "AM_PACKUNGEN(1)") Then
        ret = Format(ApoCWerte(50), "0")
    ElseIf (iFeldName = "AM_PACKUNGEN%(1)") Then
        ret = Format(ApoCWerte(107), "0")
    ElseIf (iFeldName = "AM_ERTRAG(1)") Then
        ret = Format(ApoCWerte(47), "0.00")
    ElseIf (iFeldName = "AM_ERTRAG%(1)") Then
        ret = Format(ApoCWerte(108), "0.00")
    ElseIf (iFeldName = "AM_SPANNE(1)") Then
        ret = Format(ApoCWerte(109), "0.00")
        
    ElseIf (iFeldName = "AM_UMSATZ(2)") Then
        ret = Format(ApoCWerte(110), "0.00")
    ElseIf (iFeldName = "AM_UMSATZ%(2)") Then
        ret = Format(ApoCWerte(111), "0.00")
    ElseIf (iFeldName = "AM_PACKUNGEN(2)") Then
        ret = Format(ApoCWerte(112), "0")
    ElseIf (iFeldName = "AM_PACKUNGEN%(2)") Then
        ret = Format(ApoCWerte(113), "0")
    ElseIf (iFeldName = "AM_ERTRAG(2)") Then
        ret = Format(ApoCWerte(114), "0.00")
    ElseIf (iFeldName = "AM_ERTRAG%(2)") Then
        ret = Format(ApoCWerte(115), "0.00")
    ElseIf (iFeldName = "AM_SPANNE(2)") Then
        ret = Format(ApoCWerte(116), "0.00")
        
    ElseIf (iFeldName = "AM_UMSATZ(3)") Then
        ret = Format(ApoCWerte(45), "0.00")
    ElseIf (iFeldName = "AM_UMSATZ%(3)") Then
        ret = Format(ApoCWerte(117), "0.00")
    ElseIf (iFeldName = "AM_PACKUNGEN(3)") Then
        ret = Format(ApoCWerte(51), "0")
    ElseIf (iFeldName = "AM_PACKUNGEN%(3)") Then
        ret = Format(ApoCWerte(118), "0")
    ElseIf (iFeldName = "AM_ERTRAG(3)") Then
        ret = Format(ApoCWerte(48), "0.00")
    ElseIf (iFeldName = "AM_ERTRAG%(3)") Then
        ret = Format(ApoCWerte(119), "0.00")
    ElseIf (iFeldName = "AM_SPANNE(3)") Then
        ret = Format(ApoCWerte(120), "0.00")
        
'    ElseIf (iFeldName = "") Then
'        ret = Format(ApoCWerte(), "0.00")
    End If

End If

FeldWert2$ = ret$

Call DefErrPop
End Function

Function FeldIndex%(AuswahlInd%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FeldIndex%")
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
Dim iFeldName$

ret% = -1

iFeldName = AnalyseParaName(ParaModus, AuswahlInd)
For i = 0 To (AnzFelder - 1)
    If (FeldName(i) = iFeldName) Then
        ret = i
        Exit For
    End If
Next i

FeldIndex = ret

Call DefErrPop
End Function


Function FeldType%(AuswahlInd%, Optional Datum2Char% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FeldType%")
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
Dim i%, ind%, ret%, iMakroInd%
Dim h$, iDateiName$, iFeldName$
Dim fldRecordset As adodb.Field
Dim fldRecordsetDAO As Field

ret% = 0

iFeldName = AnalyseParaName(ParaModus, AuswahlInd)
For i = 0 To (AnzFelder - 1)
    If (FeldName(i) = iFeldName) Then
        ret = FeldTyp(i)
        Exit For
    End If
Next i
'If (ParaModus = 1) And (Datum2Char) Then
'    If (ret = TYP_DATUM) Then
'        ret = TYP_CHAR
'    End If
'End If


'iFeldName = AnalyseParaName(ParaModus, AuswahlInd)
'For i = 0 To (UBound(DosFeldName))
'    If (UCase(DosFeldName(i)) = UCase(iFeldName)) Then
'        iFeldName = DbFeldName(i)
'        Exit For
'    End If
'Next i
'iFeldName = UCase(iFeldName)
'
'ind = InStr(iFeldName, ".")
'If (ind > 0) Then
'    iDateiName = Left(iFeldName, ind - 1)
'    iFeldName = Mid(iFeldName, ind + 1)
'End If
'
'If (iDateiName = "TAXE") And (TaxeDSok = 99) Then
'    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(ast.pzn)
'    On Error Resume Next
'    TaxeRec.Close
'    Err.Clear
'    On Error GoTo DefErr
'    TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'    TaxeDSok = Not (TaxeRec.EOF)
'    If (TaxeRec.EOF = False) Then
'        FabsErrf = 0
'        Call Taxe2ast(ast.pzn)
'    End If
'End If
'
'If (iDateiName = "") And (Left(iFeldName, 5) = "MAKRO") Then
'    iMakroInd = Val(Mid(iFeldName, 6))
'    Select Case iMakroInd
'        Case 1  '"Heute"
'            ret = adDBTimeStamp
'        Case 2 To 20
'            ret = adInteger
'        Case 21 To 24
'            ret = adNumeric
'        Case 25     '"% von Gesamt"
'            ret = adNumeric
'        Case 26 To 29   'TAXE
'            ret = adNumeric
'        Case 30, 31     'Zuzahlung
'            ret = adNumeric
'        Case 32, 33     'Mehrkosten
'            ret = adNumeric
'        Case 34     '"Netto-Netto-EK (Durchschnitt)"
'            ret = adNumeric
'        Case 35     '"Lagerartikel J/N"
'            ret = adVarChar
'    '    Case 36     '"Abgabeart R/P/B (Verkauf)"
'    '        s$ = AktSatz$("VK")
'    '        text$ = "B"
'    '        Art% = ALPHA
'    '        If Val(sFeld("vk.Rez")) > 0 Then
'    '          text$ = "R"
'    '        ElseIf Val(sFeld("vk.Geb")) > 0 Then
'    '          text$ = "P"
'    '        ElseIf Left$(sFeld("vk.txt"), 10) = "AUFZAHLUNG" Or Left$(sFeld("vk.txt"), 10) = "MEHRKOSTEN" Then
'    '          text$ = "R"
'    '        ElseIf Left$(sFeld("vk.txt"), 1) = "<" Then
'    '          text$ = "R"
'    '        End If
'    '    Case 37, 38     '"Preis (Verkauf)","Multiplikator (Verkauf)"
'    '        Call GetVKDS(NextMulti, IstMulti, 0, 0, ZwSum)
'    '        If Val(sFeld("vk.Rez")) > 0 Then ZwSum = Val(sFeld("vk.GebSum"))
'    '        If MakroInd% = 37 Then
'    '          text$ = Str$(FNX#(ZwSum))
'    '          Art% = N8V2
'    '        Else
'    '          If Val(sFeld("vk.Rez")) > 0 And ZwSum = 0 Then
'    '            ZwSum = Val(sFeld("vk.vPr"))    'sonst Null bei gebfrei
'    '            If ZwSum = 0 Then ZwSum = 1     'im Zweifelsfall positiv
'    '          End If
'    '          text$ = Str$(NextMulti * Sgn(ZwSum))
'    '          Art% = N5V0
'    '        End If
'    End Select
'ElseIf (iDateiName = "TAXE") And (TaxeDSok) Then
'    iFeldName$ = UCase(iFeldName$)
'    Set fldRecordset = TaxeRec.Fields(iFeldName$)
'    If Not (IsNull(fldRecordset)) Then
'        ret% = fldRecordset.Type
'    End If
'ElseIf (iDateiName = "AST") Or (iDateiName = "ASS") Then
'    Set fldRecordset = ArtikelAdoRec.Fields(iFeldName$)
'    If Not (IsNull(fldRecordset)) Then
'        ret% = fldRecordset.Type
'    End If
'ElseIf (iDateiName = "ASSVK") Then
'    ind = Val(Mid(iFeldName, Len(iFeldName) - 1, 1)) - 1
'    iFeldName = Left(iFeldName, Len(iFeldName) - 1)
'    If (iFeldName = "VKDAT") Then
'        ret = adDBTimeStamp
'    ElseIf (iFeldName = "VKMNG") Then
'        ret = adInteger
'    End If
'ElseIf ((iDateiName = "NNAEP") Or (iDateiName = "ASSLIF")) Then
'    ind = Val(Mid(iFeldName, Len(iFeldName) - 1, 1)) - 1
'    iFeldName = Left(iFeldName, Len(iFeldName) - 1)
'    If (iDateiName = "NNAEP") Then
'        If (iFeldName = "NNAEP") Then
'            ret = adNumeric
'        ElseIf (iFeldName = "LD") Then
'            ret = adDBTimeStamp
'        ElseIf (iFeldName = "BEL") Then
'            ret = adVarChar
'        ElseIf (iFeldName = "ART") Then
'            ret = adInteger
'        End If
'    Else
'        If (iFeldName = "LLIEF") Then
'            ret = adInteger
'        ElseIf (iFeldName = "LLDAT") Then
'            ret = adDBTimeStamp
'        ElseIf (iFeldName = "LLRM") Then
'            ret = adInteger
'        ElseIf (iFeldName = "LLNM") Then
'            ret = adInteger
'        End If
'    End If
'ElseIf (iDateiName = "HERST") And (HerstDSok) Then
'    Set fldRecordset = HerstellerRec.Fields(iFeldName$)
'    If Not (IsNull(fldRecordset)) Then
'        ret% = fldRecordset.Type
'    End If
'ElseIf (iDateiName = "KUN") Then
'    Set fldRecordsetDAO = KundenRec.Fields(iFeldName$)
'    If Not (IsNull(fldRecordsetDAO)) Then
'        If (fldRecordsetDAO.Type = dbDate) Then
'            ret = adDBTimeStamp
'        ElseIf (fldRecordsetDAO.Type = dbText) Then
'            ret = adVarChar
'        ElseIf (fldRecordsetDAO.Type = dbDouble) Or (fldRecordsetDAO.Type = dbFloat) Then
'            ret = adNumeric
'        Else
'            ret = adInteger
'        End If
'    End If
'End If
'
'If (ParaModus = 1) Then
'    If (ret = adDBDate) Or (ret = adDBTimeStamp) Then
'        ret = adVarChar
'    End If
'End If

FeldType = ret

Call DefErrPop
End Function

Sub InitAuswertung()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitAuswertung")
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

DosFeldName(0) = "ast.kurz": DbFeldName(0) = "ast.Name"
DosFeldName(1) = "ast.meng": DbFeldName(1) = "ast.Menge"
DosFeldName(2) = "ast.meh": DbFeldName(2) = "ast.Einheit"
DosFeldName(3) = "ast.aep": DbFeldName(3) = "ast.EK"
DosFeldName(4) = "ast.avp": DbFeldName(4) = "ast.VK"
DosFeldName(5) = "ast.mw": DbFeldName(5) = "ast.MWST"
DosFeldName(6) = "ast.mwp": DbFeldName(5) = "ast.MWST"      '???
DosFeldName(7) = "ast.kza": DbFeldName(7) = "ast.KzAufschlag"
DosFeldName(8) = "ast.wagr1": DbFeldName(8) = "ast.WG1"
DosFeldName(9) = "ast.wagr2": DbFeldName(9) = "ast.WG2"
DosFeldName(10) = "ass.abl1": DbFeldName(10) = "ass.AblaufDatum1"
DosFeldName(11) = "ass.'abl2": DbFeldName(11) = "ass.AblaufDatum2"
DosFeldName(12) = "ass.anldat": DbFeldName(12) = "ass.AnlageDatum"
DosFeldName(13) = "ass.lif": DbFeldName(13) = "ass.Lief"
DosFeldName(14) = "ass.opt": DbFeldName(14) = "ass.OptBM"
DosFeldName(15) = "ass.lld": DbFeldName(15) = "ass.LetztLieferDatum"
DosFeldName(16) = "ass.llm": DbFeldName(16) = "ass.LetztLieferMenge"

DosFeldName(17) = "asstara.hvp": DbFeldName(17) = "ass.taraplatz"
DosFeldName(18) = "asstara.hvl": DbFeldName(18) = "ass.taralager"
DosFeldName(19) = "asstara.hvmm": DbFeldName(19) = "ass.taramm"
DosFeldName(20) = "asstara.maxa": DbFeldName(20) = "ass.TaraEinzelPlatz1"
DosFeldName(21) = "asstara.akta": DbFeldName(21) = "ass.TaraEinzelLager1"
DosFeldName(22) = "asstara.mina": DbFeldName(22) = "ass.TaraEinzelMM1"
DosFeldName(23) = "asstara.maxb": DbFeldName(23) = "ass.TaraEinzelPlatz2"
DosFeldName(24) = "asstara.aktb": DbFeldName(24) = "ass.TaraEinzelLager2"
DosFeldName(25) = "asstara.minb": DbFeldName(25) = "ass.TaraEinzelMM2"
DosFeldName(26) = "asstara.maxc": DbFeldName(26) = "ass.TaraEinzelPlatz3"
DosFeldName(27) = "asstara.aktc": DbFeldName(27) = "ass.TaraEinzelLager3"
DosFeldName(28) = "asstara.minc": DbFeldName(28) = "ass.TaraEinzelMM3"
DosFeldName(29) = "asstara.maxd": DbFeldName(29) = "ass.TaraEinzelPlatz4"
DosFeldName(30) = "asstara.aktd": DbFeldName(30) = "ass.TaraEinzelLager4"
DosFeldName(31) = "asstara.mind": DbFeldName(31) = "ass.TaraEinzelMM4"
DosFeldName(32) = "asstara.fplatz": DbFeldName(32) = "ass.FilialePlatz"
DosFeldName(33) = "asstara.flag": DbFeldName(33) = "ass.FilialeLager"
DosFeldName(34) = "asstara.fmm": DbFeldName(34) = "ass.FilialeLager"

DosFeldName(35) = "taxe.aep": DbFeldName(35) = "taxe.EK"
DosFeldName(36) = "taxe.avp": DbFeldName(36) = "taxe.VK"
DosFeldName(37) = "taxe.fb": DbFeldName(37) = "taxe.Festbetrag"

DosFeldName(38) = "lif.lnr": DbFeldName(38) = "lif.LiefNr"
DosFeldName(39) = "lif.na1": DbFeldName(39) = "lif.Name1"
DosFeldName(40) = "lif.na2": DbFeldName(40) = "lif.Name2"
DosFeldName(41) = "lif.na3": DbFeldName(41) = "lif.Name3"
DosFeldName(42) = "lif.na4": DbFeldName(42) = "lif.Name4"
'DosFeldName() = "lif.": DbFeldName() = "lif."

Call DefErrPop
End Sub

Function MakroWert$(MakroInd%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MakroWert$")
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
Dim i%, ind%, iAnz%, erg%
Dim Termin&, jahr&
Dim dWert#
Dim ret$, h$, h2$, iDateiName$, iFeldName$
Dim fldRecordset As adodb.Field

ret$ = ""

Select Case MakroInd%
    Case 1  '"Heute"
'        If (ParaModus = 0) Then
'            ret = CStr(iDate(Format(Now, "DDMMYY")))
'        Else
'            ret = Format(Now, "DDMMYY")
'        End If
        ret = Format(Now, "DD.MM.YYYY")
    
    Case 2 To 20
        If (DSok(IND_AbgabenStatistik) = 0) Then
            erg% = artstat.StatistikRechnen(ast.pzn)
            AbgabenStatistikOk = True
        End If
        
        Termin& = artstat.Anfang - 1
        jahr& = (Termin& - 1) \ 12
        If (MakroInd% >= 19) Then  '"Verkauf aktuelles Jahr","Verkauf Vorjahr"
            ret = Format(artstat.JahresWert(jahr& - (MakroInd - 19)), "0")
        Else    '"Verkauf aktuelles Monat","Verkauf Vormonat"
            ret = Format(artstat.MonatsWert(MakroInd - 2 + 1), "0")
        End If
    
    Case 21 To 24
        ret = Format(FNX(AufschlagSpanne(MakroInd% - 20)), "0.00")
    Case 25     '"% von Gesamt"
    Case 26 To 29   'TAXE
        ret = Format(FNX(AufschlagSpanne(MakroInd% - 20)), "0.00")
    Case 30, 31     'Zuzahlung
        If (DSok(IND_Taxe)) Then
'            ret = Format(taxeAdoDB.MachTaxeAuswahlZuzahlung(TaxeRec), "0.00")
            ret = Format(MachTaxeZuzahlung(TaxeRec), "0.00")
        End If
    Case 32, 33     'Mehrkosten
        ret = Format(FNX(AufschlagSpanne(MakroInd%)), "0.00")
    Case 34     '"Netto-Netto-EK (Durchschnitt)"
        dWert = 0
        iAnz = 0
        For i = 0 To 4
            If (nnek.NNAEP(i) >= 0.01) Then
                dWert = dWert + nnek.NNAEP(i)
                iAnz = iAnz + 1
            End If
        Next i
        If (iAnz > 1) Then
            dWert = dWert / iAnz
        End If
        ret = Format(FNX(dWert), "0.00")
    Case 35     '"Lagerartikel J/N"
        ret = "N"
        If (ArtikelAdoRec!LagerKz) Then
            ret = "J"
        End If
    Case 36     '"Abgabeart R/P/B (Verkauf)"
'        s$ = AktSatz$("VK")
'        Text$ = "B"
'        Art% = ALPHA
'        If Val(sFeld("vk.Rez")) > 0 Then
'          Text$ = "R"
'        ElseIf Val(sFeld("vk.Geb")) > 0 Then
'          Text$ = "P"
'        ElseIf Left$(sFeld("vk.txt"), 10) = "AUFZAHLUNG" Or Left$(sFeld("vk.txt"), 10) = "MEHRKOSTEN" Then
'          Text$ = "R"
'        ElseIf Left$(sFeld("vk.txt"), 1) = "<" Then
'          Text$ = "R"
'        End If
        
        ret = "B"
        ind = VkAdoRec!RezeptArt
        If (ind = REZEPTART_KASSE) Then
            ret = "R"
        ElseIf (ind = REZEPTART_ZUZAFREI) Then
            ret = "R"
        ElseIf (ind = REZEPTART_BTM) Then
            ret = "BTM"
        ElseIf (ind = REZEPTART_BTM_ZUZAFREI) Then
            ret = "BTM"
        ElseIf (ind = REZEPTART_PRIVAT) Then
            ret = "P"
        ElseIf (ind = REZEPTART_GR‹N) Then
            ret = "G"
        ElseIf (ind = REZEPTART_IVF) Then
            ret = "IVF"
        ElseIf (ind = REZEPTART_SPRECHSTUNDENBEDARF) Then
            ret = "SP"
        End If


'    Case 37, 38     '"Preis (Verkauf)","Multiplikator (Verkauf)"
'        Call GetVKDS(NextMulti, IstMulti, 0, 0, ZwSum)
'        If Val(sFeld("vk.Rez")) > 0 Then ZwSum = Val(sFeld("vk.GebSum"))
'        If MakroInd% = 37 Then
'          text$ = Str$(FNX#(ZwSum))
'          Art% = N8V2
'        Else
'          If Val(sFeld("vk.Rez")) > 0 And ZwSum = 0 Then
'            ZwSum = Val(sFeld("vk.vPr"))    'sonst Null bei gebfrei
'            If ZwSum = 0 Then ZwSum = 1     'im Zweifelsfall positiv
'          End If
'          text$ = Str$(NextMulti * Sgn(ZwSum))
'          Art% = N5V0
'        End If
    Case 39     '"MwSt"
        ret = Format(FNX(AufschlagSpanne(MakroInd%)), "0.00")
    Case 40     '"Lagerwert"
        ret = Format(ast.aep * ass.poslag, "0.00")
    Case 41     'Sonderpreis aktiv
        ret$ = Format(Abs(CheckSonderPreis(ast.pzn) > 0))
    Case 42     '"Sonderpreis"
        ret = Format(CheckSonderPreis(ast.pzn), "0.00")
    Case 43     'Hinweistext
        SqlStr$ = "SELECT * FROM ArtikelInfo WHERE PZN = " + ast.pzn
        ret$ = Format(Abs(Artikel.OpenRecordset(ArtikelInfoRec, SqlStr, 0) = 0))
    Case 44     'Artikel in Selbstangelegten Lagern J/N
        ret = "N"
        If (LagerOk) Then
            SqlStr = "SELECT * FROM LagerEinteilung"
            SqlStr = SqlStr + " WHERE (pzn=" + SqlPzn(ast.pzn) + ") AND (LagerId<10000)"
            Set LagerRec = LagerDB.OpenRecordset(SqlStr)
            If Not (LagerRec.EOF) Then
                ret = "J"
            End If
        End If
End Select

MakroWert$ = ret$

Call DefErrPop
End Function

Function AufschlagSpanne#(Art%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AufschlagSpanne#")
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
Dim mwcode%
Dim aep#, kp#, avp#, mwst#, AVPOhneUst#

AufschlagSpanne# = 0#
If Art% > 4 And Art% <= 9 Or Art% = 33 Then
    If (DSok(IND_Taxe) = 0) Then
        Call DefErrPop: Exit Function
    End If
    
    aep = TaxeRec!Ek / 100#
    kp = TaxeRec!FESTBETRAG / 100#
    avp = TaxeRec!VK / 100#
    
    mwcode = 2
    If (TaxeRec!MWSTKz) Then mwcode = 1
    
    If Art% <= 9 Then Art% = Art% - 5
Else
    aep = ArtikelAdoRec!Ek
    kp = ArtikelAdoRec!kp
    avp = ArtikelAdoRec!VK
    mwcode = ArtikelAdoRec!mwst
End If

If (mwcode% < 4) Then
    mwst# = para.mwst(mwcode%)
Else
    mwst# = para.mwst(2)
End If

AVPOhneUst# = avp# / (1 + mwst# / 100)
If Art% > 9 Or aep# <> 0 And AVPOhneUst# <> 0 Then
    If Art% = 1 Then     'Aufschlag in Prozent
        AufschlagSpanne# = (AVPOhneUst# - aep#) / aep# * 100#
    ElseIf Art% = 2 Then 'Spanne in Prozent
        AufschlagSpanne# = 100 - (aep# * 100 / AVPOhneUst#)
    ElseIf Art% = 3 Then 'Spanne absolut
        AufschlagSpanne# = AVPOhneUst# - aep#
    ElseIf Art% = 4 Then 'AVP exkl. MwSt.
        AufschlagSpanne# = AVPOhneUst#
    ElseIf Art% = 32 Or Art% = 33 Then 'Aufzahlung
        If kp# >= 0.01 And avp# > kp# Then
            AufschlagSpanne# = avp# - kp#
        End If
    ElseIf Art% = 39 Then 'MwSt
        AufschlagSpanne = mwst
    End If
End If

Call DefErrPop
End Function

Function MachTaxeZuzahlung$(tRec As adodb.Recordset)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachTaxeZuzahlung$")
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
Dim ch$, ret$, ZuzWert!, i%, zz%, VglWert!, avp!

ret$ = ""

If (tRec!ZuzFrei = 0) And (tRec!ErstattungsF‰hig < 3) Then
    ZuzWert! = tRec!ZuzaNeu
        
'    avp! = tRec!VK  '/ 100
'    If ((tRec!FestKz) And (tRec!FESTBETRAG < avp!)) Then
'        VglWert! = tRec!FESTBETRAG
'    Else
'        VglWert! = avp!
'    End If
'
'    If ((VglWert! > 0!) And (ZuzWert! > VglWert!)) Then
'        ret$ = "VK"
'    ElseIf (ZuzWert! > 0!) Then
        ret$ = Format$(ZuzWert! / 100, "#0.00")
'    End If
End If

MachTaxeZuzahlung$ = ret$

Call DefErrPop
End Function

Function GetKundeNeu%(vsatz As Long, vMax As Long, GiltNicht As Boolean, Summe As Double, PrivUst As Double, RezAnz As Integer, _
GebBetSum As Double, GebSum As Integer, E7Pr As Double, ERez As Double, BarErtrag As Double, PrivRezErtrag As Double, _
RezErtrag As Double, BarSumme As Double, RezRausVK As Double, RezRausGeb As Double, mkz As String, KdOK As Boolean, _
MinusKd As Boolean, Betriebsausgabe As Byte, Optional SollKd As Long = 0, Optional Gr¸nRezErtrag As Double = 0, _
Optional Umw1 As Double = 0, Optional Umw2 As Double = 0, Optional ANSGAnz As Long = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetKundeNeu")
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
Dim ret%, i As Integer
Dim asatz As Long
Dim Satz1 As Long
Dim SuchSatz As Long
Dim erg As Long
Dim nnerg As Long
Dim nnsatz As Long
Dim NNAEP As Double
Dim MwStCode As Byte
Dim ok As Boolean
Dim LSGilt As Boolean
Dim wg As Byte
Dim NettoUmsatz As Double, NettoBarUmsatz As Double, ErlˆsPreis As Double
Dim RezPfl As Boolean, RXAM As Boolean, nonRXAM As Boolean, nApoAM As Boolean, nAM As Boolean, WillkAEP As Boolean, Rabatt As Boolean
Dim OTC As Boolean
Dim Rez As String, RezV As String, zeit As String, AktUser As Byte, AktSeite As Byte, AktZeit As Integer
Dim SuchText As String, geb As Integer, GebPlus As Integer, UstInd As Integer, rezz As Integer
Dim AnyMinus As Boolean, IstMulti As Boolean, markiert As Boolean, raus As Boolean
Dim GebAnz As Integer, AnzZuza As Integer, NextMulti As Integer, vz As Integer, GebBetrag As Double, Preis As Double
Dim tvk As Double, dazu As Double, KundMark As Boolean, FaktMark As Boolean, AnyMark As Boolean
Dim PrivRezNr As Integer, NettoPreis As Double
Dim aep As Double, kp As Double, avp As Double
Dim PrivKunde As Boolean, RezKunde As Boolean, Gr¸nKunde As Boolean
Dim tempSatz As Long
Dim BarMinusKd As Boolean
Dim Arzneimittel As Boolean
Dim Abschlag As Double
Dim BesorgerAbholung As Boolean, JetztZahlen As Boolean, BestellungGfundn As Boolean
Dim vk1 As New adodb.Recordset
Dim ArtikelRec2 As New adodb.Recordset
Dim vktmp As New adodb.Recordset
Dim AktLaufNr As Long
Dim FaktZeile As String
Dim KdFaktBezSumme As Double
Dim Ums20Zeile As String
Dim LaufNr As Long
Dim SQL As String

ReDim RezArtikel(0) As String

''''
PrgAction = VK_MONATSSTATISTIK
For i = 0 To UBound(Geraete)
  Geraete(i) = True
Next i
ZuzaGesFeldda = True

ReDim WGSumme(16)
ReDim FremdBetrag(11)
ReDim Packungen(U_Packungen)
ReDim cUmsatz(5)        'Umsatz Kassenrezepte
ReDim cSpanne(5)
ReDim cErtrag(4)
ReDim cKunden(4)
ReDim nUmsatz(8)
ReDim ApoCWerte(155)

ERezAbrechnung = 0
'GesANSGAnz = 0
LSAuch = 0
'frmMonStat.flxFakturen.Clear
'frmMonStat.flxFakturen.Tag = ""
'frmMonStat.flxUms20.Clear

GesSumme = 0
GesRez = 0
GesGeb = 0
'AnzGesGeb = 0
GesKunden = 0
GesBarSumme = 0
TagBarSumme = 0
BarSumme = 0
BarUmw2 = 0

TagSumme = 0
TagRez = 0
TagGeb = 0
'AnzTagGeb = 0
TagKunden = 0
TagPrivUst = 0
TagGr¸nRezSumme = 0
GesGr¸nRezSumme = 0
Gr¸nRezSum = 0
Gr¸nRezAnz = 0
TagGr¸nRezAnz = 0
GesGr¸nRezAnz = 0

TE7Pr = 0
TERez = 0
TEGes = 0

TagBarErtrag = 0
TagBar20Ertrag = 0
TagPRezErtrag = 0
TagPRez20Ertrag = 0
TagRezErtrag = 0
TagErtrag = 0
TagWillkAEPErtrag = 0
TagRabattErtrag = 0
TagGr¸nRezErtrag = 0
TagERezAbrechnung = 0
GesERezAbrechnung = 0

TagRezRausVK = 0
TagRezRausGeb = 0
TagUmw1 = 0
TagUmw2 = 0
GesUmw1 = 0
GesUmw2 = 0
GesRezRausVK = 0
GesRezRausGeb = 0

GesE7Pr = 0
GesERez = 0
GesEGes = 0

GesBarErtrag = 0
GesBar20Ertrag = 0
GesPRezErtrag = 0
GesPRez20Ertrag = 0
GesRezErtrag = 0
GesErtrag = 0
GesWillkAEPErtrag = 0
GesRabattErtrag = 0
GesGr¸nRezErtrag = 0
PrivRezAnz = 0
PrivRezSum = 0
PrivRezSumLS = 0
'''''''''
'............
TagSumme = 0
TagBarSumme = 0
TagBarUmw2 = 0
TagPrivUst = 0
TagRez = 0
TagGeb = 0
TagRezRausVK = 0
TagRezRausGeb = 0
TagGr¸nRezSumme = 0
TagGr¸nRezAnz = 0
TE7Pr = 0
TERez = 0
TagERezAbrechnung = 0
TagBarErtrag = 0
TagBar20Ertrag = 0
TagPRezErtrag = 0
TagPRez20Ertrag = 0
TagRezErtrag = 0
TagErtrag = 0
TagWillkAEPErtrag = 0
TagRabattErtrag = 0
TagGr¸nRezErtrag = 0

TagPrivRez = 0
TagPrivRezLS = 0
TagPrivRezAnz = 0
TagANSGAnz = 0
TagKunden = 0
TagLSerstellt = 0
TagLSbezahlt = 0
TagAnzKontroll = 0

TagBarAmEK = 0
TagBarnAmEK = 0
TagRezEK = 0
TagBarAMVK = 0
TagBarnAMVK = 0
TagRezKP = 0
TagUmw1 = 0
TagUmw2 = 0

GesSumme = 0
GesBarSumme = 0
GesBarUmw2 = 0
GesRez = 0
GesGeb = 0
GesKunden = 0
GesLSerstellt = 0
GesLSbezahlt = 0
GesAnzKontroll = 0

TagSumme = 0#: TagRez = 0: TagGeb = 0#: TagKunden = 0: TagPrivUst = 0
GesE7Pr = 0: TE7Pr = 0
GesERez = 0: TERez = 0
GesEGes = 0: TEGes = 0
GesERezAbrechnung = 0: TagERezAbrechnung = 0
GesBarErtrag = 0: TagBarErtrag = 0
GesBar20Ertrag = 0: TagBar20Ertrag = 0
GesPRezErtrag = 0: TagPRezErtrag = 0
GesPRez20Ertrag = 0: TagPRez20Ertrag = 0
GesRezErtrag = 0: TagRezErtrag = 0
GesErtrag = 0: TagErtrag = 0
GesPrivRezAnz = 0: TagPrivRezAnz = 0
GesANSGAnz = 0: TagANSGAnz = 0
GesPrivRez = 0: TagPrivRez = 0
GesPrivRezLS = 0: TagPrivRezLS = 0
GesGr¸nRezErtrag = 0: TagGr¸nRezErtrag = 0
GesGr¸nRezSumme = 0: TagGr¸nRezSumme = 0
GesGr¸nRezAnz = 0: TagGr¸nRezAnz = 0

GesRabattErtrag = 0
GesWillkAEPErtrag = 0
TagRabattErtrag = 0
TagWillkAEPErtrag = 0

GesBarAmEK = 0: TagBarAmEK = 0
GesBarnAmEK = 0: TagBarnAmEK = 0
GesRezEK = 0: TagRezEK = 0

GesBarAMVK = 0: TagBarAMVK = 0
GesBarnAMVK = 0: TagBarnAMVK = 0
GesRezKP = 0: TagRezKP = 0

GesRezRausVK = 0: TagRezRausVK = 0
GesRezRausGeb = 0: TagRezRausGeb = 0
GesUmw1 = 0: TagUmw1 = 0
GesUmw2 = 0: TagUmw2 = 0
'...........


Betriebsausgabe = 0
Abschlag = 2# / 3#

ret% = 0
Summe = 0#: GebSum = 0: RezAnz = 0: GebAnz = 0: Satz1 = 0
BarSumme = 0
RezV = "": zeit = "": GiltNicht = True: AnyMinus = False
GebBetrag = 0#:  GebBetSum = 0#
WillkAEPErtrag = 0
RabattErtrag = 0
LSErstellt = 0
LSbezahlt = 0
AnzKontroll = 0
'pzntest% = 0
PrivUst = 0#
E7Pr = 0: ERez = 0
BarErtrag = 0: PrivRezErtrag = 0: RezErtrag = 0: Gr¸nRezErtrag = 0
PRez20Ertrag = 0: Bar20Ertrag = 0

BarAMEK = 0
BarnAMEK = 0
BarnApoAMEK = 0
RezEK = 0
RezKP = 0
BarAMVK = 0
BarnAMVK = 0
BarnApoAMVK = 0
RezRausVK = 0
RezRausGeb = 0
NettoUmsatz = 0
NettoBarUmsatz = 0
Umw1 = 0
Umw2 = 0
BarUmw2 = 0
ERezAbrechnung = 0
ANSGAnz = 0
KdGer‰tOk = True

AE_PersCode = 0 'Personalcode bei Kundenende
'        Vk!Bediener vom letzten Datensatz des Vorgangs
AE_BONRE = ""     'Belegdruck-Kennzeichen
'        vk!Beleg aus dem letzten Datensatz: "B" (Bon) oder "R" (Rechnung)
AE_ECCR = "N"   'Zahlung mit ec/cr-Karte
'        6=eccr;Zahlung mit ec/cr-Karte;13;1;T
'        J/N: J, wenn Vk!Fremdw‰hrung aus dem letzten Datensatz = 9 ist
AE_FREMD = "N"  'Zahlung mit Fremdw‰hrung
'        7=fremd;Zahlung mit FremdwÑhrung;14;1;T
'        Wenn vk!Fremdw‰hrung aus dem letzten Datensatz <> 0 und <> 9 ist
AE_FREMDKZ = 0  'Fremdw‰hrungskennzeichen"
'        8=fremdkz;FremdwÑhrungskennzeichen;15;1;N;1
'        Vk!Fremdw‰hrung aus dem letzten Datensatz
AE_FREMDBET = 0#    'Fremdw‰hrungsbetrag
'        Vk!Fremdzahlbetrag aus dem letzten Datensatz
AE_ANZZUS% = 0      'Anzahl Zusatzverk‰ufe
'        Neu programmieren: nur, wenn in dem Vorgang irgendwo vk!Rezeptende <> 0 ist
'        (dann gab es ein Kassen- oder Privatrezept): Anzahl der PZNs <> 99999999 mit
'        VK!RezeptArt = 0
'        Achtung: ich w¸rde nicht vk!Anzahl addieren, sondern nur SGN(vk!Anzahl),
'        denn wenn 2 Packungen Aspirin verkauft wurden, ist das nur ein Zusatzverkauf
AE_SUMZUS# = 0#     'Summe Zusatzverk‰ufe
'        Neu programmieren: nur, wenn in dem Vorgang irgendwo vk!Rezeptende <> 0 ist
'        (dann gab es ein Kassen- oder Privatrezept):
'            If vk!Rezeptart=0 and vk!pzn<>99999999 (and vk!pzn <> 9999999 and
'        vk!pzn <>0) then
'                SumZus = SumZus + VK!anzahl * VK!Preis
'            End If
AE_ZUSOK% = 0


'tempSatz = vsatz
'SQL = "SELECT Datum, LaufNr, Computer, Seite FROM Verkauf WHERE Id=" + CStr(tempSatz)
'Call SQLSelect(vk1, VkAdoDB.ActiveConn, SQL)
'
'If Not vk1.EOF Then
'  AktLaufNr = VkAdoRec!LaufNr
'  Call DefErrPop
'  Call DefErrFnc("GetKundeNeu " + Format(VkAdoRec!DATUM, "dd.mm.yy hh:nn"))
'
'  SQL = "SELECT * FROM Verkauf WHERE Datum='" + Format(VkAdoRec!DATUM, "dd.mm.yyyy hh:nn:ss") + "' AND LaufNr=" + CStr(VkAdoRec!LaufNr)
'  SQL = SQL + " ORDER BY ZeilenNr"
'  Call SQLSelect(vk1, VkAdoDB.ActiveConn, SQL)
'  If Not vk1.EOF Then
'    vk1.MoveLast
'    If dCheckNull(VkAdoRec!Kundenende) = 0 Then
'      SQL = "UPDATE Verkauf SET Kundenende=1 WHERE Id=" + CStr(VkAdoRec!Id)
'      VkAdoDB.ActiveConn.CommandTimeout = 300
'      Call VkAdoDB.ActiveConn.Execute(SQL, lRecs, adExecuteNoRecords)
'    End If
'    If VkAdoRec!Fremdw‰hrung = 7 Or VkAdoRec!Fremdw‰hrung = 10 Or VkAdoRec!Fremdw‰hrung = 11 Then Betriebsausgabe = VkAdoRec!Fremdw‰hrung
'  End If
'
'  vk1.MoveFirst
'End If

MinusKd = False
Do While Not VkAdoRec.EOF
  If Not IsNull(VkAdoRec!anzahl) Then
    
    NextMulti = VkAdoRec!anzahl
    AktUser = VkAdoRec!Computer * 2 + VkAdoRec!seite
    
    If SollKd > 0 And (VkAdoRec!LaufNr Mod 10000) > SollKd Then
      On Error Resume Next
      LaufNr = (CLng(VkAdoRec!Computer * 100 + VkAdoRec!seite) * 10000) + SollKd
      SQL = "UPDATE Verkauf SET LaufNr=" + CStr(LaufNr) + " WHERE ID=" + CStr(VkAdoRec!Id)
      VkAdoDB.ActiveConn.CommandTimeout = 300
      Call VkAdoDB.ActiveConn.Execute(SQL, lRecs, adExecuteNoRecords)
      On Error GoTo DefErr
    End If
    
    If NextMulti = 0 Then NextMulti = 1
    MwStCode = VkAdoRec!MwStCode
    If MwStCode > 4 Then MwStCode = 2
    BesorgerAbholung = False
    If Betriebsausgabe Then
      ok = True
      If (PrgAction = VK_TAGESLOSUNG Or PrgAction = VK_MONATSSTATISTIK) Then
        If Geraete(AktUser) = False Then
          ok = False
          KdGer‰tOk = False
          KdOK = False
        End If
      End If
    End If
    If Trim(VkAdoRec!Text) <> "" And Betriebsausgabe = 0 And (IstEchtePZN(VkAdoRec!pzn) Or (Left(VkAdoRec!Text, 6) <> "ACONTO")) Then
  
      If VkAdoRec!MarkierungsKZ = "F" Then FaktMark = True
      If VkAdoRec!MarkierungsKZ = "-" Then markiert = True
      If InStr("+ ", VkAdoRec!MarkierungsKZ) = 0 Then AnyMark = True
      If Rez <> sCheckNull(VkAdoRec!RezeptNr) And Val(sCheckNull(VkAdoRec!RezeptNr)) > 0 Then ReDim RezArtikel(0)
      Rez = sCheckNull(VkAdoRec!RezeptNr)
      If VkAdoRec!AbholNr > 0 And Not VkAdoRec!Bestellung Then BesorgerAbholung = True
      If Val(Rez) = 0 And VkAdoRec!RezeptArt <> 0 Then
        If VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_BTM_ZUZAFREI Or VkAdoRec!RezeptArt = REZEPTART_IVF Or VkAdoRec!RezeptArt = REZEPTART_KASSE Or VkAdoRec!RezeptArt = REZEPTART_SPRECHSTUNDENBEDARF Or VkAdoRec!RezeptArt = REZEPTART_ZUZAFREI Then
  '        If PrgAction = VK_MONATSSTATISTIK Then
            Rez = "9999999999999"
  '        End If
        End If
      End If
      If Val(Rez) = 0 And Not (IstEchtePZN(VkAdoRec!pzn)) And Left(VkAdoRec!Text, 10) = "OFFENE GEB" Then Rez = "9999999999999"
      If Satz1 = 0 Then Satz1 = VkAdoRec!Id
      If VkAdoRec!KundenNr > 0 Then KundMark = True
      
      Preis = Abs(VkAdoRec!Preis)
      ErlˆsPreis = Preis
      If PrgAction = VK_MONATSSTATISTIK And ErlˆsPreis = 0 And (VkAdoRec!AbholNr = 0 Or VkAdoRec!Bestellung) Then ErlˆsPreis = Abs(VkAdoRec!VK)
      If PrgAction = VK_MONATSSTATISTIK And Val(sCheckNull(VkAdoRec!RezeptNr)) = 0 And (VkAdoRec!AbholNr <> 0 And VkAdoRec!Bestellung) Then
        'wegen Sonderpreis
        ErlˆsPreis = (VkAdoRec!Aconto + VkAdoRec!Restzahlung) / NextMulti
      ElseIf PrgAction = VK_MONATSSTATISTIK And Val(sCheckNull(VkAdoRec!RezeptNr)) = 0 And (VkAdoRec!AbholNr <> 0 And Not VkAdoRec!Bestellung) Then
        ErlˆsPreis = 0
      End If
      If VkAdoRec!Preis < 0 And VkAdoRec!anzahl > 0 Then NextMulti = -Abs(NextMulti)
      
      vz = Sgn(NextMulti)
      If vz = 0 Then vz = 1
      'NextMulti = Abs(NextMulti)
      
      tvk# = 0#
      asatz = 0
      aep = 0#
      avp = 0#
      NNAEP = 0#
      Rabatt = False
      WillkAEP = False
      
      RezPfl = False
      nAM = False
      nApoAM = False
      nonRXAM = False
      OTC = False
      RXAM = False
      Arzneimittel = False
      wg = VkAdoRec!Warengruppe
      If wg > 9 Then wg = wg \ 10 'nur Hauptwarengruppe
      
      If IstEchtePZN(VkAdoRec!pzn) And PrgAction = VK_MONATSSTATISTIK Then
        SqlStr = "SELECT * FROM Lieferungen WHERE PZN=" + CStr(VkAdoRec!pzn) + " AND NNAEP > 0 ORDER BY Belegdatum DESC"
        LieferungenRec.Open SqlStr, Artikel.ActiveConn
        If Not LieferungenRec.EOF Then
          NNAEP = LieferungenRec!NNAEP
        End If
        LieferungenRec.Close
      
        SqlStr = "SELECT * FROM Artikel WHERE PZN=" + CStr(VkAdoRec!pzn)
        ArtikelRec2.Open SqlStr, Artikel.ActiveConn
        If (ArtikelRec2.EOF = False) Then
          asatz = 1
          tvk = dCheckNull(ArtikelRec2!VK)
          aep = dCheckNull(ArtikelRec2!Ek)
          kp = dCheckNull(ArtikelRec2!kp)
          
          avp = FNX(dCheckNull(ArtikelRec2!VK) / (1# + (CDbl(para.mwst(Val(sCheckNull(ArtikelRec2!mwst)))) / 100#)))
          If aep <= dCheckNull(ArtikelRec2!VK) / 4 Then aep = 0    'das ist zu willk¸rlich -> Taxepreise nehmen
        End If
        ArtikelRec2.Close
        
        SqlStr$ = "SELECT * FROM TAXE WHERE PZN = " + CStr(VkAdoRec!pzn)
        'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
        On Error Resume Next
        TaxeRec.Close
        Err.Clear
        On Error GoTo DefErr
        TaxeRec.Open SqlStr, taxeAdoDB.ActiveConn
        If (TaxeRec.EOF = False) Then
          If TaxeRec!Ek > 0# Then
            'NNEK muss < Taxe-EK sein und >= 30% vom Taxe-EK
            If NNAEP > TaxeRec!Ek / 100# Or NNAEP# < ((TaxeRec!Ek / 100#) / 100# * 30#) Then
              If aep > 0 Then
                NNAEP = aep
              Else
                NNAEP = TaxeRec!Ek / 100#
              End If
            End If
          End If
          tvk = TaxeRec!VK / 100#
          'wenn im Stamm kein EK
          If aep = 0 Then
            asatz = -1
            aep = TaxeRec!Ek / 100#
            If aep = 0 Then aep = FNX(tvk / 2 * 3)
            If kp = 0 Then kp = TaxeRec!FESTBETRAG / 100#
            If avp = 0 Then avp = FNX(tvk / (1# + (VkAdoRec!mwst / 100#)))
          End If
          If para.Land = "D" Then
            If InStr("0,2,3,4", CStr(TaxeRec!AbgabeBest)) = 0 Then
              RezPfl = True
              If VkAdoRec!PrivRezNr > 0 Then ANSGAnz = ANSGAnz + VkAdoRec!anzahl
              
            End If
            'If InStr("2,3", CStr(TaxeRec!Abgabebest)) > 0 Then nAM = True
            If TaxeRec!AbgabeBest = 2 Then nApoAM = True
            If TaxeRec!AbgabeBest = 3 Then nAM = True
            If InStr("3,8", CStr(TaxeRec!AbgabeBest)) = 0 Then Arzneimittel = True
          Else
            If InStr("SG S1 S5 P1 P5 ++ + ", TaxeRec!RezA) > 0 Then RezPfl = True
            If TaxeRec!Warengruppe > 3 Then
              nAM = True
            ElseIf TaxeRec!Warengruppe >= 1 And TaxeRec!Warengruppe <= 2 And RezPfl Then
              RXAM = True
            End If
          End If
          If Not RezPfl And Not nAM And Not nApoAM Then
            If para.Land = "D" Then
              nonRXAM = True
            Else
              If TaxeRec!Warengruppe >= 1 And TaxeRec!Warengruppe <= 2 Then
                nonRXAM = True
              Else
                nAM = True
              End If
            End If
          End If
        ElseIf aep > 0 Then
          If NNAEP > aep Or NNAEP# < (aep / 100# * 30#) Then
            NNAEP = aep
          End If
        End If    'If Not TaxeRec.NoMatch Then
        
        'alle mˆglichen Daten aus Verkaufsdatei holen. Nicht r¸ckwirkend, weil sich Werte nicht ‰ndern sollen
        If para.Land = "D" And DateValue(VkAdoRec!DATUM) >= DateValue("01.05.2013") Then
          RezPfl = False: nApoAM = False: nAM = False: Arzneimittel = False
          If InStr("0,2,3,4", CStr(VkAdoRec!AbgabeBest)) = 0 Then RezPfl = True
          If VkAdoRec!AbgabeBest = 2 Then nApoAM = True
          If VkAdoRec!AbgabeBest = 3 Then nAM = True
          If InStr("3,8", CStr(VkAdoRec!AbgabeBest)) = 0 Then Arzneimittel = True
          NNAEP = dCheckNull(VkAdoRec!nnek)
          If dCheckNull(VkAdoRec!EKStamm) > 0 Then
            aep = VkAdoRec!EKStamm
            asatz = 1
          Else
            aep = VkAdoRec!Ek
            asatz = -1
          End If
          kp = dCheckNull(VkAdoRec!fb)
          tvk = dCheckNull(VkAdoRec!VK)
          If aep = 0 Then aep = FNX(tvk / 2 * 3)
          'NNEK muss < Taxe-EK sein und >= 30% vom Taxe-EK
          If NNAEP > VkAdoRec!Ek / 100# Or NNAEP# < ((VkAdoRec!Ek / 100#) / 100# * 30#) Then
            If aep > 0 Then
              NNAEP = aep
            Else
              NNAEP = VkAdoRec!Ek / 100#
            End If
          End If
        End If
        If asatz > 0 Then
          If Val(sCheckNull(VkAdoRec!RezeptNr)) > 0 Then
            If aep = 0 Then
              RezEK = RezEK + FNX(Abs(Preis) * Abschlag * CDbl(NextMulti))
            Else
              RezEK = RezEK + aep * CDbl(NextMulti)
            End If
            RezKP = RezKP + (kp * CDbl(NextMulti))
          Else
            
            If para.Land = "D" Then
              If Arzneimittel Then
                If aep = 0 Then
                  BarAMEK = BarAMEK + FNX(Abs(Preis) / (1# + (VkAdoRec!mwst / 100#)) * Abschlag * CDbl(NextMulti))
                Else
                  BarAMEK = BarAMEK + aep * CDbl(NextMulti)
                End If
                BarAMVK = BarAMVK + avp * CDbl(NextMulti)
              Else
                If aep = 0 Then
                  BarnAMEK = BarnAMEK + FNX(Abs(Preis) / (1# + (VkAdoRec!mwst / 100#)) * Abschlag * CDbl(NextMulti))
                Else
                  BarnAMEK = BarnAMEK + aep * CDbl(NextMulti)
                End If
                BarnAMVK = BarnAMVK + avp * CDbl(NextMulti)
              End If
            Else
              If (wg >= 1 And wg <= 2) Then
                If aep = 0 Then
                  BarAMEK = BarAMEK + FNX(Abs(Preis) / (1# + (VkAdoRec!mwst / 100#)) * Abschlag * CDbl(NextMulti))
                Else
                  BarAMEK = BarAMEK + aep * CDbl(NextMulti)
                End If
                BarAMVK = BarAMVK + avp * CDbl(NextMulti)
              ElseIf (wg >= 3) Then
                If aep = 0 Then
                  BarnAMEK = BarnAMEK + FNX(Abs(Preis) / (1# + (VkAdoRec!mwst / 100#)) * Abschlag * CDbl(NextMulti))
                Else
                  BarnAMEK = BarnAMEK + aep * CDbl(NextMulti)
                End If
                BarnAMVK = BarnAMVK + avp * CDbl(NextMulti)
              End If
            End If
          End If
        End If
      End If      'If v.pzn <> "9999999" And PrgAction = VK_MONATSSTATISTIK Then
      ok = True
      If VkAdoRec!Typ = TXTTYP_FAKTURAZAHLUNG And (PrgAction = VK_TAGESLOSUNG Or PrgAction = VK_MONATSSTATISTIK) Then
        If Geraete(AktUser) And dCheckNull(VkAdoRec!Stornokunde) <> 1 Then
          FakturenErlˆs = FakturenErlˆs + VkAdoRec!VK
          KdFaktBezSumme = KdFaktBezSumme + VkAdoRec!VK
          FaktZeile = VkAdoRec!Text
          i = InStr(FaktZeile, "bezahlt")
          If i > 0 Then FaktZeile = Trim(Left(FaktZeile, i - 1))
          FaktZeile = FaktZeile + Chr(vbKeyTab)
          If PrgAction = VK_TAGESLOSUNG Then
            FaktZeile = "Kunde " + Format(VkAdoRec!KundenNr) + ", " + FaktZeile
          ElseIf PrgAction = VK_MONATSSTATISTIK Then
            FaktZeile = "Kunde " + Format(VkAdoRec!KundenNr) + Chr(vbKeyTab) + FaktZeile
          End If
          FaktZeile = FaktZeile + Format(VkAdoRec!VK, "0.00")
          If PrgAction = VK_TAGESLOSUNG Then
'            frmTLosung.flxFakturen.AddItem FaktZeile
          ElseIf PrgAction = VK_MONATSSTATISTIK Then
            FaktZeile = Format(VkAdoRec!DATUM, "dd.mm.yy") + Chr(vbKeyTab) + FaktZeile
'            frmMonStat.flxFakturen.AddItem FaktZeile
'            frmMonStat.flxFakturen.Tag = "1"
          End If
        End If
      End If
      'Wenn LS gerechnet werden, dÅrfen Lieferscheinzeilen nicht gerechnet werden!
      If (LSAuch = 1 And (VkAdoRec!Typ = TXTTYP_LIEFERUNG Or VkAdoRec!Typ = TXTTYP_ZAHLUNG)) Then ok = False
      LSGilt = False
      
      If (PrgAction = VK_TAGESLOSUNG Or PrgAction = VK_MONATSSTATISTIK) And ok Then
        If Geraete(AktUser) = False Then
          ok = False
          KdGer‰tOk = False
        End If
      End If
      'Fehler Flx÷ Aug. 2012: bei Rezepturen im Rez blieb sehr selten aber doch "laut Taxierung" mit WG=40 stehen und wurde f‰lschlich berechnet -> Pflaster
      If para.Land = "A" And DateValue(VkAdoRec!DATUM) > DateValue("09.09.2012") And Not IstEchtePZN(VkAdoRec!pzn) And VkAdoRec!Warengruppe = 40 Then
        If Val(VkAdoRec!RezeptNr) = 0 And VkAdoRec!RezeptArt <> REZEPTART_KASSE And VkAdoRec!RezeptArt <> REZEPTART_ZUZAFREI Then
        Else
          ok = False
        End If
      End If
      
      If ok Then
        ret% = True
        If IstEchtePZN(VkAdoRec!pzn) And PrgAction = VK_MONATSSTATISTIK Then
          If Not BesorgerAbholung Then
            Packungen(P_GES) = Packungen(P_GES) + VkAdoRec!anzahl
          End If
        End If
        If PrgAction = VK_TAGESLOSUNG And para.Land = "D" And IstEchtePZN(VkAdoRec!pzn) And Not BesorgerAbholung And Val(VkAdoRec!RezeptNr) > 0 Then
        
          If (VkAdoRec!RezeptArt = REZEPTART_BTM_ZUZAFREI Or VkAdoRec!RezeptArt = REZEPTART_SPRECHSTUNDENBEDARF Or VkAdoRec!RezeptArt = REZEPTART_ZUZAFREI) _
          Or (VkAdoRec!Zuzahlung >= ZUZA_MIN And (VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_KASSE)) Then
            If InStr("1,5,6", CStr(VkAdoRec!AbgabeBest)) > 0 Then RXAM = True
            
            If InStr("0,4", CStr(VkAdoRec!AbgabeBest)) > 0 Then OTC = True
            
            If RXAM Then
              Call DebugFile("RX  " + Format(VkAdoRec!DATUM, "dd.mm.yy hh:nn") + " " + uFormat(VkAdoRec!anzahl, "###") + " " + VkAdoRec!Text)
              Packungen(P_RXAMmitLS) = Packungen(P_RXAMmitLS) + VkAdoRec!anzahl
              If VkAdoRec!MarkierungsKZ <> "F" Then
                Packungen(P_RXAMohneLS) = Packungen(P_RXAMohneLS) + VkAdoRec!anzahl
              End If
            ElseIf OTC Then
              Call DebugFile("OTC " + Format(VkAdoRec!DATUM, "dd.mm.yy hh:nn") + " " + uFormat(VkAdoRec!anzahl, "###") + " " + VkAdoRec!Text)
              Packungen(P_OTCaufRezmitLS) = Packungen(P_OTCaufRezmitLS) + VkAdoRec!anzahl
              If VkAdoRec!MarkierungsKZ <> "F" Then
                Packungen(P_OTCaufRezohneLS) = Packungen(P_OTCaufRezohneLS) + VkAdoRec!anzahl
              End If
            End If
          End If
        End If
        If InStr(" +", VkAdoRec!MarkierungsKZ) > 0 Or (LSAuch > 0 And VkAdoRec!MarkierungsKZ = "F") Then
          LSGilt = True
          GiltNicht = False
        End If
        If asatz <> 0 And Not BesorgerAbholung Then
          If RezPfl Then
            Packungen(P_REZPFLAM) = Packungen(P_REZPFLAM) + VkAdoRec!anzahl
          ElseIf nAM Then
            Packungen(P_NAM) = Packungen(P_NAM) + VkAdoRec!anzahl
          ElseIf nApoAM Then
            Packungen(P_NAPOAM) = Packungen(P_NAPOAM) + VkAdoRec!anzahl
          Else    '0,4,7,8
            Packungen(P_NONRXAM) = Packungen(P_NONRXAM) + VkAdoRec!anzahl
          End If  'If RezPfl then
        End If
        
        '* Artikel auf Rezept
        If Val(Rez) > 0 Then
          RezKunde = True
          raus = False
          If para.Land = "D" Then
            ReDim Preserve RezArtikel(UBound(RezArtikel) + 1)
            RezArtikel(UBound(RezArtikel)) = PznString(VkAdoRec!pzn) + Trim(VkAdoRec!Text) + " " + Trim(VkAdoRec!menge) + " " + Trim(VkAdoRec!einheit) + CStr(VkAdoRec!Id)
          End If
           
           'das sollte auﬂer im Fehlerfall in D jetzt echt nicht mehr geben!
'          If IstEchtePZN(VkAdoRec!PZN) And VkAdoRec!Zuzahlung = 0 And VkAdoRec!Mehrkosten = 0 And para.Land = "D" Then
'            SuchSatz = VkAdoRec!Id: SuchText = RTrim(VkAdoRec!Text)
'            'Suche, ob Artikel rausgefallen ist:
'            'zuerst weiterlesen bis zum Rezeptende
'            Do While Not VkAdoRec!RezeptEnde
'              vk1.MoveNext
'              If vk1.EOF Then vk1.MoveLast: Exit Do
'            Loop
'            'jetzt im Barverkauf suchen nach <Artikel>
'            Do While Not VkAdoRec!Kundenende And (Not raus)
'              vk1.MoveNext
'              If vk1.EOF Then Exit Do
'              If Val(sCheckNull(VkAdoRec!RezeptNr)) = 0 And Not (IstEchtePZN(VkAdoRec!PZN)) And Left(VkAdoRec!Text, 1) = "<" Then
'                If Mid(VkAdoRec!Text, 2, Len(SuchText)) = SuchText Then
'                  raus = True
'                  Preis = Abs(VkAdoRec!Preis)
'                  Exit Do
'                End If
'              End If
'              'hier ist Kunde aus oder neues Rezept fÑngt an - Abbruch
'              If VkAdoRec!RezeptEnde Or VkAdoRec!Kundenende Then Exit Do
'            Loop
'            vk1.Bookmark = bmk
'          End If
          geb = GebAnz
          
          If (IstEchtePZN(VkAdoRec!pzn) Or InStr("KON/A B/ABH/EVI", UCase(Left(VkAdoRec!Text, 3))) = 0) And InStr(UCase(VkAdoRec!Rezeptzeichen), "A") = 0 Then
            GebAnz = GebAnz + NextMulti
          End If
          GebPlus = GebAnz - geb
          GebAnz = geb
          If para.Land = "D" And Not BesorgerAbholung Then     'echte Anzahl zuzahlungen: nur zuzapflichtige Rezepte und keine zuzafreien Artikel. LS egal
            If VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_IVF Or VkAdoRec!RezeptArt = REZEPTART_KASSE Then
              If VkAdoRec!Zuzahlung <> 0 Then AnzZuza = AnzZuza + VkAdoRec!anzahl
            End If
          End If
          
          If LSGilt Then
            GebAnz = GebAnz + GebPlus
            
          End If
          If Not raus Then
            If LSGilt Then
              'If VkAdoRec!AbholNr > 0 And VkAdoRec!Bestellung And VkAdoRec!Abholid <> 0 Then       '1.0.73
              JetztZahlen = True
              BestellungGfundn = False
              If VkAdoRec!AbholNr > 0 And VkAdoRec!Bestellung And VkAdoRec!AbholID = 0 Then
                SQL = "SELECT Datum, RezeptArt, Aconto FROM Verkauf WHERE RezeptNr='" + VkAdoRec!RezeptNr + "' AND PZN=" + CStr(VkAdoRec!pzn) + " AND AbholNr=" + CStr(VkAdoRec!AbholNr)
                SQL = SQL + " AND AbholID>0 ORDER BY Datum"
                Call SQLSelect(vktmp, VkAdoDB.ActiveConn, SQL)
                If Not vktmp.EOF Then
                  vktmp.MoveLast
                  BestellungGfundn = True
                  If vktmp!RezeptArt <> REZEPTART_BTM_ZUZAFREI And vktmp!RezeptArt <> REZEPTART_ZUZAFREI And vktmp!RezeptArt <> REZEPTART_SPRECHSTUNDENBEDARF Then
                    If FNX(vktmp!Aconto) = 0 Then JetztZahlen = False
                  End If
                End If
                vktmp.Close
                
                If Not BestellungGfundn Then
                  'ev. Alternativaritkel -> irgendeinen Artikel der bestellung suchen und schauen, ob dort gleich oder sp‰ter zu zahlen war
                  SQL = "SELECT Datum, RezeptArt, Aconto FROM Verkauf WHERE RezeptNr='" + VkAdoRec!RezeptNr + "' AND AbholNr=" + CStr(VkAdoRec!AbholNr)
                  SQL = SQL + " AND AbholID>0 ORDER BY Datum"
                  Call SQLSelect(vktmp, VkAdoDB.ActiveConn, SQL)
                  If Not vktmp.EOF Then
                    vktmp.MoveLast
                    BestellungGfundn = True
                    If vktmp!RezeptArt <> REZEPTART_BTM_ZUZAFREI And vktmp!RezeptArt <> REZEPTART_ZUZAFREI And vktmp!RezeptArt <> REZEPTART_SPRECHSTUNDENBEDARF Then
                      If FNX(vktmp!Aconto) = 0 Then JetztZahlen = False
                    End If
                  End If
                  vktmp.Close
                End If
              End If
              
              If VkAdoRec!AbholNr > 0 And VkAdoRec!Bestellung Then
                If VkAdoRec!AbholID = 0 Then      'Bestellung aber nach Wiederaufruf --> Aconto und Restzahlung sind leer
                  If JetztZahlen Then
                    If (VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_IVF Or VkAdoRec!RezeptArt = REZEPTART_KASSE) And InStr(UCase(VkAdoRec!Rezeptzeichen), "A") = 0 Then
                      If ZuzaGesFeldda Then
                        If dCheckNull(VkAdoRec!ZuzaGes) > 0 Then
                          GebBetrag = GebBetrag + VkAdoRec!ZuzaGes * Sgn(VkAdoRec!anzahl)
                        Else
                          GebBetrag = GebBetrag + (VkAdoRec!Zuzahlung) * VkAdoRec!anzahl
                        End If
                      Else
                        GebBetrag = GebBetrag + (VkAdoRec!Zuzahlung) * VkAdoRec!anzahl
                      End If
                    End If
                    If Not VkAdoRec!MehrkostenVerzichtKZ And VkAdoRec!RezeptArt <> REZEPTART_SPRECHSTUNDENBEDARF Then
                      GebBetrag = GebBetrag + (VkAdoRec!Mehrkosten * VkAdoRec!anzahl)
                    End If
                  End If
                Else
                  'Fehler in ÷: Besorger auf gebfreiem Rez wurde Geb¸hr berechnet. Begrenzt bis 16.7.12 falsch lassen ... '1.1.58
                  If para.Land = "D" Or DateValue(VkAdoRec!DATUM) <= DateValue("16.07.2012") Or ((VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_IVF Or VkAdoRec!RezeptArt = REZEPTART_KASSE) And InStr(UCase(VkAdoRec!Rezeptzeichen), "A") = 0) Then
                    GebBetrag = GebBetrag + Sgn(VkAdoRec!anzahl) * VkAdoRec!Aconto
                  End If
                End If
              ElseIf Not IstEchtePZN(VkAdoRec!pzn) And Left(VkAdoRec!Text, 10) = "OFFENE GEB" Then
                GebBetrag = GebBetrag + (VkAdoRec!Preis * VkAdoRec!anzahl)
              ElseIf BesorgerAbholung Then
                'Unterscheidung wegen Artikel mit kleiner Zuza und hohem Multi (Rundungsdifferenz)
                'bringt aber Fehler, wenn z.B. Austauschartikel mit anderer Zuza reinf‰llt
                If dCheckNull(VkAdoRec!Restzahlung) > 0 And VkAdoRec!Preis > 0 And NextMulti <> 1 Then
                  GebBetrag = GebBetrag + VkAdoRec!Restzahlung
                Else
                  GebBetrag = GebBetrag + (Abs(VkAdoRec!Preis) * NextMulti)
                End If
              Else
                If (VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_IVF Or VkAdoRec!RezeptArt = REZEPTART_KASSE) And InStr(UCase(VkAdoRec!Rezeptzeichen), "A") = 0 Then
                  If ZuzaGesFeldda Then
                    If dCheckNull(VkAdoRec!ZuzaGes) > 0 Then
                      GebBetrag = GebBetrag + VkAdoRec!ZuzaGes * Sgn(VkAdoRec!anzahl)
                    Else
                      GebBetrag = GebBetrag + (VkAdoRec!Zuzahlung) * VkAdoRec!anzahl
                    End If
                  Else
                    GebBetrag = GebBetrag + (VkAdoRec!Zuzahlung) * VkAdoRec!anzahl
                  End If
                End If
                If Not VkAdoRec!MehrkostenVerzichtKZ And VkAdoRec!RezeptArt <> REZEPTART_SPRECHSTUNDENBEDARF Then
                  GebBetrag = GebBetrag + (VkAdoRec!Mehrkosten * VkAdoRec!anzahl)
                End If
              End If
            End If
            If PrgAction = VK_MONATSSTATISTIK Then
              If (VkAdoRec!AbholNr = 0 Or VkAdoRec!Bestellung) Then
                If asatz <> 0 Then
                  If Abs(Preis) > tvk * 2# And tvk > 0# Then
                    ErlˆsPreis = tvk
                  ElseIf tvk = 0# And Abs(Preis) > 100000# Then
                    ErlˆsPreis = 0#
                  End If
                  If para.Land = "A" Then
                    ERez = ERez + FNX((Preis * CDbl(NextMulti)) * (1# - Nachlass# / 100#))
                    ERezAbrechnung = ERezAbrechnung + FNX((Preis * CDbl(NextMulti)) * (1# - Nachlass# / 100#))
                    If aep = 0 Then
                      aep = FNX(Abs(Preis) * Abschlag)
                      WillkAEP = 0
                    End If
                    RezErtrag = RezErtrag + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - aep) * CDbl(NextMulti))
                    If WillkAEP Then WillkAEPErtrag = WillkAEPErtrag + Sgn(Preis) * FNX((Abs(Preis) - aep) * CDbl(NextMulti))
                    If RezPfl Then
                      cErtrag(E_REZPFLAM) = cErtrag(E_REZPFLAM) + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - aep) * CDbl(NextMulti))
                      cUmsatz(U_REZPFLAM) = cUmsatz(U_REZPFLAM) + Sgn(Preis) * Abs(Preis * CDbl(NextMulti))
                      nUmsatz(nU_REZPFLAM) = nUmsatz(nU_REZPFLAM) + Sgn(Preis) * FNX(Abs(Preis / (1# + (VkAdoRec!mwst / 100#))) * CDbl(NextMulti))
                      cSpanne(U_REZPFLAM) = cSpanne(U_REZPFLAM) + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - NNAEP) * CDbl(NextMulti))
                    ElseIf nonRXAM Then
                      cErtrag(E_NONRXAM) = cErtrag(E_NONRXAM) + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - aep) * CDbl(NextMulti))
                      cUmsatz(U_NONRXAM) = cUmsatz(U_NONRXAM) + Sgn(Preis) * Abs(Preis * CDbl(NextMulti))
                      nUmsatz(nU_NONRXAM) = nUmsatz(nU_NONRXAM) + Sgn(Preis) * FNX(Abs(Preis / (1# + (VkAdoRec!mwst / 100#))) * CDbl(NextMulti))
                      cSpanne(U_NONRXAM) = cSpanne(U_NONRXAM) + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - NNAEP) * CDbl(NextMulti))
                    ElseIf nAM Then
                      cErtrag(E_NAM) = cErtrag(E_NAM) + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - aep) * CDbl(NextMulti))
                      cUmsatz(U_NAM) = cUmsatz(U_NAM) + Sgn(Preis) * Abs(Preis * CDbl(NextMulti))
                      nUmsatz(nU_NAM) = nUmsatz(nU_NAM) + Sgn(Preis) * FNX(Abs(Preis / (1# + (VkAdoRec!mwst / 100#))) * CDbl(NextMulti))
                      cSpanne(U_NAM) = cSpanne(U_NAM) + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - NNAEP) * CDbl(NextMulti))
                    Else
                      cErtrag(E_NAPOAM) = cErtrag(E_NAPOAM) + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - aep) * CDbl(NextMulti))
                      cUmsatz(U_NAPOAM) = cUmsatz(U_NAPOAM) + Sgn(Preis) * Abs(Preis * CDbl(NextMulti))
                      nUmsatz(nU_NAPOAM) = nUmsatz(nU_NAPOAM) + Sgn(Preis) * FNX(Abs(Preis / (1# + (VkAdoRec!mwst / 100#))) * CDbl(NextMulti))
                      cSpanne(U_NAPOAM) = cSpanne(U_NAPOAM) + Sgn(Preis) * FNX((Abs(Preis) * (1# - Nachlass# / 100#) - NNAEP) * CDbl(NextMulti))
                    End If
                    If VkAdoRec!MwStCode = 1 Then
                        'KP in ÷ ist schon ohn Ust
                      Umw1 = Umw1 + Sgn(Preis) * FNX(Abs(Preis) * CDbl(NextMulti))
                    Else
                      Umw2 = Umw2 + Sgn(Preis) * FNX(Abs(Preis) * CDbl(NextMulti))
                      If Abs(Preis) * CDbl(NextMulti) <> 0 Then
                        Ums20Zeile = Format(VkAdoRec!DATUM, "dd.mm.yy ") + Format(VkAdoRec!DATUM, "hh:nn") + Chr(vbKeyTab)
                        Ums20Zeile = Ums20Zeile + CStr(NextMulti) + Chr(vbKeyTab)
                        Ums20Zeile = Ums20Zeile + Trim(VkAdoRec!Text) + " " + Trim(VkAdoRec!menge) + " " + Trim(VkAdoRec!einheit) + Chr(vbKeyTab)
                        Ums20Zeile = Ums20Zeile + Format(Sgn(Preis) * FNX(Abs(Preis) * CDbl(NextMulti)), "##,###,##0.00")
'                        frmMonStat.flxUms20.AddItem Ums20Zeile
                      End If
                    End If
                  Else
                    
                    If VkAdoRec!AbholNr > 0 And VkAdoRec!Bestellung And VkAdoRec!Aconto = 0 And VkAdoRec!Preis = 0 And VkAdoRec!VK > 0 Then
                      ERez = ERez + FNX((VkAdoRec!VK * CDbl(NextMulti)) / (1# + (VkAdoRec!mwst / 100#)))
                      ERezAbrechnung = ERezAbrechnung + FNX((VkAdoRec!VK * CDbl(NextMulti)) / (1# + (VkAdoRec!mwst / 100#)))
                    Else
                      ERez = ERez + FNX((Preis * CDbl(NextMulti)) / (1# + (VkAdoRec!mwst / 100#)))
                      If VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_IVF Or VkAdoRec!RezeptArt = REZEPTART_KASSE Then
                        If (Preis - VkAdoRec!Zuzahlung) > 0 Then
                          ERezAbrechnung = ERezAbrechnung + FNX((Preis * CDbl(NextMulti)) / (1# + (VkAdoRec!mwst / 100#)))
                        End If
                      Else
                        ERezAbrechnung = ERezAbrechnung + FNX((Preis * CDbl(NextMulti)) / (1# + (VkAdoRec!mwst / 100#)))
                      End If
                    End If
                    If aep = 0 Then
                      WillkAEP = True
                      aep = FNX((Abs(Preis) / (1# + (VkAdoRec!mwst / 100#))) * Abschlag)
                    End If
                    If RezPfl Then
                      '2 Euro Kassenrabatt abziehen
                      RezErtrag = RezErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep - 2) * CDbl(NextMulti))
                      
                      If WillkAEP Then WillkAEPErtrag = WillkAEPErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep - 2) * CDbl(NextMulti))
                      cErtrag(E_REZPFLAM) = cErtrag(E_REZPFLAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep - 2) * CDbl(NextMulti))
                      cUmsatz(U_REZPFLAM) = cUmsatz(U_REZPFLAM) + FNX(Abs(ErlˆsPreis * CDbl(NextMulti)))
                      nUmsatz(nU_REZPFLAM) = nUmsatz(nU_REZPFLAM) + FNX(Abs(ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)))
                      cSpanne(U_REZPFLAM) = cSpanne(U_REZPFLAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP - 2) * CDbl(NextMulti))
                    Else
                      '5% vom AVP abziehen
                      RezErtrag = RezErtrag + FNX((((Abs(ErlˆsPreis) * 0.95) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
  
                      If WillkAEP Then WillkAEPErtrag = WillkAEPErtrag + FNX((((Abs(ErlˆsPreis) * 0.95) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                      If nonRXAM Then
                        cErtrag(E_NONRXAM) = cErtrag(E_NONRXAM) + FNX((((Abs(ErlˆsPreis) * 0.95) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                        cUmsatz(U_NONRXAM) = cUmsatz(U_NONRXAM) + ErlˆsPreis * CDbl(NextMulti)
                        nUmsatz(nU_NONRXAM) = nUmsatz(nU_NONRXAM) + FNX(ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti))
                        cSpanne(U_NONRXAM) = cSpanne(U_NONRXAM) + FNX((((Abs(ErlˆsPreis) * 0.95) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                      ElseIf nAM Then
                        cErtrag(E_NAM) = cErtrag(E_NAM) + FNX((((Abs(ErlˆsPreis) * 0.95) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                        cUmsatz(U_NAM) = cUmsatz(U_NAM) + ErlˆsPreis * CDbl(NextMulti)
                        nUmsatz(nU_NAM) = nUmsatz(nU_NAM) + FNX(ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti))
                        cSpanne(U_NAM) = cSpanne(U_NAM) + FNX((((Abs(ErlˆsPreis) * 0.95) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                      Else
                        cErtrag(E_NAPOAM) = cErtrag(E_NAPOAM) + FNX((((Abs(ErlˆsPreis) * 0.95) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                        cUmsatz(U_NAPOAM) = cUmsatz(U_NAPOAM) + ErlˆsPreis * CDbl(NextMulti)
                        nUmsatz(nU_NAPOAM) = nUmsatz(nU_NAPOAM) + FNX(ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti))
                        cSpanne(U_NAPOAM) = cSpanne(U_NAPOAM) + FNX((((Abs(ErlˆsPreis) * 0.95) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                      End If
                    End If
                  End If
                  
                  ERez = FNX(ERez)
                  ERezAbrechnung = FNX(ERezAbrechnung)
                  cUmsatz(U_REZ) = cUmsatz(U_REZ) + ErlˆsPreis * CDbl(NextMulti)
                  NettoUmsatz = NettoUmsatz + FNX(Abs(ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#))) * CDbl(NextMulti))
                  nUmsatz(nU_REZ) = nUmsatz(nU_REZ) + FNX(Abs(ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#))) * CDbl(NextMulti))
                  
                Else      'If asatz <> 0 Then
                  If Not IstEchtePZN(VkAdoRec!pzn) And (Left(VkAdoRec!Text, 17) = "u n t a x i e r t" Or Left(VkAdoRec!Text, 6) = "a b z ") Then
                    NettoUmsatz = NettoUmsatz + FNX((ErlˆsPreis * CDbl(NextMulti)) / (1# + (CDbl(para.mwst(2)) / 100#)))
                    If para.Land = "A" Then
                      Umw1 = Umw1 + FNX((Preis * CDbl(NextMulti)))
                      'in ÷ Kontrollstop nicht rechnen
                    Else
                      ERez = ERez + FNX((ErlˆsPreis * CDbl(NextMulti)) / (1# + (CDbl(para.mwst(2)) / 100#)))
                      If VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_IVF Or VkAdoRec!RezeptArt = REZEPTART_KASSE Then
                        If (ErlˆsPreis - VkAdoRec!Zuzahlung) > 0 Then
                          ERezAbrechnung = ERezAbrechnung + FNX((ErlˆsPreis * CDbl(NextMulti)) / (1# + (CDbl(para.mwst(2)) / 100#)))
                        End If
                      Else
                        ERezAbrechnung = ERezAbrechnung + FNX((ErlˆsPreis * CDbl(NextMulti)) / (1# + (CDbl(para.mwst(2)) / 100#)))
                      End If
                      
                      cUmsatz(U_REZ) = cUmsatz(U_REZ) + ErlˆsPreis * CDbl(NextMulti)
                      If (VkAdoRec!RezeptArt = REZEPTART_BTM Or VkAdoRec!RezeptArt = REZEPTART_IVF Or VkAdoRec!RezeptArt = REZEPTART_KASSE) And InStr(UCase(VkAdoRec!Rezeptzeichen), "A") = 0 Then
                        If ZuzaGesFeldda Then
                          If dCheckNull(VkAdoRec!ZuzaGes) > 0 Then
                            RezErtrag = RezErtrag + VkAdoRec!ZuzaGes + (VkAdoRec!Mehrkosten * VkAdoRec!anzahl)
                          Else
                            RezErtrag = RezErtrag + (VkAdoRec!Zuzahlung + VkAdoRec!Mehrkosten) * VkAdoRec!anzahl
                          End If
                        Else
                          RezErtrag = RezErtrag + (VkAdoRec!Zuzahlung + VkAdoRec!Mehrkosten) * VkAdoRec!anzahl
                        End If
                      Else
                        RezErtrag = RezErtrag + (VkAdoRec!Mehrkosten * VkAdoRec!anzahl)
                        
                      End If
                      nUmsatz(nU_REZ) = nUmsatz(nU_REZ) + FNX(Abs(ErlˆsPreis / (1# + (CDbl(para.mwst(2)) / 100#))) * CDbl(NextMulti))
                    End If
                    If Left(VkAdoRec!Text, 17) = "u n t a x i e r t" Then
                      AnzKontroll = AnzKontroll + 1
                    Else
                      AnzKontroll = AnzKontroll - 1
                    End If
                  Else
                    'Preiseingabe???
                    nUmsatz(nU_REZ) = nUmsatz(nU_REZ) + FNX(Abs(ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#))) * CDbl(NextMulti))
                    If para.Land = "A" Then
                      If VkAdoRec!MwStCode = 1 Then
                        Umw1 = Umw1 + FNX((Preis * CDbl(NextMulti)))
                      Else
                        Umw2 = Umw2 + FNX((Preis * CDbl(NextMulti)))
                        If Preis * CDbl(NextMulti) <> 0 Then
                          Ums20Zeile = Format(VkAdoRec!DATUM, "dd.mm.yy ") + Format(VkAdoRec!DATUM, "hh:nn") + Chr(vbKeyTab)
                          Ums20Zeile = Ums20Zeile + CStr(NextMulti) + Chr(vbKeyTab)
                          Ums20Zeile = Ums20Zeile + Trim(VkAdoRec!Text) + " " + Trim(VkAdoRec!menge) + " " + Trim(VkAdoRec!einheit) + Chr(vbKeyTab)
                          Ums20Zeile = Ums20Zeile + Format(FNX((Preis * CDbl(NextMulti))), "##,###,##0.00")
'                          frmMonStat.flxUms20.AddItem Ums20Zeile
                        End If
                      End If
                    End If
                  End If
                End If
              End If
            End If
          Else    'If Not raus then
            'Artikel aus Rez. gefallen
            If para.Land = "D" And PrgAction = VK_MONATSSTATISTIK Then
              If (VkAdoRec!AbholNr = 0 Or VkAdoRec!Bestellung) Then
                ERez = ERez + FNX((ErlˆsPreis * CDbl(NextMulti)) / (1# + (VkAdoRec!mwst / 100#)))
                cUmsatz(U_REZ) = cUmsatz(U_REZ) + ErlˆsPreis * CDbl(NextMulti)
                NettoUmsatz = NettoUmsatz + ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)
                nUmsatz(nU_REZ) = nUmsatz(nU_REZ) + FNX(Abs(ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#))) * CDbl(NextMulti))
                If aep = 0 Then
                  WillkAEP = True
                  aep = FNX((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) * Abschlag)
                End If
                RezErtrag = RezErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                If WillkAEP Then WillkAEPErtrag = WillkAEPErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                If RezPfl Then
                  cErtrag(E_REZPFLAM) = cErtrag(E_REZPFLAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                  cUmsatz(U_REZPFLAM) = cUmsatz(U_REZPFLAM) + ErlˆsPreis * CDbl(NextMulti)
                  nUmsatz(nU_REZPFLAM) = nUmsatz(nU_REZPFLAM) + ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)
                  cSpanne(U_REZPFLAM) = cSpanne(U_REZPFLAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                ElseIf nonRXAM Then
                  cErtrag(E_NONRXAM) = cErtrag(E_NONRXAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                  cUmsatz(U_NONRXAM) = cUmsatz(U_NONRXAM) + ErlˆsPreis * CDbl(NextMulti)
                  nUmsatz(nU_NONRXAM) = nUmsatz(nU_NONRXAM) + ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)
                  cSpanne(U_NONRXAM) = cSpanne(U_NONRXAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                ElseIf nAM Then
                  cErtrag(E_NAM) = cErtrag(E_NAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                  cUmsatz(U_NAM) = cUmsatz(U_NAM) + ErlˆsPreis * CDbl(NextMulti)
                  nUmsatz(nU_NAM) = nUmsatz(nU_NAM) + ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)
                  cSpanne(U_NAM) = cSpanne(U_NAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                Else
                  cErtrag(E_NAPOAM) = cErtrag(E_NAPOAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                  cUmsatz(U_NAPOAM) = cUmsatz(U_NAPOAM) + ErlˆsPreis * CDbl(NextMulti)
                  nUmsatz(nU_NAPOAM) = nUmsatz(nU_NAPOAM) + ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)
                  cSpanne(U_NAPOAM) = cSpanne(U_NAPOAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                End If
              End If
            End If
          End If
          If IstEchtePZN(VkAdoRec!pzn) And PrgAction = VK_MONATSSTATISTIK And (VkAdoRec!AbholNr = 0 Or VkAdoRec!Bestellung) Then
            Packungen(P_REZ) = Packungen(P_REZ) + VkAdoRec!anzahl
          End If
          PrivRezNr = 0
        
        Else      'If Val(Rez) = 0 Then
          dazu = Preis * CDbl(NextMulti)
          If aep = 0 Then
            aep = FNX((Abs(Preis) / (1# + (VkAdoRec!mwst / 100#))) * Abschlag)
            WillkAEP = True
          End If
          
          If para.Land = "A" And VkAdoRec!RezRausKZ <> 0 Then      'aus Rez. gefallen
'            If IstEchtePZN(VkAdoRec!pzn) And PrgAction = VK_MONATSSTATISTIK Then
'              If Sgn(Preis) = 0 Then
'                Packungen(P_REZ) = Packungen(P_REZ) + Abs(NextMulti)
'              Else
'                Packungen(P_REZ) = Packungen(P_REZ) + Sgn(Preis) * Abs(NextMulti)
'              End If
'            End If
'            If (PrgAction = VK_MONATSSTATISTIK) Or LSGilt Then
'              If Abs(Preis) = RezGeb÷(VkAdoRec!DATUM) Then
'                RezRausGeb = RezRausGeb + dazu
'              Else
'                RezRausVK = RezRausVK + dazu
'              End If
'              If VkAdoRec!MwStCode = 1 Then
'                WGSumme(IND_MWREZRAUS1) = WGSumme(IND_MWREZRAUS1) + dazu
'              Else
'                WGSumme(IND_MWREZRAUS2) = WGSumme(IND_MWREZRAUS2) + dazu
'              End If
'            End If
'
'            NettoPreis = FNX(Preis / (1# + (CDbl(VkAdoRec!mwst) / 100#)))
'            cUmsatz(U_REZ) = cUmsatz(U_REZ) + (NettoPreis * CDbl(NextMulti))  'Rezeptumsatz ist haupts‰chlich KP, also ohne MwSt
'            NettoUmsatz = NettoUmsatz + Sgn(Preis) * Abs(Preis / (1# + (CDbl(VkAdoRec!mwst) / 100#)) * CDbl(NextMulti))
'            nUmsatz(nU_REZ) = nUmsatz(nU_REZ) + Sgn(Preis) * FNX(Abs(Preis / (1# + (CDbl(VkAdoRec!mwst) / 100#))) * CDbl(NextMulti))
'            If VkAdoRec!MwStCode = 1 Then
'              Umw1 = Umw1 + Sgn(Preis) * FNX(Abs(Preis / (1# + (CDbl(VkAdoRec!mwst) / 100#))) * CDbl(NextMulti))
'            Else
'              Umw2 = Umw2 + Sgn(Preis) * FNX(Abs(Preis / (1# + (CDbl(VkAdoRec!mwst) / 100#))) * CDbl(NextMulti))
'              If Sgn(Preis) * FNX(Abs(Preis / (1# + (CDbl(VkAdoRec!mwst) / 100#))) * CDbl(NextMulti)) <> 0 Then
'                Ums20Zeile = Format(VkAdoRec!DATUM, "dd.mm.yy ") + Format(VkAdoRec!DATUM, "hh:nn") + Chr(vbKeyTab)
'                Ums20Zeile = Ums20Zeile + CStr(NextMulti) + Chr(vbKeyTab)
'                Ums20Zeile = Ums20Zeile + Trim(VkAdoRec!Text) + " " + Trim(VkAdoRec!menge) + " " + Trim(VkAdoRec!einheit) + Chr(vbKeyTab)
'                Ums20Zeile = Ums20Zeile + Format(Sgn(Preis) * FNX(Abs(Preis / (1# + (CDbl(VkAdoRec!mwst) / 100#))) * CDbl(NextMulti)), "##,###,##0.00")
''                frmMonStat.flxUms20.AddItem Ums20Zeile
'              End If
'
'            End If
'            If LSGilt Then
'              If para.Land = "A" And VkAdoRec!RezRausKZ <> 0 Then      'aus Rez. gefallen
'              Else
'                GebBetSum = GebBetSum + dazu
'              End If
'            End If
'            ERez = ERez + (NettoPreis * CDbl(NextMulti))
'            RezErtrag = RezErtrag + Sgn(Preis) * FNX((Abs(NettoPreis) - aep) * CDbl(NextMulti))
'            If WillkAEP Then WillkAEPErtrag = WillkAEPErtrag + Sgn(Preis) * FNX((Abs(NettoPreis) - aep) * CDbl(NextMulti))
'            If RezPfl Then
'              cErtrag(E_REZPFLAM) = cErtrag(E_REZPFLAM) + Sgn(Preis) * FNX((Abs(NettoPreis) - aep) * CDbl(NextMulti))
'              cUmsatz(U_REZPFLAM) = cUmsatz(U_REZPFLAM) + Sgn(Preis) * Abs(Preis * CDbl(NextMulti))
'              nUmsatz(nU_REZPFLAM) = nUmsatz(nU_REZPFLAM) + Sgn(Preis) * Abs(NettoPreis * CDbl(NextMulti))
'              cSpanne(U_REZPFLAM) = cSpanne(U_REZPFLAM) + Sgn(Preis) * FNX((Abs(NettoPreis) - NNAEP) * CDbl(NextMulti))
'            ElseIf nonRXAM Then
'              cErtrag(E_NONRXAM) = cErtrag(E_NONRXAM) + Sgn(Preis) * FNX((Abs(NettoPreis) - aep) * CDbl(NextMulti))
'              cUmsatz(U_NONRXAM) = cUmsatz(U_NONRXAM) + Sgn(Preis) * Abs(Preis * CDbl(NextMulti))
'              nUmsatz(nU_NONRXAM) = nUmsatz(nU_NONRXAM) + Sgn(Preis) * Abs(NettoPreis * CDbl(NextMulti))
'              cSpanne(U_NONRXAM) = cSpanne(U_NONRXAM) + Sgn(Preis) * FNX((Abs(NettoPreis) - NNAEP) * CDbl(NextMulti))
'            ElseIf nAM Then
'              cErtrag(E_NAM) = cErtrag(E_NAM) + Sgn(Preis) * FNX((Abs(NettoPreis) - aep) * CDbl(NextMulti))
'              cUmsatz(U_NAM) = cUmsatz(U_NAM) + Sgn(Preis) * Abs(Preis * CDbl(NextMulti))
'              nUmsatz(nU_NAM) = nUmsatz(nU_NAM) + Sgn(Preis) * Abs(NettoPreis * CDbl(NextMulti))
'              cSpanne(U_NAM) = cSpanne(U_NAM) + Sgn(Preis) * FNX((Abs(NettoPreis) - NNAEP) * CDbl(NextMulti))
'            Else
'              cErtrag(E_NAPOAM) = cErtrag(E_NAPOAM) + Sgn(Preis) * FNX((Abs(NettoPreis) - aep) * CDbl(NextMulti))
'              cUmsatz(U_NAPOAM) = cUmsatz(U_NAPOAM) + Sgn(Preis) * Abs(Preis * CDbl(NextMulti))
'              nUmsatz(nU_NAPOAM) = nUmsatz(nU_NAPOAM) + Sgn(Preis) * Abs(NettoPreis * CDbl(NextMulti))
'              cSpanne(U_NAPOAM) = cSpanne(U_NAPOAM) + Sgn(Preis) * FNX((Abs(NettoPreis) - NNAEP) * CDbl(NextMulti))
'            End If
            

          ElseIf para.Land = "D" And Not IstEchtePZN(VkAdoRec!pzn) And Left(VkAdoRec!Text, 1) = "<" Then
            WGSumme(IND_REZRAUS) = WGSumme(IND_REZRAUS) + Preis * CDbl(NextMulti)
          End If
        '* Privatverkauf
          If (UCase(Left(VkAdoRec!Text, 6)) = "RABATT" Or UCase(Left(VkAdoRec!Text, 8)) = "ZUSCHLAG") Then
            aep = FNX(Abs(Preis) / (1# + (VkAdoRec!mwst / 100#)))
            Rabatt = True
          End If
          If LSGilt Then
            If VkAdoRec!MwStCode = 1 Then
              E7Pr = E7Pr + FNX((Preis * CDbl(NextMulti)) / (1# + (CDbl(para.mwst(1)) / 100#)))
            End If
            Summe = Summe + dazu
            PrivUst = PrivUst + dazu - FNX(dazu / (1# + (VkAdoRec!mwst / 100#)))
            If KdOK Then
              If wg = 0 And (UCase(Left(VkAdoRec!Text, 6)) = "RABATT" Or UCase(Left(VkAdoRec!Text, 8)) = "ZUSCHLAG") Then
                If VkAdoRec!MwStCode = 1 Then
                  WGSumme(IND_RABATT1) = WGSumme(IND_RABATT1) + Preis * CDbl(NextMulti)
                Else
                  WGSumme(IND_RABATT2) = WGSumme(IND_RABATT2) + Preis * CDbl(NextMulti)
                End If
              Else
                WGSumme(wg) = WGSumme(wg) + Preis * CDbl(NextMulti)
                If VkAdoRec!MwStCode = 1 Then
                  WGSumme(IND_MW1) = WGSumme(IND_MW1) + Preis * CDbl(NextMulti)
                Else
                  WGSumme(IND_MW2) = WGSumme(IND_MW2) + Preis * CDbl(NextMulti)
                End If
              End If
            End If
          End If
          
          If VkAdoRec!RezeptArt = REZEPTART_PRIVAT Or VkAdoRec!RezeptArt = REZEPTART_GR‹N Then   'Privatrezept
            PrivKunde = True
            If VkAdoRec!PrivRezNr <> PrivRezNr Then
              If Not BesorgerAbholung Then
                PrivRezNr = VkAdoRec!PrivRezNr
                If dazu < 0 Then
                  PrivRezAnz = PrivRezAnz - 1
                Else
                  PrivRezAnz = PrivRezAnz + 1
                End If
                If VkAdoRec!RezeptArt = REZEPTART_GR‹N Then
                  If dazu < 0 Then
                    Gr¸nRezAnz = Gr¸nRezAnz - 1
                  Else
                    Gr¸nRezAnz = Gr¸nRezAnz + 1
                  End If
                End If
              End If
            End If
            PrivRezSum = PrivRezSum + dazu
            If VkAdoRec!RezeptArt = REZEPTART_GR‹N Then
              Gr¸nKunde = True
              Gr¸nRezSum = Gr¸nRezSum + dazu
            End If
          Else
            PrivRezNr = 0
          End If
          If VkAdoRec!Typ = 0 Then
            If PrgAction <> VK_MONATSSTATISTIK Or Not BesorgerAbholung Then
              If PrgAction = VK_MONATSSTATISTIK Then dazu = FNX(Abs(ErlˆsPreis) * CDbl(NextMulti))
              NettoUmsatz = NettoUmsatz + ErlˆsPreis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)
              If para.Land = "A" Then
                If VkAdoRec!MwStCode = 1 Then
                  Umw1 = Umw1 + Sgn(Preis) * FNX(Abs(Preis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)))
                Else
                  Umw2 = Umw2 + Sgn(Preis) * FNX(Abs(Preis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti)))
                  If Sgn(Preis) * FNX(Abs(Preis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti))) <> 0 Then
                    Ums20Zeile = Format(VkAdoRec!DATUM, "dd.mm.yy hh:nn") + Chr(vbKeyTab)
                    Ums20Zeile = Ums20Zeile + CStr(NextMulti) + Chr(vbKeyTab)
                    Ums20Zeile = Ums20Zeile + Trim(VkAdoRec!Text) + " " + Trim(VkAdoRec!menge) + " " + Trim(VkAdoRec!einheit) + Chr(vbKeyTab)
                    Ums20Zeile = Ums20Zeile + Format(Sgn(Preis) * FNX(Abs(Preis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti))), "##,###,##0.00")
'                    frmMonStat.flxUms20.AddItem Ums20Zeile
                  End If
                End If
              End If
              
              If RezPfl Then
                cUmsatz(U_REZPFLAM) = cUmsatz(U_REZPFLAM) + dazu
                nUmsatz(nU_REZPFLAM) = nUmsatz(nU_REZPFLAM) + FNX(dazu / (1# + (VkAdoRec!mwst / 100#)))
              ElseIf nonRXAM Then
                cUmsatz(U_NONRXAM) = cUmsatz(U_NONRXAM) + dazu
                nUmsatz(nU_NONRXAM) = nUmsatz(nU_NONRXAM) + FNX(dazu / (1# + (VkAdoRec!mwst / 100#)))
              ElseIf nAM Then
                cUmsatz(U_NAM) = cUmsatz(U_NAM) + dazu
                nUmsatz(nU_NAM) = nUmsatz(nU_NAM) + FNX(dazu / (1# + (VkAdoRec!mwst / 100#)))
              Else
                cUmsatz(U_NAPOAM) = cUmsatz(U_NAPOAM) + dazu
                nUmsatz(nU_NAPOAM) = nUmsatz(nU_NAPOAM) + FNX(dazu / (1# + (VkAdoRec!mwst / 100#)))
              End If
              If VkAdoRec!RezeptArt = REZEPTART_PRIVAT Or VkAdoRec!RezeptArt = REZEPTART_GR‹N Then   'Privatrezept
                nUmsatz(nU_PRIV) = nUmsatz(nU_PRIV) + FNX(dazu / (1# + (VkAdoRec!mwst / 100#)))
                If VkAdoRec!RezeptArt = REZEPTART_GR‹N Then nUmsatz(nU_GRUEN) = nUmsatz(nU_GRUEN) + FNX(dazu / (1# + (VkAdoRec!mwst / 100#)))
                
                PrivRezErtrag = PrivRezErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                If VkAdoRec!MwStCode = 2 Then PRez20Ertrag = PRez20Ertrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                If VkAdoRec!RezeptArt = REZEPTART_GR‹N Then
                  Gr¸nRezErtrag = Gr¸nRezErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                End If
                If WillkAEP Then WillkAEPErtrag = WillkAEPErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                PrivRezSumLS = PrivRezSumLS + dazu
                If IstEchtePZN(VkAdoRec!pzn) And PrgAction = VK_MONATSSTATISTIK Then
                  Packungen(P_PRIV) = Packungen(P_PRIV) + VkAdoRec!anzahl
                  If VkAdoRec!RezeptArt = REZEPTART_GR‹N Then Packungen(P_GR‹N) = Packungen(P_GR‹N) + VkAdoRec!anzahl
                End If
                If RezPfl Then
                  cErtrag(E_REZPFLAM) = cErtrag(E_REZPFLAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                  cSpanne(U_REZPFLAM) = cSpanne(U_REZPFLAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                ElseIf nonRXAM Then
                  cErtrag(E_NONRXAM) = cErtrag(E_NONRXAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                  cSpanne(U_NONRXAM) = cSpanne(U_NONRXAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                ElseIf nAM Then
                  cErtrag(E_NAM) = cErtrag(E_NAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                  cSpanne(U_NAM) = cSpanne(U_NAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                ElseIf nApoAM Then
                  cErtrag(E_NAPOAM) = cErtrag(E_NAPOAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                  cSpanne(U_NAPOAM) = cSpanne(U_NAPOAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                End If
              Else        'reiner Barverkauf ohne Privatrezepte
                NettoBarUmsatz = NettoBarUmsatz + FNX(dazu / (1# + (VkAdoRec!mwst / 100#)))
                If VkAdoRec!AbholNr <> 0 And VkAdoRec!Bestellung Then
'                  If fnx((Abs(VkAdoRec!aconto + VkAdoRec!Restzahlung) / (1# + (VkAdoRec!mwst / 100#)) - aep)) < 0 Then
'                    Call DebugFile(uFormat(fnx((Abs(VkAdoRec!aconto + VkAdoRec!Restzahlung) / (1# + (VkAdoRec!mwst / 100#)) - aep)), "#######0.00 ") + " " + uFormat(Abs(VkAdoRec!aconto + VkAdoRec!Restzahlung) / (1# + (VkAdoRec!mwst / 100#)), "#######0.00") + " " + uFormat(aep, "########0.00") + Format(VkAdoRec!datum, " dd.mm.yy hh:nn ") + uFormat(VkAdoRec!LaufNr, "######### ") + uFormat(VkAdoRec!Zeilennr, "### ") + uFormat(VkAdoRec!PZN, "00000000 ") + VkAdoRec!Text)
'                  End If
                
                  BarErtrag = BarErtrag + FNX((Abs(VkAdoRec!Aconto + VkAdoRec!Restzahlung) / (1# + (VkAdoRec!mwst / 100#)) - aep))
                  If VkAdoRec!MwStCode = 2 Then Bar20Ertrag = Bar20Ertrag + FNX((Abs(VkAdoRec!Aconto + VkAdoRec!Restzahlung) / (1# + (VkAdoRec!mwst / 100#)) - aep))
                Else
'                  If fnx((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#)) - aep) * CDbl(NextMulti)) < 0 Then
'                    Call DebugFile(uFormat(fnx((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#)) - aep) * CDbl(NextMulti)), "#######0.00 ") + " " + uFormat(Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti), "#######0.00") + " " + uFormat(aep * CDbl(NextMulti), "########0.00") + Format(VkAdoRec!datum, " dd.mm.yy hh:nn ") + uFormat(VkAdoRec!LaufNr, "######### ") + uFormat(VkAdoRec!Zeilennr, "### ") + uFormat(VkAdoRec!PZN, "00000000 ") + VkAdoRec!Text)
'                  End If
                  BarErtrag = BarErtrag + FNX((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#)) - aep) * CDbl(NextMulti))
                  If VkAdoRec!MwStCode = 2 Then Bar20Ertrag = Bar20Ertrag + FNX((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#)) - aep) * CDbl(NextMulti))
                End If
                If VkAdoRec!MwStCode <> 1 Then
                  BarUmw2 = BarUmw2 + Sgn(Preis) * Abs(Preis / (1# + (VkAdoRec!mwst / 100#)) * CDbl(NextMulti))
                End If

                If WillkAEP Then WillkAEPErtrag = WillkAEPErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                If Rabatt Then RabattErtrag = RabattErtrag + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                If VkAdoRec!Typ = 0 Then BarSumme = BarSumme + dazu
                'Call DebugFile(uFormat(dazu, "#######0.00 ") + Format(VkAdoRec!datum, "hh:nn ") + uFormat(VkAdoRec!LaufNr, "######### ") + uFormat(VkAdoRec!Zeilennr, "### ") + uFormat(VkAdoRec!PZN, "00000000 ") + VkAdoRec!Text)
                If IstEchtePZN(VkAdoRec!pzn) And PrgAction = VK_MONATSSTATISTIK Then
                  Packungen(P_BAR) = Packungen(P_BAR) + NextMulti
                  If RezPfl Then
                    cErtrag(E_REZPFLAM) = cErtrag(E_REZPFLAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                    cSpanne(U_REZPFLAM) = cSpanne(U_REZPFLAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                  ElseIf nonRXAM Then
                    cErtrag(E_NONRXAM) = cErtrag(E_NONRXAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                    cSpanne(U_NONRXAM) = cSpanne(U_NONRXAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                  ElseIf nAM Then
                    cErtrag(E_NAM) = cErtrag(E_NAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                    cSpanne(U_NAM) = cSpanne(U_NAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                  ElseIf nApoAM Then
                    cErtrag(E_NAPOAM) = cErtrag(E_NAPOAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - aep) * CDbl(NextMulti))
                    cSpanne(U_NAPOAM) = cSpanne(U_NAPOAM) + FNX(((Abs(ErlˆsPreis) / (1# + (VkAdoRec!mwst / 100#))) - NNAEP) * CDbl(NextMulti))
                  End If
                End If
              End If
            End If      'If v.gebuehren > 0 Then   'Privatrezept
          ElseIf VkAdoRec!Typ = TXTTYP_ZAHLUNG Then
            LSbezahlt = LSbezahlt + dazu
          ElseIf VkAdoRec!Typ = TXTTYP_LIEFERUNG Then
            LSErstellt = LSErstellt + dazu
          End If
        End If      'If Val(Rez) = 0 Then
      End If      'If ok Then
      
    End If    'If VkAdoRec!Text <> String(Len(VkAdoRec!Text), 0) And Not Betriebsausgabe Then
  
    If ok Then
      '* Rezepte z‰hlen
      If Val(Rez) > 0 Then
        If DateValue(VkAdoRec!DATUM) >= DateValue("01.07.2013") Then
          If VkAdoRec!anzahl < 0 Or (InStr("a b/", Left(VkAdoRec!Text + Space(3), 3)) > 0) Then
            AnyMinus = True
            MinusKd = True
          End If
        Else
          If VkAdoRec!anzahl < 0 Or (InStr("a b/", Left(VkAdoRec!Text, 3)) > 0) Then
            AnyMinus = True
            MinusKd = True
          End If
        End If
        If Rez <> RezV And (VkAdoRec!Kundenende Or VkAdoRec!Rezeptende) Then
          If Rez <> "9999999999999" Then
            If Not AnyMinus Then rezz = 1 Else rezz = -1
          End If
          RezV = ""
  '        pzntest = 0
          'If LSGilt Then RezAnz = RezAnz + rezz
          RezAnz = RezAnz + rezz
          AnyMinus = False
        End If
      Else
        'negativer Artikel im Barverkauf gilt als Minuskunde, vorausgesetzt, es gibt kein Kassenrezept
        If IstEchtePZN(VkAdoRec!pzn) And VkAdoRec!pzn > 0 And Preis < 0 Then
          BarMinusKd = True
        End If
      End If
    End If
    '* KundenEnde oder RezeptEnde
    If (VkAdoRec!Kundenende Or VkAdoRec!Rezeptende) Then
      RezV = ""
      GebBetSum = GebBetSum + GebBetrag
      GebSum = GebSum + GebAnz
      
      GebAnz = 0
      GebBetrag = 0#
      If Not MinusKd And BarMinusKd Then
        'negativer Artikel im Barverkauf gilt als Minuskunde, vorausgesetzt, es gibt kein Kassenrezept
        If RezAnz = 0 Then MinusKd = True
      End If
    End If
    
    If (VkAdoRec!RezeptArt = 0) And (VkAdoRec!pzn <> 99999999) And (VkAdoRec!pzn <> 9999999) And (VkAdoRec!pzn <> 0) Then
        AE_ANZZUS = AE_ANZZUS + Sgn(VkAdoRec!anzahl)
        AE_SUMZUS = AE_SUMZUS + VkAdoRec!anzahl * VkAdoRec!Preis
    End If
    If (VkAdoRec!Rezeptende <> 0) Then
        AE_ZUSOK = True
    End If
    
    If VkAdoRec!Kundenende And Not IsNull(VkAdoRec!anzahl) Then Exit Do
  
  End If
  VkAdoRec.MoveNext
  
Loop

If para.Land = "D" Then GebSum = AnzZuza

If (AE_ZUSOK = 0) Then
    AE_ANZZUS = 0
    AE_SUMZUS = 0
End If

'If para.Land = "D" Then
  Summe = Summe + GebBetSum
'End If
'If vk1.EOF Then vk1.MoveLast
If VkAdoRec!Kundenende Then
  mkz = ""
  If KundMark Then mkz = "K"
  If FaktMark Then
    mkz = mkz + "L"
  ElseIf AnyMark Then
    mkz = mkz + "-"
  End If
  If VkAdoRec!Beleg = "B" Then
    mkz = mkz + "BON"
  ElseIf VkAdoRec!Beleg = "R" Then
    mkz = mkz + "RE "
  Else
    mkz = mkz + "   "
  End If
  If VkAdoRec!Fremdw‰hrung >= 1 And VkAdoRec!Fremdw‰hrung <= 11 Then
    If VkAdoRec!Fremdw‰hrung <> 6 Then mkz = mkz + "$"    'Euro
    If KdOK And ok Then
      'FremdBetrag(VkAdoRec!FremdW‰hrung) = FremdBetrag(VkAdoRec!FremdW‰hrung) + VkAdoRec!FremdZahlBetrag
      If VkAdoRec!Fremdw‰hrung < 6 Or (VkAdoRec!Fremdw‰hrung = 9 And (VkAdoRec!Fremdzahlbetrag <> 0 Or DateValue(VkAdoRec!DATUM) >= DateValue("01.12.2012"))) Then
        FremdBetrag(VkAdoRec!Fremdw‰hrung) = FremdBetrag(VkAdoRec!Fremdw‰hrung) + VkAdoRec!Fremdzahlbetrag
      Else
        FremdBetrag(VkAdoRec!Fremdw‰hrung) = FremdBetrag(VkAdoRec!Fremdw‰hrung) + Summe + KdFaktBezSumme
      End If
      If PrgAction = VK_TAGESLOSUNG And TLFwEinzel Then
        On Error Resume Next
'        If VkAdoRec!Fremdw‰hrung < 6 Then
'          frmTLosung.flxkc(20 + VkAdoRec!Fremdw‰hrung).AddItem (Format(VkAdoRec!DATUM, "hh:nn") + Chr(vbKeyTab) + Format(VkAdoRec!Fremdzahlbetrag, "###,##0.00"))
'          If Err.Number <> 0 Then
'            Load frmTLosung.flxkc(20 + VkAdoRec!Fremdw‰hrung)
'            frmTLosung.flxkc(20 + VkAdoRec!Fremdw‰hrung).AddItem FremdBez(VkAdoRec!Fremdw‰hrung)
'            frmTLosung.flxkc(20 + VkAdoRec!Fremdw‰hrung).AddItem (Format(VkAdoRec!DATUM, "hh:nn") + Chr(vbKeyTab) + Format(VkAdoRec!Fremdzahlbetrag, "###,##0.00"))
'          End If
'        ElseIf VkAdoRec!Fremdw‰hrung = 9 And OpCardDa Then
'          If DateValue(VkAdoRec!DATUM) >= DateValue("01.12.2012") Or VkAdoRec!Fremdzahlbetrag <> 0 Then
'            frmTLosung.flxkc(0).AddItem (Format(VkAdoRec!DATUM, "hh:nn") + Chr(vbKeyTab) + Format(VkAdoRec!Fremdzahlbetrag, "###,##0.00"))
'          Else
'            frmTLosung.flxkc(0).AddItem (Format(VkAdoRec!DATUM, "hh:nn") + Chr(vbKeyTab) + Format(Summe + KdFaktBezSumme, "###,##0.00"))
'          End If
'        End If
        On Error GoTo DefErr
      End If
    End If
  End If
  
    AE_PersCode = VkAdoRec!Bediener
    AE_BONRE = VkAdoRec!Beleg
    If (VkAdoRec!Fremdw‰hrung = 9) Then
        AE_ECCR = "J"
    End If
    If (VkAdoRec!Fremdw‰hrung <> 0) And (VkAdoRec!Fremdw‰hrung <> 9) Then
        AE_FREMD = "J"
    End If
    AE_FREMDKZ = VkAdoRec!Fremdw‰hrung
    AE_FREMDBET = VkAdoRec!Fremdzahlbetrag
Else
    Beep
End If

If PrgAction = VK_MONATSSTATISTIK Then
  nUmsatz(nU_GES) = nUmsatz(nU_GES) + NettoUmsatz
  If RezKunde Then
    If MinusKd Then
      cKunden(K_REZ) = cKunden(K_REZ) - 1
    Else
      cKunden(K_REZ) = cKunden(K_REZ) + 1
    End If
  End If
  If Gr¸nKunde Then
    If MinusKd Then
      cKunden(K_GRUEN) = cKunden(K_GRUEN) - 1
    Else
      cKunden(K_GRUEN) = cKunden(K_GRUEN) + 1
    End If
  End If
  If PrivKunde Then 'Privkunde= Privatrezept ODER gr¸nes Rezept
    If MinusKd Then
      cKunden(K_PRIV) = cKunden(K_PRIV) - 1
    Else
      cKunden(K_PRIV) = cKunden(K_PRIV) + 1
    End If
  ElseIf Not RezKunde Then
    If MinusKd Then
      cKunden(K_BAR) = cKunden(K_BAR) - 1
    Else
      cKunden(K_BAR) = cKunden(K_BAR) + 1
    End If
    nUmsatz(nU_BAR) = nUmsatz(nU_BAR) + NettoBarUmsatz
  End If
End If
'Call DebugFile(Format(VkAdoRec!datum, "hh:nn:ss") + " " + uFormat(Summe, "#####0.00"))
GetKundeNeu% = ret%

'................
If ok And Betriebsausgabe = 0 And KdGer‰tOk Then
    TagSumme = TagSumme + Summe
    TagBarSumme = TagBarSumme + BarSumme
    TagBarUmw2 = TagBarUmw2 + BarUmw2
    TagPrivUst = TagPrivUst + PrivUst
    TagRez = TagRez + RezAnz
    TagGeb = TagGeb + GebBetSum
    TagRezRausVK = TagRezRausVK + RezRausVK
    TagRezRausGeb = TagRezRausGeb + RezRausGeb
    TagGr¸nRezSumme = TagGr¸nRezSumme + Gr¸nRezSum
    TagGr¸nRezAnz = TagGr¸nRezAnz + Gr¸nRezAnz
    TE7Pr = TE7Pr + E7Pr
    TERez = TERez + ERez
    TagERezAbrechnung = TagERezAbrechnung + ERezAbrechnung
    TagBarErtrag = TagBarErtrag + BarErtrag
    TagBar20Ertrag = TagBar20Ertrag + Bar20Ertrag
    TagPRezErtrag = TagPRezErtrag + PRezErtrag
    TagPRez20Ertrag = TagPRez20Ertrag + PRez20Ertrag
    TagRezErtrag = TagRezErtrag + RezErtrag
    TagErtrag = TagErtrag + BarErtrag + PRezErtrag + RezErtrag
    TagWillkAEPErtrag = TagWillkAEPErtrag + WillkAEPErtrag
    TagRabattErtrag = TagRabattErtrag + RabattErtrag
    TagGr¸nRezErtrag = TagGr¸nRezErtrag + Gr¸nRezErtrag
    
    TagPrivRez = TagPrivRez + PrivRezSum
    TagPrivRezLS = TagPrivRezLS + PrivRezSumLS
    TagPrivRezAnz = TagPrivRezAnz + PrivRezAnz
    TagANSGAnz = TagANSGAnz + ANSGAnz
    'If Not GiltNicht Then
      If MinusKd Then
        TagKunden = TagKunden - 1
      Else
        TagKunden = TagKunden + 1
      End If
    '    Else
    '      If MinusKd Then
    '        AnzGiltNicht = AnzGiltNicht - 1
    '      Else
    '        AnzGiltNicht = AnzGiltNicht + 1
    '      End If
    '    End If
    TagLSerstellt = TagLSerstellt + LSErstellt
    TagLSbezahlt = TagLSbezahlt + LSbezahlt
    TagAnzKontroll = TagAnzKontroll + AnzKontroll
    
    TagBarAmEK = TagBarAmEK + BarAMEK
    TagBarnAmEK = TagBarnAmEK + BarnAMEK
    TagRezEK = TagRezEK + RezEK
    TagBarAMVK = TagBarAMVK + BarAMVK
    TagBarnAMVK = TagBarnAMVK + BarnAMVK
    TagRezKP = TagRezKP + RezKP
    TagUmw1 = TagUmw1 + Umw1
    TagUmw2 = TagUmw2 + Umw2
    
    LastTag = Tag
End If


GesSumme = GesSumme + FNX(TagSumme)
GesBarSumme = GesBarSumme + FNX(TagBarSumme): TagBarSumme = 0
GesBarUmw2 = GesBarUmw2 + FNX(TagBarUmw2): TagBarUmw2 = 0
GesRez = GesRez + TagRez
'AnzGesGeb = AnzGesGeb + AnzTagGeb
GesGeb = GesGeb + TagGeb
GesKunden = GesKunden + TagKunden
GesLSerstellt = GesLSerstellt + FNX(TagLSerstellt): TagLSerstellt = 0
GesLSbezahlt = GesLSbezahlt + FNX(TagLSbezahlt): TagLSbezahlt = 0
GesAnzKontroll = GesAnzKontroll + FNX(TagAnzKontroll): TagAnzKontroll = 0

TagSumme = 0#: TagRez = 0: TagGeb = 0#: TagKunden = 0: TagPrivUst = 0
'AnzTagGeb = 0:
GesE7Pr = GesE7Pr + TE7Pr: TE7Pr = 0
GesERez = GesERez + TERez: TERez = 0
GesEGes = GesEGes + TEGes: TEGes = 0
GesERezAbrechnung = GesERezAbrechnung + TagERezAbrechnung: TagERezAbrechnung = 0
GesBarErtrag = GesBarErtrag + TagBarErtrag: TagBarErtrag = 0
GesBar20Ertrag = GesBar20Ertrag + TagBar20Ertrag: TagBar20Ertrag = 0
GesPRezErtrag = GesPRezErtrag + TagPRezErtrag: TagPRezErtrag = 0
GesPRez20Ertrag = GesPRez20Ertrag + TagPRez20Ertrag: TagPRez20Ertrag = 0
GesRezErtrag = GesRezErtrag + TagRezErtrag: TagRezErtrag = 0
GesErtrag = GesErtrag + TagErtrag: TagErtrag = 0
GesPrivRezAnz = GesPrivRezAnz + TagPrivRezAnz: TagPrivRezAnz = 0
GesANSGAnz = GesANSGAnz + TagANSGAnz: TagANSGAnz = 0
GesPrivRez = GesPrivRez + TagPrivRez: TagPrivRez = 0
GesPrivRezLS = GesPrivRezLS + TagPrivRezLS: TagPrivRezLS = 0
GesGr¸nRezErtrag = GesGr¸nRezErtrag + TagGr¸nRezErtrag: TagGr¸nRezErtrag = 0
GesGr¸nRezSumme = GesGr¸nRezSumme + TagGr¸nRezSumme: TagGr¸nRezSumme = 0
GesGr¸nRezAnz = GesGr¸nRezAnz + TagGr¸nRezAnz: TagGr¸nRezAnz = 0

GesRabattErtrag = GesRabattErtrag + TagRabattErtrag
GesWillkAEPErtrag = GesWillkAEPErtrag + TagWillkAEPErtrag
TagRabattErtrag = 0
TagWillkAEPErtrag = 0

GesBarAmEK = GesBarAmEK + TagBarAmEK: TagBarAmEK = 0
GesBarnAmEK = GesBarnAmEK + TagBarnAmEK: TagBarnAmEK = 0
GesRezEK = GesRezEK + TagRezEK: TagRezEK = 0

GesBarAMVK = GesBarAMVK + TagBarAMVK: TagBarAMVK = 0
GesBarnAMVK = GesBarnAMVK + TagBarnAMVK: TagBarnAMVK = 0
GesRezKP = GesRezKP + TagRezKP: TagRezKP = 0

GesRezRausVK = GesRezRausVK + TagRezRausVK: TagRezRausVK = 0
GesRezRausGeb = GesRezRausGeb + TagRezRausGeb: TagRezRausGeb = 0
GesUmw1 = GesUmw1 + TagUmw1: TagUmw1 = 0
GesUmw2 = GesUmw2 + TagUmw2: TagUmw2 = 0

ApoCWerte(31) = Packungen(P_GES)
ApoCWerte(32) = GesSumme - GesGeb + cUmsatz(U_REZ)
ApoCWerte(124) = WGSumme(IND_MW1) + WGSumme(IND_MWREZRAUS1) + WGSumme(IND_RABATT1)
ApoCWerte(33) = GesErtrag
ApoCWerte(34) = GesSumme - GesGeb - GesPrivRez
If ApoCWerte(32) <> 0 Then
  ApoCWerte(99) = FNX(ApoCWerte(34) * 100# / ApoCWerte(32))
End If
ApoCWerte(35) = Packungen(P_BAR)
If Packungen(P_GES) > 0 Then
  ApoCWerte(100) = FNX(Packungen(P_BAR) * 100# / Packungen(P_GES))
End If
ApoCWerte(36) = GesBarErtrag
If GesErtrag <> 0 Then
  ApoCWerte(101) = FNX(GesBarErtrag * 100# / GesErtrag)
End If
ApoCWerte(37) = GesPrivRez - GesGr¸nRezSumme
If ApoCWerte(32) <> 0 Then
  ApoCWerte(93) = FNX((GesPrivRez - GesGr¸nRezSumme) * 100# / ApoCWerte(32))
End If
ApoCWerte(145) = GesPrivRezAnz - GesGr¸nRezAnz
ApoCWerte(38) = Packungen(P_PRIV) - Packungen(P_GR‹N)
If Packungen(P_GES) > 0 Then
  ApoCWerte(94) = FNX((Packungen(P_PRIV) - Packungen(P_GR‹N)) * 100# / Packungen(P_GES))
End If
ApoCWerte(39) = GesPRezErtrag - GesGr¸nRezErtrag
If GesErtrag > 0 Then
  ApoCWerte(95) = FNX((GesPRezErtrag - GesGr¸nRezErtrag) * 100# / GesErtrag)
End If
ApoCWerte(52) = GesGr¸nRezSumme
If ApoCWerte(32) > 0 Then
  ApoCWerte(96) = FNX(GesGr¸nRezSumme * 100# / ApoCWerte(32))
End If
ApoCWerte(146) = GesGr¸nRezAnz
ApoCWerte(53) = Packungen(P_GR‹N)
If Packungen(P_GES) <> 0 Then
  ApoCWerte(97) = FNX(Packungen(P_GR‹N) * 100# / Packungen(P_GES))
End If
ApoCWerte(54) = GesGr¸nRezErtrag
If GesErtrag <> 0 Then
  ApoCWerte(98) = FNX(GesGr¸nRezErtrag * 100# / GesErtrag)
End If
ApoCWerte(132) = GesPrivRez
If ApoCWerte(32) <> 0 Then
  ApoCWerte(133) = FNX(GesPrivRez * 100# / ApoCWerte(32))
End If
ApoCWerte(147) = GesPrivRezAnz
ApoCWerte(134) = Packungen(P_PRIV)
If Packungen(P_GES) > 0 Then
  ApoCWerte(135) = FNX(Packungen(P_PRIV) * 100# / Packungen(P_GES))
End If
ApoCWerte(136) = GesPRezErtrag
If GesErtrag > 0 Then
  ApoCWerte(137) = FNX(GesPRezErtrag * 100# / GesErtrag)
End If
ApoCWerte(40) = cUmsatz(U_REZ)
If ApoCWerte(32) <> 0 Then
  ApoCWerte(90) = FNX(cUmsatz(U_REZ) * 100# / ApoCWerte(32))
End If
ApoCWerte(41) = Packungen(P_REZ)
If Packungen(P_GES) <> 0 Then
  ApoCWerte(91) = FNX(Packungen(P_REZ) * 100# / Packungen(P_GES))
End If
ApoCWerte(42) = GesRezErtrag
If GesErtrag <> 0 Then
  ApoCWerte(92) = FNX(GesRezErtrag * 100# / GesErtrag)
End If
ApoCWerte(144) = GesRez

Umsx = cUmsatz(U_REZPFLAM) + cUmsatz(U_NONRXAM) + cUmsatz(U_NAM) + cUmsatz(U_NAPOAM)
ErtragX = cErtrag(E_REZPFLAM) + cErtrag(E_NONRXAM) + cErtrag(E_NAM) + cErtrag(E_NAPOAM)
ApoCWerte(43) = cUmsatz(U_REZPFLAM)
If Umsx <> 0 Then
  ApoCWerte(102) = FNX(cUmsatz(U_REZPFLAM) * 100# / Umsx)
End If
ApoCWerte(49) = Packungen(P_REZPFLAM)
If Packungen(P_GES) <> 0 Then
  ApoCWerte(103) = FNX(Packungen(P_REZPFLAM) * 100# / Packungen(P_GES))
End If
ApoCWerte(46) = cErtrag(E_REZPFLAM)
If ErtragX <> 0 Then
  ApoCWerte(104) = FNX(cErtrag(E_REZPFLAM) * 100# / ErtragX)
End If
If nUmsatz(nU_REZPFLAM) <> 0 Then
  ApoCWerte(105) = FNX(cSpanne(U_REZPFLAM) * 100# / nUmsatz(nU_REZPFLAM))
End If
ApoCWerte(148) = nUmsatz(nU_REZPFLAM)
ApoCWerte(149) = cSpanne(U_REZPFLAM)
ApoCWerte(44) = cUmsatz(U_NONRXAM)
If Umsx <> 0 Then
  ApoCWerte(106) = FNX(cUmsatz(U_NONRXAM) * 100# / Umsx)
End If
ApoCWerte(50) = Packungen(P_NONRXAM)
If Packungen(P_GES) <> 0 Then
  ApoCWerte(107) = FNX(Packungen(P_NONRXAM) * 100# / Packungen(P_GES))
End If
ApoCWerte(47) = cErtrag(E_NONRXAM)
If ErtragX <> 0 Then
  ApoCWerte(108) = FNX(cErtrag(E_NONRXAM) * 100# / ErtragX)
End If
If nUmsatz(nU_NONRXAM) <> 0 Then
  ApoCWerte(109) = FNX(cSpanne(U_NONRXAM) * 100# / nUmsatz(nU_NONRXAM))
End If
ApoCWerte(150) = nUmsatz(nU_NONRXAM)
ApoCWerte(151) = cSpanne(U_NONRXAM)
ApoCWerte(110) = cUmsatz(U_NAPOAM)
If Umsx <> 0 Then
  ApoCWerte(111) = FNX(cUmsatz(U_NAPOAM) * 100# / Umsx)
End If
ApoCWerte(112) = Packungen(P_NAPOAM)
If Packungen(P_GES) <> 0 Then
  ApoCWerte(113) = FNX(Packungen(P_NAPOAM) * 100# / Packungen(P_GES))
End If
ApoCWerte(114) = cErtrag(E_NAPOAM)
If ErtragX <> 0 Then
  ApoCWerte(115) = FNX(cErtrag(E_NAPOAM) * 100# / ErtragX)
End If
If nUmsatz(nU_NAPOAM) <> 0 Then
  ApoCWerte(116) = FNX(cSpanne(U_NAPOAM) * 100# / nUmsatz(nU_NAPOAM))
End If
ApoCWerte(152) = nUmsatz(nU_NAPOAM)
ApoCWerte(153) = cSpanne(U_NAPOAM)
ApoCWerte(45) = cUmsatz(U_NAM)
If Umsx <> 0 Then
  ApoCWerte(117) = FNX(cUmsatz(U_NAM) * 100# / Umsx)
End If
ApoCWerte(51) = Packungen(P_NAM)
If Packungen(P_GES) <> 0 Then
  ApoCWerte(118) = FNX(Packungen(P_NAM) * 100# / Packungen(P_GES))
End If
ApoCWerte(48) = cErtrag(E_NAM)
If ErtragX <> 0 Then
  ApoCWerte(119) = FNX(cErtrag(E_NAM) * 100# / ErtragX)
End If
If nUmsatz(nU_NAM) <> 0 Then
  ApoCWerte(120) = FNX(cSpanne(U_NAM) * 100# / nUmsatz(nU_NAM))
End If
ApoCWerte(154) = nUmsatz(nU_NAM)
ApoCWerte(155) = cSpanne(U_NAM)
ApoCWerte(61) = GesKunden
ApoCWerte(62) = cKunden(K_BAR)
If GesKunden > 0 Then
  ApoCWerte(63) = CDbl(cKunden(K_BAR)) / GesKunden * 100#
End If
ApoCWerte(64) = cKunden(K_PRIV) - cKunden(K_GRUEN)
If GesKunden > 0 Then
  ApoCWerte(65) = CDbl(cKunden(K_PRIV) - cKunden(K_GRUEN)) / GesKunden * 100#
End If
ApoCWerte(66) = cKunden(K_REZ)
If GesKunden > 0 Then
  ApoCWerte(67) = CDbl(cKunden(K_REZ)) / GesKunden * 100#
End If
If GesKunden > 0 Then
  ApoCWerte(121) = nUmsatz(nU_GES) / GesKunden
End If

'Warenkˆrbe laut DrS bezogen auf Anzahl Rezepte, nicht auch Anzahl Rezeptkunden (29.11.11)
'If cKunden(K_REZ) <> 0 Then
'  ApoCWerte(122) = (nUmsatz(nU_REZ)) / (cKunden(K_REZ))
'End If
If GesRez <> 0 Then
  ApoCWerte(122) = (nUmsatz(nU_REZ)) / (GesRez)
End If

If cKunden(K_BAR) <> 0 Then
  ApoCWerte(123) = nUmsatz(nU_BAR) / cKunden(K_BAR)
End If
'If (cKunden(K_PRIV) - cKunden(K_GRUEN)) <> 0 Then
'  ApoCWerte(125) = (nUmsatz(nU_PRIV) - nUmsatz(nU_GRUEN)) / (cKunden(K_PRIV) - cKunden(K_GRUEN))
'End If
If (GesPrivRezAnz - GesGr¸nRezAnz) <> 0 Then
  ApoCWerte(125) = (nUmsatz(nU_PRIV) - nUmsatz(nU_GRUEN)) / (GesPrivRezAnz - GesGr¸nRezAnz)
End If

'If cKunden(K_GRUEN) <> 0 Then
'  ApoCWerte(126) = nUmsatz(nU_GRUEN) / cKunden(K_GRUEN)
'End If
If GesGr¸nRezAnz <> 0 Then
  ApoCWerte(126) = nUmsatz(nU_GRUEN) / GesGr¸nRezAnz
End If

'If cKunden(K_PRIV) <> 0 Then    'Privat+Gr¸n
'  ApoCWerte(127) = nUmsatz(nU_PRIV) / cKunden(K_PRIV)
'End If
If GesPrivRezAnz <> 0 Then    'Privat+Gr¸n
  ApoCWerte(127) = nUmsatz(nU_PRIV) / GesPrivRezAnz
End If

ApoCWerte(128) = cKunden(K_GRUEN)
If GesKunden > 0 Then
  ApoCWerte(129) = CDbl(cKunden(K_GRUEN)) / GesKunden * 100#
End If
ApoCWerte(130) = cKunden(K_PRIV)
If GesKunden > 0 Then
  ApoCWerte(131) = CDbl(cKunden(K_PRIV)) / GesKunden * 100#
End If
ApoCWerte(138) = nUmsatz(nU_GES)
ApoCWerte(139) = nUmsatz(nU_REZ)
ApoCWerte(140) = nUmsatz(nU_BAR)
ApoCWerte(141) = nUmsatz(nU_PRIV) - nUmsatz(nU_GRUEN)
ApoCWerte(142) = nUmsatz(nU_GRUEN)
ApoCWerte(143) = nUmsatz(nU_PRIV)
'................



'Dim h$
'h = ""
'
'h = h + "Summe: " + Format(Summe, "0.00") + vbCrLf
'h = h + "PrivUst: " + Format(PrivUst, "0.00") + vbCrLf
'h = h + "RezAnz: " + Format(RezAnz, "0") + vbCrLf
'h = h + "GebBetSum: " + Format(GebBetSum, "0.00") + vbCrLf
'h = h + "GebSum: " + Format(GebSum, "0") + vbCrLf
'h = h + "E7Pr: " + Format(E7Pr, "0.00") + vbCrLf
'h = h + "ERez: " + Format(ERez, "0.00") + vbCrLf
'h = h + "BarErtrag: " + Format(BarErtrag, "0.00") + vbCrLf
'h = h + "PrivRezErtrag: " + Format(PrivRezErtrag, "0.00") + vbCrLf
'h = h + "RezErtrag: " + Format(RezErtrag, "0.00") + vbCrLf
'h = h + "BarSumme: " + Format(BarSumme, "0.00") + vbCrLf
'h = h + "RezRausVK: " + Format(RezRausVK, "0.00") + vbCrLf
'h = h + "RezRausGeb: " + Format(RezRausGeb, "0.00") + vbCrLf
'h = h + "mkz: " + mkz + vbCrLf
'h = h + "KdOK: " + Format(KdOK, "0") + vbCrLf
'h = h + "MinusKd: " + Format(MinusKd, "0") + vbCrLf
'h = h + "Betriebsausgabe: " + Format(Betriebsausgabe, "0") + vbCrLf
'h = h + "SollKd: " + Format(SollKd, "0") + vbCrLf
'h = h + "Gr¸nRezErtrag: " + Format(Gr¸nRezErtrag, "0.00") + vbCrLf
'h = h + "Umw1: " + Format(Umw1, "0.00") + vbCrLf
'h = h + "Umw2: " + Format(Umw2, "0.00") + vbCrLf
'h = h + "ANSGAnz: " + Format(ANSGAnz, "0") + vbCrLf
'
'h = h + "Packungen: "
'For i = 0 To UBound(Packungen)
'    h = h + Str(Packungen(i))
'Next i
'h = h + vbCrLf
'
'h = h + "cUmsatz: "
'For i = 0 To UBound(cUmsatz)
'    h = h + Format(cUmsatz(i), " 0.00")
'Next i
'h = h + vbCrLf
'
'h = h + "cSpanne: "
'For i = 0 To UBound(cSpanne)
'    h = h + Format(cSpanne(i), " 0.00")
'Next i
'h = h + vbCrLf
'
'h = h + "cErtrag: "
'For i = 0 To UBound(cErtrag)
'    h = h + Format(cErtrag(i), " 0.00")
'Next i
'h = h + vbCrLf
'
'h = h + "cKunden: "
'For i = 0 To UBound(cKunden)
'    h = h + Str(cKunden(i))
'Next i
'h = h + vbCrLf
'
'h = h + "nUmsatz: "
'For i = 0 To UBound(nUmsatz)
'    h = h + Format(nUmsatz(i), " 0.00")
'Next i
'h = h + vbCrLf
'
'MsgBox (h)
    
Call DefErrPop
End Function

Public Sub SQLSelect(d As adodb.Recordset, c As adodb.Connection, s As String)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SQLSelect " + s)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
If (Err.Number = (999 + vbObjectError)) Then End
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
'On Error GoTo 0
'Err.Raise 999 + vbObjectError, "DSK.VBP", "Fehler in DLL"
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

On Error Resume Next
d.Close
On Error GoTo DefErr
d.Open s, c
Call DefErrPop
End Sub

Public Function dCheckNull(f As Variant) As Double
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("dCheckNull")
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
On Error Resume Next
If Not IsNull(f) Then
  dCheckNull = f
End If
Call DefErrPop
End Function

Public Function sCheckNull(f As Variant) As String
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("sCheckNull")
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
On Error Resume Next
If Not IsNull(f) Then
  sCheckNull = f
End If
Call DefErrPop

End Function

Function IstEchtePZN(pzn As Long) As Boolean

If pzn <> 9999999 And pzn <> 99999999 Then IstEchtePZN = True

End Function


Sub DebugFile(Text As String, Optional Dateiname As String = "WVKDEB.$$$")

'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DebugFile")
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
If (Err.Number = (999 + vbObjectError)) Then End
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
'On Error GoTo 0
'Err.Raise 999 + vbObjectError, "DSK.VBP", "Fehler in DLL"
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim s As String
Dim fhdeb As Long

fhdeb = FreeFile
Open Dateiname For Append Shared As #fhdeb
Print #fhdeb, s; Text
Close #fhdeb
Call DefErrPop
End Sub

'Function RezGeb÷(d As Date) As Double
'
'RezGebRec.index = "PrimaryKey"
'RezGebRec.Seek "<=", d
'If RezGebRec.NoMatch Then RezGebRec.MoveFirst
'RezGeb÷ = RezGebRec!Rezeptgeb¸hr
'
'End Function


