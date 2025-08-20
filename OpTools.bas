Attribute VB_Name = "modOpTools"
Option Explicit

Declare Function OemToChar Lib "user32" Alias "OemToCharA" (ByVal lpszSrc As String, ByVal lpszDst As String) As Long
Declare Function CharToOem Lib "user32" Alias "CharToOemA" (ByVal lpszSrc As String, ByVal lpszDst As String) As Long
Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As Any, ByVal lpString As Any, ByVal lpFileName As String) As Long
Declare Sub RoundRect Lib "gdi32" (ByVal hdc&, ByVal x1&, ByVal Y1&, ByVal x2&, ByVal Y2&, ByVal x3&, ByVal y3&)
Declare Function GetDiskFreeSpaceEx Lib "kernel32" Alias "GetDiskFreeSpaceExA" (ByVal Path As String, ByVal UserFree As Any, ByVal TotalSize As Any, ByVal TotalFree As Any) As Long
Declare Function GetDiskFreeSpace Lib "kernel32" Alias "GetDiskFreeSpaceA" (ByVal lpRootPathName As String, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTtoalNumberOfClusters As Long) As Long
Declare Function GetFileSize Lib "kernel32" (ByVal hFile As Long, lpFileSizeHigh As Long) As Long
'Declare Function SHAppBarMessage Lib "shell32.dll" (ByVal dwMessage As Long, pData As APPBARDATA) As Long
Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" _
(ByVal uAction As Long, ByVal uParam As Long, lpvParam As Any, ByVal fuWinIni As Long) As Long
Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long

Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, lpExitCode As Long) As Long
Declare Function GetWindow Lib "user32" (ByVal hWnd As Long, ByVal wCmd As Long) As Long
Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hWnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
Declare Function GetWindowTextLength Lib "user32" Alias "GetWindowTextLengthA" (ByVal hWnd As Long) As Long
Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As Long, lpdwProcessId As Long) As Long
Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As Long, ByVal uExitCode As Long) As Long

Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" (ByVal lpFileName As String, lpFindFileData As WIN32_FIND_DATA) As Long
Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileA" (ByVal hFindFile As Long, lpFindFileData As WIN32_FIND_DATA) As Long
Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long

Declare Function GetDriveType Lib "kernel32" Alias "GetDriveTypeA" (ByVal nDrive As String) As Long

Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (hpvDest As Any, hpvSource As Any, ByVal cbcopy As Long)
Declare Function WinCopyFile Lib "kernel32" Alias "CopyFileA" (ByVal lpExistingFileName As String, ByVal lpNewFileName As String, ByVal bFailIfExists As Long) As Long

Declare Function GetVersionExA Lib "kernel32" (lpVersionInformation As OSVERSIONINFO) As Long

Type OSVERSIONINFO
        dwOSVersionInfoSize As Long
        dwMajorVersion As Long
        dwMinorVersion As Long
        dwBuildNumber As Long
        dwPlatformId As Long
        szCSDVersion As String * 128      '  Maintenance string for PSS usage
End Type


Declare Sub DxToIEEEd Lib "mbfiee32.dll" (mbf As Double)
Declare Sub DxToIEEEs Lib "mbfiee32.dll" (mbf As Single)
Declare Sub DxToMBFd Lib "mbfiee32.dll" (ieee As Double)
Declare Sub DxToMBFs Lib "mbfiee32.dll" (ieee As Single)

Public Const MAX_PATH = 260
Public Const MAXDWORD = &HFFFF
Public Const INVALID_HANDLE_VALUE = -1
Public Const FILE_ATTRIBUTE_DIRECTORY = &H10

Public Const GMEM_MOVEABLE = &H2
Public Const GMEM_ZEROINIT = &H40
Public Const GHND = (GMEM_MOVEABLE Or GMEM_ZEROINIT)

'Windows-Message
Public Const WM_MOUSEMOVE = &H200

'Mausklicks
Public Const WM_LBUTTONDBLCLK = &H203   'Double-click
Public Const WM_LBUTTONDOWN = &H201     'Button down
Public Const WM_RBUTTONDBLCLK = &H206   'Double-click
Public Const WM_RBUTTONDOWN = &H204     'Button down


Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long


Public Const WAWI_DB = "wawidat.mdb"
Public Const MERKZETTEL_DB = "merkzett.mdb"


Type FILETIME
        dwLowDateTime As Long
        dwHighDateTime As Long
End Type

Type WIN32_FIND_DATA
        dwFileAttributes As Long
        ftCreationTime As FILETIME
        ftLastAccessTime As FILETIME
        ftLastWriteTime As FILETIME
        nFileSizeHigh As Long
        nFileSizeLow As Long
        dwReserved0 As Long
        dwReserved1 As Long
        cFileName As String * MAX_PATH
        cAlternate As String * 14
End Type

Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Public Const PHYSICALHEIGHT = 111 '  Physical Height in device units
Public Const PHYSICALOFFSETX = 112 '  Physical Printable Area x margin
Public Const PHYSICALOFFSETY = 113 '  Physical Printable Area y margin
Public Const PHYSICALWIDTH = 110 '  Physical Width in device units
Public Const LOGPIXELSX = 88        '  Logical pixels/inch in X
Public Const LOGPIXELSY = 90        '  Logical pixels/inch in Y
Public Const HORZRES = 8            '  Horizontal width in pixels
Public Const HORZSIZE = 4           '  Horizontal size in millimeters
Public Const VERTRES = 10           '  Vertical width in pixels
Public Const VERTSIZE = 6           '  Vertical size in millimeters

Declare Function PlaySound Lib "winmm.dll" Alias "PlaySoundA" (ByVal lpszName As String, ByVal hModule As Long, ByVal dwFlags As Long) As Long
Public Const SND_FILENAME = &H20000     '  name is a file name
Public Const SND_ASYNC = &H1         '  play asynchronously


Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Type APPBARDATA
    cbSize As Long
    hWnd As Long
    uCallBackMessage As Long
    uEdge As Long
    rc As RECT
    lParam As Long
End Type

Type DruckSpalteStruct
    Titel As String * 20
    TypStr As String * 50
    BreiteX As Integer
    StartX As Long
    Ausrichtung As String * 1
    Attrib As Byte
End Type


Public Const FRMSCROLLHEIGHT% = 450

Public Const EDIT_GANZ = 0
Public Const EDIT_ALLES = 1
Public Const EDIT_UHR = 2
Public Const EDIT_KOMMA = 4
Public Const EDIT_ABLAUF = 5
Public Const EDIT_GANZ_NEGATIV = 6
Public Const EDIT_TTMM = 9
Public Const EDIT_DATUM = 10
Public Const EDIT_ALT_DATUM = 11
Public Const EDIT_LIEF = 21
Public Const EDIT_PHC_TYP = 22

Public Const ANZMATCHKONVERTIERUNGEN = 24

Public Const WININFO_INI = "\USER\WININFO.INI"
Public Const GLOBAL_SECTION = "Global"

'Declare constants used by GetWindow.
Global Const GW_HWNDFIRST = 0
Global Const GW_HWNDLAST = 1
Global Const GW_HWNDNEXT = 2
Global Const GW_HWNDPREV = 3
Global Const GW_OWNER = 4
Global Const GW_CHILD = 5

Public LINKSX%
Public TITELY%
Public BUTTONX%
Public BUTTONY%

Global ApplId$

Global buf$
Global grecno&

Public TaxeLw$, CdLw$, LwK$

'Public TaxeDB As Database
'Public TaxeRec As Recordset
'Public TaxeOk%

Public CdUpdateAbbruch%

Public BildFaktor!, BildFaktor2!

Public cmd$
Public FabsErrf%
Public FabsRecno&
Public IndexBelegt%(20)

Public fName$
Public fSize%

Public user$

Public Fistam1$, Fistam2$, Benutz$, Land$

Public DruckSeite%

Public LabelX%, LabelY%, FlexY%, CmdX%, CmdY%

Public UserSection$

Public DruckerFistamY%
Public AnzDruckSpalten%
Public DruckSpalte() As DruckSpalteStruct
Public DruckFontSize%
Public AktDruckModus%

Public StartZeit!
Public AnzUpdateIndexZeilen%

Public INI_DATEI$

Public FortschrittAbbruch%
Public FortschrittModus%

Public iMwst(4) As Byte

Private Const DefErrModul = "OPTOOLS.BAS"

Function MKDatum(ByVal d As Date) As String

Dim S As String

's = MKI(CLng(d) - 26298&)

MKDatum = Right(S, 1) + Left(S, 1)

End Function

Function MKDate$(iDatum%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MKDate$")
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
Dim d$

d$ = MKI$(iDatum%)
MKDate$ = Right$(d$, 1) + Left$(d$, 1)

Call DefErrPop
End Function

Function iDate%(sDatum$)
Dim x%, xd%, xm%, xy%
Dim xdatum$

'* 1.1.1972 (= 1) bis 31.12.2049 (=28490)
x% = 0: xdatum$ = sDatum$
If (Len(xdatum$) = 6) Then
    Do
        x% = InStr(xdatum$, " ")
        If (x% > 0) Then Mid$(xdatum$, x%, 1) = "0"
    Loop While x% > 0
    xd% = xVal(Mid$(xdatum$, 1, 2))
    xm% = xVal(Mid$(xdatum$, 3, 2))
    xy% = xVal(Mid$(xdatum$, 5, 2))
    If (xy% < 50) Then xy% = xy% + 2000 Else xy% = xy% + 1900
    x% = Int(365.25 * (xy% - 1972) + 0.75) + Int(30.55 * xm% - 29.95 + 0.001)
    x% = x% + 2 * (xm% > 2) + xd% - ((xm% > 2) And xy% / 4 = Int(xy% / 4))
    If (xdatum$ <> sDate$(CLng(x%))) Then x% = 0
End If
iDate% = x%

End Function

Function sDate$(iDatum&)
Dim i%, xy%, XN%, xm%, xd%
Dim datum$

'* 1.1.1972 bis 31.12.2049 !!

datum$ = ""
'If iDatum& >= 1 And iDatum& <= 28490 Then
    xy% = Int((iDatum& - 1) / 365.25) + 1972
    XN% = iDatum& - Int(365.25 * (xy% - 1972) + 0.75)
    xm% = Int((XN% + 31) / 30)
    If Int(30.55 * xm% - 29.95 + 0.001) + 2 * (xm% > 2) - (xm% > 2 And xy% / 4 = Int(xy% / 4)) >= XN% Then xm% = xm% - 1
    xd% = XN% - Int(30.55 * xm% - 29.95 + 0.001) - 2 * (xm% > 2) + ((xm% > 2) And (xy% Mod 4) = 0)
    
    If xy% > 1999 Then xy% = xy% - 2000 Else xy% = xy% - 1900
    datum$ = Right$(Str$(xd%), 2) + Right$(Str$(xm%), 2) + Right$(Str$(xy%), 2)
    For i% = 1 To 6
      If Mid$(datum$, i%, 1) = " " Then Mid$(datum$, i%, 1) = "0"
    Next i%
'End If

sDate$ = datum$

End Function

Public Function xVal(ByVal x As String) As Double
Dim i As Integer
Dim j As Integer

i = InStr(x, ",")
j = InStr(x, ".")

If i > 0 Then
  If j = 0 Then
    Mid(x, i, 1) = "."
  Else
    'erst die Tausendertrennzeichen weg
    While j > 0
      x = Left(x, j - 1) + Mid(x, j + 1)
      j = InStr(x, ".")
    Wend
    i = InStr(x, ",")
    Mid(x, i, 1) = "."
  End If
End If
xVal = Val(x)

End Function

Function MKI$(x%)
Dim temp$

temp$ = String(2, 0)
CopyMemory ByVal temp$, x%, 2
MKI$ = temp$

End Function

Function MKL$(x&)
Dim temp$

temp$ = String(4, 0)
CopyMemory ByVal temp$, x&, 4
MKL$ = temp$

End Function

Function FileExist%(sDatei$)
Dim SearchHandle&
Dim FindDataRec As WIN32_FIND_DATA

SearchHandle& = FindFirstFile(sDatei$, FindDataRec)
FileExist% = (SearchHandle& <> INVALID_HANDLE_VALUE)

End Function

Sub InitFont(frm As Form)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitFont")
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
Dim c As Control

On Error Resume Next
For Each c In frm.Controls
    c.Font.Name = fName$
    c.Font.Size = fSize%
    
    If (TypeOf c Is TextBox) Or (TypeOf c Is Label) Or (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
        frm.Font.Name = c.Font.Name
        frm.Font.Size = c.Font.Size
        frm.Font.Bold = c.Font.Bold
        c.Height = frm.TextHeight("Äg") + 60
        If (TypeOf c Is TextBox) Then
        ElseIf (TypeOf c Is Label) Then
            c.Width = frm.TextWidth(c.Caption) + 90
        Else
            c.Width = frm.TextWidth(c.Caption) + 600
        End If
    End If
Next
On Error GoTo 0

frm.Font.Name = fName$
frm.Font.Size = fSize%
frm.Font.Bold = False

Call DefErrPop
End Sub


Function CVI%(x$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CVI%")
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
Dim temp%

CopyMemory temp%, ByVal x$, 2
CVI% = temp%

Call DefErrPop
End Function

Function CVL&(x$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CVL&")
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
Dim temp&

CopyMemory temp&, ByVal x$, 4
CVL& = temp&

Call DefErrPop
End Function

Function CVS!(x$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CVS!")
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
Dim temp!

CopyMemory temp!, ByVal x$, 4
Call DxToIEEEs(temp!)
CVS! = temp!

Call DefErrPop
End Function

Function CVD#(x$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CVD#")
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
Dim temp#

CopyMemory temp#, ByVal x$, 8
Call DxToIEEEd(temp#)
CVD# = temp#

Call DefErrPop
End Function

Function MKD$(x#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MKD$")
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

temp$ = String(8, 0)
Call DxToMBFd(x#)
CopyMemory ByVal temp$, x#, 8
MKD$ = temp$

Call DefErrPop
End Function

Function CVDat%(cDatum$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CVDat%")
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
Dim d$

d$ = Right$(cDatum$, 1) + Left$(cDatum$, 1)
CVDat% = CVI%(d$)

Call DefErrPop
End Function

Function CVDatum$(cDatum$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CVDatum$")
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
Dim d$

d$ = Right$(cDatum$, 1) + Left$(cDatum$, 1)
d$ = sDate$(CVI%(d$))
If Len(d$) < 6 Then
    d$ = Space$(8)
Else
    d$ = DateLong$(d$)
End If
CVDatum$ = d$

Call DefErrPop
End Function

Function CVDatum2$(ByVal iDatum%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CVDatum2$")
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
Dim d$

d$ = sDate$(CLng(iDatum%))
If Len(d$) < 6 Then
    d$ = Space$(8)
Else
    d$ = DateLong$(d$)
End If
CVDatum2$ = d$

Call DefErrPop
End Function

Function DateLong$(sDatum$)
Dim yy%

yy% = Val(Right$(sDatum$, 2))
If yy% >= 50 Then yy% = yy% + 1900 Else yy% = yy% + 2000
DateLong$ = Right$(Str$(yy%), 4) + Mid$(sDatum$, 3, 2) + Left$(sDatum$, 2)

End Function

Function uInt&(x%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("uInt&")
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
Dim ret&

ret& = CLng(x%)
If (x% < 0) Then
    ret& = ret& + 65536
End If

uInt& = ret&

Call DefErrPop
End Function

Function fnInt%(x&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("fnInt%")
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

fnInt% = Int(x& + (x& > 32767) * 65536)

Call DefErrPop
End Function

Function FileOpen%(fName$, fAttr$, Optional modus$ = "B", Optional SATZLEN% = 100)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FileOpen%")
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
Dim Handle%

On Error Resume Next
FileOpen% = False
Handle% = FreeFile

fAttr$ = UCase(fAttr$)

If (fAttr$ = "R") Then
    If (modus$ = "B") Then
        Open fName$ For Binary Access Read Shared As #Handle%
    Else
        Open fName$ For Random Access Read Shared As #Handle% Len = SATZLEN%
    End If
    If (Err = 0) Then
        If (LOF(Handle%) = 0) Then
            Close #Handle%
            Kill (fName$)
            Err.Raise 53
        Else
            Call iLock(Handle%, 1)
            Call iUnLock(Handle%, 1)
        End If
    End If
ElseIf (fAttr$ = "W") Then
    If (modus$ = "B") Then
        Open fName$ For Binary Access Write As #Handle%
    Else
        Open fName$ For Random Access Write As #Handle% Len = SATZLEN%
    End If
ElseIf (fAttr$ = "RW") Then
    If (modus$ = "B") Then
        Open fName$ For Binary Access Read Write Shared As #Handle%
    Else
        Open fName$ For Random Access Read Write Shared As #Handle% Len = SATZLEN%
    End If
    Call iLock(Handle%, 1)
    Call iUnLock(Handle%, 1)
ElseIf (fAttr$ = "RWL") Then
    If (modus$ = "B") Then
        Open fName$ For Binary Access Read Write Lock Read Write As #Handle%
    Else
        Open fName$ For Random Access Read Write Lock Read Write As #Handle% Len = SATZLEN%
    End If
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
    Call DefErrAnswer(Err.Source, Err.Number, Err.Description + " (" + fName$ + ")", DefErrModul, 1)
    End
End If

Call DefErrPop
End Function

Sub iLock(file As Integer, SatzNr&)
Dim LockTime As Date
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("iLock")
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
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Lock #file, SatzNr&

Call DefErrPop
End Sub

Sub iUnLock(file As Integer, SatzNr&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("iUnLock")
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

Unlock #file, SatzNr&

Call DefErrPop
End Sub

Function SucheFreienIndex%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SucheFreienIndex%")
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

ret% = -1

For i% = 20 To 0 Step -1
    If (IndexBelegt%(i%) = 0) Then
        IndexBelegt%(i%) = True
        ret% = i%
        Exit For
    End If
Next i%

SucheFreienIndex% = ret%

Call DefErrPop
End Function

Function IndexCreate1%(iName$, iHandle%, iKeyLen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexCreate1%")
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
Dim ind%, iInd%, ret%
Dim FullName$

ret% = -1

ind% = InStr(iName$, "\")
If (ind% <= 0) Then
    FullName$ = CurDir + "\" + iName$
Else
    FullName$ = iName$
End If
On Error Resume Next
Kill FullName$
On Error GoTo DefErr
Do
    ind% = InStr(FullName$, "\")
    If (ind% > 0) Then
        Mid$(FullName$, ind%, 1) = "/"
    Else
        Exit Do
    End If
Loop

iInd% = SucheFreienIndex
If (iInd% >= 0) Then
    iHandle% = iInd%
    cmd$ = "C\" + RTrim$(FullName$) + "\" + Mid$(Str$(iKeyLen%), 2) + "\1\A\" + Mid$(Str$(iInd%), 2)
'    ret% = clsfabs.Cmnd(cmd$, FabsRecno&)
    ret = 99
End If

If (ret% <> 0) Then
    Call DefErrAnswer("", (ret%), cmd$, DefErrModul, 1)
    End
'    Call MsgBox("Index-Fehler" + Str$(ret%) + " bei Befehl " + vbCr + cmd$, vbCritical, "IndexOpen")
End If

IndexCreate1% = ret%

Call DefErrPop
End Function

Function IndexOpen%(iName$, iHandle%, Optional MitReorg% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexOpen%")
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
Dim ind%, iInd%, ret%
Dim FullName$

ind% = InStr(iName$, "\")
If (ind% <= 0) Then
    FullName$ = CurDir + "\" + iName$
Else
    FullName$ = iName$
End If

ret% = 22
If (Dir$(FullName$) <> "") Then
    If (CalcFileSize(FullName$) >= 1024) Then
        ret% = -1
    End If
End If


If (ret% = -1) Then
    Do
        ind% = InStr(FullName$, "\")
        If (ind% > 0) Then
            Mid$(FullName$, ind%, 1) = "/"
        Else
            Exit Do
        End If
    Loop
    
    iInd% = SucheFreienIndex
    If (iInd% >= 0) Then
        iHandle% = iInd%
        cmd$ = "O\" + RTrim$(FullName$) + "\" + Mid$(Str$(iInd%), 2)
'        ret% = clsfabs.Cmnd(cmd$, FabsRecno&)
        ret = 99
    End If
End If

    
If (ret% <> 0) Then
    Call DefErrAnswer("", (ret%), "(" + iName$ + ")", DefErrModul, 1)
    End
End If

IndexOpen% = ret%

Call DefErrPop
End Function

Function IndexClose%(ind%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexClose%")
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
Dim iRecno&

FabsErrf% = 0
If (ind% > 0) Then
    cmd$ = "K\" + Mid$(Str$(ind%), 2)
'    FabsErrf% = clsfabs.Cmnd(cmd$, iRecno&)
    FabsErrf = 99
    IndexBelegt%(ind%) = False
End If
ind% = 0

IndexClose% = FabsErrf%

Call DefErrPop
End Function

Function IndexGeneric1%(ind%, key$, FabsRecno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexGeneric1%")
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

cmd$ = "G\1\" + Mid$(Str$(ind%), 2) + "\" + key$
'FabsErrf% = clsfabs.Cmnd(cmd$, FabsRecno&)
FabsErrf = 99

IndexGeneric1% = FabsErrf%

Call DefErrPop
End Function

Function IndexSearch1%(ind%, key$, FabsRecno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexSearch1%")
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
Dim S$

cmd$ = "S\1\" + Mid$(Str$(ind%), 2) + "\" + key$
'FabsErrf% = clsfabs.Cmnd(cmd$, FabsRecno&)
FabsErrf = 99
IndexSearch1% = FabsErrf%

Call DefErrPop
End Function

Function IndexFirst1%(ind%, FabsRecno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexFirst1%")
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

cmd$ = "F\1\" + Mid$(Str$(ind%), 2)
'FabsErrf% = clsfabs.Cmnd(cmd$, FabsRecno&)
FabsErrf = 99

IndexFirst1% = FabsErrf%

Call DefErrPop
End Function

Function IndexNext1%(ind%, AltRecno&, key$, FabsRecno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexNext1%")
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

cmd$ = "A\1\" + Mid$(Str$(AltRecno&), 2) + "\" + Mid$(Str$(ind%), 2) + "\" + key$
'FabsErrf% = clsfabs.Cmnd(cmd$, FabsRecno&)
FabsErrf = 99

IndexNext1% = FabsErrf%

Call DefErrPop
End Function

Function IndexInsert1%(ind%, key$, FabsRecno&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("IndexInsert1%")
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

cmd$ = "I\" + Mid$(Str$(ind%), 2) + "\" + key$
'FabsErrf% = clsfabs.Cmnd(cmd$, FabsRecno&)
FabsErrf = 99

IndexInsert1% = FabsErrf%

Call DefErrPop
End Function

Function CalcFileSize&(FileName$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CalcFileSize&")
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
Dim SearchHandle&
Dim FindDataRec As WIN32_FIND_DATA

SearchHandle& = FindFirstFile(FileName$, FindDataRec)
If (SearchHandle& = INVALID_HANDLE_VALUE) Then
    CalcFileSize& = 0&
Else
    CalcFileSize& = FindDataRec.nFileSizeHigh * MAXDWORD + FindDataRec.nFileSizeLow
End If
erg% = FindClose(SearchHandle&)

Call DefErrPop
End Function

Sub StartAnimation(hForm As Object, Optional text$ = "Aufgabe wird bearbeitet ...")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StartAnimation")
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

With hForm
    .MousePointer = vbHourglass
    .aniAnimation.Open "findfile.avi"
    .lblAnimation.Caption = text$
    .picAnimationBack.Left = (.ScaleWidth - .picAnimationBack.Width) / 2
    .picAnimationBack.Top = (.ScaleHeight - .picAnimationBack.Height) / 2
'    .picAnimationBack.Left = .Left + (.ScaleWidth - .picAnimationBack.Width) / 2
'    .picAnimationBack.Top = .Top + (.ScaleHeight - .picAnimationBack.Height) / 2
    .picAnimationBack.Visible = True
    .aniAnimation.Play
    .Refresh
End With

Call DefErrPop
End Sub

Sub StopAnimation(hForm As Object)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StopAnimation")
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

With hForm
    .aniAnimation.Stop
    .picAnimationBack.Visible = False
    .MousePointer = vbDefault
End With

Call DefErrPop
End Sub



Sub DecodPfade()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DecodPfade")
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
Dim PDATEI%, erg%
Dim l&
Dim S$, h$, h2$

TaxeLw$ = "Y"
CdLw$ = "Y"
LwK$ = "K"

S$ = "pdatei.dat"
'PDATEI% = FileOpen%(s$, "R")
'If (PDATEI% = False) Then
If (Dir$(S$) = "") Then
    erg% = MsgBox("Datei " + S$ + " ist nicht vorhanden !", vbCritical)
    End
End If
PDATEI% = FileOpen(S$, "R")

Seek PDATEI%, 895
Get PDATEI%, , TaxeLw$
Seek PDATEI%, 1271
Get PDATEI%, , CdLw$
Seek PDATEI%, 1273
Get PDATEI%, , LwK$
Close PDATEI%

Call DefErrPop
End Sub

Sub ReadMwSt()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ReadMwSt")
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
Dim PDATEI%, j%
Dim S$, iPD2$, x$
Dim PdateiFix As String * 30

S$ = "pdatei.dat"
PDATEI% = FileOpen(S$, "R", "R", Len(PdateiFix))
If (PDATEI% > 0) Then
    Get #PDATEI%, 2, PdateiFix$: iPD2$ = PdateiFix
    x$ = Mid$(iPD2$, 15, 4)
    For j% = 1 To 4
        iMwst(j%) = Asc(Mid$(x$, j%, 1))
    Next j%
    
    Close #PDATEI%
End If

Call DefErrPop
End Sub



Sub HoleFirmenStamm()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleFirmenStamm")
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
Dim Fistam%, S$, erg%, buf$

S$ = "fistam.dat"
If (Dir$(S$) = "") Then
    erg% = MsgBox("Datei " + S$ + " ist nicht vorhanden !", vbCritical)
    End
End If
Fistam% = FileOpen(S$, "R")

buf$ = Space$(45)
Get Fistam%, , buf$
Land$ = Mid(buf$, 18, 1)
If (Land$ = "A") Then
    Close Fistam%
    S$ = "fistamop.dat"
    If (Dir$(S$) = "") Then
        erg% = MsgBox("Datei " + S$ + " ist nicht vorhanden !", vbCritical)
        End
    End If
    Fistam% = FileOpen(S$, "R")
    Get Fistam%, , buf$
End If

Get Fistam%, , buf$
Fistam1$ = RTrim$(buf$)
Call OemToChar(Fistam1$, Fistam1$)
Get Fistam%, , buf$
Fistam2$ = RTrim$(buf$)
Call OemToChar(Fistam2$, Fistam2$)
Get Fistam%, , buf$
Benutz$ = RTrim$(buf$)
Close Fistam%

Call DefErrPop
End Sub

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

Function GetLastKey$(KeyLen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetLastKey$")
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

'GetLastKey$ = clsfabs.LastKey(KeyLen%)
GetLastKey = String("A", KeyLen)

Call DefErrPop
End Function

Public Function Ansi2Oem$(ByVal sOrgText As String)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Ansi2Oem$")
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
Dim S As String
Dim l As Long

S = Space(Len(sOrgText))
If Len(sOrgText) > 0 Then l = CharToOem(sOrgText, S)
Ansi2Oem = S

Call DefErrPop
End Function

Public Function Oem2Ansi(sOrgText As String) As String
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Oem2Ansi")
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
Dim S As String
Dim l As Long

S = Space(Len(sOrgText))
If Len(sOrgText) > 0 Then
  l = OemToChar(sOrgText, S)
End If
Oem2Ansi = S

Call DefErrPop
End Function

Function SqlPzn(ByVal S As String, Optional IstZahl% = True) As String
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlPzn " + S)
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

ret = CStr(xVal(S))
If (IstZahl) Then
Else
    ret = Right$(String(7, "0") + ret, 7)
End If
SqlPzn = ret$

Call DefErrPop
End Function

'Sub ExecDosJob(ProgName$)
'Dim process As New clsProcess
'
'process.ProgramName = ProgName$
'process.Arguments = ""
'process.Exec
'Do While Not process.IsTerminated
'    DoEvents
'Loop
'Set process = Nothing
'
'End Sub


Function FNX#(Wert#)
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

FNX# = Sgn(Wert#) * CDbl(Int(Abs(Wert#) * 100# + 0.501) / 100#)

Call DefErrPop
End Function


Function uFormat(ByVal Wert As Double, ByVal maske As String) As String
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("uFormat")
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
Dim S As String
Dim i As Integer
Dim Stellen As Integer

Stellen = Len(maske)
S = Format(Abs(Wert), maske)
S = LTrim(S)
If Wert < 0 Then S = "-" + S
''GS: LTRIM genügt nicht bei negativen Zahlen, da minus ganz vorne steht --> Leerzeichen fressen
'i = InStr(s, " ")
'While Len(s) > Stellen And i > 0
'  s = Left(s, i - 1) + Mid(s, i + 1)
'  i = InStr(s, " ")
'Wend
If Len(S) < Stellen Then S = Right(Space(Stellen) + S, Stellen)
i = InStr(S, ","): If i > 0 Then Mid(S, i, 1) = "."
uFormat = S

Call DefErrPop
End Function

Function EnvironUSER$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EnvironUSER$")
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
Dim h$, ret$, sClientName$

ret = Environ$("USER")

sClientName = Trim(Environ$("CLIENTNAME"))
If (sClientName <> "") Then
    h$ = "01"
    l& = GetPrivateProfileString("ComputerNr", sClientName, "01", h$, 3, CurDir + "\OpUser.ini")
    ret = CStr(Val(h))
End If

EnvironUSER = ret

Call DefErrPop
End Function



