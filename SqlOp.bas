Attribute VB_Name = "modSqlOp"
Option Explicit

Private Const PLATFORM_ID_DOS = 300
Private Const PLATFORM_ID_OS2 = 400
Private Const PLATFORM_ID_NT = 500
Private Const PLATFORM_ID_OSF = 600
Private Const PLATFORM_ID_VMS = 700

Private Type WKSTA_INFO_102
   wki100_platform_id As Long
   pwki100_computername As Long
   pwki100_langroup As Long
   wki100_ver_major As Long
   wki100_ver_minor As Long
   pwki102_lanroot As Long
   wki102_logged_on_users As Long
End Type

Declare Function NetWkstaGetInfo Lib "netapi32" (ByVal servername As String, ByVal level As Long, lpBuf As Any) As Long
'Declare Function NetApiBufferFree Lib "netapi32" (ByVal Buffer As Long) As Long
'Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (hpvDest As Any, ByVal hpvSource As Long, ByVal cbCopy As Long)

Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
Declare Function NetServerEnum Lib "netapi32" (strServername As Any, ByVal level As Long, bufptr As Long, ByVal prefmaxlen As Long, entriesread As Long, totalentries As Long, ByVal servertype As Long, strDomain As Any, resumehandle As Long) As Long
Declare Function NetApiBufferFree Lib "Netapi32.dll" (ByVal lpBuffer As Long) As Long
'Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Const SV_TYPE_SERVER As Long = &H2
Const SV_TYPE_SQLSERVER As Long = &H4
Type SV_100
    platform As Long
    Name As Long
End Type

Public Const SQL_TAXE = 0
Public Const SQL_LIEFERANTEN = 1
Public Const SQL_ARTIKEL = 2
Public Const SQL_WAWI = 3

'Public SqlServer$
'Public ConnectionString$, SqlConnectionstring$(1)
'Public SqlServerDataPath$, NetworkDataPath$
'Public SqlDatabase$(3), SqlServerAktiv%(3)
'Public SqlConnectErg%
'Public GlobalConn As New ADODB.Connection
'Public GlobalComm As New ADODB.Command

'''''
Public SqlServers$(10), SqlConnectionString$(10)
Public AnzSqlServers%

Public SqlServerDataPath$, NetworkDataPath$
Public SqlServerDB$(100)
Public SqlServerDBind%(100)
Public SqlSuffix$(10)
Public TaxeDatum$

'Dim SqlError&
'Dim SqlErrorDesc$

Dim SqlConnectErg%

Dim GlobalConn(10) As New ADODB.Connection
Dim GlobalComm(10) As New ADODB.Command

Public SqlDatabase$(3)
Public SqlServerAktiv%(3)
'''''

Public lRecs&

Private Const DefErrModul = "SqlOp.bas"

Function SqlInit%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlInit%")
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
Dim ret%, erg%, SqlServerNötig%, j%
Dim h$, h2$

Dim l As Long
Dim entriesread As Long
Dim totalentries As Long
Dim hREsume As Long
Dim bufptr As Long
Dim level As Long
Dim prefmaxlen As Long
Dim lType As Long
Dim domain() As Byte
Dim i As Long
Dim sv100 As SV_100
Dim strComputername$, strWorkgroup$, strSqlServers$, sPath$, sProtocol$
'Dim SqlServers$(10)
'Dim AnzSqlServers%
Dim tRec As New ADODB.Recordset

Dim sKey$, sSection$, SQLStr$, ConnectionString$, SqlServer$

h$ = Space$(50)
l& = GetPrivateProfileString("LetzteAktionen", "AktiveTaxe", h$, h$, 51, "z:\user\SysManag.ini")
TaxeDatum = Trim$(Left$(h$, l&))
If (TaxeDatum <> "") Then
    TaxeDatum = "_" + TaxeDatum
End If

SqlConnectionString(0) = "Provider=Microsoft.Jet.OLEDB.4.0;"
For i = 1 To 10
    SqlServers(i) = ""
    SqlConnectionString(i) = ""
Next i

For i = 0 To 9
    SqlSuffix(i + 1) = ""
    sKey = "Suffix" + CStr(i + 1)
    h$ = Space(51)
    l& = GetPrivateProfileString("SqlSuffix", sKey, h$, h$, 50, "z:\user\OpDrives.ini")
    h = Trim$(Left$(h$, l&))
    If (Len(h) = 1) Then
        SqlSuffix(i + 1) = UCase(h)
    End If
Next i

sProtocol = ""
For i = 1 To 10
    If (i = 1) Then
        sSection = "SqlServer"
    Else
        sSection = "SqlServer" + CStr(i)
    End If
    h$ = Space$(50)
    l& = GetPrivateProfileString(sSection, "SqlServer", h$, h$, 51, CurDir + "\SqlOp.ini")
    h = Trim$(Left$(h$, l&))
    If (h <> "") Then
        AnzSqlServers = i
        SqlServers(i) = h
        
        If (i = 1) Then
            sSection = "Connection"
        End If
            
        sKey = "Protocol"
        h$ = Space$(50)
        l& = GetPrivateProfileString(sSection, sKey, h$, h$, 51, CurDir + "\SqlOp.ini")
        h = Trim$(Left$(h$, l&))
        If (h <> "") Then
            SqlServers(i) = h + ":" + SqlServers(i)
        ElseIf (sProtocol <> "") Then
            SqlServers(i) = sProtocol + ":" + SqlServers(i)
        End If
        If (i = 1) Then
            sProtocol = h
        End If
            
        ConnectionString = ""
        
        sKey = "Provider"
        h$ = Space$(50)
        l& = GetPrivateProfileString(sSection, "Provider", h$, h$, 51, CurDir + "\SqlOp.ini")
        h = Trim$(Left$(h$, l&))
        If (h = "") Then
            SqlConnectionString(i) = SqlConnectionString(1)
        Else
            ConnectionString = ConnectionString + sKey + "=" + h$ + ";"
            
            sKey = "Integrated Security"
            h$ = Space$(50)
            l& = GetPrivateProfileString(sSection, sKey, h$, h$, 51, CurDir + "\SqlOp.ini")
            h = Trim$(Left$(h$, l&))
            If (h <> "") Then
                ConnectionString = ConnectionString + sKey + "=" + h$ + ";"
            Else
                sKey = "Trusted Connection"
                h$ = Space$(50)
                l& = GetPrivateProfileString(sSection, sKey, h$, h$, 51, CurDir + "\SqlOp.ini")
                h = Trim$(Left$(h$, l&))
                If (h <> "") Then
                    ConnectionString = ConnectionString + sKey + "=" + h$ + ";"
                End If
                
                sKey = "User Id"
                h$ = Space$(50)
                l& = GetPrivateProfileString(sSection, sKey, h$, h$, 51, CurDir + "\SqlOp.ini")
                h = Trim$(Left$(h$, l&))
                If (h <> "") Then
                    ConnectionString = ConnectionString + sKey + "=" + h$ + ";"
                End If
                
                sKey = "Password"
                h$ = Space$(50)
                l& = GetPrivateProfileString(sSection, sKey, h$, h$, 51, CurDir + "\SqlOp.ini")
                h = Trim$(Left$(h$, l&))
                If (h <> "") Then
                    ConnectionString = ConnectionString + sKey + "=" + h$ + ";"
                End If
            End If
        
            sKey = "Initial Catalog"
            h$ = Space$(50)
            l& = GetPrivateProfileString(sSection, sKey, h$, h$, 51, CurDir + "\SqlOp.ini")
            h = Trim$(Left$(h$, l&))
            ConnectionString = ConnectionString + sKey + "=" + h$ + ";"
            SqlConnectionString(i) = ConnectionString
        End If
    Else
        Exit For
    End If
Next i

For i = 0 To UBound(SqlServerDB)
    SqlServerDB(i) = ""
    SqlServerDBind(i) = 0
Next i
j = 0


On Error Resume Next
For i = 1 To AnzSqlServers
    With GlobalConn(i)
        .CursorLocation = adUseServer
        SqlServer = SqlServers(i)
        .ConnectionString = SqlConnectionString(i) + "Data Source=" + SqlServer
        .Open
        If (Err) And (i = 1) Then
            If (InStr(UCase(SqlServer), "EXPRESS") <= 0) Then
                Err.Clear
                SqlServer = SqlServer + "\SQLEXPRESS"
                .ConnectionString = ConnectionString + "Data Source=" + SqlServer
                .Open
            End If
        End If
        If (Err) Then
            Call MsgBox("Keine Verbindung zu SQl-Server '" + SqlServer + "'")
            ret = 0
        Else
            ret = True
            On Error GoTo DefErr
            GlobalComm(i).ActiveConnection = GlobalConn(i)
    
            SQLStr = "SELECT NAME FROM  Sys.DATABASES WHERE database_id>4"
            tRec.Open SQLStr$, GlobalConn(i)
            Do
                If (tRec.EOF) Then
                    Exit Do
                End If
                
                SqlServerDB(j) = tRec!Name
                SqlServerDBind(j) = i
                j = j + 1
                If (j >= 99) Then
                    Exit Do
                End If
        
                tRec.MoveNext
            Loop
            tRec.Close
        End If
    End With
Next i
On Error GoTo DefErr



SqlDatabase(0) = "Taxe" + TaxeDatum
SqlDatabase(1) = "Lieferanten"
SqlDatabase(2) = "Artikel"
SqlDatabase(3) = "Wawi"
For i = 0 To 3
    SqlServerAktiv(i) = SqlCheckDatabase(SqlDatabase(i), 0, True)
Next i

'SqlServerNötig = 0
'For i = 0 To 19
'    sKey = "Database" + CStr(i + 1)
'    h$ = Space(51)
'    l& = GetPrivateProfileString("SqlDatabases", sKey, h$, h$, 50, CurDir + "\SqlOp.ini")
'    h = Trim$(Left$(h$, l&))
'    If (UCase(h) = "LIEFERANTEN") Then
'        SqlServerAktiv(1) = True
'        SqlServerNötig = True
''        Exit For
'    ElseIf (UCase(h) = "ARTIKEL") Then
'        SqlServerAktiv(2) = True
'        SqlServerNötig = True
''        Exit For
'    ElseIf (UCase(h) = "WAWI") Then
'        SqlServerAktiv(3) = True
'        SqlServerNötig = True
''        Exit For
'    End If
'Next i
'SqlServerAktiv(2) = True
'SqlServerAktiv(3) = True
SqlServerNötig = True


If (ret) Then
    sKey = "SqlServer"
    h$ = Space$(50)
    l& = GetPrivateProfileString("DataPath", sKey, h$, h$, 51, CurDir + "\SqlOp.ini")
    h = Trim$(Left$(h$, l&))
    If (h = "") Then
        SQLStr = "select physical_name from sys.database_files"
        tRec.Open SQLStr$, GlobalConn
        If Not (tRec.EOF) Then
            h = tRec!physical_name
            l& = WritePrivateProfileString("DataPath", sKey, h$, CurDir + "\SqlOp.ini")
        End If
        tRec.Close
    End If
    SqlServerDataPath = h$
    
    sKey = "Network"
    h$ = Space$(50)
    l& = GetPrivateProfileString("DataPath", sKey, h$, h$, 51, CurDir + "\SqlOp.ini")
    h = Trim$(Left$(h$, l&))
    If (h = "") Then
        h = "Z" + Mid$(SqlServerDataPath, 2)
        l& = WritePrivateProfileString("DataPath", sKey, h$, CurDir + "\SqlOp.ini")
    End If
    NetworkDataPath = h$
'    erg% = CreateDirectory(NetworkDataPath)
Else
    Call MsgBox("Keine Verbindung zu SqlServer" + SqlServer + "möglich!", vbCritical)
End If

SqlInit = ret

Call DefErrPop
End Function

Private Function Pointer2stringw(ByVal l As Long) As String
Dim Buffer() As Byte
Dim nLen As Long '

nLen = lstrlenW(l) * 2
If nLen Then
    ReDim Buffer(0 To (nLen - 1)) As Byte
    CopyMemory Buffer(0), ByVal l, nLen
    Pointer2stringw = Buffer
End If
End Function

'This function is used to stripoff all the unnecessary chr$(0)'s
Private Function StripTerminator(sInput As String) As String
    Dim ZeroPos As Integer
    'Search the first chr$(0)
    ZeroPos = InStr(1, sInput, vbNullChar)
    If ZeroPos > 0 Then
        StripTerminator = Left$(sInput, ZeroPos - 1)
    Else
        StripTerminator = sInput
    End If
End Function

Function SqlCheckDatabase%(sDatabase$, Optional DateienCheck% = False, Optional iSqlAktiv% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlCheckDatabase%")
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
Dim i%, ret%, ErrNumber%
Dim SQLStr$
Dim tRec As New ADODB.Recordset
Dim CheckDB As Database

'SQLStr = "SELECT HOST_NAME() as HostName"
'tRec.Open SQLStr$, GlobalConn
'If Not (tRec.EOF) Then
'    MsgBox ("Hostname:  " + tRec!HostName)
'End If
'tRec.Close
'
'SQLStr = "SELECT SUSER_NAME() as UserName"
'tRec.Open SQLStr$, GlobalConn
'If Not (tRec.EOF) Then
'    MsgBox ("Username:  " + tRec!UserName)
'End If
'tRec.Close

ret% = 0
If (iSqlAktiv) Then
'    SQLStr = "SELECT NAME FROM  Sys.DATABASES"
'    tRec.Open SQLStr$, GlobalConn
'    Do
'        If (tRec.EOF) Then
'            Exit Do
'        End If
'
'        If (UCase(tRec!Name) = UCase(sDatabase)) Then
''            If (DateienCheck) Then
''                ret = (Dir(NetworkDataPath + "\" + sDatabase + ".mdf") <> "")
''            Else
'                ret = True
''            End If
'            Exit Do
'        End If
'
'        tRec.MoveNext
'    Loop
'    tRec.Close

    For i = 0 To UBound(SqlServerDB)
        If (UCase(SqlServerDB(i)) = UCase(sDatabase)) Then
'            ret = True
            ret = SqlServerDBind(i)
            Exit For
        End If
    Next i
Else
    On Error Resume Next
    Err.Clear
    Set CheckDB = OpenDatabase(sDatabase$, False, False)
    ErrNumber = Err.Number
    On Error GoTo DefErr
    
    If (ErrNumber = 0) Then
        CheckDB.Close
        ret = True
    End If
End If
   
SqlCheckDatabase = ret

Call DefErrPop
End Function

Function SqlCreateDatabase%(adoConn As ADODB.Connection, adoComm As ADODB.Command, sDatabase$, sDateien$, Optional sPfad$ = "")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlCreateDatabase%")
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
Dim ret%, gInd%
Dim SQLStr$, SQLPfad$

gInd = 1

ret% = SqlDeleteDatabase(sDatabase)
If (ret) Then
    SQLStr = "CREATE DATABASE " + sDatabase
    SQLStr = SQLStr + " ON (NAME='" + sDateien + "', FILENAME='" + SqlServerDataPath + "\" + sDatabase + ".mdf" + "')"
    SQLStr = SQLStr + " LOG ON (NAME='" + sDateien + "_log" + "', FILENAME = '" + SqlServerDataPath + "\" + sDatabase + "_log.ldf" + "')"
'    SQLStr = SQLStr + " ON (NAME='" + SqlDatenDir + "\" + sDatabase + "', FILENAME='" + SqlDatenDir + "\" + sDatabase + "555.mdf" + "')"
'    SQLStr = SQLStr + " LOG ON (NAME='" + SqlDatenDir + "\" + sDatabase + "_log" + "', FILENAME = '" + SqlDatenDir + "\" + sDatabase + "_log555.ldf" + "')"

    ret = SqlCommand(GlobalConn(gInd), SQLStr)
End If
If (ret) Then
    SQLStr = "ALTER DATABASE " + sDatabase + " SET RECOVERY SIMPLE"
    ret = SqlCommand(GlobalConn(gInd), SQLStr)
End If
If (ret) Then
    ret = SqlConnect(adoConn, adoComm, sDatabase, adUseServer)
End If

SqlCreateDatabase = ret

Call DefErrPop
End Function

Function SqlDeleteDatabase%(sDatabase$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlDeleteDatabase%")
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
Dim ret%, gef%
Dim SQLStr$
    
ret = True

gef% = SqlCheckDatabase(sDatabase)
If (gef) Then
    If (ret) Then
        SQLStr = "ALTER DATABASE " + sDatabase + " SET SINGLE_USER WITH ROLLBACK IMMEDIATE"
        ret = SqlCommand(GlobalConn(gef), SQLStr, False)
        ret = True
    End If
    If (ret) Then
        SQLStr = "DROP DATABASE " + sDatabase
        ret = SqlCommand(GlobalConn(gef), SQLStr)
    End If
End If

On Error Resume Next
Kill NetworkDataPath + "\" + sDatabase + ".mdf"
Kill NetworkDataPath + "\" + sDatabase + "_log.ldf"
On Error GoTo DefErr
    
SqlDeleteDatabase = ret

Call DefErrPop
End Function

Function SqlCommand%(adoConn As ADODB.Connection, sCommand$, Optional FehlerAnzeige% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlCommand%")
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
Dim lRecs&

ret = True
With adoConn
'    .CommandText = sCommand$
    .CommandTimeout = 300   '120
    On Error Resume Next
    Call .Execute(sCommand, lRecs&, adExecuteNoRecords)
    If (Err) Then
'        SqlError = Err.Number
'        SqlErrorDesc = Err.Description
        Call SqlError(Err.Source, Err.Number, Err.Description, DefErrModul)
        If (FehlerAnzeige) Then
            Call MsgBox("Fehler bei '" + sCommand + "': " + vbCrLf + Str(Err.Number) + " " + Err.Description, vbCritical)
        End If
        ret = 0
    End If
    On Error GoTo DefErr
End With

SqlCommand = ret

Call DefErrPop
End Function

'Function SqlCommand2%(sCommand$, Optional FehlerAnzeige% = True)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SqlCommand2%")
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
'Dim LockTime As Date
'
'ret = True
'
'On Error Resume Next
'LockTime = DateAdd("s", 120, Now)
'With GlobalConn
'    Do
''        .CommandText = sCommand$
'        .CommandTimeout = 300   '120
'        Call .Execute(sCommand, lRecs&, adExecuteNoRecords)
'        If (Err) Then
'    '        SqlError = Err.Number
'    '        SqlErrorDesc = Err.Description
'            Call SqlError(Err.Source, Err.Number, Err.Description, DefErrModul)
'            If LockTime > Now Then
'            Else
'                If (FehlerAnzeige) Then
'                    Call MsgBox("Fehler bei '" + sCommand + "': " + vbCrLf + Str(Err.Number) + " " + Err.Description, vbCritical)
'                End If
'                ret = 0
'                Exit Do
'            End If
'        Else
'            Exit Do
'        End If
'    Loop
'End With
'On Error GoTo DefErr
'
'SqlCommand2 = ret
'
'Call DefErrPop
'End Function

Sub SqlError(src As String, num As Long, desc As String, modul As String, Optional FehlerModus% = 0)
Dim WINERROR%, ret%
Dim i%, ind%
Dim S As String, s2$, aZeit$

'src = ProjektForm.Caption
ind% = InStr(src, "-")
If (ind% > 0) Then
    src = Left$(src, ind% - 1)
End If
aZeit$ = Format(Now, "hh:nn:ss")

S = ""
S = S + Format(Now, "dd.mm.yyyy") + "," + aZeit$
S = S + "," + CStr(num)
S = S + "," + CStr(0)
S = S + "," + App.Path + "\" + App.EXEName + ".EXE"
S = S + "," + Format(App.Major) + "." + Format(App.Minor) + "." + Format(App.Revision)
S = S + "," + user$
S = S + "," + src
S = S + "," + modul
S = S + "," + DefErrFncStr(DefErrStk)

WINERROR% = FreeFile
Open "WINERROR.TXT" For Append As #WINERROR%
For i% = 1 To DefErrStk
    Print #WINERROR%, "    " + DefErrModStr(i%) + ":  "; DefErrFncStr(i%)
Next i%
Print #WINERROR%, "    " + "Fehler " + CStr(num) + ":  "; desc
Print #WINERROR%, S
Close #WINERROR%

End Sub

Function SqlConnect%(adoConn As ADODB.Connection, adoComm As ADODB.Command, sDatabase$, Optional CursorLocation% = adUseClient)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlConnect%")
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
Dim ret%, ind%
Dim h$, h2$, h3$

ret = True
With adoConn
    If (.State = adStateOpen) Then 'Wenn Verbindung besteht
        .Close 'Verbindung trennen
    End If
'    Set adoConn = Nothing 'Objekt löschen
'    Set adoComm = Nothing

'    Set adoConn = New ADODB.Connection
'    Set adoComm = New ADODB.Command
    
    h = SqlConnectionString(1)
    If (SqlServers(1) <> "") Then
        h2 = sDatabase
        Do
            ind = InStr(h2, "\")
            If (ind > 0) Then
                h2 = Mid(h2, ind + 1)
            Else
                Exit Do
            End If
        Loop
        ind = InStr(h2, ".")
        If (ind > 0) Then
            h2 = Left(h2, ind - 1)
        End If
        
        If (SqlCheckDatabase(h2, True) = 0) Then
            h3 = "Problem im SqlConnect: 'Checkdatabase " + h2 + "' lieferte 0"
            Call SqlError("", 9999999, h3, DefErrModul)
            Call MsgBox(h3, vbCritical)
            ret = 0
            SqlConnect = 0
            Call DefErrPop: Exit Function
        End If
        
    '    .ConnectionString = "Provider=SQLOLEDB; Integrated Security=SSPI; Initial Catalog=" + sDatabase + "; Data Source=" + SqlServer
        .ConnectionString = Left(h, Len(h) - 1) + h2 + "; Data Source=" + SqlServers(1)
    Else
        .ConnectionString = h + "Data Source=" + sDatabase
    End If
    .CursorLocation = adUseClient   'adUseServer
    .CommandTimeout = 300
    On Error Resume Next
    Err.Clear
    .Open
    If (Err) Then
'        SqlError = Err.Number
'        SqlErrorDesc = Err.Description
        Call SqlError(Err.Source, Err.Number, Err.Description, DefErrModul)
        Call MsgBox("Fehler bei '" + .ConnectionString + "': " + vbCrLf + Str(Err.Number) + " " + Err.Description, vbCritical)
        ret = 0
    End If
    On Error GoTo DefErr
    adoComm.ActiveConnection = adoConn
End With

SqlConnect = ret

Call DefErrPop
End Function

Function SqlCopyDatabase%(sDatabaseSrc$, sDatabaseDest$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlCopyDatabase%")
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
Dim SQLStr$
    
ret% = SqlCheckDatabase(sDatabaseSrc, True)
If (ret) Then
    ret% = SqlDeleteDatabase(sDatabaseDest)
End If
If (ret) Then
    Dim StartTimer
    StartTimer = Timer
    Do
        If ((Timer - StartTimer) > 20) Then Exit Do
        DoEvents
    Loop
        
    FileCopy NetworkDataPath + "\" + sDatabaseSrc + ".mdf", NetworkDataPath + "\" + sDatabaseDest + ".mdf"
    FileCopy NetworkDataPath + "\" + sDatabaseSrc + "_log.ldf", NetworkDataPath + "\" + sDatabaseDest + "_log.ldf"
    
    SQLStr = "CREATE DATABASE " + sDatabaseDest
    SQLStr = SQLStr + " ON (FILENAME = '" + SqlServerDataPath + "\" + sDatabaseDest + ".mdf" + "'),"
    SQLStr = SQLStr + " (FILENAME = '" + SqlServerDataPath + "\" + sDatabaseDest + "_log.ldf" + "')"
    SQLStr = SQLStr + " FOR ATTACH;"
    ret = SqlCommand(GlobalConn(1), SQLStr)
End If
If (ret) Then
    ret% = SqlCheckDatabase(sDatabaseDest, True)
End If

SqlCopyDatabase = ret

Call DefErrPop
End Function

Function SqlRenameDatabase%(sDatabaseSrc$, sDatabaseDest$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SqlRenameDatabase%")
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
Dim ret%, ret2%, DestDa%
Dim SQLStr$
    
'frmAction.lblAnimation2(3) = LCase$(sDatabaseSrc$)
'frmAction.lblAnimation2(3).Refresh
'frmAction.lblAnimation2(4) = LCase$(sDatabaseDest$)
'frmAction.lblAnimation2(4).Refresh
    
DestDa% = SqlCheckDatabase(sDatabaseDest, True)
If (DestDa) Then
    ret = SqlCopyDatabase(sDatabaseDest, sDatabaseDest + "xxx")
    If (ret = 0) Then
        SqlRenameDatabase = ret
        Call DefErrPop: Exit Function
    End If
End If

ret2 = 0
ret = SqlCopyDatabase(sDatabaseSrc, sDatabaseDest)
If (ret) Then
    ret% = SqlDeleteDatabase(sDatabaseSrc)
    If (DestDa) Then
        ret2% = SqlDeleteDatabase(sDatabaseDest + "xxx")
    End If
Else
    If (DestDa) Then
        ret2 = SqlCopyDatabase(sDatabaseDest + "xxx", sDatabaseDest)
        If (ret2) Then
            ret2% = SqlDeleteDatabase(sDatabaseDest + "xxx")
        End If
    End If
End If

SqlRenameDatabase = ret

Call DefErrPop
End Function

'Function SqlRenameDatabase%(sDatabaseOld$, sDatabaseNew$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SqlRenameDatabase%")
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
'Dim SQLStr$, SQLPfad$
'
''SQLPfad = "C" + Mid(TaxeDBdir, 2)
'SQLPfad = TaxeDBdir
'
'ret% = SqlCheckDatabase(sDatabaseOld)
'If (ret) Then
'    SQLStr = "ALTER DATABASE " + sDatabaseOld + " SET OFFLINE"
'    ret = SqlCommand2(SQLStr)
'End If
'If (ret) Then
'    ret% = SqlDeleteDatabase(sDatabaseNew)
'End If
''If (ret) Then
''    SQLStr = "DBCC SHRINKFILE (" + sDatabaseOld + "_log" + " ,5, TRUNCATEONLY);"
''    ret = SqlCommand(GlobalComm, SQLStr, False)
''End If
'If (ret) Then
''    Name VorabTaxeDir + "\" + sDatabaseNew + ".mdf" As TaxeDBdir + "\" + sDatabaseNew + ".mdf"
''    SQLStr = "ALTER DATABASE " + sDatabaseOld + " MODIFY file(Name='" + sDatabaseNew + "', FILENAME='" + SQLPfad + "\" + sDatabaseNew + ".mdf'" + ")"
'    Name NetworkDataPath + "\" + sDatabaseOld + ".mdf" As NetworkDataPath + "\" + sDatabaseNew + ".mdf"
'    SQLStr = "ALTER DATABASE " + sDatabaseOld + " MODIFY file(Name='" + sDatabaseNew + "', FILENAME='" + SqlServerDataPath + "\" + sDatabaseNew + ".mdf'" + ")"
'    ret = SqlCommand(GlobalConn, SQLStr)
'End If
'If (ret) Then
''    Name VorabTaxeDir + "\" + sDatabaseNew + "_log.ldf" As TaxeDBdir + "\" + sDatabaseNew + "_log.ldf"
''    SQLStr = "ALTER DATABASE " + sDatabaseOld + " MODIFY file(Name='" + sDatabaseNew + "_log" + "', FILENAME='" + SQLPfad + "\" + sDatabaseNew + "_log.ldf'" + ")"
'    Name NetworkDataPath + "\" + sDatabaseOld + "_log.ldf" As NetworkDataPath + "\" + sDatabaseNew + "_log.ldf"
'    SQLStr = "ALTER DATABASE " + sDatabaseOld + " MODIFY file(Name='" + sDatabaseNew + "_log" + "', FILENAME='" + SqlServerDataPath + "\" + sDatabaseNew + "_log.ldf'" + ")"
'    ret = SqlCommand(GlobalConn, SQLStr)
'End If
'If (ret) Then
'    SQLStr = "ALTER DATABASE " + sDatabaseOld + " SET ONLINE"
'    ret = SqlCommand(GlobalConn, SQLStr)
'End If
'
'If (ret) Then
'    SQLStr = "ALTER DATABASE " + sDatabaseOld + " MODIFY NAME=" + sDatabaseNew
'    ret = SqlCommand(GlobalConn, SQLStr)
'End If
'
'''If (ret) Then
'''    SQLStr = "ALTER DATABASE " + sDatabaseNew + " MODIFY file(Name='" + SqlDatenDir + "\" + sDatabaseOld + "', NEWNAME='" + SqlDatenDir + "\" + sDatabaseNew + "')"
'''    ret = SqlCommand(GlobalComm, SQLStr)
'''End If
''If (ret) Then
'''    SQLStr = "ALTER DATABASE " + sDatabaseNew + " MODIFY file(Name='" + sDatabaseNew + "_log" + "', FILENAME='" + TaxeDBdir + "\" + sDatabaseNew + "_log" + ".mdf'" + ")"
''    SQLStr = "ALTER DATABASE " + sDatabaseNew + " MODIFY file(Name='" + sDatabaseNew + "_log" + "', FILENAME='" + "c:\taxe" + "\" + sDatabaseNew + "_log" + ".mdf'" + ")"
'''    SQLStr = "ALTER DATABASE " + sDatabaseNew + " MODIFY file(Name='" + SqlDatenDir + "\" + sDatabaseOld + "_log" + "', NEWNAME='" + SqlDatenDir + "\" + sDatabaseNew + "_log" + "')"
''    ret = SqlCommand(GlobalComm, SQLStr)
''End If
''If (ret) Then
'''    If (Dir(aFile$) <> "") Then Kill aFile$
'''    Name SqlDatenDir + "\" + sDatabaseOld + ".mdf" As SqlDatenDir + "\" + sDatabaseNew + ".mdf"
'''    SQLStr = "ALTER DATABASE " + sDatabaseNew + " MODIFY file(Name='" + sDatabaseOld + "', FILENAME='" + SqlDatenDir + "\" + sDatabaseNew + ".mdf'" + ")"
'''    ret = SqlCommand(GlobalComm, SQLStr)
''End If
'''If (ret) Then
''''    If (Dir(aFile$) <> "") Then Kill aFile$
'''    Name SqlDatenDir + "\" + sDatabaseOld + "_log" + ".mdf" As SqlDatenDir + "\" + sDatabaseNew + "_log" + ".mdf"
'''    SQLStr = "ALTER DATABASE " + sDatabaseNew + " MODIFY file(Name='" + sDatabaseOld + "_log" + "', FILENAME='" + SqlDatenDir + "\" + sDatabaseNew + "_log" + ".mdf'" + ")"
'''    ret = SqlCommand(GlobalComm, SQLStr)
'''End If
'''If (ret) Then
'''    SQLStr = "ALTER DATABASE " + sDatabaseNew + " MODIFY file(Name=" + sDatabaseOld + "_log" + ", NEWNAME=" + sDatabaseNew + "_log" + ", FILENAME='" + SqlDatenDir + "\" + sDatabaseNew + "_log.ldf'" + ")"
'''    ret = SqlCommand(GlobalComm, SQLStr)
'''End If
'
'SqlRenameDatabase = ret
'
'Call DefErrPop
'End Function

'Function OpenLieferantenDB%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("OpenLieferantenDB%")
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
'Dim DbOk%, ret%
'Dim ErrNumber&
'Dim DBname$, h$, s$
'
'ret% = False
'
'If (SqlServerAktiv(SQL_LIEFERANTEN)) Then
'    DBname$ = "Lieferanten"
'Else
'    DBname$ = "Liferant.mdb"
'End If
'DbOk = SqlCheckDatabase(DBname, True, SqlServerAktiv(SQL_LIEFERANTEN))
'If (DbOk) Then
''    h = ConnectionString
'    If (SqlServerAktiv(SQL_LIEFERANTEN)) Then
'        h = SqlConnectionstring(1)
'        LieferantenConn.ConnectionString = Left(h, Len(h) - 1) + DBname + "; Data Source=" + SqlServer
'    Else
'        LieferantenConn.ConnectionString = SqlConnectionstring(0) + "Data Source=" + DBname
'    End If
'
'    LieferantenConn.CursorLocation = adUseClient
'    On Error Resume Next
'    Err.Clear
'    LieferantenConn.Open
'    ErrNumber = Err.Number
'
'    On Error GoTo DefErr
'    If (ErrNumber = 0) Then
'        ret = True
'        LieferantenDbOk = True
'        LieferantenComm.ActiveConnection = LieferantenConn
'    End If
'End If
'
'If (ret = 0) Then
'    s$ = "ACHTUNG:" + vbCrLf + vbCrLf
'    s$ = s$ + "Lieferanten-Datenbank NICHT vorhanden!" + vbCrLf + vbCrLf
'    s$ = s$ + " Bitte durch Aufruf der Lieferanten-Stammdaten konvertieren!"
'    Call MsgBox(s$, vbCritical, "WinInfo")
'End If
'
'OpenLieferantenDB% = ret
'
'Call DefErrPop
'End Function



'Sub SqlCopy()
'Dim ret%
'Dim sDatabaseOld$, sDatabaseNew$
'
'With TaxeConn
'    If (.State = adStateOpen) Then 'Wenn Verbindung besteht
'        .Close 'Verbindung trennen
'    End If
'End With
'
'sDatabaseOld = "Taxe"
'sDatabaseNew = "Taxe_alt"
'FileCopy NetworkDataPath + "\" + sDatabaseOld + ".mdf", NetworkDataPath + "\" + sDatabaseNew + ".mdf"
'FileCopy NetworkDataPath + "\" + sDatabaseOld + "_log.ldf", NetworkDataPath + "\" + sDatabaseNew + "_log.ldf"
'
'SQLStr = "CREATE DATABASE " + sDatabaseNew
'SQLStr = SQLStr + " ON (FILENAME = '" + NetworkDataPath + "\" + sDatabaseNew + ".mdf" + "'),"
'SQLStr = SQLStr + " (FILENAME = '" + NetworkDataPath + "\" + sDatabaseNew + "_log.ldf" + "')"
'SQLStr = SQLStr + " FOR ATTACH;"
'ret = SqlCommand(GlobalConn, SQLStr)
'End Sub

'Function OpenWawiDB%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("OpenWawiDB%")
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
'Dim DbOk%, ret%
'Dim ErrNumber&
'Dim DBname$, h$, S$
'
'ret% = False
'
'If (SqlServerAktiv(SQL_WAWI)) Then
'    DBname$ = "Wawi"
'Else
'    DBname$ = "Wawidat.mdb"
'End If
'DbOk = SqlCheckDatabase(DBname, True, SqlServerAktiv(SQL_WAWI))
'If (DbOk) Then
''    h = ConnectionString
'    If (SqlServerAktiv(SQL_WAWI)) Then
'        h = SqlConnectionString(DbOk)
'        WawiConn.ConnectionString = Left(h, Len(h) - 1) + DBname + "; Data Source=" + SqlServers(DbOk)
'    Else
'        WawiConn.ConnectionString = SqlConnectionString(0) + "Data Source=" + DBname
'    End If
'
'    WawiConn.CursorLocation = adUseClient
'    On Error Resume Next
'    Err.Clear
'    WawiConn.Open
'    ErrNumber = Err.Number
'
'    On Error GoTo DefErr
'    If (ErrNumber = 0) Then
'        ret = True
'        WawiDbOk = True
'        WawiComm.ActiveConnection = WawiConn
'    End If
'End If
'
'If (ret = 0) Then
'    S$ = "ACHTUNG:" + vbCrLf + vbCrLf
'    S$ = S$ + "Warenwirtschafts-Datenbank NICHT vorhanden!" + vbCrLf + vbCrLf
''    S$ = S$ + " Bitte durch Aufruf der Lieferanten-Stammdaten konvertieren!"
'    Call MsgBox(S$, vbCritical, "WinInfo")
'End If
'
'OpenWawiDB% = ret
'
'Call DefErrPop
'End Function

Function OpenTaxeDB%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenTaxeDB%")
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
Dim DbOk%, ret%
Dim ErrNumber&
Dim DBname$, h$, S$

ret% = False

If (SqlServerAktiv(SQL_TAXE)) Then
    DBname$ = "Taxe" + TaxeDatum
Else
    DBname$ = "taxe.mdb"
End If
DbOk = SqlCheckDatabase(DBname, True, SqlServerAktiv(SQL_TAXE))
If (DbOk) Then
'    h = ConnectionString
    If (SqlServerAktiv(SQL_TAXE)) Then
        h = SqlConnectionString(DbOk)
        TaxeConn.ConnectionString = Left(h, Len(h) - 1) + DBname + "; Data Source=" + SqlServers(DbOk)
    Else
        TaxeConn.ConnectionString = SqlConnectionString(0) + "Data Source=" + DBname
    End If

    TaxeConn.CursorLocation = adUseClient
    On Error Resume Next
    Err.Clear
    TaxeConn.Open
    ErrNumber = Err.Number

    On Error GoTo DefErr
    If (ErrNumber = 0) Then
        ret = True
        TaxeDbOk = True
        TaxeComm.ActiveConnection = TaxeConn
    End If
End If

If (ret = 0) Then
    S$ = "ACHTUNG:" + vbCrLf + vbCrLf
    S$ = S$ + "Taxe-Datenbank NICHT vorhanden!" + vbCrLf + vbCrLf
'    S$ = S$ + " Bitte durch Aufruf der Lieferanten-Stammdaten konvertieren!"
    Call MsgBox(S$, vbCritical, "WinInfo")
End If

OpenTaxeDB% = ret

Call DefErrPop
End Function

'Function OpenkKassenDB%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("OpenkKassenDB%")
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
'Dim DbOk%, ret%
'Dim ErrNumber&
'Dim DBname$, h$, S$
'
'ret% = False
'
'If (SqlServerAktiv(SQL_TAXE)) Then
'    DBname$ = "Kkassen" + TaxeDatum
'Else
'    DBname$ = "kkassen.mdb"
'End If
'DbOk = SqlCheckDatabase(DBname, True, SqlServerAktiv(SQL_TAXE))
'If (DbOk) Then
''    h = ConnectionString
'    If (SqlServerAktiv(SQL_TAXE)) Then
'        h = SqlConnectionString(DbOk)
'        KkassenConn.ConnectionString = Left(h, Len(h) - 1) + DBname + "; Data Source=" + SqlServers(DbOk)
'    Else
'        KkassenConn.ConnectionString = SqlConnectionString(0) + "Data Source=" + DBname
'    End If
'
'    KkassenConn.CursorLocation = adUseClient
'    On Error Resume Next
'    Err.Clear
'    KkassenConn.Open
'    ErrNumber = Err.Number
'
'    On Error GoTo DefErr
'    If (ErrNumber = 0) Then
'        ret = True
'        KkassenDbOk = True
'        KkassenComm.ActiveConnection = KkassenConn
'    End If
'End If
'
''If (ret = 0) Then
''    S$ = "ACHTUNG:" + vbCrLf + vbCrLf
''    S$ = S$ + "Taxe-Datenbank NICHT vorhanden!" + vbCrLf + vbCrLf
'''    S$ = S$ + " Bitte durch Aufruf der Lieferanten-Stammdaten konvertieren!"
''    Call MsgBox(S$, vbCritical, "WinInfo")
''End If
'
'OpenkKassenDB% = ret
'
'Call DefErrPop
'End Function




