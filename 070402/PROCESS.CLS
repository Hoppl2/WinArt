VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsProcess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
     
Private Type STARTUPINFO
    cb As Long
    lpReserved As String
    lpDesktop As String
    lpTitle As String
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type

Private Type PROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessID As Long
    dwThreadID As Long
End Type

Private Declare Function WaitForSingleObject Lib "kernel32" _
    (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long

Private Declare Function CreateProcessA Lib "kernel32" _
    (ByVal lpApplicationName As Long, ByVal lpCommandLine As String, _
    ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, _
    ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, _
    ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, _
    lpStartupInfo As STARTUPINFO, lpProcessInformation As _
    PROCESS_INFORMATION) As Long

Private Declare Function CloseHandle Lib "kernel32" _
    (ByVal hObject As Long) As Long

Private Const NORMAL_PRIORITY_CLASS = &H20&
Private Const INFINITE = -1&

Private m_ProcessInfo As PROCESS_INFORMATION
Private m_StartupInfo As STARTUPINFO

Private m_ProgramName As String
Private m_Arguments As String

Public Property Let ProgramName(szName As String)

m_ProgramName = szName

End Property

Public Property Let Arguments(szArg As String)

m_Arguments = szArg

End Property

Public Sub Exec()
Dim ret As Long
        
m_StartupInfo.cb = Len(m_StartupInfo)

ret = CreateProcessA(0&, m_ProgramName & " " & m_Arguments, 0&, 0&, 1&, _
    NORMAL_PRIORITY_CLASS, 0&, 0&, m_StartupInfo, m_ProcessInfo)

End Sub

Public Property Get IsTerminated() As Boolean
        
IsTerminated = (WaitForSingleObject(m_ProcessInfo.hProcess, 10) = 0)

End Property

