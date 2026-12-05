Attribute VB_Name = "modAdmin"
Option Explicit

'Advanced mode (WORKPLAN T3.2): whether DiskFiller runs with admin rights, and the restart as admin with
'the hand-over of the filled drives.
'
'The old copy starts the new one with the "runas" verb (UAC). If the prompt is refused or the start fails,
'nothing changes. Otherwise it waits until the new copy reports that its window is up (a named event), and
'only then releases its drives and closes. The new copy waits until the old one has gone (so that the old
'filler files are deleted) and then fills the same drives to the same targets.
'Command line of the new copy:
'  /handover <old process id> /sid <user SID> [/fill <letter> <mode> <target> <hold 0|1>]...

Public Type HandoverFill
  Drive As Long             '0 = A: ... 25 = Z:
  Mode As Long              'FILL_USED or FILL_FREE
  Target As Double
  Hold As Boolean
End Type

Public HandoverPid As Long  'the old copy's process id, 0 if this copy was not started by a hand-over
Public HandoverSid As String
Public HandoverFills() As HandoverFill
Public HandoverCount As Long

Private Type SHELLEXECUTEINFO
  cbSize As Long
  fMask As Long
  hwnd As Long
  lpVerb As String
  lpFile As String
  lpParameters As String
  lpDirectory As String
  nShow As Long
  hInstApp As Long
  lpIDList As Long
  lpClass As String
  hkeyClass As Long
  dwHotKey As Long
  hIcon As Long
  hProcess As Long
End Type

Private Const SEE_MASK_NOCLOSEPROCESS As Long = &H40
Private Const SEE_MASK_FLAG_NO_UI As Long = &H400
Private Const SW_SHOWNORMAL As Long = 1
Private Const SYNCHRONIZE As Long = &H100000
Private Const EVENT_MODIFY_STATE As Long = &H2
Private Const WAIT_OBJECT_0 As Long = 0
Private Const WAIT_TIMEOUT As Long = 258
Private Const ERROR_CANCELLED As Long = 1223
Private Const READY_PREFIX As String = "UbesDiskFiller-Ready-"

Private ReadyEvent As Long
Private NewProcess As Long

Private Declare Function IsUserAnAdmin Lib "shell32" () As Long
Private Declare Function ShellExecuteEx Lib "shell32" Alias "ShellExecuteExA" (lpExecInfo As SHELLEXECUTEINFO) As Long
Private Declare Function CreateEvent Lib "kernel32" Alias "CreateEventA" (ByVal lpEventAttributes As Long, ByVal bManualReset As Long, ByVal bInitialState As Long, ByVal lpName As String) As Long
Private Declare Function OpenEvent Lib "kernel32" Alias "OpenEventA" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As String) As Long
Private Declare Function SetEvent Lib "kernel32" (ByVal hEvent As Long) As Long
Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function WaitForMultipleObjects Lib "kernel32" (ByVal nCount As Long, lpHandles As Long, ByVal bWaitAll As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long

'True if DiskFiller runs with admin rights (elevated on Vista and later, an administrator on XP).
Public Function IsAdmin() As Boolean
  On Error Resume Next
  IsAdmin = (IsUserAnAdmin() <> 0)
  On Error GoTo 0
End Function

'The command line that hands this copy's filled drives and the user over to a new copy.
Public Function HandoverArgs() As String
  Dim s As String, i As Long
  s = ("/handover " & CStr(GetCurrentProcessId()) & " /sid " & OwnUserSid())
  For i = 0 To 25
    If IsFilled(i) Then s = (s & " /fill " & DriveLetter(i) & " " & CStr(FillMode(i)) & " " & Trim$(Str$(FillTarget(i))) & " " & IIf(IsHeld(i), "1", "0"))
  Next i
  HandoverArgs = s
End Function

'Starts ExePath as admin with Args (the UAC prompt). Returns 0 if it started, ERROR_CANCELLED (1223) if the
'prompt was refused, or another Windows error. After 0, call WaitForNewCopy.
Public Function StartAsAdmin(ByVal OwnerWnd As Long, ByVal ExePath As String, ByVal Args As String) As Long
  Dim sei As SHELLEXECUTEINFO
  CloseHandover
  ReadyEvent = CreateEvent(0&, 1&, 0&, (READY_PREFIX & CStr(GetCurrentProcessId())))
  With sei
    .cbSize = Len(sei)
    .fMask = (SEE_MASK_NOCLOSEPROCESS Or SEE_MASK_FLAG_NO_UI)
    .hwnd = OwnerWnd
    .lpVerb = "runas"
    .lpFile = ExePath
    .lpParameters = Args
    .nShow = SW_SHOWNORMAL
  End With
  If ShellExecuteEx(sei) = 0 Then
    StartAsAdmin = Err.LastDllError
    If StartAsAdmin = 0 Then StartAsAdmin = ERROR_CANCELLED
    CloseHandover
    Exit Function
  End If
  NewProcess = sei.hProcess
End Function

'Waits (keeping the window alive) until the new copy reports that it is ready. Returns False if it ended
'first or did not report within TimeoutSeconds: then this copy stays.
Public Function WaitForNewCopy(ByVal TimeoutSeconds As Long) As Boolean
  Dim h(0 To 1) As Long, t As Long, r As Long, n As Long
  If ReadyEvent = 0 Then Exit Function
  h(0) = ReadyEvent
  n = 1
  If NewProcess <> 0 Then
    h(1) = NewProcess
    n = 2
  End If
  t = GetTickCount()
  Do
    r = WaitForMultipleObjects(n, h(0), 0&, 100&)
    If r = WAIT_OBJECT_0 Then
      WaitForNewCopy = True
      Exit Do
    End If
    If r <> WAIT_TIMEOUT Then Exit Do   'the new copy ended, or an error
    DoEvents
  Loop While (GetTickCount() - t) < (TimeoutSeconds * 1000)
  CloseHandover
End Function

'Reads a hand-over from the command line. Returns True if there is one (HandoverPid and the rest set).
Public Function ReadHandover(ByVal CmdLine As String) As Boolean
  Dim a() As String, k As Long, n As Long, d As Long
  HandoverPid = 0
  HandoverSid = ""
  HandoverCount = 0
  a = Split(Trim$(CmdLine), " ")
  Do While k <= UBound(a)
    Select Case LCase$(a(k))
      Case "/handover"
        If k < UBound(a) Then HandoverPid = CLng(Val(a(k + 1)))
        k = (k + 1)
      Case "/sid"
        If k < UBound(a) Then HandoverSid = a(k + 1)
        k = (k + 1)
      Case "/fill"
        If (k + 4) <= UBound(a) Then
          d = (Asc(UCase$(a(k + 1))) - 65)
          If (d >= 0) And (d <= 25) Then
            ReDim Preserve HandoverFills(n)
            With HandoverFills(n)
              .Drive = d
              .Mode = CLng(Val(a(k + 2)))
              .Target = Val(a(k + 3))
              .Hold = (Val(a(k + 4)) <> 0)
            End With
            n = (n + 1)
          End If
        End If
        k = (k + 4)
    End Select
    k = (k + 1)
  Loop
  HandoverCount = n
  ReadHandover = (HandoverPid <> 0)
End Function

'The new copy: tells the old one that this window is up.
Public Sub SignalReady()
  Dim e As Long
  If HandoverPid = 0 Then Exit Sub
  e = OpenEvent(EVENT_MODIFY_STATE, 0&, (READY_PREFIX & CStr(HandoverPid)))
  If e <> 0 Then
    Call SetEvent(e)
    Call CloseHandle(e)
  End If
End Sub

'The new copy: waits (keeping the window alive) until the old copy has ended. Returns False if it is still
'running after TimeoutSeconds.
Public Function WaitForOldCopy(ByVal TimeoutSeconds As Long) As Boolean
  Dim p As Long, t As Long
  If HandoverPid = 0 Then
    WaitForOldCopy = True
    Exit Function
  End If
  p = OpenProcess(SYNCHRONIZE, 0&, HandoverPid)
  If p = 0 Then
    WaitForOldCopy = True   'already gone
    Exit Function
  End If
  t = GetTickCount()
  Do
    If WaitForSingleObject(p, 100&) <> WAIT_TIMEOUT Then
      WaitForOldCopy = True
      Exit Do
    End If
    DoEvents
  Loop While (GetTickCount() - t) < (TimeoutSeconds * 1000)
  Call CloseHandle(p)
End Function

Private Sub CloseHandover()
  If ReadyEvent <> 0 Then Call CloseHandle(ReadyEvent)
  If NewProcess <> 0 Then Call CloseHandle(NewProcess)
  ReadyEvent = 0
  NewProcess = 0
End Sub
