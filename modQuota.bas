Attribute VB_Name = "modQuota"
Option Explicit

'Advanced mode (WORKPLAN Phase 3): makes an NTFS drive look full to one user with a disk quota, without
'reserving or writing anything. It needs admin rights (a handle to the volume). The user is the one who
'started DiskFiller unelevated (QuotaInit); only that user's programs see the drive as full. Files of
'elevated programs belong to Administrators and are not counted.
'
'A quota outlives the program, unlike a filler file. Before the first change the drive's quota state is
'recorded in the registry (section "Quota-<letter>"), and QuotaRelease puts it back. A record whose
'DiskFiller is no longer running is a leftover (IsQuotaLeftover), restored with QuotaRestoreLeftover.
'Found in WORKPLAN T3.1: quotas are enabled with the flags (f And Not &H303) Or 2 (ENFORCE alone; 3 does
'nothing); while quotas are off the user's entry reads as zeros, so the entry to restore is read after
'enabling; NTFS sets 0x100 (QUOTAS_INCOMPLETE) by itself when quotas are turned off.

Private Const FILE_VC_QUOTA_ENFORCE As Long = &H2
Private Const FILE_VC_QUOTA_MASK As Long = &H3
Private Const FILE_VC_QUOTA_STATE As Long = &H300   'QUOTAS_INCOMPLETE Or QUOTAS_REBUILDING (NTFS's own)
Private Const FS_CONTROL_CLASS As Long = 6          'FileFsControlInformation

Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const FILE_SHARE_READ As Long = &H1
Private Const FILE_SHARE_WRITE As Long = &H2
Private Const OPEN_EXISTING As Long = 3
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const TOKEN_QUERY As Long = &H8
Private Const TOKEN_USER_CLASS As Long = 1
Private Const STATUS_ACCESS_DENIED As Long = &HC0000022
Private Const ERROR_ACCESS_DENIED As Long = 5

Private Const TWO32 As Double = 4294967296#
Private Const RECORD_APP As String = "UbesDiskFiller"   'as SETTINGS_APPNAME
Private Const RECORD_PREFIX As String = "Quota-"
Private Const COUNT_WAIT_MS As Long = 300000           'longest wait for NTFS to count the files (5 minutes)

Private Type IO_STATUS_BLOCK
  Status As Long
  Information As Long
End Type

Private Type QuotaState
  Active As Boolean
  Hold As Boolean
  Mode As Long              'FILL_USED or FILL_FREE
  Target As Double
  WantFree As Double        'free bytes the user should see
  Used As Double            'the user's usage at the last check
  Limit As Double           'the limit DiskFiller set
End Type

Private Quotas(0 To 25) As QuotaState
Private UserSid() As Byte
Private UserSidText As String
Private UserName As String
Private QuotaError As String

Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileA" (ByVal lpFileName As String, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Long, lpVolumeSerialNumber As Long, lpMaximumComponentLength As Long, lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Long) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function lstrlenA Lib "kernel32" (ByVal lpString As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function OpenProcessToken Lib "advapi32" (ByVal ProcessHandle As Long, ByVal DesiredAccess As Long, TokenHandle As Long) As Long
Private Declare Function GetTokenInformation Lib "advapi32" (ByVal TokenHandle As Long, ByVal TokenInformationClass As Long, TokenInformation As Any, ByVal TokenInformationLength As Long, ReturnLength As Long) As Long
Private Declare Function ConvertSidToStringSid Lib "advapi32" Alias "ConvertSidToStringSidA" (ByVal Sid As Long, StringSid As Long) As Long
Private Declare Function ConvertStringSidToSid Lib "advapi32" Alias "ConvertStringSidToSidA" (ByVal StringSid As String, Sid As Long) As Long
Private Declare Function GetLengthSid Lib "advapi32" (ByVal pSid As Long) As Long
Private Declare Function LookupAccountSid Lib "advapi32" Alias "LookupAccountSidA" (ByVal lpSystemName As String, Sid As Any, ByVal Name As String, cchName As Long, ByVal ReferencedDomainName As String, cchReferencedDomainName As Long, peUse As Long) As Long
Private Declare Function NtQueryVolumeInformationFile Lib "ntdll" (ByVal FileHandle As Long, IoStatusBlock As IO_STATUS_BLOCK, FsInformation As Any, ByVal Length As Long, ByVal FsInformationClass As Long) As Long
Private Declare Function NtSetVolumeInformationFile Lib "ntdll" (ByVal FileHandle As Long, IoStatusBlock As IO_STATUS_BLOCK, FsInformation As Any, ByVal Length As Long, ByVal FsInformationClass As Long) As Long
Private Declare Function NtQueryQuotaInformationFile Lib "ntdll" (ByVal FileHandle As Long, IoStatusBlock As IO_STATUS_BLOCK, Buffer As Any, ByVal Length As Long, ByVal ReturnSingleEntry As Long, SidList As Any, ByVal SidListLength As Long, ByVal StartSid As Long, ByVal RestartScan As Long) As Long
Private Declare Function NtSetQuotaInformationFile Lib "ntdll" (ByVal FileHandle As Long, IoStatusBlock As IO_STATUS_BLOCK, Buffer As Any, ByVal Length As Long) As Long

'Sets the user whose quota DiskFiller limits: a SID as text ("S-1-5-21-..."), or "" for the user this
'process runs as. Returns False if the SID is not valid.
Public Function QuotaInit(ByVal SidText As String) As Boolean
  Dim b() As Byte
  If Len(SidText) = 0 Then SidText = OwnUserSid()
  If Not SidBytes(SidText, b) Then Exit Function
  UserSid = b
  UserSidText = SidText
  UserName = AccountName(UserSid)
  QuotaInit = True
End Function

'The SID of the user this process runs as, as text ("" if it cannot be read).
Public Function OwnUserSid() As String
  Dim t As Long, buf(0 To 255) As Byte, n As Long, p As Long, sp As Long, L As Long, s As String
  If OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, t) = 0 Then Exit Function
  If GetTokenInformation(t, TOKEN_USER_CLASS, buf(0), 256, n) <> 0 Then
    Call CopyMemory(p, buf(0), 4)
    If ConvertSidToStringSid(p, sp) <> 0 Then
      L = lstrlenA(sp)
      s = String$(L, vbNullChar)
      Call CopyMemory(ByVal s, ByVal sp, L)
      Call LocalFree(sp)
      OwnUserSid = s
    End If
  End If
  Call CloseHandle(t)
End Function

'"PC\Name" of the quota's user, or its SID if the name cannot be found.
Public Function QuotaUserName() As String
  QuotaUserName = UserName
End Function

Public Function QuotaUserSid() As String
  QuotaUserSid = UserSidText
End Function

'The last error of QuotaDrive, QuotaRelease or QuotaRestoreLeftover, as a sentence for the status bar.
Public Function QuotaLastError() As String
  QuotaLastError = QuotaError
End Function

Public Function IsQuota(ByVal i As Long) As Boolean
  IsQuota = Quotas(i).Active
End Function

Public Function IsQuotaHeld(ByVal i As Long) As Boolean
  IsQuotaHeld = (Quotas(i).Active And Quotas(i).Hold)
End Function

Public Function QuotaMode(ByVal i As Long) As Long
  QuotaMode = Quotas(i).Mode
End Function

Public Function QuotaTarget(ByVal i As Long) As Double
  QuotaTarget = Quotas(i).Target
End Function

'The user's usage on drive i and the limit DiskFiller set, at the last check.
Public Function QuotaUsed(ByVal i As Long) As Double
  QuotaUsed = Quotas(i).Used
End Function

Public Function QuotaLimit(ByVal i As Long) As Double
  QuotaLimit = Quotas(i).Limit
End Function

'Free bytes the quota's user sees on drive i: the limit left, or the real free space if that is less.
Public Function QuotaUserFree(ByVal i As Long) As Double
  Dim f As Double
  f = (Quotas(i).Limit - Quotas(i).Used)
  If f > Drives(i).FreeBytes Then f = Drives(i).FreeBytes
  If f < 0 Then f = 0
  QuotaUserFree = f
End Function

'Limits the user's quota on drive i so that the user sees the target, or changes the target of a drive
'that is already limited. Hold: keep the target in QuotaTick while the user's usage changes. Returns False
'if nothing was changed (QuotaLastError says why).
Public Function QuotaDrive(ByVal i As Long, ByVal Mode As Long, ByVal Target As Double, ByVal Hold As Boolean) As Boolean
  Dim h As Long, s As Long, f As Long, used As Double, thr As Double, lim As Double, L As String
  QuotaError = ""
  L = (DriveLetter(i) & ":")
  If Not Drives(i).Present Then
    QuotaError = ("Drive " & L & " is not there.")
    Exit Function
  End If
  If Not Drives(i).CanQuota Then
    QuotaError = (L & " has no disk quotas (only NTFS drives have them).")
    Exit Function
  End If
  If Len(UserSidText) = 0 Then
    QuotaError = "No user for the quota."
    Exit Function
  End If
  If Not RefreshSpace(i) Then
    QuotaError = ("Cannot read the free space of " & L & ".")
    Exit Function
  End If
  h = OpenVolume(i)
  If h = INVALID_HANDLE_VALUE Then
    QuotaError = ("Cannot open " & L & " for the quota: " & IIf(Err.LastDllError = ERROR_ACCESS_DENIED, "admin rights needed", ("Windows error " & CStr(Err.LastDllError))) & ".")
    Exit Function
  End If
  If Not Quotas(i).Active Then
    s = GetFlags(h, f)
    If s <> 0 Then
      QuotaError = ("Cannot read the quota settings of " & L & ": " & StatusText(s) & ".")
      GoTo Done
    End If
    'The record first: if DiskFiller ends before QuotaRelease, the next start puts the old state back.
    SaveRecord i, f
    If (f And FILE_VC_QUOTA_MASK) <> FILE_VC_QUOTA_ENFORCE Then
      s = SetFlags(h, ((f And (Not &H303)) Or FILE_VC_QUOTA_ENFORCE))
      If s <> 0 Then
        QuotaError = ("Cannot turn on quotas on " & L & ": " & StatusText(s) & ".")
        Call DeleteRecord(i)
        GoTo Done
      End If
    End If
    If Not WaitCounted(h) Then
      QuotaError = ("Windows was still counting the files on " & L & " after 5 minutes. Try again later.")
      Call SetFlags(h, f)
      Call DeleteRecord(i)
      GoTo Done
    End If
    s = GetEntry(h, UserSid, used, thr, lim)
    If s <> 0 Then
      QuotaError = ("Cannot read the quota of " & UserName & " on " & L & ": " & StatusText(s) & ".")
      Call SetFlags(h, f)
      Call DeleteRecord(i)
      GoTo Done
    End If
    SaveRecordEntry i, thr, lim
    Quotas(i).Active = True
    Quotas(i).Limit = -1
  End If
  With Quotas(i)
    .Mode = Mode
    .Target = Target
    .Hold = Hold
    .WantFree = TargetFree(i, Mode, Target)
  End With
  QuotaDrive = ApplyLimit(i, h, True)
Done:
  Call CloseHandle(h)
End Function

'Puts back the quota state drive i had before QuotaDrive. Returns False if that failed (QuotaLastError).
Public Function QuotaRelease(ByVal i As Long) As Boolean
  Dim h As Long
  QuotaError = ""
  If Not Quotas(i).Active Then
    QuotaRelease = True
    Exit Function
  End If
  h = OpenVolume(i)
  If h = INVALID_HANDLE_VALUE Then
    QuotaError = ("Cannot open " & DriveLetter(i) & ": to remove the quota (Windows error " & CStr(Err.LastDllError) & ").")
    Exit Function
  End If
  QuotaRelease = RestoreRecord(i, h)
  Call CloseHandle(h)
  Quotas(i).Active = False
  Call RefreshSpace(i)
End Function

Public Sub QuotaReleaseAll()
  Dim i As Long
  For i = 0 To 25
    If Quotas(i).Active Then Call QuotaRelease(i)
  Next i
End Sub

'Call about once a second: reads the user's usage on every limited drive and, for held drives, moves the
'limit so that the user keeps seeing the target. Returns True if a limit changed.
Public Function QuotaTick() As Boolean
  Dim i As Long, h As Long, b As Double
  For i = 0 To 25
    If Quotas(i).Active Then
      h = OpenVolume(i)
      If h <> INVALID_HANDLE_VALUE Then
        b = Quotas(i).Limit
        Call ApplyLimit(i, h, Quotas(i).Hold)
        If Quotas(i).Limit <> b Then QuotaTick = True
        Call CloseHandle(h)
      End If
    End If
  Next i
End Function

'A quota record on drive i that no running DiskFiller owns (it ended without putting the quota back).
Public Function IsQuotaLeftover(ByVal i As Long) As Boolean
  Dim s As String
  If Quotas(i).Active Then Exit Function
  s = GetSetting(RECORD_APP, (RECORD_PREFIX & DriveLetter(i)), "Pid", "")
  If Len(s) = 0 Then Exit Function
  IsQuotaLeftover = (Not IsDiskFillerRunning(CLng(Val(s))))
End Function

'Puts back the quota state of a leftover record on drive i (needs admin rights). Returns False if that
'failed (QuotaLastError).
Public Function QuotaRestoreLeftover(ByVal i As Long) As Boolean
  Dim h As Long
  QuotaError = ""
  If Not IsQuotaLeftover(i) Then Exit Function
  If Not Drives(i).Present Then
    QuotaError = ("Drive " & DriveLetter(i) & ": is not there.")
    Exit Function
  End If
  If CStr(VolumeSerial(i)) <> GetSetting(RECORD_APP, (RECORD_PREFIX & DriveLetter(i)), "Serial", "") Then
    QuotaError = ("The quota was set on another drive that had the letter " & DriveLetter(i) & ":.")
    Exit Function
  End If
  h = OpenVolume(i)
  If h = INVALID_HANDLE_VALUE Then
    QuotaError = ("Cannot open " & DriveLetter(i) & ": to remove the quota: " & IIf(Err.LastDllError = ERROR_ACCESS_DENIED, "admin rights needed", ("Windows error " & CStr(Err.LastDllError))) & ".")
    Exit Function
  End If
  QuotaRestoreLeftover = RestoreRecord(i, h)
  Call CloseHandle(h)
  Call RefreshSpace(i)
End Function

'Reads the user's usage and, if MoveLimit, sets the limit to usage + the wanted free space (threshold the
'same). Returns False on an error.
Private Function ApplyLimit(ByVal i As Long, ByVal h As Long, ByVal MoveLimit As Boolean) As Boolean
  Dim s As Long, used As Double, thr As Double, lim As Double, want As Double
  s = GetEntry(h, UserSid, used, thr, lim)
  If s <> 0 Then
    QuotaError = ("Cannot read the quota of " & UserName & " on " & DriveLetter(i) & ": " & StatusText(s) & ".")
    Exit Function
  End If
  Quotas(i).Used = used
  Quotas(i).Limit = lim
  If MoveLimit Then
    want = (used + Quotas(i).WantFree)
    If (lim <> want) Or (thr <> want) Then
      s = SetEntry(h, UserSid, want, want)
      If s <> 0 Then
        QuotaError = ("Cannot set the quota of " & UserName & " on " & DriveLetter(i) & ": " & StatusText(s) & ".")
        Exit Function
      End If
      Quotas(i).Limit = want
    End If
  End If
  ApplyLimit = True
End Function

'Puts the user's entry and the volume's quota flags back as recorded, then deletes the record.
Private Function RestoreRecord(ByVal i As Long, ByVal h As Long) As Boolean
  Dim sec As String, f As Long, cur As Long, s As Long, sid() As Byte, ok As Boolean
  sec = (RECORD_PREFIX & DriveLetter(i))
  ok = True
  If Len(GetSetting(RECORD_APP, sec, "Limit", "")) > 0 Then
    If SidBytes(GetSetting(RECORD_APP, sec, "Sid", ""), sid) Then
      s = SetEntry(h, sid, Val(GetSetting(RECORD_APP, sec, "Threshold", "-1")), Val(GetSetting(RECORD_APP, sec, "Limit", "-1")))
      If s <> 0 Then
        QuotaError = ("Cannot put back the old quota on " & DriveLetter(i) & ": " & StatusText(s) & ".")
        ok = False
      End If
    End If
  End If
  f = CLng(Val(GetSetting(RECORD_APP, sec, "Flags", "0")))
  s = GetFlags(h, cur)
  If s = 0 Then
    If (cur And FILE_VC_QUOTA_MASK) <> (f And FILE_VC_QUOTA_MASK) Then s = SetFlags(h, ((cur And (Not &H303)) Or (f And FILE_VC_QUOTA_MASK)))
  End If
  If s <> 0 Then
    QuotaError = ("Cannot put back the quota settings of " & DriveLetter(i) & ": " & StatusText(s) & ".")
    ok = False
  End If
  If ok Then Call DeleteRecord(i)
  RestoreRecord = ok
End Function

Private Sub SaveRecord(ByVal i As Long, ByVal Flags As Long)
  Dim sec As String
  sec = (RECORD_PREFIX & DriveLetter(i))
  SaveSetting RECORD_APP, sec, "Pid", CStr(GetCurrentProcessId())
  SaveSetting RECORD_APP, sec, "Serial", CStr(VolumeSerial(i))
  SaveSetting RECORD_APP, sec, "Sid", UserSidText
  SaveSetting RECORD_APP, sec, "Flags", CStr(Flags)
  SaveSetting RECORD_APP, sec, "Threshold", ""
  SaveSetting RECORD_APP, sec, "Limit", ""
End Sub

Private Sub SaveRecordEntry(ByVal i As Long, ByVal Threshold As Double, ByVal Limit As Double)
  SaveSetting RECORD_APP, (RECORD_PREFIX & DriveLetter(i)), "Threshold", Trim$(Str$(Threshold))
  SaveSetting RECORD_APP, (RECORD_PREFIX & DriveLetter(i)), "Limit", Trim$(Str$(Limit))
End Sub

Private Function DeleteRecord(ByVal i As Long) As Boolean
  On Error Resume Next
  DeleteSetting RECORD_APP, (RECORD_PREFIX & DriveLetter(i))
  DeleteRecord = (Err.Number = 0)
  On Error GoTo 0
End Function

'Waits until NTFS has counted the files (no QUOTAS_INCOMPLETE / REBUILDING), at most COUNT_WAIT_MS. The first
'time quotas are turned on, NTFS counts the owner of every file on the volume, which takes seconds to
'minutes on a big drive (the owner's D:, WORKPLAN T3.5). The window stays alive meanwhile (DoEvents): the
'caller locks its buttons and shows a message.
Private Function WaitCounted(ByVal h As Long) As Boolean
  Dim t As Long, f As Long
  t = GetTickCount()
  Do
    If GetFlags(h, f) <> 0 Then Exit Function
    If (f And FILE_VC_QUOTA_STATE) = 0 Then
      WaitCounted = True
      Exit Function
    End If
    Sleep 50
    DoEvents
  Loop While (GetTickCount() - t) < COUNT_WAIT_MS
End Function

Private Function OpenVolume(ByVal i As Long) As Long
  OpenVolume = CreateFile(("\\.\" & DriveLetter(i) & ":"), (GENERIC_READ Or GENERIC_WRITE), (FILE_SHARE_READ Or FILE_SHARE_WRITE), 0&, OPEN_EXISTING, 0&, 0&)
End Function

Private Function VolumeSerial(ByVal i As Long) As Long
  Dim serial As Long, maxLen As Long, flags As Long
  Call GetVolumeInformation(DriveRoot(i), vbNullString, 0&, serial, maxLen, flags, vbNullString, 0&)
  VolumeSerial = serial
End Function

'FILE_FS_CONTROL_INFORMATION: five LARGE_INTEGERs, then the flags (48 bytes with padding).
Private Function GetFlags(ByVal h As Long, Flags As Long) As Long
  Dim c(0 To 11) As Long, io As IO_STATUS_BLOCK
  GetFlags = NtQueryVolumeInformationFile(h, io, c(0), 48, FS_CONTROL_CLASS)
  Flags = c(10)
End Function

Private Function SetFlags(ByVal h As Long, ByVal Flags As Long) As Long
  Dim c(0 To 11) As Long, io As IO_STATUS_BLOCK, s As Long
  s = NtQueryVolumeInformationFile(h, io, c(0), 48, FS_CONTROL_CLASS)
  If s = 0 Then
    c(10) = Flags
    s = NtSetVolumeInformationFile(h, io, c(0), 48, FS_CONTROL_CLASS)
  End If
  SetFlags = s
End Function

'FILE_QUOTA_INFORMATION: NextEntryOffset, SidLength, ChangeTime, QuotaUsed (16), QuotaThreshold (24),
'QuotaLimit (32), Sid (40). The query takes a FILE_GET_QUOTA_INFORMATION list with the one SID.
Private Function GetEntry(ByVal h As Long, Sid() As Byte, Used As Double, Threshold As Double, Limit As Double) As Long
  Dim list() As Byte, b(0 To 511) As Byte, io As IO_STATUS_BLOCK, n As Long, s As Long
  n = (UBound(Sid) + 1)
  ReDim list(0 To (7 + n))
  Call CopyMemory(list(4), n, 4)
  Call CopyMemory(list(8), Sid(0), n)
  s = NtQueryQuotaInformationFile(h, io, b(0), 512, 1&, list(0), (8 + n), 0&, 1&)
  If s = 0 Then
    Used = PairAt(b, 16)
    Threshold = PairAt(b, 24)
    Limit = PairAt(b, 32)
  End If
  GetEntry = s
End Function

Private Function SetEntry(ByVal h As Long, Sid() As Byte, ByVal Threshold As Double, ByVal Limit As Double) As Long
  Dim b() As Byte, io As IO_STATUS_BLOCK, n As Long
  n = (UBound(Sid) + 1)
  ReDim b(0 To (39 + n))
  Call CopyMemory(b(4), n, 4)
  PutPair b, 24, Threshold
  PutPair b, 32, Limit
  Call CopyMemory(b(40), Sid(0), n)
  SetEntry = NtSetQuotaInformationFile(h, io, b(0), (40 + n))
End Function

'A signed 64-bit value at b(Offset) as a Double (exact up to 2^53, far more than any drive).
Private Function PairAt(b() As Byte, ByVal Offset As Long) As Double
  Dim lo As Long, hi As Long, d As Double
  Call CopyMemory(lo, b(Offset), 4)
  Call CopyMemory(hi, b(Offset + 4), 4)
  If lo < 0 Then d = (CDbl(lo) + TWO32) Else d = CDbl(lo)
  PairAt = ((CDbl(hi) * TWO32) + d)
End Function

Private Sub PutPair(b() As Byte, ByVal Offset As Long, ByVal Value As Double)
  Dim lo As Long, hi As Long, d As Double
  d = Int(Value / TWO32)
  hi = CLng(d)
  d = (Value - (d * TWO32))
  If d >= 2147483648# Then lo = CLng(d - TWO32) Else lo = CLng(d)
  Call CopyMemory(b(Offset), lo, 4)
  Call CopyMemory(b(Offset + 4), hi, 4)
End Sub

Private Function SidBytes(ByVal SidText As String, b() As Byte) As Boolean
  Dim p As Long, n As Long
  If Len(SidText) = 0 Then Exit Function
  If ConvertStringSidToSid(SidText, p) = 0 Then Exit Function
  n = GetLengthSid(p)
  If n > 0 Then
    ReDim b(0 To (n - 1))
    Call CopyMemory(b(0), ByVal p, n)
    SidBytes = True
  End If
  Call LocalFree(p)
End Function

Private Function AccountName(Sid() As Byte) As String
  Dim nm As String, dm As String, nl As Long, dl As Long, use As Long
  nl = 256
  dl = 256
  nm = String$(nl, vbNullChar)
  dm = String$(dl, vbNullChar)
  If LookupAccountSid(vbNullString, Sid(0), nm, nl, dm, dl, use) <> 0 Then
    nm = Left$(nm, nl)
    dm = Left$(dm, dl)
    If Len(dm) > 0 Then AccountName = (dm & "\" & nm) Else AccountName = nm
  Else
    AccountName = UserSidText
  End If
End Function

Private Function StatusText(ByVal s As Long) As String
  If s = STATUS_ACCESS_DENIED Then
    StatusText = "access denied"
  Else
    StatusText = ("Windows status 0x" & Right$(("0000000" & Hex$(s)), 8))
  End If
End Function
