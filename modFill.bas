Attribute VB_Name = "modFill"
Option Explicit

'The fill engine (WORKPLAN T1.1): makes a drive look full without writing the data.
'
'A filler file is a normal (not sparse) file in <drive>:\DiskFiller.tmp that is made long with
'SetFilePointerEx + SetEndOfFile. The file system reserves the clusters but writes nothing. FAT32 and
'exFAT write zeros into the whole file when a normal handle to it closes, but not when the file is deleted
'on close (WORKPLAN T0.2). So every filler file is created with FILE_FLAG_DELETE_ON_CLOSE and only ever
'closed through that handle: the space comes back when a file is released, when the program ends and when
'it crashes. Never open a filler file any other way.
'
'Drives are numbered 0 to 25 (A: to Z:). Several drives may be filled at the same time.

Public Const FILL_USED As Long = 0          'target: percent of the drive used
Public Const FILL_FREE As Long = 1          'target: MB left free

Public Const FILLER_FOLDER As String = "DiskFiller.tmp"
Private Const FILLER_EXT As String = ".fill"
Private Const MUTEX_PREFIX As String = "UbesDiskFiller-"  'one per running DiskFiller, named by its process id

Public Type DriveInfo
  Present As Boolean        'a fixed or removable drive with a readable volume
  Label As String
  FileSystem As String
  TotalBytes As Double      'size of the drive (as the current user sees it)
  FreeBytes As Double       'free space for the current user, as Explorer shows it
  ClusterBytes As Double
  IsWindowsDrive As Boolean
  CanFill As Boolean
  Refusal As String         'why CanFill is False, e.g. "cannot fill ReFS"
  CanQuota As Boolean       'NTFS with disk quotas, not read-only (advanced mode, modQuota)
End Type

Public Drives(0 To 25) As DriveInfo

Private Type FillerState
  Filled As Boolean
  Hold As Boolean           'keep the target while other programs use or free space
  Mode As Long              'FILL_USED or FILL_FREE
  Target As Double          'percent used or MB free
  WantFree As Double        'free bytes the fill aims for, whole clusters
  Count As Long             'open filler files
  Handles() As Long
  Sizes() As Double
  NextNumber As Long        'for file names: a name is never used twice while its file may still exist
End Type

Private Fillers(0 To 25) As FillerState
Private ProcessMutex As Long
Private WindowsLetter As String
Private FillError As String

Private Type FILETIME
  dwLowDateTime As Long
  dwHighDateTime As Long
End Type

Private Type WIN32_FIND_DATA
  dwFileAttributes As Long
  ftCreationTime As FILETIME
  ftLastAccessTime As FILETIME
  ftLastWriteTime As FILETIME
  nFileSizeHigh As Long
  nFileSizeLow As Long
  dwReserved0 As Long
  dwReserved1 As Long
  cFileName As String * 260
  cAlternate As String * 14
End Type

Private Const DRIVE_REMOVABLE As Long = 2
Private Const DRIVE_FIXED As Long = 3
Private Const FILE_READ_ONLY_VOLUME As Long = &H80000
Private Const FILE_VOLUME_QUOTAS As Long = &H20
Private Const SEM_FAILCRITICALERRORS As Long = &H1

Private Const GENERIC_READ As Long = &H80000000
Private Const GENERIC_WRITE As Long = &H40000000
Private Const DELETE_ACCESS As Long = &H10000
Private Const SYNCHRONIZE As Long = &H100000
Private Const FILE_SHARE_READ As Long = &H1
Private Const FILE_SHARE_DELETE As Long = &H4
Private Const CREATE_NEW As Long = 1
Private Const OPEN_EXISTING As Long = 3
Private Const FILE_ATTRIBUTE_NORMAL As Long = &H80
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Private Const FILE_FLAG_DELETE_ON_CLOSE As Long = &H4000000
Private Const FILE_BEGIN As Long = 0
Private Const INVALID_HANDLE_VALUE As Long = -1

Private Const ERROR_ACCESS_DENIED As Long = 5
Private Const ERROR_WRITE_PROTECT As Long = 19
Private Const ERROR_NOT_READY As Long = 21
Private Const ERROR_SHARING_VIOLATION As Long = 32
Private Const ERROR_HANDLE_DISK_FULL As Long = 39
Private Const ERROR_DISK_FULL As Long = 112
Private Const ERROR_ALREADY_EXISTS As Long = 183

Private Const FAT32_MAX_FILE As Double = 4294967295#   '4 GB - 1
Private Const OTHER_MAX_FILE As Double = 8796093022208# '8 TB per file on NTFS and exFAT

Private Declare Function GetLogicalDrives Lib "kernel32" () As Long
Private Declare Function GetDriveType Lib "kernel32" Alias "GetDriveTypeA" (ByVal nDrive As String) As Long
Private Declare Function GetVolumeInformation Lib "kernel32" Alias "GetVolumeInformationA" (ByVal lpRootPathName As String, ByVal lpVolumeNameBuffer As String, ByVal nVolumeNameSize As Long, lpVolumeSerialNumber As Long, lpMaximumComponentLength As Long, lpFileSystemFlags As Long, ByVal lpFileSystemNameBuffer As String, ByVal nFileSystemNameSize As Long) As Long
Private Declare Function GetDiskFreeSpaceEx Lib "kernel32" Alias "GetDiskFreeSpaceExA" (ByVal lpDirectoryName As String, lpFreeBytesAvailableToCaller As Currency, lpTotalNumberOfBytes As Currency, lpTotalNumberOfFreeBytes As Currency) As Long
Private Declare Function GetDiskFreeSpace Lib "kernel32" Alias "GetDiskFreeSpaceA" (ByVal lpRootPathName As String, lpSectorsPerCluster As Long, lpBytesPerSector As Long, lpNumberOfFreeClusters As Long, lpTotalNumberOfClusters As Long) As Long
Private Declare Function GetWindowsDirectory Lib "kernel32" Alias "GetWindowsDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
Private Declare Function SetErrorMode Lib "kernel32" (ByVal wMode As Long) As Long
Private Declare Function CreateDirectory Lib "kernel32" Alias "CreateDirectoryA" (ByVal lpPathName As String, ByVal lpSecurityAttributes As Long) As Long
Private Declare Function RemoveDirectory Lib "kernel32" Alias "RemoveDirectoryA" (ByVal lpPathName As String) As Long
Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileA" (ByVal lpFileName As String, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function SetFilePointerEx Lib "kernel32" (ByVal hFile As Long, ByVal liDistanceToMove As Currency, ByVal lpNewFilePointer As Long, ByVal dwMoveMethod As Long) As Long
Private Declare Function SetEndOfFile Lib "kernel32" (ByVal hFile As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" (ByVal lpFileName As String, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileA" (ByVal hFindFile As Long, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As Long
Private Declare Function CreateMutex Lib "kernel32" Alias "CreateMutexA" (ByVal lpMutexAttributes As Long, ByVal bInitialOwner As Long, ByVal lpName As String) As Long
Private Declare Function OpenMutex Lib "kernel32" Alias "OpenMutexA" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As String) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long

'Call once at start: marks this process as a running DiskFiller (so other copies don't take its filler
'files for leftovers), stops Windows from asking for a disk in empty drives, and reads the drives.
Public Sub FillInit()
  Dim s As String, n As Long
  Call SetErrorMode(SEM_FAILCRITICALERRORS)
  If ProcessMutex = 0 Then ProcessMutex = CreateMutex(0&, 0&, MUTEX_PREFIX & CStr(GetCurrentProcessId()))
  s = String$(261, vbNullChar)
  n = GetWindowsDirectory(s, 261)
  If n > 0 Then WindowsLetter = UCase$(Left$(s, 1))
  Call RefreshDrives
End Sub

'Reads every drive again. Returns the number of drives present.
Public Function RefreshDrives() As Long
  Dim i As Long, mask As Long, n As Long
  mask = GetLogicalDrives()
  For i = 0 To 25
    If (mask And CLng(2 ^ i)) <> 0 Then
      ReadDrive i
    Else
      Drives(i).Present = False
    End If
    If Drives(i).Present Then n = (n + 1)
  Next i
  RefreshDrives = n
End Function

'The drives Windows has now, one bit per letter (bit 0 = A:). When it changes, call RefreshDrives.
Public Function DriveMask() As Long
  DriveMask = GetLogicalDrives()
End Function

'Reads the free space of drive i again (Drives(i).FreeBytes). Returns False if it cannot be read.
Public Function RefreshSpace(ByVal i As Long) As Boolean
  RefreshSpace = ReadSpace(i)
End Function

Public Function DriveLetter(ByVal i As Long) As String
  DriveLetter = Chr$(65 + i)
End Function

Public Function DriveRoot(ByVal i As Long) As String
  DriveRoot = (Chr$(65 + i) & ":\")
End Function

Public Function FillerPath(ByVal i As Long) As String
  FillerPath = (DriveRoot(i) & FILLER_FOLDER)
End Function

'The last error of FillDrive or DeleteLeftovers, as a sentence for the status bar.
Public Function FillLastError() As String
  FillLastError = FillError
End Function

Public Function IsFilled(ByVal i As Long) As Boolean
  IsFilled = Fillers(i).Filled
End Function

Public Function IsHeld(ByVal i As Long) As Boolean
  IsHeld = (Fillers(i).Filled And Fillers(i).Hold)
End Function

Public Function FillMode(ByVal i As Long) As Long
  FillMode = Fillers(i).Mode
End Function

Public Function FillTarget(ByVal i As Long) As Double
  FillTarget = Fillers(i).Target
End Function

'Bytes reserved by drive i's filler files.
Public Function FillerBytes(ByVal i As Long) As Double
  Dim k As Long, t As Double
  For k = 0 To (Fillers(i).Count - 1)
    t = (t + Fillers(i).Sizes(k))
  Next k
  FillerBytes = t
End Function

Public Function FillerFiles(ByVal i As Long) As Long
  FillerFiles = Fillers(i).Count
End Function

'Free bytes a target leaves on drive i, rounded up to whole clusters.
Public Function TargetFree(ByVal i As Long, ByVal Mode As Long, ByVal Target As Double) As Double
  Dim w As Double, cl As Double
  With Drives(i)
    If Mode = FILL_USED Then
      If Target < 0 Then Target = 0
      If Target > 100 Then Target = 100
      w = (.TotalBytes * ((100# - Target) / 100#))
    Else
      w = (Target * 1048576#)
    End If
    If w < 0 Then w = 0
    cl = .ClusterBytes
    If cl > 0 Then w = (Int((w + (cl - 1)) / cl) * cl)
    If w > .TotalBytes Then w = .TotalBytes
  End With
  TargetFree = w
End Function

'Bytes a fill of drive i to this target would reserve in total (0 if the drive is already that full).
Public Function FillNeeded(ByVal i As Long, ByVal Mode As Long, ByVal Target As Double) As Double
  Dim n As Double
  n = ((Drives(i).FreeBytes + FillerBytes(i)) - TargetFree(i, Mode, Target))
  If n < 0 Then n = 0
  FillNeeded = n
End Function

'Fills drive i to a target, or changes the target of a drive that is already filled. Hold: keep the
'target in HoldTick. Returns False if nothing could be filled (FillLastError says why).
Public Function FillDrive(ByVal i As Long, ByVal Mode As Long, ByVal Target As Double, ByVal Hold As Boolean) As Boolean
  FillError = ""
  If Not Drives(i).Present Then
    FillError = ("Drive " & DriveLetter(i) & ": is not there.")
    Exit Function
  End If
  If Not Drives(i).CanFill Then
    FillError = ("Drive " & DriveLetter(i) & ": " & Drives(i).Refusal & ".")
    Exit Function
  End If
  If Not ReadSpace(i) Then
    FillError = ("Cannot read the free space of " & DriveLetter(i) & ":.")
    Exit Function
  End If
  With Fillers(i)
    .Mode = Mode
    .Target = Target
    .Hold = Hold
    .WantFree = TargetFree(i, Mode, Target)
    If Not .Filled Then
      If ((Drives(i).FreeBytes - .WantFree) < Drives(i).ClusterBytes) And (Not Hold) Then
        FillError = (DriveLetter(i) & ": already has no more free space than the target.")
        Exit Function
      End If
      If Not MakeFolder(i) Then Exit Function
      .Filled = True
    End If
  End With
  If Not Adjust(i) Then
    If FillerBytes(i) = 0 And (Not Fillers(i).Hold) Then ReleaseDrive i
    Exit Function
  End If
  FillDrive = True
End Function

'Gives drive i's space back: closes (and so deletes) its filler files and removes the folder if empty.
Public Sub ReleaseDrive(ByVal i As Long)
  With Fillers(i)
    Do While .Count > 0
      Call CloseHandle(.Handles(.Count - 1))
      .Count = (.Count - 1)
    Loop
    .Filled = False
  End With
  Call RemoveDirectory(FillerPath(i))  'fails while another DiskFiller's files are in it: then it stays
  Call ReadSpace(i)
End Sub

Public Sub ReleaseAll()
  Dim i As Long
  For i = 0 To 25
    If Fillers(i).Filled Then ReleaseDrive i
  Next i
End Sub

'Call about once a second: grows or shrinks the filler of every held drive whose free space has moved
'away from its target. Returns True if a filler changed.
Public Function HoldTick() As Boolean
  Dim i As Long, b As Double
  For i = 0 To 25
    If Fillers(i).Filled And Fillers(i).Hold Then
      b = FillerBytes(i)
      Call Adjust(i)
      If FillerBytes(i) <> b Then HoldTick = True
    End If
  Next i
End Function

'Counts the filler files on drive i that no running DiskFiller holds (left over if Windows could not
'delete them, e.g. after a power cut). Bytes returns their total size. An empty filler folder (left when
'a DiskFiller was killed: Windows deletes the files, not the folder) is removed.
Public Function FindLeftovers(ByVal i As Long, Bytes As Double) As Long
  Dim h As Long, fd As WIN32_FIND_DATA, n As Long, nm As String
  Bytes = 0
  If Not Drives(i).Present Then Exit Function
  If Not Fillers(i).Filled Then Call RemoveDirectory(FillerPath(i))  'fails unless the folder is empty
  h = FindFirstFile((FillerPath(i) & "\*" & FILLER_EXT), fd)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  Do
    If (fd.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      nm = TrimNull(fd.cFileName)
      If IsLeftover(nm) Then
        n = (n + 1)
        Bytes = (Bytes + (UnsignedLong(fd.nFileSizeHigh) * 4294967296#) + UnsignedLong(fd.nFileSizeLow))
      End If
    End If
  Loop While FindNextFile(h, fd) <> 0
  Call FindClose(h)
  FindLeftovers = n
End Function

'Deletes drive i's leftover filler files (see FindLeftovers) and the folder if it is then empty. Returns
'the number of files that could not be deleted (FillLastError says why).
Public Function DeleteLeftovers(ByVal i As Long) As Long
  Dim h As Long, f As Long, fd As WIN32_FIND_DATA, nm As String, names() As String, n As Long, k As Long, e As Long
  FillError = ""
  h = FindFirstFile((FillerPath(i) & "\*" & FILLER_EXT), fd)
  If h = INVALID_HANDLE_VALUE Then Exit Function
  Do
    If (fd.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then
      nm = TrimNull(fd.cFileName)
      If IsLeftover(nm) Then
        ReDim Preserve names(n)
        names(n) = nm
        n = (n + 1)
      End If
    End If
  Loop While FindNextFile(h, fd) <> 0
  Call FindClose(h)
  For k = 0 To (n - 1)
    'Deleted on close, as every filler file: on FAT32 and exFAT a normal close could write the whole file.
    f = CreateFile((FillerPath(i) & "\" & names(k)), DELETE_ACCESS, 0&, 0&, OPEN_EXISTING, FILE_FLAG_DELETE_ON_CLOSE, 0&)
    If f = INVALID_HANDLE_VALUE Then
      e = Err.LastDllError
      FillError = ("Cannot delete " & FillerPath(i) & "\" & names(k) & ": " & ErrorText(e) & ".")
      DeleteLeftovers = (DeleteLeftovers + 1)
    Else
      Call CloseHandle(f)
    End If
  Next k
  If Not Fillers(i).Filled Then Call RemoveDirectory(FillerPath(i))
  Call ReadSpace(i)
End Function

Private Sub ReadDrive(ByVal i As Long)
  Dim root As String, t As Long, lbl As String, fs As String, serial As Long, maxLen As Long, flags As Long
  root = DriveRoot(i)
  With Drives(i)
    .Present = False
    .CanFill = False
    .CanQuota = False
    .Refusal = ""
    .ClusterBytes = 0
    t = GetDriveType(root)
    If (t <> DRIVE_FIXED) And (t <> DRIVE_REMOVABLE) Then Exit Sub
    lbl = String$(261, vbNullChar)
    fs = String$(261, vbNullChar)
    If GetVolumeInformation(root, lbl, 261, serial, maxLen, flags, fs, 261) = 0 Then Exit Sub
    .Label = TrimNull(lbl)
    .FileSystem = TrimNull(fs)
    If Not ReadSpace(i) Then Exit Sub
    .IsWindowsDrive = (DriveLetter(i) = WindowsLetter)
    If (flags And FILE_READ_ONLY_VOLUME) <> 0 Then
      .Refusal = "is read-only"
    ElseIf Not IsAllowedFileSystem(.FileSystem) Then
      .Refusal = ("cannot fill " & .FileSystem)
    Else
      .CanFill = True
    End If
    If (flags And FILE_READ_ONLY_VOLUME) = 0 Then .CanQuota = ((UCase$(.FileSystem) = "NTFS") And ((flags And FILE_VOLUME_QUOTAS) <> 0))
    .Present = True
  End With
End Sub

'Only the file systems WORKPLAN T0.2 proved: they reserve the space without writing it.
Private Function IsAllowedFileSystem(ByVal fs As String) As Boolean
  Select Case UCase$(fs)
    Case "NTFS", "FAT32", "EXFAT"
      IsAllowedFileSystem = True
  End Select
End Function

Private Function ReadSpace(ByVal i As Long) As Boolean
  Dim root As String, cFree As Currency, cTotal As Currency, cAllFree As Currency
  Dim secs As Long, bps As Long, fc As Long, tc As Long
  root = DriveRoot(i)
  If GetDiskFreeSpaceEx(root, cFree, cTotal, cAllFree) = 0 Then Exit Function
  With Drives(i)
    .FreeBytes = (CDbl(cFree) * 10000#)
    .TotalBytes = (CDbl(cTotal) * 10000#)
    If .ClusterBytes <= 0 Then
      If GetDiskFreeSpace(root, secs, bps, fc, tc) <> 0 Then .ClusterBytes = (CDbl(secs) * CDbl(bps))
      If .ClusterBytes <= 0 Then .ClusterBytes = 4096
    End If
  End With
  ReadSpace = True
End Function

'Grows or shrinks drive i's filler until the free space is its target (within a cluster). Returns False
'on an error (FillError says which); the filler keeps the size it reached.
Private Function Adjust(ByVal i As Long) As Boolean
  Dim pass As Long, diff As Double, want As Double, cl As Double, backoff As Double, e As Long
  cl = Drives(i).ClusterBytes
  For pass = 1 To 16
    If Not ReadSpace(i) Then
      FillError = ("Cannot read the free space of " & DriveLetter(i) & ":.")
      Exit Function
    End If
    diff = (Drives(i).FreeBytes - Fillers(i).WantFree)
    If (diff < cl) And (diff > -cl) Then Exit For
    want = (Int(((FillerBytes(i) + diff) - backoff) / cl) * cl)
    If want < 0 Then want = 0
    If want = FillerBytes(i) Then Exit For  'as close as it gets (nothing left to shrink, or the drive is full)
    e = SetFillerSize(i, want)
    If e <> 0 Then
      If (e = ERROR_DISK_FULL) Or (e = ERROR_HANDLE_DISK_FULL) Then
        'The file system needs some clusters for itself: ask for less.
        If backoff = 0 Then backoff = cl Else backoff = (backoff * 2)
      Else
        FillError = ("Cannot fill " & DriveLetter(i) & ": " & ErrorText(e) & ".")
        Exit Function
      End If
    End If
  Next pass
  Adjust = True
End Function

'Spreads Total bytes over the filler files (as few as the file system allows), creating or closing files
'as needed. Returns 0 or the Windows error code.
Private Function SetFillerSize(ByVal i As Long, ByVal Total As Double) As Long
  Dim cap As Double, n As Long, k As Long, sz As Double, e As Long
  cap = FileCap(i)
  If Total > 0 Then n = CLng(-Int(-Total / cap))
  With Fillers(i)
    Do While .Count > n   'the last files first
      Call CloseHandle(.Handles(.Count - 1))
      .Count = (.Count - 1)
    Loop
  End With
  For k = 0 To (n - 1)
    If k < (n - 1) Then sz = cap Else sz = (Total - (cap * (n - 1)))
    If k >= Fillers(i).Count Then
      e = NewFile(i)
      If e <> 0 Then
        SetFillerSize = e
        Exit Function
      End If
    End If
    If Fillers(i).Sizes(k) <> sz Then
      e = SetFileSize(Fillers(i).Handles(k), sz)
      If e <> 0 Then
        SetFillerSize = e
        Exit Function
      End If
      Fillers(i).Sizes(k) = sz
    End If
  Next k
End Function

'The largest filler file on drive i, whole clusters.
Private Function FileCap(ByVal i As Long) As Double
  Dim cl As Double
  cl = Drives(i).ClusterBytes
  If UCase$(Drives(i).FileSystem) = "FAT32" Then
    FileCap = (Int(FAT32_MAX_FILE / cl) * cl)
  Else
    FileCap = (Int(OTHER_MAX_FILE / cl) * cl)
  End If
End Function

'Creates an empty filler file on drive i, deleted when its handle closes. Returns 0 or the error code.
Private Function NewFile(ByVal i As Long) As Long
  Dim path As String, h As Long, n As Long
  Fillers(i).NextNumber = (Fillers(i).NextNumber + 1)
  path = (FillerPath(i) & "\" & CStr(GetCurrentProcessId()) & "-" & CStr(Fillers(i).NextNumber) & FILLER_EXT)
  h = CreateFile(path, (GENERIC_READ Or GENERIC_WRITE Or DELETE_ACCESS), (FILE_SHARE_READ Or FILE_SHARE_DELETE), 0&, CREATE_NEW, (FILE_ATTRIBUTE_NORMAL Or FILE_FLAG_DELETE_ON_CLOSE), 0&)
  If h = INVALID_HANDLE_VALUE Then
    NewFile = Err.LastDllError
    Exit Function
  End If
  n = Fillers(i).Count
  ReDim Preserve Fillers(i).Handles(n)
  ReDim Preserve Fillers(i).Sizes(n)
  Fillers(i).Handles(n) = h
  Fillers(i).Sizes(n) = 0
  Fillers(i).Count = (n + 1)
End Function

'Sets the length of an open file without writing its data. Returns 0 or the error code.
Private Function SetFileSize(ByVal h As Long, ByVal Size As Double) As Long
  If SetFilePointerEx(h, CCur(Size / 10000#), 0&, FILE_BEGIN) = 0 Then
    SetFileSize = Err.LastDllError
    Exit Function
  End If
  If SetEndOfFile(h) = 0 Then SetFileSize = Err.LastDllError
End Function

Private Function MakeFolder(ByVal i As Long) As Boolean
  Dim e As Long
  If CreateDirectory(FillerPath(i), 0&) = 0 Then
    e = Err.LastDllError
    If e <> ERROR_ALREADY_EXISTS Then
      FillError = ("Cannot make " & FillerPath(i) & ": " & ErrorText(e) & ".")
      Exit Function
    End If
  End If
  MakeFolder = True
End Function

'True if the process with this id is a running DiskFiller (its mutex exists), this one included.
Public Function IsDiskFillerRunning(ByVal pid As Long) As Boolean
  Dim m As Long
  If pid = GetCurrentProcessId() Then
    IsDiskFillerRunning = True
    Exit Function
  End If
  m = OpenMutex(SYNCHRONIZE, 0&, (MUTEX_PREFIX & CStr(pid)))
  If m <> 0 Then
    Call CloseHandle(m)
    IsDiskFillerRunning = True
  End If
End Function

'A filler file name is "<process id>-<number>.fill". It is a leftover unless that process is a running
'DiskFiller (its mutex exists).
Private Function IsLeftover(ByVal FileName As String) As Boolean
  Dim p As Long, pid As Long, m As Long
  p = InStr(FileName, "-")
  If p < 2 Then Exit Function
  pid = CLng(Val(Left$(FileName, (p - 1))))
  If pid = GetCurrentProcessId() Then Exit Function
  m = OpenMutex(SYNCHRONIZE, 0&, (MUTEX_PREFIX & CStr(pid)))
  If m <> 0 Then
    Call CloseHandle(m)
    Exit Function
  End If
  IsLeftover = True
End Function

Private Function ErrorText(ByVal e As Long) As String
  Select Case e
    Case ERROR_ACCESS_DENIED
      ErrorText = "access denied"
    Case ERROR_WRITE_PROTECT
      ErrorText = "the drive is write-protected"
    Case ERROR_NOT_READY
      ErrorText = "the drive is not ready"
    Case ERROR_SHARING_VIOLATION
      ErrorText = "the file is in use"
    Case ERROR_DISK_FULL, ERROR_HANDLE_DISK_FULL
      ErrorText = "the drive is full"
    Case Else
      ErrorText = ("Windows error " & CStr(e))
  End Select
End Function

Private Function TrimNull(ByVal s As String) As String
  Dim p As Long
  p = InStr(s, vbNullChar)
  If p > 0 Then s = Left$(s, (p - 1))
  TrimNull = s
End Function

Private Function UnsignedLong(ByVal v As Long) As Double
  If v < 0 Then UnsignedLong = (CDbl(v) + 4294967296#) Else UnsignedLong = CDbl(v)
End Function
