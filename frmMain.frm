VERSION 5.00
Begin VB.Form frmMain
   BackColor       =   &H00202020&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "DiskFiller"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   8670
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8670
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrTick
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
   Begin DiskFiller.StatusBar Status1
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   13
      Top             =   5610
      Width           =   8670
      _ExtentX        =   15293
      _ExtentY        =   556
   End
   Begin DiskFiller.Frame fraDrives
      Height          =   5490
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   4950
      _ExtentX        =   8731
      _ExtentY        =   9684
      Caption         =   "Drives"
      Begin DiskFiller.CheckBox chkAllow
         Height          =   300
         Left            =   120
         TabIndex        =   2
         Top             =   4800
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   529
         Caption         =   "Allow filling C:"
      End
      Begin DiskFiller.DriveList lstDrives
         Height          =   4500
         Left            =   90
         TabIndex        =   1
         Top             =   360
         Width           =   4770
         _ExtentX        =   8414
         _ExtentY        =   7938
      End
   End
   Begin DiskFiller.Frame fraTarget
      Height          =   3630
      Left            =   5070
      TabIndex        =   3
      Top             =   30
      Width           =   3585
      _ExtentX        =   6324
      _ExtentY        =   6403
      Caption         =   "Fill target"
      Begin DiskFiller.RadioButton optUsed
         Height          =   660
         Left            =   120
         TabIndex        =   4
         Top             =   330
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   1164
         Caption         =   "Used"
         Value           =   -1  'True
      End
      Begin DiskFiller.RadioButton optFree
         Height          =   660
         Left            =   1785
         TabIndex        =   5
         Top             =   330
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   1164
         Caption         =   "Free"
      End
      Begin VB.TextBox txtTarget
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Left            =   1080
         MaxLength       =   3
         TabIndex        =   6
         Text            =   "99"
         Top             =   1125
         Width           =   960
      End
      Begin DiskFiller.CheckBox chkHold
         Height          =   300
         Left            =   120
         TabIndex        =   7
         Top             =   1920
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   529
         Caption         =   "Hold at target"
         Value           =   1
      End
      Begin DiskFiller.CheckBox chkOnTop
         Height          =   300
         Left            =   120
         TabIndex        =   8
         Top             =   3150
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   529
         Caption         =   "Keep window on top"
      End
      Begin DiskFiller.CheckBox chkQuota
         Height          =   300
         Left            =   120
         TabIndex        =   16
         Top             =   2700
         Visible         =   0   'False
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   529
         Caption         =   "Use a quota"
      End
      Begin DiskFiller.Button cmdAdvanced
         Height          =   315
         Left            =   120
         TabIndex        =   17
         Top             =   2700
         Visible         =   0   'False
         Width           =   3300
         _ExtentX        =   5821
         _ExtentY        =   556
         Caption         =   "Advanced mode (admin)..."
         FontName        =   "Consolas"
         FontSize        =   9
         FontBold        =   -1  'True
      End
      Begin VB.Label lblQuotaNote
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Only this user sees it full"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   450
         TabIndex        =   18
         Top             =   3000
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.Label lblHoldNote
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Grows/shrinks the filler"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   450
         TabIndex        =   15
         Top             =   2250
         Width           =   2415
      End
      Begin VB.Label lblReserve
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Reserves 0 B"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   120
         TabIndex        =   14
         Top             =   1530
         Width           =   1260
      End
      Begin VB.Label lblUnit
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "% used"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   2160
         TabIndex        =   12
         Top             =   1170
         Width           =   630
      End
      Begin VB.Label lblTarget
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Target:"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   120
         TabIndex        =   11
         Top             =   1170
         Width           =   735
      End
   End
   Begin DiskFiller.Button cmdFill
      Height          =   795
      Left            =   5520
      TabIndex        =   9
      Top             =   3810
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "Fill"
      Enabled         =   0   'False
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin DiskFiller.Button cmdRelease
      Height          =   795
      Left            =   5520
      TabIndex        =   10
      Top             =   4770
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "Release"
      Enabled         =   0   'False
      ButtonStyle     =   2
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'DiskFiller's main window (WORKPLAN T1.2): the drive list, the fill target and the Fill / Release
'buttons. The filling itself is done by modFill.

Private Const STATUS_IDLE As String = "Ready. No drive filled."

Dim m_Mask As Long          'the drives (GetLogicalDrives) at the last check
Dim m_TextUsed As String    'the target box's text for each mode
Dim m_TextFree As String
Dim m_Message As String     'an error for the status bar, shown until the next action
Dim m_Admin As Boolean      'running with admin rights: advanced mode (quotas) is available
Dim m_WantAdmin As Boolean  'restart as admin once the window is up (to remove a leftover quota)
Dim m_Busy As String        'while Windows counts the files for a quota: the status text (buttons locked)
Dim m_MinWidth As Long      'the smallest (and default) client area, twips (MoveObjects)
Dim m_MinHeight As Long
Dim m_SavedWidth As Long    'the window size of the last run, twips (0 = none)
Dim m_SavedHeight As Long

Private Const DRIVES_WIDTH As Long = 344  'the "Drives" frame at the default size, pixels (room for the scroll bar)

Friend Sub SetForm()
  Dim handover As Boolean
  handover = ReadHandover(Command$)
  m_Admin = IsAdmin()
  LoadUISettings
  Me.Caption = GetApplicationName
  FillInit
  If m_Admin Then
    Me.Caption = (Me.Caption & " - Admin")
    Call QuotaInit(HandoverSid)
    If Len(QuotaUserName()) <= 20 Then lblQuotaNote.Caption = ("For " & QuotaUserName() & " only") Else lblQuotaNote.Caption = "For one user only"
  End If
  chkQuota.Visible = m_Admin
  lblQuotaNote.Visible = m_Admin
  cmdAdvanced.Visible = (Not m_Admin)
  m_Mask = DriveMask()
  lstDrives.CheckHeight = chkAllow.Height
  lstDrives.UpdateRows
  SelectStartDrive
  UpdateAll
  MoveObjects
  SizeWindow
  WindowHook Me.hWnd
  Me.Show
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  DoEvents
  If handover Then FinishHandover
  CheckLeftovers
  tmrTick.Enabled = True
  If m_WantAdmin Then SwitchToAdmin
End Sub

'Advanced mode (WORKPLAN T3.2): starts DiskFiller again as admin and hands the filled drives over. This copy
'stays if the UAC prompt is refused or the new copy does not report that it is ready; otherwise it closes
'(and so releases its drives, which the new copy then fills again).
Private Sub SwitchToAdmin()
  Dim r As Long, exe As String
  m_WantAdmin = False
  SaveUISettings
  cmdAdvanced.Enabled = False
  m_Message = "Waiting for the UAC prompt..."
  UpdateStatus
  exe = App.Path
  If Right$(exe, 1) <> "\" Then exe = (exe & "\")
  exe = (exe & App.EXEName & ".exe")
  r = StartAsAdmin(Me.hWnd, exe, HandoverArgs())
  If r = 0 Then
    m_Message = "Starting DiskFiller as admin..."
    UpdateStatus
    If WaitForNewCopy(60) Then
      Unload Me
      Exit Sub
    End If
    m_Message = "DiskFiller did not start as admin. This copy stays."
  ElseIf r = 1223 Then
    m_Message = "Advanced mode needs admin rights: the UAC prompt was refused."
  Else
    m_Message = ("Cannot start DiskFiller as admin (Windows error " & CStr(r) & ").")
  End If
  cmdAdvanced.Enabled = True
  UpdateAll
End Sub

'True if the next Fill sets a quota instead of filler files (advanced mode).
Private Function UseQuota() As Boolean
  If m_Admin Then UseQuota = (chkQuota.Value = vbChecked)
End Function

'This copy was started as admin by another DiskFiller (WORKPLAN T3.2): tells it that this window is up,
'waits until it has released its drives and ended, then fills the same drives to the same targets.
Private Sub FinishHandover()
  Dim k As Long, n As Long, failed As String
  SignalReady
  If Not WaitForOldCopy(15) Then
    m_Message = "The other DiskFiller is still running: its drives were not filled here."
    UpdateAll
    Exit Sub
  End If
  Call RefreshDrives
  For k = 0 To (HandoverCount - 1)
    With HandoverFills(k)
      If FillDrive(.Drive, .Mode, .Target, .Hold) Then
        n = (n + 1)
      ElseIf Len(failed) = 0 Then
        failed = FillLastError()
      End If
    End With
  Next k
  If Len(failed) > 0 Then
    m_Message = failed
  ElseIf n > 0 Then
    m_Message = ("Restarted as admin. " & CStr(n) & IIf(n = 1, " drive", " drives") & " filled again.")
  Else
    m_Message = "Restarted as admin."
  End If
  lstDrives.UpdateRows
  UpdateAll
End Sub

'The default size, which is also the smallest (WORKPLAN T3.6), and the size of the last run if larger.
Private Sub SizeWindow()
  Dim bw As Long, bh As Long, w As Long, h As Long
  bw = (Me.Width - Me.ScaleWidth)
  bh = (Me.Height - Me.ScaleHeight)
  w = (m_MinWidth + bw)
  h = (m_MinHeight + bh)
  MinTrackWidth = (w \ Screen.TwipsPerPixelX)
  MinTrackHeight = (h \ Screen.TwipsPerPixelY)
  If m_SavedWidth > w Then w = m_SavedWidth
  If m_SavedHeight > h Then h = m_SavedHeight
  Me.Move Me.Left, Me.Top, w, h
End Sub

'The mouse wheel anywhere over the window scrolls the drive list, one row per notch (modWindow).
Friend Sub WheelScroll(ByVal Notches As Double)
  lstDrives.ScrollBy CLng(-(Notches * lstDrives.RowStep()))
End Sub

'All positions come from here (Design.md, section 4). The window is resizable (WORKPLAN T3.6): the
'"Fill target" frame with the two big buttons under it keeps its size at the right; the "Drives" frame on
'the left takes the rest, and its list scrolls when the drives do not fit.
Private Sub MoveObjects()
  Static Busy As Boolean
  Dim pX As Long, pY As Long, t As Long, w As Long, rightBottom As Long, h As Long
  If Busy = True Then Exit Sub
  Busy = True
  On Error GoTo MoveError
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  t = (Me.ScaleWidth - (pX * 242))
  If t < (pX * (DRIVES_WIDTH + 8)) Then t = (pX * (DRIVES_WIDTH + 8))
  fraTarget.Move t, (pY * 2), (pX * 239)
  w = fraTarget.Width
  optUsed.Move (pX * 8), (pY * 24), ((w - (pX * 16)) \ 2)
  optFree.Move (optUsed.Left + optUsed.Width), optUsed.Top, optUsed.Width
  t = ((optUsed.Top + optUsed.Height) + (pY * 6))
  lblTarget.Move (pX * 8), (t + (((pY * 21) - lblTarget.Height) \ 2))
  txtTarget.Move ((lblTarget.Left + lblTarget.Width) + (pX * 5)), t, (pX * 64), (pY * 21)
  lblUnit.Move ((txtTarget.Left + txtTarget.Width) + (pX * 5)), lblTarget.Top
  lblReserve.Move lblTarget.Left, ((txtTarget.Top + txtTarget.Height) + (pY * 5))
  chkHold.Move (pX * 8), ((lblReserve.Top + lblReserve.Height) + (pY * 12))
  lblHoldNote.Move ((chkHold.Left + chkHold.Height) + (pX * 5)), ((chkHold.Top + chkHold.Height) + pY)
  t = ((lblHoldNote.Top + lblHoldNote.Height) + (pY * 8))
  If m_Admin Then
    chkQuota.Move chkHold.Left, t
    lblQuotaNote.Move lblHoldNote.Left, ((chkQuota.Top + chkQuota.Height) + pY)
    t = ((lblQuotaNote.Top + lblQuotaNote.Height) + (pY * 8))
  End If
  chkOnTop.Move chkHold.Left, t
  t = (chkOnTop.Top + chkOnTop.Height)
  If Not m_Admin Then
    cmdAdvanced.Move (pX * 8), (t + (pY * 10)), (w - (pX * 16)), (pY * 21)
    t = (cmdAdvanced.Top + cmdAdvanced.Height)
  End If
  fraTarget.Height = (t + (pY * 10))
  cmdFill.Move (fraTarget.Left + ((fraTarget.Width - (pX * 180)) \ 2)), ((fraTarget.Top + fraTarget.Height) + (pY * 10)), (pX * 180), (pY * 53)
  cmdRelease.Move cmdFill.Left, ((cmdFill.Top + cmdFill.Height) + (pY * 11)), cmdFill.Width, cmdFill.Height
  rightBottom = (cmdRelease.Top + cmdRelease.Height)
  'The default client area: as high as the right column, the "Drives" frame DRIVES_WIDTH wide.
  m_MinWidth = (pX * ((2 + DRIVES_WIDTH + 6) + 239 + 3))
  m_MinHeight = ((rightBottom + (pY * 5)) + Status1.Height)
  h = (((Me.ScaleHeight - Status1.Height) - (pY * 5)) - fraTarget.Top)
  If h < (rightBottom - fraTarget.Top) Then h = (rightBottom - fraTarget.Top)
  fraDrives.Move (pX * 2), fraTarget.Top, (fraTarget.Left - (pX * 8)), h
  lstDrives.Move (pX * 6), (pY * 24), (fraDrives.Width - (pX * 12)), (fraDrives.Height - (pY * 32))
  chkAllow.Move (lstDrives.Left + lstDrives.WarningCheckLeft), (lstDrives.Top + lstDrives.WarningCheckTop)
  chkAllow.ZOrder 0
MoveError:
  On Error GoTo 0
  Busy = False
End Sub

'The drive selected at start: the last one, else the first that can be filled and isn't the Windows
'drive, else the first.
Private Sub SelectStartDrive()
  Dim s As String, i As Long, pick As Long
  pick = -1
  s = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_DRIVE, "")
  If Len(s) = 1 Then
    i = (Asc(UCase$(s)) - 65)
    If (i >= 0) And (i <= 25) Then
      If Drives(i).Present Then pick = i
    End If
  End If
  If pick < 0 Then
    For i = 0 To 25
      If Drives(i).Present And Drives(i).CanFill And (Not Drives(i).IsWindowsDrive) Then
        pick = i
        Exit For
      End If
    Next i
  End If
  If pick < 0 Then
    For i = 0 To 25
      If Drives(i).Present Then
        pick = i
        Exit For
      End If
    Next i
  End If
  lstDrives.Selected = pick
End Sub

Private Sub UpdateAll()
  UpdateInfo
  UpdateTargetNote
  UpdateButtons
  UpdateStatus
  lstDrives.Refresh
End Sub

'The text under the drive rows: the filler of the selected drive, why it cannot be filled, the warning
'for the Windows drive (with the "Allow filling" check box), or its free space.
Private Sub UpdateInfo()
  Dim i As Long, L As String, t As String, s As String, warn As Boolean
  i = lstDrives.Selected
  If i >= 0 Then
    L = (DriveLetter(i) & ":")
    With Drives(i)
      If IsQuota(i) Then
        If IsQuotaHeld(i) Then t = ("Quota on " & L & " (holding)") Else t = ("Quota on " & L & " (not held)")
        s = ("User:      " & QuotaUserName() & vbLf)
        s = (s & "Sees:      " & SizeText(QuotaUserFree(i)) & " free" & vbLf)
        s = (s & "Limit:     " & SizeText(QuotaLimit(i)) & ", uses " & SizeText(QuotaUsed(i)) & vbLf)
        s = (s & "Target:    " & TargetText(QuotaMode(i), QuotaTarget(i)) & IIf(IsQuotaHeld(i), ", checked every 1 s", ", not held"))
      ElseIf IsFilled(i) Then
        If IsHeld(i) Then t = ("Filler on " & L & " (holding)") Else t = ("Filler on " & L & " (not held)")
        s = ("Reserved:  " & SizeText(FillerBytes(i)) & " in " & CStr(FillerFiles(i)) & IIf(FillerFiles(i) = 1, " file", " files") & vbLf)
        s = (s & "Written:   nothing, space reserved only" & vbLf)
        s = (s & "Target:    " & TargetText(FillMode(i), FillTarget(i)) & IIf(IsHeld(i), ", checked every 1 s", ", not held") & vbLf)
        s = (s & "Folder:    " & FillerPath(i))
      ElseIf UseQuota() And (Not .CanQuota) Then
        t = (L & " has no disk quotas")
        s = ("Quotas exist only on NTFS drives." & vbLf & "Clear ""Use a quota"" to fill it with" & vbLf & "filler files instead.")
      ElseIf Not .CanFill Then
        t = (L & " cannot be filled")
        If .Refusal = "is read-only" Then
          s = (L & " is read-only.")
        Else
          s = (L & " uses " & .FileSystem & ". DiskFiller fills only" & vbLf & "NTFS, FAT32 and exFAT drives: on these" & vbLf & "it reserves the space without writing it.")
        End If
      ElseIf .IsWindowsDrive Then
        t = (L & " is the Windows drive.")
        s = ("When it is full, Windows and the programs" & vbLf & "on this PC may stop working until space" & vbLf & "is released.")
        warn = True
      Else
        t = (L & " is not filled")
        s = ("Free:      " & SizeText(.FreeBytes) & " of " & SizeText(.TotalBytes) & vbLf)
        If UseQuota() Then
          s = (s & "Quota for: " & QuotaUserName() & vbLf)
          s = (s & "Quota:     sets a limit, reserves nothing" & vbLf)
          s = (s & "Others:    not limited (admin, Windows)")
        Else
          s = (s & "Cluster:   " & SizeText(.ClusterBytes) & vbLf)
          s = (s & "Filling:   reserves space, writes nothing" & vbLf)
          s = (s & "Folder:    " & FillerPath(i))
        End If
      End If
    End With
  End If
  lstDrives.SetInfo t, s, warn
  If warn Then
    If chkAllow.Caption <> ("Allow filling " & L) Then chkAllow.Caption = ("Allow filling " & L)
  End If
  If chkAllow.Visible <> warn Then chkAllow.Visible = warn
End Sub

'The note under the target box: how much a fill would reserve, or what the filler has reserved.
Private Sub UpdateTargetNote()
  Dim i As Long, s As String, n As Double
  i = lstDrives.Selected
  If i >= 0 Then
    If IsQuota(i) Then
      s = ("Limit " & SizeText(QuotaLimit(i)))
    ElseIf IsFilled(i) Then
      s = ("Reserved " & SizeText(FillerBytes(i)))
    ElseIf UseQuota() Then
      If Drives(i).CanQuota Then
        If Not TargetValid() Then
          If TargetMode() = FILL_USED Then s = "Enter 0 to 100" Else s = "Enter a number of MB"
        Else
          s = ("User sees " & SizeText(TargetFree(i, TargetMode(), Val(txtTarget.Text))) & " free")
        End If
      End If
    ElseIf Drives(i).CanFill Then
      If Not TargetValid() Then
        If TargetMode() = FILL_USED Then s = "Enter 0 to 100" Else s = "Enter a number of MB"
      Else
        n = FillNeeded(i, TargetMode(), Val(txtTarget.Text))
        If n < Drives(i).ClusterBytes Then s = "Nothing to fill" Else s = ("Reserves " & SizeText(n))
      End If
    End If
  End If
  If lblReserve.Caption <> s Then lblReserve.Caption = s
  If UseQuota() Then s = "Moves the user's limit" Else s = "Grows/shrinks the filler"
  If lblHoldNote.Caption <> s Then
    lblHoldNote.Caption = s
    fraTarget.Refresh   'the label is transparent: a shorter caption leaves the old text without this
  End If
End Sub

Private Sub UpdateButtons()
  Dim i As Long, L As String, ok As Boolean
  i = lstDrives.Selected
  If i >= 0 Then
    L = (" " & DriveLetter(i) & ":")
    If UseQuota() Then
      ok = (Drives(i).CanQuota And (Not IsFilled(i)) And (Not IsQuota(i)) And TargetValid())
    Else
      ok = (Drives(i).CanFill And (Not IsFilled(i)) And (Not IsQuota(i)) And TargetValid())
      If ok Then ok = (FillNeeded(i, TargetMode(), Val(txtTarget.Text)) >= Drives(i).ClusterBytes)
    End If
    If ok And Drives(i).IsWindowsDrive Then ok = (chkAllow.Value = vbChecked)
  End If
  If cmdFill.Caption <> ("Fill" & L) Then cmdFill.Caption = ("Fill" & L)
  If cmdRelease.Caption <> ("Release" & L) Then cmdRelease.Caption = ("Release" & L)
  If Len(m_Busy) > 0 Then ok = False
  If cmdFill.Enabled <> ok Then cmdFill.Enabled = ok
  ok = False
  If i >= 0 Then ok = (IsFilled(i) Or IsQuota(i))
  If Len(m_Busy) > 0 Then ok = False
  If cmdRelease.Enabled <> ok Then cmdRelease.Enabled = ok
  ok = (Len(m_Busy) = 0)
  If cmdAdvanced.Enabled <> ok Then cmdAdvanced.Enabled = ok
End Sub

'"D: held at 99% used. 1 drive filled." for the selected drive if it is filled, else for the first
'filled one; an error until the next action.
Private Sub UpdateStatus()
  Dim i As Long, n As Long, f As Long, s As String
  If Len(m_Busy) > 0 Then
    s = m_Busy
  ElseIf Len(m_Message) > 0 Then
    s = m_Message
  Else
    f = -1
    For i = 0 To 25
      If IsFilled(i) Or IsQuota(i) Then
        n = (n + 1)
        If f < 0 Then f = i
      End If
    Next i
    If n = 0 Then
      s = STATUS_IDLE
    Else
      i = lstDrives.Selected
      If i >= 0 Then
        If Not (IsFilled(i) Or IsQuota(i)) Then i = f
      Else
        i = f
      End If
      If IsQuota(i) Then
        If IsQuotaHeld(i) Then s = (DriveLetter(i) & ": quota held at ") Else s = (DriveLetter(i) & ": quota set to ")
        s = (s & TargetText(QuotaMode(i), QuotaTarget(i)))
      Else
        If IsHeld(i) Then s = (DriveLetter(i) & ": held at ") Else s = (DriveLetter(i) & ": filled to ")
        s = (s & TargetText(FillMode(i), FillTarget(i)))
      End If
      s = (s & ". " & CStr(n) & IIf(n = 1, " drive", " drives") & " filled.")
    End If
  End If
  If Status1.Text <> s Then Status1.Text = s
End Sub

Private Function TargetMode() As Long
  If optFree.Value = True Then TargetMode = FILL_FREE Else TargetMode = FILL_USED
End Function

Private Function TargetValid() As Boolean
  If Len(txtTarget.Text) = 0 Then Exit Function
  If TargetMode() = FILL_USED Then
    If Val(txtTarget.Text) > 100 Then Exit Function
  End If
  TargetValid = True
End Function

Private Function TargetText(ByVal Mode As Long, ByVal Target As Double) As String
  If Mode = FILL_FREE Then TargetText = (Format$(Target, "0") & " MB free") Else TargetText = (Format$(Target, "0") & "% used")
End Function

Private Function SizeText(ByVal Bytes As Double) As String
  If Bytes < 1024 Then
    SizeText = (Format$(Bytes, "0") & " B")
  ElseIf Bytes < 1048576 Then
    SizeText = (Format$((Bytes / 1024#), "0") & " KB")
  ElseIf Bytes < 1073741824 Then
    SizeText = (Format$((Bytes / 1048576#), "0.0") & " MB")
  Else
    SizeText = (Format$((Bytes / 1073741824#), "0.0") & " GB")
  End If
End Function

'Shows the target of the current mode in the box, with its unit.
Private Sub ShowTargetText()
  If TargetMode() = FILL_FREE Then
    txtTarget.MaxLength = 9
    txtTarget.Text = m_TextFree
    lblUnit.Caption = "MB free"
  Else
    txtTarget.MaxLength = 3
    txtTarget.Text = m_TextUsed
    lblUnit.Caption = "% used"
  End If
End Sub

'Filler files of an earlier DiskFiller that Windows could not delete (only after a power cut or a crash
'of Windows itself): offers to delete them.
Private Sub CheckLeftovers()
  Dim i As Long, n As Long, b As Double, total As Long, failed As Long, list As String
  CheckQuotaLeftovers
  For i = 0 To 25
    If Drives(i).Present And Drives(i).CanFill Then
      n = FindLeftovers(i, b)
      If n > 0 Then
        list = (list & vbCrLf & "    " & DriveLetter(i) & ":  " & CStr(n) & IIf(n = 1, " file, ", " files, ") & SizeText(b))
        total = (total + n)
      End If
    End If
  Next i
  If total = 0 Then Exit Sub
  If MsgBox(("Filler files from an earlier DiskFiller are still there:" & vbCrLf & list & vbCrLf & vbCrLf & "Windows deletes them when DiskFiller ends, so they are only left after a power cut or a crash of Windows." & vbCrLf & vbCrLf & "Delete them now?"), (vbYesNo Or vbQuestion), "DiskFiller") <> vbYes Then Exit Sub
  For i = 0 To 25
    If Drives(i).Present And Drives(i).CanFill Then
      If FindLeftovers(i, b) > 0 Then failed = (failed + DeleteLeftovers(i))
    End If
  Next i
  If failed > 0 Then m_Message = FillLastError()
  UpdateAll
End Sub

'Quotas set by an earlier DiskFiller that ended without removing them (killed, or a crash): its user still
'sees the drive as full. Offers to remove them; that needs admin rights, so without them it offers to
'restart as admin (m_WantAdmin).
Private Sub CheckQuotaLeftovers()
  Dim i As Long, list As String, msg As String
  For i = 0 To 25
    If Drives(i).Present Then
      If IsQuotaLeftover(i) Then list = (list & " " & DriveLetter(i) & ":")
    End If
  Next i
  If Len(list) = 0 Then Exit Sub
  msg = ("A disk quota set by an earlier DiskFiller is still on" & list & "." & vbCrLf & vbCrLf & "That DiskFiller ended without removing it, so its user still sees the drive as full." & vbCrLf & vbCrLf)
  If Not m_Admin Then
    If MsgBox((msg & "Removing it needs admin rights. Restart DiskFiller as admin now?"), (vbYesNo Or vbQuestion), "DiskFiller") = vbYes Then m_WantAdmin = True
    Exit Sub
  End If
  If MsgBox((msg & "Remove it now?"), (vbYesNo Or vbQuestion), "DiskFiller") <> vbYes Then Exit Sub
  For i = 0 To 25
    If Drives(i).Present Then
      If IsQuotaLeftover(i) Then
        If Not QuotaRestoreLeftover(i) Then m_Message = QuotaLastError()
      End If
    End If
  Next i
  UpdateAll
End Sub

Private Sub LoadUISettings()
  ChangedByCode = True
  chkOnTop.Value = IIf(CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, False)), vbChecked, vbUnchecked)
  chkHold.Value = IIf(CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HOLD, True)), vbChecked, vbUnchecked)
  chkQuota.Value = IIf(CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_QUOTA, False)), vbChecked, vbUnchecked)
  m_TextUsed = DigitsOnly(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_USED, "99"), 3)
  m_TextFree = DigitsOnly(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FREE, "100"), 9)
  If Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MODE, "0")) = FILL_FREE Then
    optFree.Value = True
  Else
    optUsed.Value = True
  End If
  ShowTargetText
  ChangedByCode = False
  Me.Move GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left), GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top)
  m_SavedWidth = CLng(Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, "0")))
  m_SavedHeight = CLng(Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, "0")))
End Sub

Private Sub SaveUISettings()
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, (chkOnTop.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HOLD, (chkHold.Value = vbChecked)
  If m_Admin Then SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_QUOTA, (chkQuota.Value = vbChecked)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MODE, CStr(TargetMode())
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_USED, m_TextUsed
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_FREE, m_TextFree
  If lstDrives.Selected >= 0 Then SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_DRIVE, DriveLetter(lstDrives.Selected)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_WIDTH, Me.Width
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_HEIGHT, Me.Height
End Sub

Private Function DigitsOnly(ByVal s As String, ByVal MaxLen As Long) As String
  Dim k As Long, c As String, r As String
  For k = 1 To Len(s)
    c = Mid$(s, k, 1)
    If (c >= "0") And (c <= "9") Then r = (r & c)
  Next k
  DigitsOnly = Left$(r, MaxLen)
End Function

Private Sub cmdFill_Click()
  Dim i As Long
  i = lstDrives.Selected
  If i < 0 Then Exit Sub
  If UseQuota() Then
    'The first time, Windows counts every file on the drive before the quota works (seconds to minutes).
    m_Busy = ("Setting the quota on " & DriveLetter(i) & ": - Windows may first count the files...")
    UpdateButtons
    UpdateStatus
    If QuotaDrive(i, TargetMode(), Val(txtTarget.Text), (chkHold.Value = vbChecked)) = True Then
      m_Message = ""
    Else
      m_Message = QuotaLastError()
    End If
    m_Busy = ""
  ElseIf FillDrive(i, TargetMode(), Val(txtTarget.Text), (chkHold.Value = vbChecked)) = True Then
    m_Message = ""
  Else
    m_Message = FillLastError()
  End If
  If Drives(i).IsWindowsDrive Then
    'Filling the Windows drive again needs a new confirmation.
    ChangedByCode = True
    chkAllow.Value = vbUnchecked
    ChangedByCode = False
  End If
  UpdateAll
End Sub

Private Sub cmdRelease_Click()
  Dim i As Long
  i = lstDrives.Selected
  If i < 0 Then Exit Sub
  m_Message = ""
  If IsQuota(i) Then
    If Not QuotaRelease(i) Then m_Message = QuotaLastError()
  Else
    ReleaseDrive i
  End If
  UpdateAll
End Sub

Private Sub cmdAdvanced_Click()
  SwitchToAdmin
End Sub

Private Sub chkQuota_Click()
  m_Message = ""
  UpdateAll
End Sub

Private Sub chkAllow_Click()
  UpdateButtons
End Sub

'Changes "Hold at target" of the selected drive's filler too, if it is filled.
Private Sub chkHold_Click()
  Dim i As Long
  i = lstDrives.Selected
  If i >= 0 Then
    If IsFilled(i) Then Call FillDrive(i, FillMode(i), FillTarget(i), (chkHold.Value = vbChecked))
    If IsQuota(i) Then Call QuotaDrive(i, QuotaMode(i), QuotaTarget(i), (chkHold.Value = vbChecked))
  End If
  UpdateAll
End Sub

Private Sub chkOnTop_Click()
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
End Sub

Private Sub lstDrives_SelectionChanged()
  m_Message = ""
  UpdateAll
End Sub

Private Sub optFree_Click()
  ShowTargetText
  UpdateAll
End Sub

Private Sub optUsed_Click()
  ShowTargetText
  UpdateAll
End Sub

Private Sub txtTarget_Change()
  If TargetMode() = FILL_FREE Then m_TextFree = txtTarget.Text Else m_TextUsed = txtTarget.Text
  UpdateTargetNote
  UpdateButtons
End Sub

Private Sub txtTarget_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyUp, vbKeyDown, vbKeyLeft, vbKeyRight, vbKeyHome, vbKeyEnd, vbKeyDelete, vbKeyBack, vbKeyTab
      'do nothing...
    Case Else
      If (KeyCode < vbKey0 Or KeyCode > vbKey9) And (KeyCode < vbKeyNumpad0 Or KeyCode > vbKeyNumpad9) Then KeyCode = 0
  End Select
End Sub

Private Sub txtTarget_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyBack Then Exit Sub 'vbKeyDelete is a key code; as KeyAscii, 46 is "."
  If (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub

'Every second: notices drives that came or went, keeps held drives at their target and shows the new
'free space.
Private Sub tmrTick_Timer()
  Dim i As Long, m As Long
  m = DriveMask()
  If m <> m_Mask Then
    m_Mask = m
    Call RefreshDrives
    For i = 0 To 25
      If IsFilled(i) And (Not Drives(i).Present) Then ReleaseDrive i
    Next i
    lstDrives.UpdateRows
    If lstDrives.Selected < 0 Then SelectStartDrive
    MoveObjects
  End If
  Call HoldTick
  Call QuotaTick
  For i = 0 To 25
    If Drives(i).Present Then Call RefreshSpace(i)
  Next i
  UpdateAll
End Sub

Private Sub Form_Resize()
  MoveObjects
End Sub

'Not while Windows counts the files for a quota: the quota is being set and must be recorded first.
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If Len(m_Busy) > 0 Then Cancel = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
  tmrTick.Enabled = False
  WindowUnhook
  ReleaseAll
  QuotaReleaseAll
  SaveUISettings
End Sub
