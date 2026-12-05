VERSION 5.00
Begin VB.UserControl DriveList
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   3600
   ScaleWidth      =   4800
End
Attribute VB_Name = "DriveList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IMouseClient

'The "Drives" list (WORKPLAN T1.2): one row per drive in modFill's Drives() with its name, used / total
'space, a bar in the load color and the percentage. A click selects a row. Under the rows: the details of
'the selected drive, or the warning box for the Windows drive; the form puts its "Allow filling" check
'box into that box at WarningCheckTop. Drawn on a memory bitmap with modDraw.
'The info area keeps its place at the bottom; when the rows do not fit above it, they scroll (WORKPLAN
'T3.6): a thin scroll bar on the right (drag the thumb, click the track for a page), ScrollBy for the
'mouse wheel (the form gets it, modWindow), and Up/Down keep the selected row in view.

Private Const SB_WIDTH As Long = 10       'the scroll bar
Private Const SB_GAP As Long = 4          'between the rows and the scroll bar
Private Const SB_MIN_THUMB As Long = 20
Private Const ROW_HEIGHT As Long = 46     'all sizes in pixels
Private Const ROW_GAP As Long = 4
Private Const ROW_PAD As Long = 6
Private Const TEXT_LEFT As Long = 20
Private Const TEXT_TOP As Long = 4
Private Const MARK_SIZE As Long = 7
Private Const BAR_TOP As Long = 23
Private Const BAR_HEIGHT As Long = 15
Private Const INFO_GAP As Long = 10
Private Const BOX_PAD As Long = 7
Private Const INFO_LINES As Long = 4      'details: a title and up to 4 lines
Private Const WARNING_LINES As Long = 3   'warning box: a title, up to 3 lines and the check box

Dim m_Buffer As DRAW_BUFFER
Dim m_Rows(0 To 25) As Long     'drive index of each row
Dim m_Count As Long
Dim m_Selected As Long          'drive index, -1 = none
Dim m_HoverRow As Long          '-1 = none
Dim m_DownRow As Long           'row the left button went down on, -1 = none
Dim m_InfoTitle As String
Dim m_InfoLines() As String
Dim m_InfoCount As Long
Dim m_Warning As Boolean
Dim m_CheckHeight As Long       'twips kept free in the warning box for the form's check box
Dim m_MouseModule As Boolean    'modMouse handles the mouse (False in the IDE: UserControl_MouseDown does).
Dim m_Scroll As Long            'pixels the rows are scrolled up
Dim m_BarHover As Boolean       'the mouse is over the scroll bar's thumb
Dim m_BarDrag As Boolean        'the thumb is being dragged
Dim m_DragOffset As Long        'where in the thumb it was grabbed (pixels)
Dim m_Inside As Boolean         'the mouse is over the control (modMouse): the hovered row follows a scroll
Dim m_MouseX As Long            'its last position (pixels)
Dim m_MouseY As Long

Dim fBold As StdFont            'Consolas 9 bold: drive names, info titles
Dim fNormal As StdFont          'Consolas 9: sizes, info lines
Dim fValue As StdFont           'Consolas 11.25 bold: the percentage next to a bar

Public Event SelectionChanged()

Public Property Get Selected() As Long
  Selected = m_Selected
End Property

'Selects a drive by code (no SelectionChanged).
Public Property Let Selected(ByVal New_Selected As Long)
  If m_Selected = New_Selected Then Exit Property
  m_Selected = New_Selected
  ShowSelected
  Refresh
End Property

'Scrolls the rows by Pixels (positive: down). For the mouse wheel.
Public Sub ScrollBy(ByVal Pixels As Long)
  Dim s As Long
  s = m_Scroll
  m_Scroll = (m_Scroll + Pixels)
  ClampScroll
  If m_Scroll <> s Then Refresh
End Sub

'One row's height with its gap (pixels): what one notch of the mouse wheel scrolls.
Public Function RowStep() As Long
  RowStep = (ROW_HEIGHT + ROW_GAP)
End Function

Public Property Get RowCount() As Long
  RowCount = m_Count
End Property

'The height (twips) of the box's free space for the form's check box.
Public Property Let CheckHeight(ByVal New_CheckHeight As Long)
  m_CheckHeight = New_CheckHeight
End Property

'Reads the rows again from modFill's Drives() (the present drives, A: to Z:). A selected drive that is
'gone leaves nothing selected.
Public Sub UpdateRows()
  Dim i As Long
  m_Count = 0
  For i = 0 To 25
    If Drives(i).Present Then
      m_Rows(m_Count) = i
      m_Count = (m_Count + 1)
    End If
  Next i
  If m_Selected >= 0 Then
    If Not Drives(m_Selected).Present Then m_Selected = -1
  End If
  If m_HoverRow >= m_Count Then m_HoverRow = -1
  m_DownRow = -1
  ClampScroll
End Sub

'The text under the rows: a title and lines separated by vbLf. Warning: drawn in the yellow box with
'room for the check box.
Public Sub SetInfo(Title As String, Lines As String, ByVal Warning As Boolean)
  Dim a() As String, k As Long
  m_InfoTitle = Title
  m_Warning = Warning
  m_InfoCount = 0
  If Len(Lines) > 0 Then
    a = Split(Lines, vbLf)
    m_InfoCount = (UBound(a) + 1)
    ReDim m_InfoLines(UBound(a))
    For k = 0 To UBound(a)
      m_InfoLines(k) = a(k)
    Next k
  End If
End Sub

'The height (twips) the control needs for its rows and the larger of the two info areas.
Public Function NeededHeight() As Long
  Dim lh As Long, h As Long, w As Long
  lh = LineHeight()
  h = (lh * (INFO_LINES + 1))
  w = WarningBoxHeight()
  If w > h Then h = w
  NeededHeight = ((RowsBottom() + INFO_GAP + h) * Screen.TwipsPerPixelY)
End Function

'Where the form puts its check box in the warning box (twips, relative to the control).
Public Function WarningCheckTop() As Long
  WarningCheckTop = ((InfoTop() + BOX_PAD + (LineHeight() * (WARNING_LINES + 1)) + 4) * Screen.TwipsPerPixelY)
End Function

Public Function WarningCheckLeft() As Long
  WarningCheckLeft = (BOX_PAD * Screen.TwipsPerPixelX)
End Function

Public Property Get hWnd() As Long
  hWnd = UserControl.hWnd
End Property

Public Sub Refresh()
  Dim r As Long, b As Long
  If Not DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) Then Exit Sub
  'After a scroll (wheel, thumb, track) another row is under the mouse.
  If m_Inside And (m_DownRow = -1) And (Not m_BarDrag) Then m_HoverRow = RowAt(m_MouseX, m_MouseY)
  DrawClear m_Buffer, COLOR_BACKGROUND
  For r = 0 To (m_Count - 1)
    DrawRow r
  Next r
  'A row scrolled half out at the bottom must not run into the info area.
  b = AreaHeight()
  If RowsBottom() > b Then Box 0, b, (WidthPx() - 1), (HeightPx() - 1), COLOR_BACKGROUND
  DrawBar
  DrawInfo
  DrawPresent m_Buffer
End Sub

'--- Layout (pixels) ---

Private Function RowsBottom() As Long
  If m_Count > 0 Then RowsBottom = ((m_Count * (ROW_HEIGHT + ROW_GAP)) - ROW_GAP)
End Function

Private Function HeightPx() As Long
  HeightPx = (UserControl.ScaleHeight \ Screen.TwipsPerPixelY)
End Function

'The info area under the rows: room for the larger of the details and the warning box.
Private Function InfoAreaHeight() As Long
  Dim h As Long, w As Long
  h = (LineHeight() * (INFO_LINES + 1))
  w = WarningBoxHeight()
  If w > h Then h = w
  InfoAreaHeight = (INFO_GAP + h)
End Function

'The height the rows may use; the rest of the control is the info area.
Private Function AreaHeight() As Long
  AreaHeight = (HeightPx() - InfoAreaHeight())
  If AreaHeight < 0 Then AreaHeight = 0
End Function

Private Function MaxScroll() As Long
  MaxScroll = (RowsBottom() - AreaHeight())
  If MaxScroll < 0 Then MaxScroll = 0
End Function

Private Function HasBar() As Boolean
  HasBar = (MaxScroll() > 0)
End Function

'The rows' width: the control's, less the scroll bar when there is one.
Private Function RowsWidth() As Long
  RowsWidth = WidthPx()
  If HasBar() Then RowsWidth = (RowsWidth - (SB_WIDTH + SB_GAP))
End Function

'Directly under the last row, or under the rows' area when they scroll.
Private Function InfoTop() As Long
  If RowsBottom() < AreaHeight() Then InfoTop = (RowsBottom() + INFO_GAP) Else InfoTop = (AreaHeight() + INFO_GAP)
End Function

Private Sub ClampScroll()
  If m_Scroll > MaxScroll() Then m_Scroll = MaxScroll()
  If m_Scroll < 0 Then m_Scroll = 0
End Sub

'Scrolls so that the selected row is fully in view.
Private Sub ShowSelected()
  Dim r As Long, y As Long
  For r = 0 To (m_Count - 1)
    If m_Rows(r) = m_Selected Then
      y = (r * (ROW_HEIGHT + ROW_GAP))
      If y < m_Scroll Then m_Scroll = y
      If (y + ROW_HEIGHT) > (m_Scroll + AreaHeight()) Then m_Scroll = ((y + ROW_HEIGHT) - AreaHeight())
      ClampScroll
      Exit Sub
    End If
  Next r
End Sub

'The thumb's top and height (pixels).
Private Sub ThumbPos(ThumbTop As Long, ThumbHeight As Long)
  Dim a As Long
  a = AreaHeight()
  ThumbHeight = a
  If RowsBottom() > 0 Then ThumbHeight = ((a * a) \ RowsBottom())
  If ThumbHeight < SB_MIN_THUMB Then ThumbHeight = SB_MIN_THUMB
  If ThumbHeight > a Then ThumbHeight = a
  ThumbTop = 0
  If MaxScroll() > 0 Then ThumbTop = (((a - ThumbHeight) * m_Scroll) \ MaxScroll())
End Sub

Private Function OnBar(ByVal xPx As Long, ByVal yPx As Long) As Boolean
  If Not HasBar() Then Exit Function
  OnBar = ((xPx >= (WidthPx() - SB_WIDTH)) And (yPx >= 0) And (yPx < AreaHeight()))
End Function

Private Function LineHeight() As Long
  LineHeight = (DrawTextHeight(fNormal) \ Screen.TwipsPerPixelY)
End Function

Private Function WarningBoxHeight() As Long
  WarningBoxHeight = ((BOX_PAD * 2) + (LineHeight() * (WARNING_LINES + 1)) + 4 + (m_CheckHeight \ Screen.TwipsPerPixelY))
End Function

Private Function WidthPx() As Long
  WidthPx = (UserControl.ScaleWidth \ Screen.TwipsPerPixelX)
End Function

Private Function TextPx(Text As String, Font As StdFont) As Long
  TextPx = (DrawTextWidth(Text, Font) \ Screen.TwipsPerPixelX)
End Function

Private Function RowAt(ByVal xPx As Long, ByVal yPx As Long) As Long
  Dim r As Long
  RowAt = -1
  If (yPx < 0) Or (yPx >= AreaHeight()) Or (xPx >= RowsWidth()) Then Exit Function
  yPx = (yPx + m_Scroll)
  r = (yPx \ (ROW_HEIGHT + ROW_GAP))
  If r >= m_Count Then Exit Function
  If (yPx - (r * (ROW_HEIGHT + ROW_GAP))) >= ROW_HEIGHT Then Exit Function
  RowAt = r
End Function

'--- Drawing (modDraw takes twips) ---

Private Sub Box(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long, Optional ByVal Filled As Boolean = True)
  If Filled Then
    DrawFill m_Buffer, (X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY), (X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY), Color
  Else
    DrawFrame m_Buffer, (X1 * Screen.TwipsPerPixelX), (Y1 * Screen.TwipsPerPixelY), (X2 * Screen.TwipsPerPixelX), (Y2 * Screen.TwipsPerPixelY), Color
  End If
End Sub

Private Sub Txt(ByVal X As Long, ByVal Y As Long, Text As String, Font As StdFont, ByVal Color As Long)
  modDraw.DrawText m_Buffer, (X * Screen.TwipsPerPixelX), (Y * Screen.TwipsPerPixelY), Text, Font, Color
End Sub

'Cuts Text with "..." until it is at most MaxPx wide.
Private Function FitText(ByVal Text As String, Font As StdFont, ByVal MaxPx As Long) As String
  Do While (Len(Text) > 3) And (TextPx(Text, Font) > MaxPx)
    Text = (Left$(Text, (Len(Text) - 4)) & "...")
  Loop
  FitText = Text
End Function

Private Function LoadColor(ByVal Percent As Double) As Long
  If Percent >= 90 Then
    LoadColor = COLOR_RED
  ElseIf Percent >= 70 Then
    LoadColor = COLOR_YELLOW
  Else
    LoadColor = COLOR_GREEN
  End If
End Function

Private Sub DrawRow(ByVal r As Long)
  Dim i As Long, y As Long, w As Long, back As Long, tc As Long, pct As Double, fr As Double
  Dim rowTitle As String, sizeText As String, pctText As String, lh As Long, vh As Long
  Dim bx1 As Long, bx2 As Long, fx As Long
  i = m_Rows(r)
  y = ((r * (ROW_HEIGHT + ROW_GAP)) - m_Scroll)
  If ((y + ROW_HEIGHT) <= 0) Or (y >= AreaHeight()) Then Exit Sub   'scrolled out of view
  w = RowsWidth()
  lh = LineHeight()
  If i = m_Selected Then
    back = COLOR_BUTTON_HOVER
  ElseIf (r = m_DownRow) And (r = m_HoverRow) Then
    back = COLOR_BUTTON_PRESSED
  ElseIf r = m_HoverRow Then
    back = COLOR_BUTTON_HOVER
  Else
    back = COLOR_CONTROLS
  End If
  Box 0, y, (w - 1), ((y + ROW_HEIGHT) - 1), back
  If i = m_Selected Then
    Box 0, y, (w - 1), ((y + ROW_HEIGHT) - 1), COLOR_OUTLINE_LIGHT, False
    Box ROW_PAD, (y + TEXT_TOP + ((lh - MARK_SIZE) \ 2)), ((ROW_PAD + MARK_SIZE) - 1), ((y + TEXT_TOP + ((lh - MARK_SIZE) \ 2) + MARK_SIZE) - 1), COLOR_GREEN
  End If
  With Drives(i)
    'A drive with a quota (advanced mode) shows what the quota's user sees.
    If IsQuota(i) Then fr = QuotaUserFree(i) Else fr = .FreeBytes
    If .CanFill Then tc = COLOR_TEXT Else tc = COLOR_TEXT_DISABLED
    If .TotalBytes > 0 Then pct = (((.TotalBytes - fr) / .TotalBytes) * 100#)
    If .CanFill Then
      sizeText = (Format$(((.TotalBytes - fr) / 1073741824#), "0.0") & " / " & Format$((.TotalBytes / 1073741824#), "0.0") & " GB")
    Else
      sizeText = .Refusal
    End If
    If Len(.Label) > 0 Then
      rowTitle = (DriveLetter(i) & ": " & .Label & " (" & .FileSystem & ")")
    Else
      rowTitle = (DriveLetter(i) & ": (" & .FileSystem & ")")
    End If
  End With
  rowTitle = FitText(rowTitle, fBold, ((w - TEXT_LEFT) - ROW_PAD - TextPx(sizeText, fNormal) - 10))
  Txt TEXT_LEFT, (y + TEXT_TOP), rowTitle, fBold, tc
  Txt ((w - ROW_PAD) - TextPx(sizeText, fNormal)), (y + TEXT_TOP), sizeText, fNormal, tc
  'The bar: the empty part in the window background, so it shows on the row's lighter gray.
  bx1 = TEXT_LEFT
  bx2 = ((w - ROW_PAD) - TextPx("100%", fValue) - 6)
  Box bx1, (y + BAR_TOP), bx2, ((y + BAR_TOP + BAR_HEIGHT) - 1), COLOR_BACKGROUND
  fx = (bx1 + CLng(((bx2 - bx1) * pct) / 100#))
  If fx > bx1 Then Box bx1, (y + BAR_TOP), fx, ((y + BAR_TOP + BAR_HEIGHT) - 1), LoadColor(pct)
  Box bx1, (y + BAR_TOP), bx2, ((y + BAR_TOP + BAR_HEIGHT) - 1), COLOR_OUTLINE_LIGHT, False
  pctText = (Format$(pct, "0") & "%")
  vh = (DrawTextHeight(fValue) \ Screen.TwipsPerPixelY)
  Txt ((w - ROW_PAD) - TextPx(pctText, fValue)), ((y + BAR_TOP) + ((BAR_HEIGHT - vh) \ 2)), pctText, fValue, LoadColor(pct)
End Sub

'The scroll bar: a COLOR_CONTROLS track as the rows, the thumb in the disabled gray, lighter on hover and
'while dragged (Design.md has no scroll bar yet).
Private Sub DrawBar()
  Dim x As Long, t As Long, h As Long, c As Long
  If Not HasBar() Then Exit Sub
  x = (WidthPx() - SB_WIDTH)
  Box x, 0, (WidthPx() - 1), (AreaHeight() - 1), COLOR_CONTROLS
  ThumbPos t, h
  If m_BarDrag Or m_BarHover Then c = COLOR_OUTLINE_LIGHT Else c = COLOR_BACKGROUND_DISABLED
  Box (x + 2), (t + 2), (WidthPx() - 3), ((t + h) - 3), c
End Sub

Private Sub DrawInfo()
  Dim y As Long, w As Long, lh As Long, k As Long, tx As Long, maxPx As Long
  If (Len(m_InfoTitle) = 0) And (m_InfoCount = 0) Then Exit Sub
  y = InfoTop()
  w = WidthPx()
  lh = LineHeight()
  If m_Warning Then
    Box 0, y, (w - 1), ((y + WarningBoxHeight()) - 1), COLOR_YELLOW, False
    tx = BOX_PAD
    y = (y + BOX_PAD)
    Txt tx, y, FitText(m_InfoTitle, fBold, (w - (BOX_PAD * 2))), fBold, COLOR_YELLOW
  Else
    tx = 2
    Txt tx, y, FitText(m_InfoTitle, fBold, (w - 4)), fBold, COLOR_TEXT
  End If
  maxPx = (w - (tx * 2))
  For k = 0 To (m_InfoCount - 1)
    Txt tx, (y + (lh * (k + 1))), FitText(m_InfoLines(k), fNormal, maxPx), fNormal, COLOR_TEXT
  Next k
End Sub

Private Sub SelectRow(ByVal r As Long)
  If (r < 0) Or (r >= m_Count) Then Exit Sub
  If m_Rows(r) = m_Selected Then Exit Sub
  m_Selected = m_Rows(r)
  ShowSelected
  Refresh
  RaiseEvent SelectionChanged
End Sub

'--- Mouse through modMouse ---

Private Sub IMouseClient_MouseEnter()
End Sub

Private Sub IMouseClient_MouseExit()
  m_Inside = False
  If (m_HoverRow = -1) And (Not m_BarHover) Then Exit Sub
  m_HoverRow = -1
  m_BarHover = False
  Refresh
End Sub

Private Sub IMouseClient_MouseMove(ByVal X As Long, ByVal Y As Long)
  Dim r As Long, t As Long, h As Long, a As Long, bh As Boolean
  m_Inside = True
  m_MouseX = X
  m_MouseY = Y
  If m_BarDrag Then
    'The thumb follows the mouse; the rows scroll in proportion.
    ThumbPos t, h
    a = (AreaHeight() - h)
    If a > 0 Then m_Scroll = (((Y - m_DragOffset) * MaxScroll()) \ a)
    ClampScroll
    Refresh
    Exit Sub
  End If
  r = RowAt(X, Y)
  If OnBar(X, Y) Then
    ThumbPos t, h
    bh = ((Y >= t) And (Y < (t + h)))
  End If
  If (r = m_HoverRow) And (bh = m_BarHover) Then Exit Sub
  m_HoverRow = r
  m_BarHover = bh
  Refresh
End Sub

Private Sub IMouseClient_MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  Dim t As Long, h As Long
  If MouseButton <> mcbLeft Then Exit Sub
  If OnBar(X, Y) Then
    m_DownRow = -1
    ThumbPos t, h
    If Y < t Then
      ScrollBy -AreaHeight()          'the track above the thumb: a page up
    ElseIf Y >= (t + h) Then
      ScrollBy AreaHeight()           'below it: a page down
    Else
      m_BarDrag = True
      m_DragOffset = (Y - t)
    End If
    Refresh
    Exit Sub
  End If
  m_DownRow = RowAt(X, Y)
  m_HoverRow = m_DownRow
  Refresh
End Sub

Private Sub IMouseClient_MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  If MouseButton <> mcbLeft Then Exit Sub
  m_BarDrag = False
  m_HoverRow = RowAt(X, Y)
  If m_DownRow <> m_HoverRow Then m_DownRow = -1
  Refresh
End Sub

Private Sub IMouseClient_Click()
  Dim r As Long
  r = m_DownRow
  m_DownRow = -1
  If r >= 0 Then SelectRow r
End Sub

Private Sub RegisterMouse()
  If m_MouseModule = True Then Exit Sub
  If UserControl.Ambient.UserMode = False Then Exit Sub
  m_MouseModule = MouseRegister(UserControl.hWnd, Me)
End Sub

'--- Own mouse handling, used when modMouse is not available (IDE): a click selects, no hover ---

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If m_MouseModule = True Then Exit Sub
  If Button = vbLeftButton Then SelectRow RowAt((CLng(X) \ Screen.TwipsPerPixelX), (CLng(Y) \ Screen.TwipsPerPixelY))
End Sub

'--- Keyboard: Up and Down move the selection ---

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
  Dim r As Long, cur As Long
  cur = -1
  For r = 0 To (m_Count - 1)
    If m_Rows(r) = m_Selected Then cur = r
  Next r
  If KeyCode = vbKeyUp Then
    If cur > 0 Then SelectRow (cur - 1)
  ElseIf KeyCode = vbKeyDown Then
    If cur < (m_Count - 1) Then SelectRow (cur + 1)
  End If
End Sub

Private Sub UserControl_Initialize()
  m_Selected = -1
  m_HoverRow = -1
  m_DownRow = -1
  Set fBold = NewFont(FONT_SECONDARY, FONTSIZE_SECONDARY, True)
  Set fNormal = NewFont(FONT_SECONDARY, FONTSIZE_SECONDARY, False)
  Set fValue = NewFont(FONT_SECONDARY, 11.25, True)
End Sub

Private Function NewFont(ByVal Name As String, ByVal Size As Single, ByVal Bold As Boolean) As StdFont
  Set NewFont = New StdFont
  NewFont.Name = Name
  NewFont.Size = Size
  NewFont.Bold = Bold
End Function

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
  RegisterMouse
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) = True Then DrawPresent m_Buffer Else Refresh
End Sub

Private Sub UserControl_Resize()
  ClampScroll
  Refresh
End Sub

Private Sub UserControl_Terminate()
  If m_MouseModule = True Then MouseUnregister UserControl.hWnd
  DrawFree m_Buffer
End Sub
