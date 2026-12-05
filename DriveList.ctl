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
  Refresh
End Property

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
  Dim r As Long
  If Not DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) Then Exit Sub
  DrawClear m_Buffer, COLOR_BACKGROUND
  For r = 0 To (m_Count - 1)
    DrawRow r
  Next r
  DrawInfo
  DrawPresent m_Buffer
End Sub

'--- Layout (pixels) ---

Private Function RowsBottom() As Long
  If m_Count > 0 Then RowsBottom = ((m_Count * (ROW_HEIGHT + ROW_GAP)) - ROW_GAP)
End Function

Private Function InfoTop() As Long
  InfoTop = (RowsBottom() + INFO_GAP)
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

Private Function RowAt(ByVal yPx As Long) As Long
  Dim r As Long
  RowAt = -1
  If yPx < 0 Then Exit Function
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
  Dim i As Long, y As Long, w As Long, back As Long, tc As Long, pct As Double
  Dim rowTitle As String, sizeText As String, pctText As String, lh As Long, vh As Long
  Dim bx1 As Long, bx2 As Long, fx As Long
  i = m_Rows(r)
  y = (r * (ROW_HEIGHT + ROW_GAP))
  w = WidthPx()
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
    If .CanFill Then tc = COLOR_TEXT Else tc = COLOR_TEXT_DISABLED
    If .TotalBytes > 0 Then pct = (((.TotalBytes - .FreeBytes) / .TotalBytes) * 100#)
    If .CanFill Then
      sizeText = (Format$(((.TotalBytes - .FreeBytes) / 1073741824#), "0.0") & " / " & Format$((.TotalBytes / 1073741824#), "0.0") & " GB")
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
  Refresh
  RaiseEvent SelectionChanged
End Sub

'--- Mouse through modMouse ---

Private Sub IMouseClient_MouseEnter()
End Sub

Private Sub IMouseClient_MouseExit()
  If m_HoverRow = -1 Then Exit Sub
  m_HoverRow = -1
  Refresh
End Sub

Private Sub IMouseClient_MouseMove(ByVal X As Long, ByVal Y As Long)
  Dim r As Long
  r = RowAt(Y)
  If r = m_HoverRow Then Exit Sub
  m_HoverRow = r
  Refresh
End Sub

Private Sub IMouseClient_MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  If MouseButton <> mcbLeft Then Exit Sub
  m_DownRow = RowAt(Y)
  m_HoverRow = m_DownRow
  Refresh
End Sub

Private Sub IMouseClient_MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
  If MouseButton <> mcbLeft Then Exit Sub
  m_HoverRow = RowAt(Y)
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
  If Button = vbLeftButton Then SelectRow RowAt(CLng(Y) \ Screen.TwipsPerPixelY)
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
  Refresh
End Sub

Private Sub UserControl_Terminate()
  If m_MouseModule = True Then MouseUnregister UserControl.hWnd
  DrawFree m_Buffer
End Sub
