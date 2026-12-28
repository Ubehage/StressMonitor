VERSION 5.00
Begin VB.Form frmMenu
   AutoRedraw      =   -1  'True
   BackColor       =   &H002A2A2A&
   BorderStyle     =   0  'None
   Caption         =   "StressMonitor menu"
   ClientHeight    =   1500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2400
   ControlBox      =   0   'False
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
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1500
   ScaleWidth      =   2400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin VB.Timer WatchTimer
      Enabled         =   0   'False
      Interval        =   100
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "frmMenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'A popup menu in the program's own look (Windows' popup menus cannot be given the dark colors without
'drawing every item anyway). Use: MenuClear, MenuAdd / MenuAddSeparator, MenuShow. The menu opens at the
'cursor and raises Chosen(Id) when the user picks an item; nothing is raised when it is closed without a
'choice (Escape, a click elsewhere, another program coming to the front).
'
'While the menu is open it holds the mouse capture. A click outside closes it and is then passed on to
'the window under the cursor, as with a Windows menu, except to the window set with KeepClickFrom.
'Keys: Up, Down, Enter, Escape.

Public Event Chosen(ByVal Id As Long)

Private Const SM_XVIRTUALSCREEN As Long = 76
Private Const SM_YVIRTUALSCREEN As Long = 77
Private Const SM_CXVIRTUALSCREEN As Long = 78
Private Const SM_CYVIRTUALSCREEN As Long = 79

Private Const ITEM_HEIGHT_PX As Long = 22
Private Const SEPARATOR_HEIGHT_PX As Long = 7
Private Const TEXT_LEFT_PX As Long = 24   'Room for the mark of the current item.
Private Const TEXT_RIGHT_PX As Long = 16
Private Const MIN_WIDTH_PX As Long = 120
Private Const EDGE_PX As Long = 3

Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Sub mouse_event Lib "user32" (ByVal dwFlags As Long, ByVal dx As Long, ByVal dy As Long, ByVal cButtons As Long, ByVal dwExtraInfo As Long)

Private Const MOUSEEVENTF_LEFTDOWN As Long = &H2&

Private Type MENU_ITEM
  Text As String
  Id As Long
  Checked As Boolean
  Separator As Boolean
  Top As Long       'Twips, set by MenuShow.
  Height As Long
End Type

Dim Items() As MENU_ITEM
Dim ItemCount As Long
Dim HotItem As Long     'Highlighted item (1-based), 0 = none.
Dim IsOpen As Boolean
Dim KeepClickFromWnd As Long  'A click on this window only closes the menu (see Form_MouseDown).

Friend Sub MenuClear()
  ItemCount = 0
  HotItem = 0
End Sub

'A click outside the menu is passed on to the window under the cursor, except to this one (0 = none).
Friend Property Let KeepClickFrom(ByVal hWnd As Long)
  KeepClickFromWnd = hWnd
End Property

Friend Sub MenuAdd(Text As String, ByVal Id As Long, Optional ByVal Checked As Boolean = False)
  AddItem Text, Id, Checked, False
End Sub

Friend Sub MenuAddSeparator()
  AddItem "", 0, False, True
End Sub

Private Sub AddItem(Text As String, ByVal Id As Long, ByVal Checked As Boolean, ByVal Separator As Boolean)
  ItemCount = (ItemCount + 1)
  If ItemCount = 1 Then
    ReDim Items(1 To 8) As MENU_ITEM
  ElseIf ItemCount > UBound(Items) Then
    ReDim Preserve Items(1 To (UBound(Items) * 2)) As MENU_ITEM
  End If
  Items(ItemCount).Text = Text
  Items(ItemCount).Id = Id
  Items(ItemCount).Checked = Checked
  Items(ItemCount).Separator = Separator
End Sub

'Opens the menu at the cursor, inside the screen, in front of OwnerForm.
Friend Sub MenuShow(OwnerForm As Form)
  Dim px As Long, py As Long, i As Long, w As Long, h As Long, tw As Long
  Dim p As POINTAPI, X As Long, Y As Long, sx As Long, sy As Long, sw As Long, sh As Long
  If ItemCount = 0 Then Exit Sub
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  w = (MIN_WIDTH_PX * px)
  h = (EDGE_PX * py)
  For i = 1 To ItemCount
    Items(i).Top = h
    If Items(i).Separator = True Then
      Items(i).Height = (SEPARATOR_HEIGHT_PX * py)
    Else
      Items(i).Height = (ITEM_HEIGHT_PX * py)
      tw = (Me.TextWidth(Items(i).Text) + ((TEXT_LEFT_PX + TEXT_RIGHT_PX) * px))
      If tw > w Then w = tw
    End If
    h = (h + Items(i).Height)
  Next
  h = (h + (EDGE_PX * py))
  Call GetCursorPos(p)
  X = (p.X * px)
  Y = (p.Y * py)
  sx = (GetSystemMetrics(SM_XVIRTUALSCREEN) * px)
  sy = (GetSystemMetrics(SM_YVIRTUALSCREEN) * py)
  sw = (GetSystemMetrics(SM_CXVIRTUALSCREEN) * px)
  sh = (GetSystemMetrics(SM_CYVIRTUALSCREEN) * py)
  If (sw > 0) And (sh > 0) Then
    If (X + w) > (sx + sw) Then X = ((sx + sw) - w)
    If (Y + h) > (sy + sh) Then Y = ((sy + sh) - h)
    If X < sx Then X = sx
    If Y < sy Then Y = sy
  End If
  HotItem = 0
  IsOpen = True
  Me.Move X, Y, w, h
  DrawMenu
  Me.Show vbModeless, OwnerForm
  WindowOnTop Me.hWnd, True
  Call SetForegroundWindow(Me.hWnd)
  On Error Resume Next
  Me.SetFocus
  On Error GoTo 0
  Call SetCapture(Me.hWnd)
  WatchTimer.Enabled = True
End Sub

'Closes the menu. Id <> 0: the user chose that item.
Private Sub CloseMenu(ByVal Id As Long)
  If IsOpen = False Then Exit Sub
  IsOpen = False
  WatchTimer.Enabled = False
  Call ReleaseCapture
  Me.Hide
  If Id <> 0 Then RaiseEvent Chosen(Id)
End Sub

Private Sub DrawMenu()
  Dim px As Long, py As Long, i As Long, w As Long, h As Long, Y As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  w = Me.ScaleWidth
  h = Me.ScaleHeight
  Me.Cls
  Me.Line (0, 0)-((w - px), (h - py)), COLOR_OUTLINE_LIGHT, B
  For i = 1 To ItemCount
    If Items(i).Separator = True Then
      Y = (Items(i).Top + ((Items(i).Height \ py) \ 2) * py)
      Me.Line ((px * 6), Y)-((w - (px * 6)), Y), COLOR_OUTLINE_LIGHT
    Else
      If i = HotItem Then
        Me.Line ((px * 2), Items(i).Top)-((w - (px * 3)), ((Items(i).Top + Items(i).Height) - py)), COLOR_BUTTON_HOVER, BF
        Me.ForeColor = COLOR_TEXT_HOVER
      Else
        Me.ForeColor = COLOR_TEXT
      End If
      If Items(i).Checked = True Then
        Y = (Items(i).Top + ((Items(i).Height - (py * 8)) \ 2))
        Me.Line ((px * 9), Y)-((px * 16), (Y + (py * 7))), COLOR_GREEN, BF
      End If
      Me.CurrentX = (TEXT_LEFT_PX * px)
      Me.CurrentY = (Items(i).Top + ((Items(i).Height - Me.TextHeight(Items(i).Text)) \ 2))
      Me.Print Items(i).Text
    End If
  Next
End Sub

'Item (1-based) at a point in twips; 0 = none, a separator, or outside the menu.
Private Function ItemAt(ByVal X As Single, ByVal Y As Single) As Long
  Dim i As Long
  If (X < 0) Or (X >= Me.ScaleWidth) Or (Y < 0) Or (Y >= Me.ScaleHeight) Then Exit Function
  For i = 1 To ItemCount
    If (Y >= Items(i).Top) And (Y < (Items(i).Top + Items(i).Height)) Then
      If Items(i).Separator = False Then ItemAt = i
      Exit Function
    End If
  Next
End Function

Private Function IsInside(ByVal X As Single, ByVal Y As Single) As Boolean
  IsInside = ((X >= 0) And (X < Me.ScaleWidth) And (Y >= 0) And (Y < Me.ScaleHeight))
End Function

Private Sub SetHot(ByVal NewHot As Long)
  If NewHot = HotItem Then Exit Sub
  HotItem = NewHot
  DrawMenu
End Sub

'Moves the highlight to the next (Direction 1) or previous (-1) item that can be chosen, wrapping around.
Private Sub MoveHot(ByVal Direction As Long)
  Dim i As Long, n As Long
  If ItemCount = 0 Then Exit Sub
  i = HotItem
  If (i = 0) And (Direction < 0) Then i = (ItemCount + 1)
  For n = 1 To ItemCount
    i = (i + Direction)
    If i > ItemCount Then i = 1
    If i < 1 Then i = ItemCount
    If Items(i).Separator = False Then
      SetHot i
      Exit Sub
    End If
  Next
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If IsOpen = False Then Exit Sub
  Select Case KeyCode
    Case vbKeyEscape
      CloseMenu 0
    Case vbKeyDown
      MoveHot 1
    Case vbKeyUp
      MoveHot -1
    Case vbKeyReturn, vbKeySpace
      If HotItem > 0 Then CloseMenu Items(HotItem).Id
  End Select
  KeyCode = 0
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
  Dim p As POINTAPI, hUnder As Long
  If IsOpen = False Then Exit Sub
  If IsInside(X, Y) = True Then Exit Sub
  'A click outside closes the menu. The menu held the mouse, so the window under the cursor has not
  'seen the click: it is sent on (the button is still down, the user's release completes it), so that
  'for example the main window's close button works with one click. Only the window named in
  'KeepClickFrom does not get it: there the click would do something the user did not ask for.
  CloseMenu 0
  If Button <> vbLeftButton Then Exit Sub
  Call GetCursorPos(p)
  hUnder = WindowFromPoint(p.X, p.Y)
  If (hUnder <> 0) And (hUnder <> KeepClickFromWnd) Then Call mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If IsOpen = False Then Exit Sub
  SetHot ItemAt(X, Y)
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  Dim i As Long
  If IsOpen = False Then Exit Sub
  i = ItemAt(X, Y)
  If i > 0 Then
    CloseMenu Items(i).Id
  Else
    Call SetCapture(Me.hWnd)  'VB let go of the capture with the button; the menu is still open.
  End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  WatchTimer.Enabled = False
  IsOpen = False
End Sub

'Another window came to the front (Alt+Tab, a click on the taskbar, a message box): close the menu.
Private Sub WatchTimer_Timer()
  If IsOpen = False Then
    WatchTimer.Enabled = False
  ElseIf GetForegroundWindow() <> Me.hWnd Then
    CloseMenu 0
  End If
End Sub
