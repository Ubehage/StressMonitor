Attribute VB_Name = "modMouse"
Option Explicit

'Central mouse handling for user controls. Self-contained: needs only IMouseClient.cls, no other module.
'
'A control implements IMouseClient and calls MouseRegister(UserControl.hWnd, Me) once it has a window
'and runs in user mode, and MouseUnregister(UserControl.hWnd) from UserControl_Terminate. MouseRegister
'returns False in the VB6 IDE (subclassing there crashes the IDE when code stops) and for windows that
'cannot be subclassed; the control then keeps its own mouse code.
'
'The module subclasses each registered window and turns its mouse messages into IMouseClient calls (see
'IMouseClient.cls for the rules). The "visible area" is where WindowFromPoint returns the control (or one
'of its child windows): a window lying over the control hides it. Leaving is detected by WM_MOUSEMOVE,
'WM_MOUSELEAVE, lost capture, hiding or disabling, and by a safety timer that re-checks every
'SAFETY_INTERVAL ms while any control is hovered or pressed, so MouseExit is reported even if a message
'is lost. Clients are kept as weak references (ObjPtr), so a control must unregister before it dies;
'WM_DESTROY unhooks as a safety measure.

Private Const SAFETY_INTERVAL As Long = 60

Private Const GWL_WNDPROC As Long = -4
Private Const WM_DESTROY As Long = &H2
Private Const WM_ENABLE As Long = &HA
Private Const WM_SHOWWINDOW As Long = &H18
Private Const WM_CANCELMODE As Long = &H1F
Private Const WM_NCDESTROY As Long = &H82
Private Const WM_MOUSEMOVE As Long = &H200
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202
Private Const WM_LBUTTONDBLCLK As Long = &H203
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_RBUTTONUP As Long = &H205
Private Const WM_RBUTTONDBLCLK As Long = &H206
Private Const WM_CAPTURECHANGED As Long = &H215
Private Const WM_MOUSELEAVE As Long = &H2A3
Private Const TME_LEAVE As Long = &H2

Private Type MM_POINT
  X As Long
  Y As Long
End Type

Private Type MM_TRACKMOUSEEVENT
  cbSize As Long
  dwFlags As Long
  hwndTrack As Long
  dwHoverTime As Long
End Type

Private Type MOUSE_ENTRY
  hWnd As Long        '0 = free slot.
  OldProc As Long
  Client As Long      'ObjPtr of the IMouseClient (weak reference); 0 after unregistering.
  Zombie As Boolean   'Unregistered, but another subclass sits on top of ours: only forward messages.
  Hovering As Boolean
  LeftDown As Boolean
  RightDown As Boolean
End Type

Private Enum ClientCall
  mmcEnter = 1
  mmcExit = 2
  mmcMove = 3
  mmcDown = 4
  mmcUp = 5
  mmcClick = 6
End Enum

Private Declare Function MM_SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function MM_GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Private Declare Function MM_CallWindowProc Lib "user32" Alias "CallWindowProcA" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function MM_DefWindowProc Lib "user32" Alias "DefWindowProcA" (ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function MM_IsWindow Lib "user32" Alias "IsWindow" (ByVal hWnd As Long) As Long
Private Declare Function MM_IsChild Lib "user32" Alias "IsChild" (ByVal hWndParent As Long, ByVal hWnd As Long) As Long
Private Declare Function MM_GetCursorPos Lib "user32" Alias "GetCursorPos" (lpPoint As MM_POINT) As Long
Private Declare Function MM_WindowFromPoint Lib "user32" Alias "WindowFromPoint" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function MM_ScreenToClient Lib "user32" Alias "ScreenToClient" (ByVal hWnd As Long, lpPoint As MM_POINT) As Long
Private Declare Function MM_ClientToScreen Lib "user32" Alias "ClientToScreen" (ByVal hWnd As Long, lpPoint As MM_POINT) As Long
Private Declare Function MM_SetCapture Lib "user32" Alias "SetCapture" (ByVal hWnd As Long) As Long
Private Declare Function MM_GetCapture Lib "user32" Alias "GetCapture" () As Long
Private Declare Function MM_ReleaseCapture Lib "user32" Alias "ReleaseCapture" () As Long
Private Declare Function MM_TrackMouseEvent Lib "user32" Alias "TrackMouseEvent" (lpEventTrack As MM_TRACKMOUSEEVENT) As Long
Private Declare Function MM_SetTimer Lib "user32" Alias "SetTimer" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function MM_KillTimer Lib "user32" Alias "KillTimer" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private Declare Function MM_GetWindowThreadProcessId Lib "user32" Alias "GetWindowThreadProcessId" (ByVal hWnd As Long, lpdwProcessId As Long) As Long
Private Declare Function MM_GetCurrentProcessId Lib "kernel32" Alias "GetCurrentProcessId" () As Long
Private Declare Sub MM_CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

'Never hold a With block on m_Entries() across a client call: a client may register another control
'during the call, and ReDim Preserve fails on a locked array.
Dim m_Entries() As MOUSE_ENTRY
Dim m_Count As Long           'Allocated slots.
Dim m_TimerID As Long
Dim m_OwnRelease As Long      'hWnd whose WM_CAPTURECHANGED is expected (own or VB's release), not a loss.

'--- Public interface ---

Public Function MouseRegister(ByVal hWnd As Long, ByVal Client As IMouseClient) As Boolean
  Dim i As Long, pid As Long, OldProc As Long
  If IsInIDE() = True Then Exit Function
  If (hWnd = 0 Or (Client Is Nothing)) Then Exit Function
  If MM_IsWindow(hWnd) = 0 Then Exit Function
  Call MM_GetWindowThreadProcessId(hWnd, pid)
  If pid <> MM_GetCurrentProcessId() Then Exit Function
  i = FindEntry(hWnd)
  If i >= 0 Then 'Already hooked (registered again, or a zombie coming back).
    m_Entries(i).Client = ObjPtr(Client)
    m_Entries(i).Zombie = False
    MouseRegister = True
    Exit Function
  End If
  i = GetFreeSlot()
  m_Entries(i).hWnd = hWnd
  m_Entries(i).Client = ObjPtr(Client)
  m_Entries(i).Zombie = False
  m_Entries(i).Hovering = False
  m_Entries(i).LeftDown = False
  m_Entries(i).RightDown = False
  m_Entries(i).OldProc = 0
  OldProc = MM_SetWindowLong(hWnd, GWL_WNDPROC, AddressOf MouseWndProc)
  If OldProc = 0 Then
    m_Entries(i).hWnd = 0
    m_Entries(i).Client = 0
    Exit Function
  End If
  m_Entries(i).OldProc = OldProc
  MouseRegister = True
End Function

'Stops all calls to the control at once (no MouseExit/MouseUp is sent) and removes the subclass.
Public Sub MouseUnregister(ByVal hWnd As Long)
  Dim i As Long
  i = FindEntry(hWnd)
  If i < 0 Then Exit Sub
  m_Entries(i).Client = 0
  m_Entries(i).Hovering = False
  If (m_Entries(i).LeftDown = True Or m_Entries(i).RightDown = True) Then
    m_Entries(i).LeftDown = False
    m_Entries(i).RightDown = False
    If MM_GetCapture() = hWnd Then OwnReleaseCapture hWnd
  End If
  Unhook i
  UpdateTimer
End Sub

'--- Window procedure and timer (must be Public for AddressOf) ---

Public Function MouseWndProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
  Dim i As Long, OldProc As Long, IsUp As Boolean
  i = FindEntry(hWnd)
  If i < 0 Then 'Should not happen: we are no longer in the table but still in the chain.
    MouseWndProc = MM_DefWindowProc(hWnd, uMsg, wParam, lParam)
    Exit Function
  End If
  OldProc = m_Entries(i).OldProc
  If (uMsg = WM_DESTROY Or uMsg = WM_NCDESTROY) Then
    m_Entries(i).Client = 0
    m_Entries(i).Hovering = False
    m_Entries(i).LeftDown = False
    m_Entries(i).RightDown = False
    Unhook i
    If uMsg = WM_NCDESTROY Then RemoveEntry hWnd 'Last message: drop a zombie too.
    UpdateTimer
    MouseWndProc = MM_CallWindowProc(OldProc, hWnd, uMsg, wParam, lParam)
    Exit Function
  End If
  If m_Entries(i).Zombie = False Then
    Select Case uMsg
      Case WM_MOUSEMOVE
        OnMouseMove hWnd, lParam
      Case WM_LBUTTONDOWN, WM_LBUTTONDBLCLK
        OnButtonDown hWnd, mcbLeft, lParam
      Case WM_RBUTTONDOWN, WM_RBUTTONDBLCLK
        OnButtonDown hWnd, mcbRight, lParam
      Case WM_LBUTTONUP
        OnButtonUp hWnd, mcbLeft, lParam
        IsUp = True
      Case WM_RBUTTONUP
        OnButtonUp hWnd, mcbRight, lParam
        IsUp = True
      Case WM_MOUSELEAVE
        OnMouseLeave hWnd
      Case WM_CAPTURECHANGED
        If (lParam <> hWnd And m_OwnRelease <> hWnd) Then CancelButtons hWnd
      Case WM_CANCELMODE
        CancelButtons hWnd
      Case WM_ENABLE, WM_SHOWWINDOW
        If wParam = 0 Then CancelAll hWnd
    End Select
    If MM_IsWindow(hWnd) = 0 Then Exit Function 'A client call destroyed the window.
  End If
  If IsUp = True Then
    'VB releases the capture on a button-up; that is not a lost capture. If the other button is still
    'held, take the capture back.
    m_OwnRelease = hWnd
    MouseWndProc = MM_CallWindowProc(OldProc, hWnd, uMsg, wParam, lParam)
    m_OwnRelease = 0
    i = FindEntry(hWnd)
    If i >= 0 Then
      If (m_Entries(i).LeftDown = True Or m_Entries(i).RightDown = True) Then
        If MM_GetCapture() <> hWnd Then Call MM_SetCapture(hWnd)
      End If
    End If
  Else
    MouseWndProc = MM_CallWindowProc(OldProc, hWnd, uMsg, wParam, lParam)
  End If
End Function

Public Sub MouseTimerProc(ByVal hWnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
  Dim i As Long, h As Long
  i = 0
  Do While i < m_Count 'm_Count can grow during client calls; read it every time.
    h = m_Entries(i).hWnd
    If h <> 0 Then
      If MM_IsWindow(h) = 0 Then
        RemoveEntry h
      ElseIf m_Entries(i).Zombie = False Then
        If (m_Entries(i).LeftDown = True Or m_Entries(i).RightDown = True) Then
          If MM_GetCapture() <> h Then CancelButtons h 'Capture lost without a message.
        ElseIf m_Entries(i).Hovering = True Then
          CheckHoverNow h
        End If
      End If
    End If
    i = (i + 1)
  Loop
  UpdateTimer
End Sub

'--- Message handlers ---

Private Sub OnMouseMove(ByVal hWnd As Long, ByVal lParam As Long)
  Dim i As Long, X As Long, Y As Long
  X = LoWordSigned(lParam)
  Y = HiWordSigned(lParam)
  i = FindEntry(hWnd)
  If IsVisibleAtClient(hWnd, X, Y) = True Then
    If m_Entries(i).Hovering = False Then
      m_Entries(i).Hovering = True
      StartLeaveTracking hWnd
      UpdateTimer
      CallClient hWnd, mmcEnter
      i = FindEntry(hWnd)
      If i < 0 Then Exit Sub
      If m_Entries(i).Hovering = False Then Exit Sub
    End If
    CallClient hWnd, mmcMove, 0, X, Y
  ElseIf m_Entries(i).Hovering = True Then
    m_Entries(i).Hovering = False
    UpdateTimer
    CallClient hWnd, mmcExit
  End If
End Sub

Private Sub OnButtonDown(ByVal hWnd As Long, ByVal MouseButton As MouseClientButton, ByVal lParam As Long)
  Dim i As Long, X As Long, Y As Long
  X = LoWordSigned(lParam)
  Y = HiWordSigned(lParam)
  i = FindEntry(hWnd)
  If MouseButton = mcbLeft Then
    If m_Entries(i).LeftDown = True Then Exit Sub
    m_Entries(i).LeftDown = True
  Else
    If m_Entries(i).RightDown = True Then Exit Sub
    m_Entries(i).RightDown = True
  End If
  If MM_GetCapture() <> hWnd Then Call MM_SetCapture(hWnd)
  UpdateTimer
  If (m_Entries(i).Hovering = False And IsVisibleAtClient(hWnd, X, Y) = True) Then
    m_Entries(i).Hovering = True
    StartLeaveTracking hWnd
    CallClient hWnd, mmcEnter
    i = FindEntry(hWnd)
    If i < 0 Then Exit Sub
    If IsButtonDown(i, MouseButton) = False Then Exit Sub
  End If
  CallClient hWnd, mmcDown, MouseButton, X, Y
End Sub

Private Sub OnButtonUp(ByVal hWnd As Long, ByVal MouseButton As MouseClientButton, ByVal lParam As Long)
  Dim i As Long, X As Long, Y As Long, Inside As Boolean
  X = LoWordSigned(lParam)
  Y = HiWordSigned(lParam)
  i = FindEntry(hWnd)
  If IsButtonDown(i, MouseButton) = False Then Exit Sub 'MouseUp only after our MouseDown.
  If MouseButton = mcbLeft Then
    m_Entries(i).LeftDown = False
  Else
    m_Entries(i).RightDown = False
  End If
  If (m_Entries(i).LeftDown = False And m_Entries(i).RightDown = False) Then
    If MM_GetCapture() = hWnd Then OwnReleaseCapture hWnd
  End If
  Inside = IsVisibleAtClient(hWnd, X, Y)
  CallClient hWnd, mmcUp, MouseButton, X, Y
  If (MouseButton = mcbLeft And Inside = True) Then CallClient hWnd, mmcClick
  i = FindEntry(hWnd)
  If i < 0 Then Exit Sub
  If (m_Entries(i).LeftDown = False And m_Entries(i).RightDown = False) Then CheckHoverNow hWnd
  UpdateTimer
End Sub

Private Sub OnMouseLeave(ByVal hWnd As Long)
  Dim i As Long
  i = FindEntry(hWnd)
  If (m_Entries(i).LeftDown = True Or m_Entries(i).RightDown = True) Then Exit Sub 'Captured: moves decide.
  CheckHoverNow hWnd
End Sub

'A press that ends without a button-up message (capture taken by another window, WM_CANCELMODE, ...):
'MouseUp for each held button, no Click, then the hover state is checked.
Private Sub CancelButtons(ByVal hWnd As Long)
  Dim i As Long, p As MM_POINT, HadLeft As Boolean, HadRight As Boolean
  i = FindEntry(hWnd)
  If i < 0 Then Exit Sub
  HadLeft = m_Entries(i).LeftDown
  HadRight = m_Entries(i).RightDown
  If (HadLeft = False And HadRight = False) Then Exit Sub
  m_Entries(i).LeftDown = False
  m_Entries(i).RightDown = False
  If MM_GetCapture() = hWnd Then OwnReleaseCapture hWnd
  Call MM_GetCursorPos(p)
  Call MM_ScreenToClient(hWnd, p)
  If HadLeft = True Then CallClient hWnd, mmcUp, mcbLeft, p.X, p.Y
  If HadRight = True Then CallClient hWnd, mmcUp, mcbRight, p.X, p.Y
  CheckHoverNow hWnd
  UpdateTimer
End Sub

'Hidden or disabled: end any press and the hover.
Private Sub CancelAll(ByVal hWnd As Long)
  Dim i As Long
  CancelButtons hWnd
  i = FindEntry(hWnd)
  If i < 0 Then Exit Sub
  If m_Entries(i).Hovering = True Then
    m_Entries(i).Hovering = False
    UpdateTimer
    CallClient hWnd, mmcExit
  End If
End Sub

'Reports MouseExit if the cursor is no longer in the visible area; keeps the leave tracking armed otherwise.
Private Sub CheckHoverNow(ByVal hWnd As Long)
  Dim i As Long, p As MM_POINT
  i = FindEntry(hWnd)
  If i < 0 Then Exit Sub
  If m_Entries(i).Hovering = False Then Exit Sub
  If MM_GetCursorPos(p) <> 0 Then
    If IsVisibleAtScreen(hWnd, p.X, p.Y) = True Then
      StartLeaveTracking hWnd
      Exit Sub
    End If
  End If
  m_Entries(i).Hovering = False
  UpdateTimer
  CallClient hWnd, mmcExit
End Sub

'--- Helpers ---

Private Sub CallClient(ByVal hWnd As Long, ByVal What As ClientCall, Optional ByVal MouseButton As Long = 0, Optional ByVal X As Long = 0, Optional ByVal Y As Long = 0)
  Dim i As Long, p As Long, Weak As IMouseClient, Client As IMouseClient
  i = FindEntry(hWnd)
  If i < 0 Then Exit Sub
  If m_Entries(i).Zombie = True Then Exit Sub
  p = m_Entries(i).Client
  If p = 0 Then Exit Sub
  'Turn the weak pointer into a counted reference for the duration of the call.
  Call MM_CopyMemory(Weak, p, 4)
  Set Client = Weak
  Call MM_CopyMemory(Weak, 0&, 4)
  On Error Resume Next 'An error in a client must not escape into the window procedure.
  Select Case What
    Case mmcEnter
      Client.MouseEnter
    Case mmcExit
      Client.MouseExit
    Case mmcMove
      Client.MouseMove X, Y
    Case mmcDown
      Client.MouseDown MouseButton, X, Y
    Case mmcUp
      Client.MouseUp MouseButton, X, Y
    Case mmcClick
      Client.Click
  End Select
  On Error GoTo 0
  Set Client = Nothing
End Sub

Private Function IsVisibleAtClient(ByVal hWnd As Long, ByVal X As Long, ByVal Y As Long) As Boolean
  Dim p As MM_POINT
  p.X = X
  p.Y = Y
  Call MM_ClientToScreen(hWnd, p)
  IsVisibleAtClient = IsVisibleAtScreen(hWnd, p.X, p.Y)
End Function

Private Function IsVisibleAtScreen(ByVal hWnd As Long, ByVal X As Long, ByVal Y As Long) As Boolean
  Dim w As Long
  w = MM_WindowFromPoint(X, Y)
  If w = 0 Then Exit Function
  If w = hWnd Then
    IsVisibleAtScreen = True
  ElseIf MM_IsChild(hWnd, w) <> 0 Then
    IsVisibleAtScreen = True
  End If
End Function

Private Function IsButtonDown(ByVal i As Long, ByVal MouseButton As MouseClientButton) As Boolean
  If i < 0 Then Exit Function
  If MouseButton = mcbLeft Then
    IsButtonDown = m_Entries(i).LeftDown
  Else
    IsButtonDown = m_Entries(i).RightDown
  End If
End Function

Private Sub StartLeaveTracking(ByVal hWnd As Long)
  Dim t As MM_TRACKMOUSEEVENT
  t.cbSize = Len(t)
  t.dwFlags = TME_LEAVE
  t.hwndTrack = hWnd
  Call MM_TrackMouseEvent(t)
End Sub

Private Sub OwnReleaseCapture(ByVal hWnd As Long)
  m_OwnRelease = hWnd
  Call MM_ReleaseCapture
  m_OwnRelease = 0
End Sub

'Runs the safety timer while any control is hovered or pressed.
Private Sub UpdateTimer()
  Dim i As Long, Need As Boolean
  For i = 0 To (m_Count - 1)
    If (m_Entries(i).hWnd <> 0 And m_Entries(i).Zombie = False) Then
      If (m_Entries(i).Hovering = True Or m_Entries(i).LeftDown = True Or m_Entries(i).RightDown = True) Then
        Need = True
        Exit For
      End If
    End If
  Next
  If (Need = True And m_TimerID = 0) Then
    m_TimerID = MM_SetTimer(0, 0, SAFETY_INTERVAL, AddressOf MouseTimerProc)
  ElseIf (Need = False And m_TimerID <> 0) Then
    Call MM_KillTimer(0, m_TimerID)
    m_TimerID = 0
  End If
End Sub

'Restores the original window procedure if ours is on top; otherwise the entry becomes a zombie that
'only forwards messages until the window is destroyed.
Private Sub Unhook(ByVal i As Long)
  Dim h As Long
  h = m_Entries(i).hWnd
  If MM_IsWindow(h) = 0 Then
    RemoveEntry h
  ElseIf MM_GetWindowLong(h, GWL_WNDPROC) = GetAddress(AddressOf MouseWndProc) Then
    Call MM_SetWindowLong(h, GWL_WNDPROC, m_Entries(i).OldProc)
    RemoveEntry h
  Else
    m_Entries(i).Zombie = True
  End If
End Sub

Private Sub RemoveEntry(ByVal hWnd As Long)
  Dim i As Long
  i = FindEntry(hWnd)
  If i < 0 Then Exit Sub
  m_Entries(i).hWnd = 0
  m_Entries(i).OldProc = 0
  m_Entries(i).Client = 0
  m_Entries(i).Zombie = False
  m_Entries(i).Hovering = False
  m_Entries(i).LeftDown = False
  m_Entries(i).RightDown = False
End Sub

Private Function FindEntry(ByVal hWnd As Long) As Long
  Dim i As Long
  FindEntry = -1
  If hWnd = 0 Then Exit Function
  For i = 0 To (m_Count - 1)
    If m_Entries(i).hWnd = hWnd Then
      FindEntry = i
      Exit Function
    End If
  Next
End Function

Private Function GetFreeSlot() As Long
  Dim i As Long
  For i = 0 To (m_Count - 1)
    If m_Entries(i).hWnd = 0 Then
      GetFreeSlot = i
      Exit Function
    End If
  Next
  If m_Count = 0 Then
    ReDim m_Entries(0 To 7) As MOUSE_ENTRY
    m_Count = 8
    GetFreeSlot = 0
  Else
    ReDim Preserve m_Entries(0 To ((m_Count * 2) - 1)) As MOUSE_ENTRY
    GetFreeSlot = m_Count
    m_Count = (m_Count * 2)
  End If
End Function

Private Function LoWordSigned(ByVal Value As Long) As Long
  LoWordSigned = (Value And &HFFFF&)
  If LoWordSigned > &H7FFF& Then LoWordSigned = (LoWordSigned - &H10000)
End Function

Private Function HiWordSigned(ByVal Value As Long) As Long
  HiWordSigned = ((Value And &HFFFF0000) \ &H10000)
End Function

Private Function GetAddress(ByVal Address As Long) As Long
  GetAddress = Address
End Function

'True when running in the VB6 IDE (Debug.Assert is removed from compiled code).
Private Function IsInIDE() As Boolean
  Static Checked As Boolean, Result As Boolean
  If Checked = False Then
    Debug.Assert SetTrue(Result)
    Checked = True
  End If
  IsInIDE = Result
End Function

Private Function SetTrue(Value As Boolean) As Boolean
  Value = True
  SetTrue = True
End Function
