VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IMouseClient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'Interface for controls whose mouse handling is done by modMouse. A control writes
'"Implements IMouseClient", calls modMouse.MouseRegister(UserControl.hWnd, Me) and, if that returns True,
'reacts only to these calls. Coordinates are in pixels relative to the control's client area.
'
'Order of the calls:
' - MouseEnter, then MouseMove for every move while the cursor is in the control's visible area (the part
'   not covered by another window). MouseExit when it leaves that area, for any reason.
' - MouseDown(Button) for the left or right button pressed over the control. Exactly one MouseUp(Button)
'   follows for every MouseDown, also when the press is cancelled (for example when another window takes
'   the mouse capture); then X and Y are the cursor position at that moment.
' - Click after MouseUp(mcbLeft), only when the left button was released inside the visible area.
' - While a button is held the control keeps the mouse capture, so MouseExit and MouseEnter can follow
'   each other while the cursor is dragged out and back in.

Public Enum MouseClientButton
  mcbLeft = 1
  mcbRight = 2
End Enum

Public Sub MouseEnter()
End Sub

Public Sub MouseExit()
End Sub

Public Sub MouseMove(ByVal X As Long, ByVal Y As Long)
End Sub

Public Sub MouseDown(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
End Sub

Public Sub MouseUp(ByVal MouseButton As MouseClientButton, ByVal X As Long, ByVal Y As Long)
End Sub

Public Sub Click()
End Sub
