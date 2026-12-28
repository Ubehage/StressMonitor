VERSION 5.00
Begin VB.UserControl CompactView
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7500
   ScaleHeight     =   375
   ScaleWidth      =   7500
End
Attribute VB_Name = "CompactView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'The compact view (WORKPLAN T1.3): one line of small bars, each with a label and its value in the load
'color: CPU (total), RAM, the busiest disk, the busiest network adapter, the GPU. Items can be hidden
'(the form hides those whose panel is hidden). The data come from modSensors; the form calls Redraw.

Private Const COMPACT_ITEMS As Long = 5  'CPU, RAM, Disk, Net, GPU (ShowItem's index)

Private Const PAD_PX As Long = 5          'around the line
Private Const ITEM_GAP_PX As Long = 14    'between items
Private Const INNER_GAP_PX As Long = 5    'label - bar - value
Private Const BAR_HEIGHT_PX As Long = 15

Dim m_Buf As DRAW_BUFFER
Dim m_LabelFont As StdFont
Dim m_ValueFont As StdFont
Dim m_Show(0 To (COMPACT_ITEMS - 1)) As Boolean
Dim m_ShowSet As Boolean

Public Event RightClick()

Public Property Let ShowItem(ByVal Index As Long, ByVal Value As Boolean)
  InitShow
  If (Index < 0 Or Index >= COMPACT_ITEMS) Then Exit Property
  m_Show(Index) = Value
End Property

'The height the control needs (twips).
Public Function NeededHeight() As Long
  EnsureFonts
  NeededHeight = ((BAR_HEIGHT_PX + (PAD_PX * 2)) * Screen.TwipsPerPixelY)
End Function

Public Sub Redraw()
  Dim i As Long, n As Long, px As Long, py As Long, W As Long, H As Long, itemW As Long, x As Long
  Dim labelW As Long, valueW As Long, barL As Long, barR As Long, yBar As Long, yText As Long, v As Single, s As String
  If DrawEnsure(m_Buf, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) = False Then Exit Sub
  EnsureFonts
  InitShow
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  W = (UserControl.ScaleWidth \ px)
  H = (UserControl.ScaleHeight \ py)
  DrawClear m_Buf, COLOR_BACKGROUND
  For i = 0 To (COMPACT_ITEMS - 1)
    If IsShown(i) = True Then n = (n + 1)
  Next
  If n > 0 Then
    itemW = (((W - (PAD_PX * 2)) - ((n - 1) * ITEM_GAP_PX)) \ n)
    labelW = (DrawTextWidth("Disk", m_LabelFont) \ px)
    valueW = (DrawTextWidth("100%", m_ValueFont) \ px)
    yBar = ((H - BAR_HEIGHT_PX) \ 2)
    yText = ((H - (DrawTextHeight(m_LabelFont) \ py)) \ 2)
    x = PAD_PX
    For i = 0 To (COMPACT_ITEMS - 1)
      If IsShown(i) = True Then
        v = ItemValue(i)
        DrawText m_Buf, (x * px), (yText * py), ItemLabel(i), m_LabelFont, COLOR_TEXT
        barL = (x + labelW + INNER_GAP_PX)
        barR = (((x + itemW) - 1) - (valueW + INNER_GAP_PX))
        If barR > (barL + 4) Then DrawBar m_Buf, (barL * px), (yBar * py), (barR * px), ((yBar + BAR_HEIGHT_PX - 1) * py), (v / 100)
        s = (CStr(Int(v + 0.5)) & "%")
        DrawText m_Buf, ((((x + itemW) - 1) - (DrawTextWidth(s, m_ValueFont) \ px)) * px), (yText * py), s, m_ValueFont, GetLoadColor(v)
        x = (x + itemW + ITEM_GAP_PX)
      End If
    Next
  End If
  DrawPresent m_Buf
End Sub

'An item is drawn if the form wants it and its value exists (the GPU only with its counters).
Private Function IsShown(ByVal Index As Long) As Boolean
  IsShown = m_Show(Index)
  If Index = 4 Then IsShown = (m_Show(Index) And GPUAvailable)
End Function

Private Function ItemLabel(ByVal Index As Long) As String
  Select Case Index
    Case 0: ItemLabel = "CPU"
    Case 1: ItemLabel = "RAM"
    Case 2: ItemLabel = "Disk"
    Case 3: ItemLabel = "Net"
    Case 4: ItemLabel = "GPU"
  End Select
End Function

'The item's value, %: the busiest disk and adapter for Disk and Net.
Private Function ItemValue(ByVal Index As Long) As Single
  Dim i As Long, v As Single
  Select Case Index
    Case 0: v = CPUTotal
    Case 1: v = MemLoad
    Case 2
      For i = 1 To MAX_DISKS
        If Disks(i).Present = True Then
          If Disks(i).Active > v Then v = Disks(i).Active
        End If
      Next
    Case 3
      For i = 1 To MAX_NETS
        If Nets(i).Present = True Then
          If Nets(i).Load > v Then v = Nets(i).Load
        End If
      Next
    Case 4: v = GPULoad
  End Select
  ItemValue = v
End Function

Private Sub InitShow()
  Dim i As Long
  If m_ShowSet = True Then Exit Sub
  For i = 0 To (COMPACT_ITEMS - 1)
    m_Show(i) = True
  Next
  m_ShowSet = True
End Sub

Private Sub EnsureFonts()
  If m_LabelFont Is Nothing Then Set m_LabelFont = NewFont(FONT_SECONDARY, FONTSIZE_SECONDARY, True)
  If m_ValueFont Is Nothing Then Set m_ValueFont = NewFont(FONT_SECONDARY, FONTSIZE_SECONDARY, True)
End Sub

Private Sub UserControl_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If Button = vbRightButton Then RaiseEvent RightClick
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buf, UserControl.ScaleWidth, UserControl.ScaleHeight) = True Then
    DrawPresent m_Buf
  Else
    Redraw
  End If
End Sub

Private Sub UserControl_Resize()
  Redraw
End Sub

Private Sub UserControl_Terminate()
  DrawFree m_Buf
End Sub
