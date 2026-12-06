VERSION 5.00
Begin VB.UserControl CoreView
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   3600
   ScaleWidth      =   4800
End
Attribute VB_Name = "CoreView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'The CPU panel (WORKPLAN T1.2), after CPU-Stress's CPUView: a tile per physical core with a graph per
'logical processor in it, and a graph of the total below. The layout picks the column count that gives
'the largest graphs (each about twice as tall as wide). The data come from modSensors; the form calls
'Redraw after each sample. Packages are not drawn separately (CPUView frames them).

Private Const CORE_GAP_PX As Long = 6     'between core tiles
Private Const CORE_PAD_PX As Long = 3     'from a core tile's edge to its graphs
Private Const BAR_GAP_PX As Long = 2      'between the graphs of one core
Private Const LINE_GAP_PX As Long = 2
Private Const SECTION_GAP_PX As Long = 6
Private Const TOTAL_MIN_PX As Long = 30   'the total graph's smallest height
Private Const BORDER_PX As Long = 2
Private Const CAPTION_GAP_PX As Long = 8

Private Type PX_RECT
  Left As Long          'pixels, all inclusive
  Top As Long
  Right As Long
  Bottom As Long
End Type

Dim m_Buf As DRAW_BUFFER
Dim m_TitleFont As StdFont
Dim m_CaptionFont As StdFont
Dim m_ValueFont As StdFont
Dim m_Bars(0 To (MAX_CPUS - 1)) As PX_RECT   'per logical processor
Dim m_Tiles() As PX_RECT                      'per core, 1-based
Dim m_Total As PX_RECT
Dim m_TotalCaptionTop As Long
Dim m_NameTop As Long
Dim m_LayoutW As Long                         'the size the layout was made for (twips)
Dim m_LayoutH As Long

Public Event RightClick()

'Draws the whole panel and copies it to the screen.
Public Sub Redraw()
  Dim i As Long, c As Long, px As Long, py As Long, xL As Long, xR As Long, vW As Long, s As String
  If DrawEnsure(m_Buf, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) = False Then Exit Sub
  EnsureFonts
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  DrawClear m_Buf, COLOR_BACKGROUND
  m_NameTop = (DrawPanelFrame(m_Buf, UserControl.ScaleWidth, UserControl.ScaleHeight, "CPU", m_TitleFont) \ py)
  If (m_LayoutW <> UserControl.ScaleWidth Or m_LayoutH <> UserControl.ScaleHeight) Then Layout
  xL = (BORDER_PX + PANEL_PAD_PX - 2)
  xR = ((UserControl.ScaleWidth \ px) - (BORDER_PX + PANEL_PAD_PX - 1))
  'Name line: the processor on the left, cores and threads on the right.
  s = (CStr(CoreCount) & " cores, " & CStr(CPUCount) & " threads")
  vW = (DrawTextWidth(s, m_ValueFont) \ px)
  DrawText m_Buf, ((xR - vW) * px), (m_NameTop * py), s, m_ValueFont, COLOR_TEXT
  DrawText m_Buf, (xL * px), (m_NameTop * py), FitText(CPUName, m_CaptionFont, ((((xR - xL) - vW) - CAPTION_GAP_PX) * px)), m_CaptionFont, COLOR_TEXT
  For c = 1 To CoreCount
    With m_Tiles(c)
      If .Right > .Left Then DrawFill m_Buf, (.Left * px), (.Top * py), (.Right * px), (.Bottom * py), COLOR_CONTROLS
    End With
  Next
  For i = 0 To (CPUCount - 1)
    With m_Bars(i)
      If (.Right - .Left) >= 2 And (.Bottom - .Top) >= 2 Then DrawGraphTile m_Buf, (.Left * px), (.Top * py), (.Right * px), (.Bottom * py), (SER_CPU_FIRST + i), PercentText(CPULoad(i)), m_ValueFont
    End With
  Next
  'The total.
  If m_Total.Bottom > m_Total.Top Then
    s = PercentText(CPUTotal)
    vW = (DrawTextWidth(s, m_CaptionFont) \ px)
    DrawText m_Buf, (xL * px), (m_TotalCaptionTop * py), "Total", m_CaptionFont, COLOR_TEXT
    DrawText m_Buf, ((xR - vW) * px), (m_TotalCaptionTop * py), s, m_CaptionFont, GetLoadColor(CPUTotal)
    With m_Total
      DrawGraphTile m_Buf, (.Left * px), (.Top * py), (.Right * px), (.Bottom * py), SER_CPU_TOTAL, "", m_ValueFont
    End With
  End If
  DrawPresent m_Buf
End Sub

'The smallest sensible height (twips): name line, a row of small tiles, the total graph.
Public Function MinHeight() As Long
  Dim h As Long, lineH As Long
  EnsureFonts
  lineH = (DrawTextHeight(m_CaptionFont) \ Screen.TwipsPerPixelY)
  h = ((Screen.TwipsPerPixelY + DrawTextHeight(m_TitleFont)) \ Screen.TwipsPerPixelY) + PANEL_PAD_PX
  h = (h + lineH + SECTION_GAP_PX + 40 + SECTION_GAP_PX + lineH + LINE_GAP_PX + TOTAL_MIN_PX + PANEL_PAD_PX)
  MinHeight = (h * Screen.TwipsPerPixelY)
End Function

Private Function PercentText(ByVal Load As Single) As String
  PercentText = (CStr(Int(Load + 0.5)) & "%")
End Function

Private Sub Layout()
  Dim px As Long, py As Long, lineH As Long, xL As Long, xR As Long, gTop As Long, gBottom As Long, totalH As Long
  Dim i As Long, c As Long, k As Long, maxThreads As Long, cc As Long, rr As Long, cols As Long, rows As Long
  Dim cellW As Long, cellH As Long, bw As Long, bh As Long, score As Long, best As Long, barW As Long, barH As Long
  Dim gridW As Long, offX As Long, innerW As Long, innerH As Long, t As Long, n As Long, startX As Long
  Dim threads() As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  m_LayoutW = UserControl.ScaleWidth
  m_LayoutH = UserControl.ScaleHeight
  ReDim m_Tiles(1 To IIf(CoreCount > 0, CoreCount, 1)) As PX_RECT
  For i = 0 To (MAX_CPUS - 1)
    m_Bars(i).Left = 0: m_Bars(i).Right = 0: m_Bars(i).Top = 0: m_Bars(i).Bottom = 0
  Next
  If (CPUCount < 1 Or CoreCount < 1) Then Exit Sub
  lineH = (DrawTextHeight(m_CaptionFont) \ py)
  xL = (BORDER_PX + PANEL_PAD_PX - 2)
  xR = ((UserControl.ScaleWidth \ px) - (BORDER_PX + PANEL_PAD_PX - 1))
  gTop = (m_NameTop + lineH + SECTION_GAP_PX)
  gBottom = ((UserControl.ScaleHeight \ py) - (BORDER_PX + PANEL_PAD_PX - 1))
  'The total graph takes a quarter of the area (at least TOTAL_MIN_PX), the cores the rest.
  totalH = (((gBottom - gTop) - (lineH + LINE_GAP_PX + SECTION_GAP_PX)) \ 4)
  If totalH < TOTAL_MIN_PX Then totalH = TOTAL_MIN_PX
  m_Total.Left = xL
  m_Total.Right = xR
  m_Total.Bottom = gBottom
  m_Total.Top = ((gBottom - totalH) + 1)
  m_TotalCaptionTop = (m_Total.Top - (LINE_GAP_PX + lineH))
  gBottom = (m_TotalCaptionTop - SECTION_GAP_PX)
  'Threads per core.
  ReDim threads(1 To CoreCount) As Long
  For i = 0 To (CPUCount - 1)
    threads(CPUCore(i)) = (threads(CPUCore(i)) + 1)
  Next
  maxThreads = 1
  For c = 1 To CoreCount
    If threads(c) > maxThreads Then maxThreads = threads(c)
  Next
  k = CoreCount
  innerW = ((xR - xL) + 1)
  innerH = ((gBottom - gTop) + 1)
  If (innerW < 4 Or innerH < 4) Then Exit Sub
  best = -1
  For cc = 1 To k
    rr = ((k + cc - 1) \ cc)
    cellW = ((innerW - ((cc - 1) * CORE_GAP_PX)) \ cc)
    cellH = ((innerH - ((rr - 1) * CORE_GAP_PX)) \ rr)
    bw = ((cellW - (CORE_PAD_PX * 2) - ((maxThreads - 1) * BAR_GAP_PX)) \ maxThreads)
    bh = (cellH - (CORE_PAD_PX * 2))
    If (bw > 0 And bh > 0) Then
      score = bw
      If (bh \ 2) < score Then score = (bh \ 2)
      If score > best Then
        best = score
        cols = cc
        barW = bw
        barH = bh
      End If
    End If
  Next
  If best < 0 Then Exit Sub  'too small: only the frame, the name and the total
  cellW = ((maxThreads * barW) + ((maxThreads - 1) * BAR_GAP_PX) + (CORE_PAD_PX * 2))
  cellH = (barH + (CORE_PAD_PX * 2))
  rows = ((k + cols - 1) \ cols)
  gridW = ((cols * cellW) + ((cols - 1) * CORE_GAP_PX))
  offX = ((innerW - gridW) \ 2)
  If offX < 0 Then offX = 0
  For c = 1 To k
    With m_Tiles(c)
      .Left = (xL + offX + (((c - 1) Mod cols) * (cellW + CORE_GAP_PX)))
      .Top = (gTop + (((c - 1) \ cols) * (cellH + CORE_GAP_PX)))
      .Right = ((.Left + cellW) - 1)
      .Bottom = ((.Top + cellH) - 1)
      n = threads(c)
      startX = (.Left + CORE_PAD_PX + (((maxThreads - n) * (barW + BAR_GAP_PX)) \ 2))  'cores with fewer threads centered
      t = 0
      For i = 0 To (CPUCount - 1)
        If CPUCore(i) = c Then
          m_Bars(i).Left = (startX + (t * (barW + BAR_GAP_PX)))
          m_Bars(i).Top = (.Top + CORE_PAD_PX)
          m_Bars(i).Right = ((m_Bars(i).Left + barW) - 1)
          m_Bars(i).Bottom = ((m_Bars(i).Top + barH) - 1)
          t = (t + 1)
        End If
      Next
    End With
  Next
End Sub

Private Sub EnsureFonts()
  If m_TitleFont Is Nothing Then Set m_TitleFont = NewFont(FONT_MAIN, FONTSIZE_MAIN, True)
  If m_CaptionFont Is Nothing Then Set m_CaptionFont = NewFont(FONT_SECONDARY, FONTSIZE_SECONDARY, True)
  If m_ValueFont Is Nothing Then Set m_ValueFont = NewFont(FONT_SECONDARY, FONTSIZE_SECONDARY, False)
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
  m_LayoutW = 0
  Redraw
End Sub

Private Sub UserControl_Terminate()
  DrawFree m_Buf
End Sub
