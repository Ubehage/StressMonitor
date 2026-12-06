VERSION 5.00
Begin VB.UserControl InfoPanel
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   3600
   ScaleWidth      =   4800
End
Attribute VB_Name = "InfoPanel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'A titled panel of rows (WORKPLAN T1.2): memory, disks, network, GPU and system are each one InfoPanel.
'A row has a caption on the left and a value on the right, and under them either a graph tile (the history
'of a modSensors series), a bar, or nothing (a text row). Graph rows share the height that is left.
'The form sets the rows (ClearRows, AddRow, SetRow) and calls Redraw after each sample.

Public Enum InfoRowKind
  irText = 0
  irBar = 1
  irGraph = 2
End Enum

Private Const LINE_GAP_PX As Long = 2     'between the caption line and its bar or graph
Private Const ROW_GAP_PX As Long = 6      'between rows
Private Const BAR_HEIGHT_PX As Long = 15
Private Const GRAPH_MIN_PX As Long = 24
Private Const BORDER_PX As Long = 2       'the frame's two lines
Private Const CAPTION_GAP_PX As Long = 8  'at least between caption and value

Private Type INFO_ROW
  Kind As InfoRowKind
  Caption As String
  Value As String
  ValueColor As Long
  Series As Long        'irGraph: the modSensors series
  GraphText As String   'irGraph: the value inside the tile ("45%")
  BytesPerPercent As Double  'irGraph: > 0 scales the graph in bytes/s (DrawGraphTile, SetRowScale)
  Fraction As Single    'irBar: 0-1
  Top As Long           'pixels, set by the layout
  Height As Long        'pixels: the bar's or graph's height (0 for a text row)
End Type

Dim m_Title As String
Dim m_Rows() As INFO_ROW
Dim m_RowCount As Long
Dim m_Buf As DRAW_BUFFER
Dim m_TitleFont As StdFont
Dim m_CaptionFont As StdFont   'Consolas 9 bold
Dim m_ValueFont As StdFont     'Consolas 9 regular
Dim m_ScaleFont As StdFont     'Consolas 7 regular, grey: a graph's top (owner, 2026-12-07)

Public Event RightClick()

Public Property Get Title() As String
  Title = m_Title
End Property
Public Property Let Title(New_Title As String)
  m_Title = New_Title
End Property

Public Property Get RowCount() As Long
  RowCount = m_RowCount
End Property

Public Sub ClearRows()
  m_RowCount = 0
End Sub

'Adds a row and returns its index (1-based).
Public Function AddRow(ByVal Kind As InfoRowKind, Caption As String, Optional ByVal Series As Long = 0) As Long
  m_RowCount = (m_RowCount + 1)
  If m_RowCount = 1 Then
    ReDim m_Rows(1 To 8) As INFO_ROW
  ElseIf m_RowCount > UBound(m_Rows) Then
    ReDim Preserve m_Rows(1 To (UBound(m_Rows) * 2)) As INFO_ROW
  End If
  With m_Rows(m_RowCount)
    .Kind = Kind
    .Caption = Caption
    .Value = ""
    .ValueColor = COLOR_TEXT
    .Series = Series
    .GraphText = ""
    .BytesPerPercent = 0
    .Fraction = 0
  End With
  AddRow = m_RowCount
End Function

'A graph row whose series is a % of a link speed: BytesPerPercent bytes/s are 1 %. The graph's top then
'follows its highest value in view in rate steps, shown in the corner (modGraph.DrawGraphTile). 0 = 0-100 %.
Public Sub SetRowScale(ByVal Index As Long, ByVal BytesPerPercent As Double)
  If (Index < 1 Or Index > m_RowCount) Then Exit Sub
  m_Rows(Index).BytesPerPercent = BytesPerPercent
End Sub

'Sets a row's texts. Fraction (bars) also gives the value its load color; GraphText is shown in a graph.
Public Sub SetRow(ByVal Index As Long, Caption As String, Value As String, Optional ByVal Fraction As Single = -1, Optional GraphText As String = "")
  If (Index < 1 Or Index > m_RowCount) Then Exit Sub
  With m_Rows(Index)
    .Caption = Caption
    .Value = Value
    .GraphText = GraphText
    If Fraction >= 0 Then
      .Fraction = Fraction
      .ValueColor = GetLoadColor(Fraction * 100)
    End If
  End With
End Sub

'The height (twips) the panel needs with every graph at its smallest. The form's layout uses it.
Public Function MinHeight() As Long
  Dim i As Long, h As Long, lineH As Long
  EnsureFonts
  lineH = (DrawTextHeight(m_CaptionFont) \ Screen.TwipsPerPixelY)
  h = ((Screen.TwipsPerPixelY + DrawTextHeight(m_TitleFont)) \ Screen.TwipsPerPixelY) + PANEL_PAD_PX + PANEL_PAD_PX
  For i = 1 To m_RowCount
    h = (h + lineH + RowExtra(m_Rows(i).Kind, GRAPH_MIN_PX))
    If i < m_RowCount Then h = (h + ROW_GAP_PX)
  Next
  MinHeight = (h * Screen.TwipsPerPixelY)
End Function

Public Function GraphCount() As Long
  Dim i As Long
  For i = 1 To m_RowCount
    If m_Rows(i).Kind = irGraph Then GraphCount = (GraphCount + 1)
  Next
End Function

'Draws the whole panel and copies it to the screen.
Public Sub Redraw()
  Dim i As Long, px As Long, py As Long, xL As Long, xR As Long, y As Long, lineH As Long, vW As Long
  Dim sCaption As String
  If DrawEnsure(m_Buf, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) = False Then Exit Sub
  EnsureFonts
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  DrawClear m_Buf, COLOR_BACKGROUND
  y = (DrawPanelFrame(m_Buf, UserControl.ScaleWidth, UserControl.ScaleHeight, m_Title, m_TitleFont) \ py)
  Layout y
  xL = (BORDER_PX + PANEL_PAD_PX - 2)
  xR = ((UserControl.ScaleWidth \ px) - (BORDER_PX + PANEL_PAD_PX - 1))
  lineH = (DrawTextHeight(m_CaptionFont) \ py)
  For i = 1 To m_RowCount
    With m_Rows(i)
      If ((.Top + lineH) * py) > UserControl.ScaleHeight Then Exit For
      vW = (DrawTextWidth(.Value, m_ValueFont) \ px)
      If Len(.Value) > 0 Then DrawText m_Buf, ((xR - vW) * px), (.Top * py), .Value, m_ValueFont, .ValueColor
      sCaption = FitText(.Caption, m_CaptionFont, (((xR - xL) - vW) - CAPTION_GAP_PX) * px)
      DrawText m_Buf, (xL * px), (.Top * py), sCaption, m_CaptionFont, COLOR_TEXT
      Select Case .Kind
        Case irBar
          DrawBar m_Buf, (xL * px), ((.Top + lineH + LINE_GAP_PX) * py), (xR * px), ((.Top + lineH + LINE_GAP_PX + .Height - 1) * py), .Fraction
        Case irGraph
          If .Height >= 3 Then DrawGraphTile m_Buf, (xL * px), ((.Top + lineH + LINE_GAP_PX) * py), (xR * px), ((.Top + lineH + LINE_GAP_PX + .Height - 1) * py), .Series, .GraphText, m_ValueFont, .BytesPerPercent, m_ScaleFont
      End Select
    End With
  Next
  DrawPresent m_Buf
End Sub

'Positions of the rows (pixels), from the top of the content area. Graphs share what is left over.
Private Sub Layout(ByVal ContentTop As Long)
  Dim i As Long, lineH As Long, fixed As Long, nGraphs As Long, graphH As Long, extraPx As Long, y As Long, total As Long
  lineH = (DrawTextHeight(m_CaptionFont) \ Screen.TwipsPerPixelY)
  total = ((UserControl.ScaleHeight \ Screen.TwipsPerPixelY) - (ContentTop + PANEL_PAD_PX))
  For i = 1 To m_RowCount
    fixed = (fixed + lineH + RowExtra(m_Rows(i).Kind, 0))
    If i < m_RowCount Then fixed = (fixed + ROW_GAP_PX)
    If m_Rows(i).Kind = irGraph Then nGraphs = (nGraphs + 1)
  Next
  If nGraphs > 0 Then
    graphH = ((total - fixed) \ nGraphs)
    If graphH < GRAPH_MIN_PX Then graphH = GRAPH_MIN_PX
    extraPx = ((total - fixed) - (graphH * nGraphs))  'the pixels left by the division go to the last graph
    If extraPx < 0 Then extraPx = 0
  End If
  y = ContentTop
  For i = 1 To m_RowCount
    With m_Rows(i)
      .Top = y
      Select Case .Kind
        Case irText
          .Height = 0
        Case irBar
          .Height = BAR_HEIGHT_PX
        Case irGraph
          .Height = graphH
          nGraphs = (nGraphs - 1)
          If nGraphs = 0 Then .Height = (.Height + extraPx)
      End Select
      y = (y + lineH + RowExtra(.Kind, .Height) + ROW_GAP_PX)
    End With
  Next
End Sub

'Pixels a row needs below its caption line.
Private Function RowExtra(ByVal Kind As InfoRowKind, ByVal GraphHeight As Long) As Long
  Select Case Kind
    Case irBar
      RowExtra = (LINE_GAP_PX + BAR_HEIGHT_PX)
    Case irGraph
      RowExtra = (LINE_GAP_PX + GraphHeight)
  End Select
End Function

Private Sub EnsureFonts()
  If m_TitleFont Is Nothing Then Set m_TitleFont = NewFont(FONT_MAIN, FONTSIZE_MAIN, True)
  If m_CaptionFont Is Nothing Then Set m_CaptionFont = NewFont(FONT_SECONDARY, FONTSIZE_SECONDARY, True)
  If m_ValueFont Is Nothing Then Set m_ValueFont = NewFont(FONT_SECONDARY, FONTSIZE_SECONDARY, False)
  If m_ScaleFont Is Nothing Then Set m_ScaleFont = NewFont(FONT_SECONDARY, 7, False)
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
