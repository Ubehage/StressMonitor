Attribute VB_Name = "modGraph"
Option Explicit

'Drawing shared by StressMonitor's views (Design.md, section 3): the panel frame with its title, the graph
'tile (CPUView's DrawCPUGraph), the bar, and the load colors. Everything draws through modDraw.
'Coordinates of the public procedures are in twips and inclusive, as modDraw's; inside they work in pixels.

Global Const PANEL_TITLE_TOP_PX As Long = 10  'the frame's top line (the title sits on it)
Global Const PANEL_PAD_PX As Long = 7         'content: from the frame's inner edge and below the title

Private Const NEWEST_PX As Long = 3           'the newest sample's column: 3 times a sample's (owner, 2026-12-06)
Private Const GRAPH_MIN_PX As Long = 12       'a narrower graph shows only the newest sample
'A network graph's top in its corner (owner, 2026-12-07: smaller and apart from the other text).
Private Const SCALE_TEXT_COLOR As Long = vbBlack
Private Const SCALE_OUTLINE_COLOR As Long = COLOR_TEXT_DISABLED

'Green below 70 %, yellow from 70 %, red from 90 % (Design.md, "Load colors").
Public Function GetLoadColor(ByVal Load As Single, Optional ByVal Hover As Boolean = False) As Long
  If Load >= 90 Then
    If Hover = True Then GetLoadColor = COLOR_RED_HOVER Else GetLoadColor = COLOR_RED
  ElseIf Load >= 70 Then
    If Hover = True Then GetLoadColor = COLOR_YELLOW_HOVER Else GetLoadColor = COLOR_YELLOW
  Else
    If Hover = True Then GetLoadColor = COLOR_GREEN_HOVER Else GetLoadColor = COLOR_GREEN
  End If
End Function

'The frame of a panel of Width x Height twips: two 1-pixel rectangles in COLOR_OUTLINE whose top is
'PANEL_TITLE_TOP_PX down, and the title on it. Returns the top of the content area (twips).
Public Function DrawPanelFrame(Buffer As DRAW_BUFFER, ByVal Width As Long, ByVal Height As Long, Title As String, TitleFont As StdFont) As Long
  Dim px As Long, py As Long, cY As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  cY = (py * PANEL_TITLE_TOP_PX)
  DrawFrame Buffer, 0, cY, (Width - px), (Height - py), COLOR_OUTLINE
  DrawFrame Buffer, px, (cY + py), (Width - (px * 2)), (Height - (py * 2)), COLOR_OUTLINE
  DrawText Buffer, (px * 10), py, Title, TitleFont, COLOR_TEXT
  DrawPanelFrame = (py + DrawTextHeight(TitleFont) + (py * PANEL_PAD_PX))
End Function

'A graph tile in (X1, Y1)-(X2, Y2): COLOR_BACKGROUND, the history of Series as an area graph (oldest left,
'newest right, one pixel column per sample, each in its load color), the newest sample in its own column
'of 3 pixels in the hover shade, 1 pixel apart, a COLOR_OUTLINE_LIGHT edge, and Text centered at the bottom with a black
'outline (only if it fits).
'BytesPerPercent > 0 (network, owner 2026-12-07): the series is a % of a link speed and this many bytes/s
'are 1 %. The top of the tile is then the highest sample in view in bytes/s, rounded up to a step of
'RateScaleTop, instead of 100 %, and that top is written in ScaleFont in the upper right corner. The
'colors still follow the sample's own %.
Public Sub DrawGraphTile(Buffer As DRAW_BUFFER, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Series As Long, Text As String, TextFont As StdFont, Optional ByVal BytesPerPercent As Double = 0, Optional ScaleFont As StdFont)
  Dim px As Long, py As Long, gL As Long, gT As Long, gB As Long, gW As Long, gH As Long, nW As Long, hW As Long
  Dim n As Long, Age As Long, lvl As Single, colH As Long, colC As Long, FullScale As Single
  Dim maxLvl As Single, topBytes As Double, sScale As String, tW As Long, tH As Long
  Dim sX As Long, sY As Long, bW As Long, bH As Long, ok As Boolean
  Dim runAge As Long, runW As Long, runH As Long, runC As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  DrawFill Buffer, X1, Y1, X2, Y2, COLOR_BACKGROUND
  'The inside, in pixels: left and top inclusive, bottom exclusive.
  gL = ((X1 \ px) + 1)
  gT = ((Y1 \ py) + 1)
  gB = (Y2 \ py)
  gW = ((X2 \ px) - gL)
  gH = (gB - gT)
  If (gW >= 1 And gH >= 1 And HistCount > 0) Then
    If gW >= GRAPH_MIN_PX Then
      nW = NEWEST_PX
      hW = (gW - (nW + 1))
    Else
      nW = gW
      hW = 0
    End If
    n = (HistCount - 1)
    If n > hW Then n = hW
    FullScale = 100
    If BytesPerPercent > 0 Then
      For Age = 0 To n
        lvl = GetHistory(Series, Age)
        If lvl > maxLvl Then maxLvl = lvl
      Next
      topBytes = RateScaleTop(maxLvl * BytesPerPercent)
      FullScale = (topBytes / BytesPerPercent)
      sScale = RateScaleText(topBytes)
    End If
    lvl = GetHistory(Series, 0)
    FillColumns Buffer, ((gL + gW) - nW), nW, gB, LevelHeight(lvl, gH, FullScale), GetLoadColor(lvl, True)
    If hW > 0 Then
      'Neighbouring columns of the same height and color are filled as one rectangle.
      For Age = 1 To n
        lvl = GetHistory(Series, Age)
        colH = LevelHeight(lvl, gH, FullScale)
        colC = GetLoadColor(lvl)
        If (runW > 0 And colH = runH And colC = runC) Then
          runW = (runW + 1)
        Else
          If runW > 0 Then FillColumns Buffer, (((gL + hW) - runAge) - (runW - 1)), runW, gB, runH, runC
          runAge = Age
          runW = 1
          runH = colH
          runC = colC
        End If
      Next
      If runW > 0 Then FillColumns Buffer, (((gL + hW) - runAge) - (runW - 1)), runW, gB, runH, runC
    End If
  End If
  DrawFrame Buffer, X1, Y1, X2, Y2, COLOR_OUTLINE_LIGHT
  DrawOutlinedText Buffer, X1, Y1, X2, Y2, Text, TextFont
  'The top's value, 3 px in from the right and top edges, if it fits in the tile and does not touch the
  'bottom text (centered, so they only meet in a low and narrow tile).
  If (Len(sScale) > 0 And (Not ScaleFont Is Nothing)) Then
    tW = DrawTextWidth(sScale, ScaleFont)
    tH = DrawTextHeight(ScaleFont)
    sX = ((((X2 - tW) \ px) - 3) * px)
    sY = (((Y1 \ py) + 3) * py)
    If (((X2 - X1) - (px * 8)) >= tW And ((Y2 - Y1) - (py * 6)) >= tH) Then
      ok = True
      If Len(Text) > 0 Then
        bW = DrawTextWidth(Text, TextFont)
        bH = DrawTextHeight(TextFont)
        If (((X2 - X1) - (px * 4)) >= bW And ((Y2 - Y1) - (py * 4)) >= bH) Then
          'The bottom text is drawn (DrawOutlinedText): its outlined box against the label's.
          If ((sY + tH + py) >= (Y2 - (bH + (py * 3)))) Then
            If ((sX - (px * 2)) <= (X1 + (((X2 - X1) - bW) \ 2) + bW + px)) Then ok = False
          End If
        End If
      End If
      If ok = True Then DrawOutlinedAt Buffer, sX, sY, sScale, ScaleFont, SCALE_TEXT_COLOR, SCALE_OUTLINE_COLOR
    End If
  End If
End Sub

'The top of a network graph (bytes/s) for its highest value in view: rounded up to a step that grows with
'the value (owner, 2026-12-07): 100 KB/s up to 1 MB/s, 0.5 MB/s up to 5 MB/s, 5 MB/s up to 50 MB/s,
'50 MB/s up to 500 MB/s, 500 MB/s above. Never below 100 KB/s, so near-idle traffic stays low.
Public Function RateScaleTop(ByVal BytesPerSecond As Double) As Double
  Const KB As Double = 1024#
  Const MB As Double = 1048576#
  Dim stepB As Double, t As Double
  If BytesPerSecond <= MB Then
    stepB = (100# * KB)
  ElseIf BytesPerSecond <= (5# * MB) Then
    stepB = (0.5 * MB)
  ElseIf BytesPerSecond <= (50# * MB) Then
    stepB = (5# * MB)
  ElseIf BytesPerSecond <= (500# * MB) Then
    stepB = (50# * MB)
  Else
    stepB = (500# * MB)
  End If
  t = (-Int(-BytesPerSecond / stepB) * stepB)
  If t < stepB Then t = stepB
  RateScaleTop = t
End Function

'RateScaleTop's value as text: "300 KB/s", "1.5 MB/s", "50 MB/s" (decimal sign as Windows has it).
Public Function RateScaleText(ByVal BytesPerSecond As Double) As String
  Dim v As Double
  If BytesPerSecond < 1048576# Then
    RateScaleText = (FormatNum(BytesPerSecond / 1024#, 0) & " KB/s")
  Else
    v = (BytesPerSecond / 1048576#)
    If v = Int(v) Then RateScaleText = (FormatNum(v, 0) & " MB/s") Else RateScaleText = (FormatNum(v, 1) & " MB/s")
  End If
End Function

'Text at (X, Y) in Color with a 1-pixel outline in OutlineColor.
Private Sub DrawOutlinedAt(Buffer As DRAW_BUFFER, ByVal X As Long, ByVal Y As Long, Text As String, TextFont As StdFont, ByVal Color As Long, ByVal OutlineColor As Long)
  Dim px As Long, py As Long, dx As Long, dy As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  For dy = -1 To 1
    For dx = -1 To 1
      If (dx <> 0 Or dy <> 0) Then DrawText Buffer, (X + (dx * px)), (Y + (dy * py)), Text, TextFont, OutlineColor
    Next
  Next
  DrawText Buffer, X, Y, Text, TextFont, Color
End Sub

'A bar in (X1, Y1)-(X2, Y2): the share Fraction (0-1) filled in its load color from the left, the rest
'COLOR_CONTROLS, a 1-pixel COLOR_OUTLINE_LIGHT edge.
Public Sub DrawBar(Buffer As DRAW_BUFFER, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Fraction As Single)
  Dim px As Long, py As Long, w As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  If Fraction < 0 Then Fraction = 0
  If Fraction > 1 Then Fraction = 1
  DrawFill Buffer, X1, Y1, X2, Y2, COLOR_CONTROLS
  w = Int((((X2 - X1) \ px) - 1) * Fraction + 0.5)
  If w > 0 Then DrawFill Buffer, (X1 + px), (Y1 + py), (X1 + (w * px)), (Y2 - py), GetLoadColor(Fraction * 100)
  DrawFrame Buffer, X1, Y1, X2, Y2, COLOR_OUTLINE_LIGHT
End Sub

'Text centered at the bottom of a rectangle, in COLOR_TEXT with a 1-pixel black outline, if it fits.
Public Sub DrawOutlinedText(Buffer As DRAW_BUFFER, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, Text As String, TextFont As StdFont)
  Dim px As Long, py As Long, tW As Long, tH As Long, X As Long, Y As Long, dx As Long, dy As Long
  If Len(Text) = 0 Then Exit Sub
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  tW = DrawTextWidth(Text, TextFont)
  tH = DrawTextHeight(TextFont)
  If (((X2 - X1) - (px * 4)) < tW Or ((Y2 - Y1) - (py * 4)) < tH) Then Exit Sub
  X = (X1 + (((X2 - X1) - tW) \ 2))
  X = ((X \ px) * px)
  Y = (Y2 - (tH + (py * 2)))
  Y = ((Y \ py) * py)
  For dy = -1 To 1
    For dx = -1 To 1
      If (dx <> 0 Or dy <> 0) Then DrawText Buffer, (X + (dx * px)), (Y + (dy * py)), Text, TextFont, vbBlack
    Next
  Next
  DrawText Buffer, X, Y, Text, TextFont, COLOR_TEXT
End Sub

'Text cut to fit Width twips, ending in "..." (Consolas is fixed-width, but this works for any font).
Public Function FitText(Text As String, TextFont As StdFont, ByVal Width As Long) As String
  Dim n As Long
  If DrawTextWidth(Text, TextFont) <= Width Then
    FitText = Text
    Exit Function
  End If
  For n = (Len(Text) - 1) To 1 Step -1
    If DrawTextWidth((Left$(Text, n) & "..."), TextFont) <= Width Then
      FitText = (Left$(Text, n) & "...")
      Exit Function
    End If
  Next
End Function

'A font for the views (Design.md, section 2).
Public Function NewFont(FontName As String, ByVal Size As Single, ByVal Bold As Boolean) As StdFont
  Set NewFont = New StdFont
  NewFont.Name = FontName
  NewFont.Size = Size
  NewFont.Bold = Bold
End Function

'Bytes as text with a unit: "512 KB", "3.4 MB", "1.25 GB".
Public Function FormatBytes(ByVal Bytes As Double) As String
  If Bytes >= 1099511627776# Then
    FormatBytes = (FormatNum(Bytes / 1099511627776#, 2) & " TB")
  ElseIf Bytes >= 1073741824# Then
    FormatBytes = (FormatNum(Bytes / 1073741824#, 1) & " GB")
  ElseIf Bytes >= 1048576# Then
    FormatBytes = (FormatNum(Bytes / 1048576#, 1) & " MB")
  Else
    FormatBytes = (FormatNum(Bytes / 1024#, 0) & " KB")
  End If
End Function

'A number with Decimals decimals, in the Windows number format.
Public Function FormatNum(ByVal Value As Double, ByVal Decimals As Long) As String
  If Decimals <= 0 Then
    FormatNum = format$(Value, "0")
  Else
    FormatNum = format$(Value, ("0." & String$(Decimals, "0")))
  End If
End Function

Private Sub FillColumns(Buffer As DRAW_BUFFER, ByVal X As Long, ByVal W As Long, ByVal Bottom As Long, ByVal H As Long, ByVal Color As Long)
  If (W < 1 Or H < 1) Then Exit Sub
  DrawFill Buffer, (X * Screen.TwipsPerPixelX), ((Bottom - H) * Screen.TwipsPerPixelY), (((X + W) - 1) * Screen.TwipsPerPixelX), ((Bottom - 1) * Screen.TwipsPerPixelY), Color
End Sub

'FullScale: the value at the tile's top (100, or the auto-scaled top).
Private Function LevelHeight(ByVal Load As Single, ByVal Height As Long, ByVal FullScale As Single) As Long
  Dim h As Long
  h = Int(((Height * Load) / FullScale) + 0.5)
  If h > Height Then h = Height
  If h < 0 Then h = 0
  LevelHeight = h
End Function
