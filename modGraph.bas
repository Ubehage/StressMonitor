Attribute VB_Name = "modGraph"
Option Explicit

'Drawing shared by StressMonitor's views (Design.md, section 3): the panel frame with its title, the graph
'tile (CPUView's DrawCPUGraph), the bar, and the load colors. Everything draws through modDraw.
'Coordinates of the public procedures are in twips and inclusive, as modDraw's; inside they work in pixels.

Global Const PANEL_TITLE_TOP_PX As Long = 10  'the frame's top line (the title sits on it)
Global Const PANEL_PAD_PX As Long = 7         'content: from the frame's inner edge and below the title

Private Const NEWEST_PX As Long = 3           'the newest sample's column: 3 times a sample's (owner, 2026-12-06)
Private Const GRAPH_MIN_PX As Long = 12       'a narrower graph shows only the newest sample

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
Public Sub DrawGraphTile(Buffer As DRAW_BUFFER, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Series As Long, Text As String, TextFont As StdFont)
  Dim px As Long, py As Long, gL As Long, gT As Long, gB As Long, gW As Long, gH As Long, nW As Long, hW As Long
  Dim n As Long, Age As Long, lvl As Single, colH As Long, colC As Long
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
    lvl = GetHistory(Series, 0)
    FillColumns Buffer, ((gL + gW) - nW), nW, gB, LevelHeight(lvl, gH), GetLoadColor(lvl, True)
    If hW > 0 Then
      'Neighbouring columns of the same height and color are filled as one rectangle.
      n = (HistCount - 1)
      If n > hW Then n = hW
      For Age = 1 To n
        lvl = GetHistory(Series, Age)
        colH = LevelHeight(lvl, gH)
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

Private Function LevelHeight(ByVal Load As Single, ByVal Height As Long) As Long
  Dim h As Long
  h = Int(((Height * Load) / 100) + 0.5)
  If h > Height Then h = Height
  If h < 0 Then h = 0
  LevelHeight = h
End Function
