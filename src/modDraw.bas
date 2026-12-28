Attribute VB_Name = "modDraw"
Option Explicit

'GDI drawing on a memory bitmap for user controls. Self-contained: needs no other module.
'
'A control sets AutoRedraw = False, keeps one DRAW_BUFFER as a private variable and draws with the
'procedures below instead of VB's Line, Circle, Print and Cls. The memory bitmap keeps what was drawn
'(as AutoRedraw did), so a control may redraw only a part of itself. Nothing reaches the screen until
'DrawPresent copies the bitmap to the window with BitBlt (never over the control's child windows or over sibling windows lying on top of it):
'
'  Refresh:                DrawEnsure, draw..., DrawPresent
'  UserControl_Paint:      If DrawIsCurrent(...) Then DrawPresent Else Refresh (a full one)
'  UserControl_Terminate:  DrawFree
'
'Coordinates are in twips and inclusive, like VB's Line (X1, Y1)-(X2, Y2), , B/BF, so layout code
'written for VB's drawing keeps its numbers. Colors may be OLE colors (system colors are translated).
'Every drawing procedure does nothing while the buffer has no bitmap.
'
'Text is drawn with the GDI font of a StdFont (the font VB's Print and Label use), so it looks the same.
'A DRAW_LABEL replaces a VB.Label with AutoSize = True and a transparent background: a windowless
'label does not work on these controls, because DrawPresent would paint over it.

Private Const SRCCOPY As Long = &HCC0020
Private Const TRANSPARENT_BK As Long = 1
Private Const ETO_OPAQUE As Long = 2
Private Const ETO_CLIPPED As Long = 4
Private Const PS_SOLID As Long = 0
Private Const NULL_BRUSH As Long = 5
Private Const DCX_CACHE As Long = &H2
Private Const DCX_CLIPCHILDREN As Long = &H8
Private Const DCX_CLIPSIBLINGS As Long = &H10

Private Type DR_RECT
  Left As Long
  Top As Long
  Right As Long
  Bottom As Long
End Type

Private Type DR_SIZE
  cx As Long
  cy As Long
End Type

Public Type DRAW_BUFFER
  hWnd As Long      'Window the bitmap is copied to.
  hDC As Long       'Memory DC.
  hBmp As Long      'Bitmap of the size of the window, selected into hDC.
  hOldBmp As Long
  Width As Long     'Size of the bitmap in pixels.
  Height As Long
End Type

Public Type DRAW_LABEL
  Caption As String
  Left As Long      'Position and size in twips. The size follows the caption (DrawLabelCaption).
  Top As Long
  Width As Long
  Height As Long
  ForeColor As Long
  Visible As Boolean
  Font As StdFont
End Type

Private Declare Function DR_GetDC Lib "user32" Alias "GetDC" (ByVal hWnd As Long) As Long
Private Declare Function DR_GetDCEx Lib "user32" Alias "GetDCEx" (ByVal hWnd As Long, ByVal hrgnClip As Long, ByVal dwFlags As Long) As Long
Private Declare Function DR_ReleaseDC Lib "user32" Alias "ReleaseDC" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function DR_CreateCompatibleDC Lib "gdi32" Alias "CreateCompatibleDC" (ByVal hDC As Long) As Long
Private Declare Function DR_CreateCompatibleBitmap Lib "gdi32" Alias "CreateCompatibleBitmap" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function DR_SelectObject Lib "gdi32" Alias "SelectObject" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function DR_DeleteObject Lib "gdi32" Alias "DeleteObject" (ByVal hObject As Long) As Long
Private Declare Function DR_DeleteDC Lib "gdi32" Alias "DeleteDC" (ByVal hDC As Long) As Long
Private Declare Function DR_BitBlt Lib "gdi32" Alias "BitBlt" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Function DR_SetBkMode Lib "gdi32" Alias "SetBkMode" (ByVal hDC As Long, ByVal nBkMode As Long) As Long
Private Declare Function DR_SetBkColor Lib "gdi32" Alias "SetBkColor" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function DR_SetTextColor Lib "gdi32" Alias "SetTextColor" (ByVal hDC As Long, ByVal crColor As Long) As Long
Private Declare Function DR_ExtTextOut Lib "gdi32" Alias "ExtTextOutA" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal wOptions As Long, lpRect As DR_RECT, ByVal lpString As Long, ByVal nCount As Long, ByVal lpDx As Long) As Long
Private Declare Function DR_ExtTextOutText Lib "gdi32" Alias "ExtTextOutA" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal wOptions As Long, lpRect As DR_RECT, ByVal lpString As String, ByVal nCount As Long, ByVal lpDx As Long) As Long
Private Declare Function DR_TextOut Lib "gdi32" Alias "TextOutA" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal lpString As String, ByVal nCount As Long) As Long
Private Declare Function DR_GetTextExtentPoint32 Lib "gdi32" Alias "GetTextExtentPoint32A" (ByVal hDC As Long, ByVal lpsz As String, ByVal cbString As Long, lpSize As DR_SIZE) As Long
Private Declare Function DR_CreatePen Lib "gdi32" Alias "CreatePen" (ByVal nPenStyle As Long, ByVal nWidth As Long, ByVal crColor As Long) As Long
Private Declare Function DR_CreateSolidBrush Lib "gdi32" Alias "CreateSolidBrush" (ByVal crColor As Long) As Long
Private Declare Function DR_GetStockObject Lib "gdi32" Alias "GetStockObject" (ByVal nIndex As Long) As Long
Private Declare Function DR_Ellipse Lib "gdi32" Alias "Ellipse" (ByVal hDC As Long, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long) As Long
Private Declare Function DR_MoveToEx Lib "gdi32" Alias "MoveToEx" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal lpPoint As Long) As Long
Private Declare Function DR_LineTo Lib "gdi32" Alias "LineTo" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function DR_OleTranslateColor Lib "oleaut32" Alias "OleTranslateColor" (ByVal lOleColor As Long, ByVal hPalette As Long, lColorRef As Long) As Long

Dim m_MeasureDC As Long 'Memory DC used only to measure text; created on first use, lives until the program ends.

'--- The buffer ---

'Makes sure the buffer has a bitmap of the window's size (given in twips, as ScaleWidth and ScaleHeight).
'A new bitmap is filled with BackColor. Returns False if there is nothing to draw on.
Public Function DrawEnsure(Buffer As DRAW_BUFFER, ByVal hWnd As Long, ByVal WidthTw As Long, ByVal HeightTw As Long, ByVal BackColor As Long) As Boolean
  Dim w As Long, h As Long, hScreen As Long, r As DR_RECT
  w = (WidthTw \ Screen.TwipsPerPixelX)
  h = (HeightTw \ Screen.TwipsPerPixelY)
  If (w < 1 Or h < 1) Then Exit Function
  With Buffer
    .hWnd = hWnd
    If (.hDC <> 0 And .hBmp <> 0 And w = .Width And h = .Height) Then
      DrawEnsure = True
      Exit Function
    End If
    hScreen = DR_GetDC(0)
    If .hDC = 0 Then
      .hDC = DR_CreateCompatibleDC(hScreen)
      Call DR_SetBkMode(.hDC, TRANSPARENT_BK)
    End If
    If .hBmp <> 0 Then
      Call DR_SelectObject(.hDC, .hOldBmp)
      Call DR_DeleteObject(.hBmp)
      .hBmp = 0
    End If
    If .hDC <> 0 Then .hBmp = DR_CreateCompatibleBitmap(hScreen, w, h)
    Call DR_ReleaseDC(0, hScreen)
    If (.hDC = 0 Or .hBmp = 0) Then Exit Function
    .hOldBmp = DR_SelectObject(.hDC, .hBmp)
    .Width = w
    .Height = h
    r.Right = w
    r.Bottom = h
    FillPx .hDC, r, BackColor
  End With
  DrawEnsure = True
End Function

'True if the buffer has a bitmap of this size (in twips): its content can be presented as it is.
Public Function DrawIsCurrent(Buffer As DRAW_BUFFER, ByVal WidthTw As Long, ByVal HeightTw As Long) As Boolean
  With Buffer
    If (.hDC = 0 Or .hBmp = 0) Then Exit Function
    DrawIsCurrent = (.Width = (WidthTw \ Screen.TwipsPerPixelX) And .Height = (HeightTw \ Screen.TwipsPerPixelY))
  End With
End Function

'Copies the whole bitmap to the window.
Public Sub DrawPresent(Buffer As DRAW_BUFFER)
  Dim hWndDC As Long
  With Buffer
    If (.hDC = 0 Or .hBmp = 0 Or .hWnd = 0) Then Exit Sub
    hWndDC = DR_GetDCEx(.hWnd, 0, (DCX_CACHE Or DCX_CLIPCHILDREN Or DCX_CLIPSIBLINGS))
    If hWndDC = 0 Then Exit Sub
    Call DR_BitBlt(hWndDC, 0, 0, .Width, .Height, .hDC, 0, 0, SRCCOPY)
    Call DR_ReleaseDC(.hWnd, hWndDC)
  End With
End Sub

'Copies a part of the bitmap (in twips, inclusive) to the window.
Public Sub DrawPresentRect(Buffer As DRAW_BUFFER, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long)
  Dim hWndDC As Long, r As DR_RECT
  With Buffer
    If (.hDC = 0 Or .hBmp = 0 Or .hWnd = 0) Then Exit Sub
    GetPxRect X1, Y1, X2, Y2, r
    hWndDC = DR_GetDCEx(.hWnd, 0, (DCX_CACHE Or DCX_CLIPCHILDREN Or DCX_CLIPSIBLINGS))
    If hWndDC = 0 Then Exit Sub
    Call DR_BitBlt(hWndDC, r.Left, r.Top, (r.Right - r.Left), (r.Bottom - r.Top), .hDC, r.Left, r.Top, SRCCOPY)
    Call DR_ReleaseDC(.hWnd, hWndDC)
  End With
End Sub

'Frees the bitmap and the DC. Call it from UserControl_Terminate.
Public Sub DrawFree(Buffer As DRAW_BUFFER)
  With Buffer
    If (.hDC <> 0 And .hBmp <> 0) Then Call DR_SelectObject(.hDC, .hOldBmp)
    If .hBmp <> 0 Then Call DR_DeleteObject(.hBmp)
    If .hDC <> 0 Then Call DR_DeleteDC(.hDC)
    .hBmp = 0
    .hDC = 0
    .hOldBmp = 0
    .Width = 0
    .Height = 0
  End With
End Sub

'--- Drawing ---

'Fills the whole bitmap (VB's Cls).
Public Sub DrawClear(Buffer As DRAW_BUFFER, ByVal Color As Long)
  Dim r As DR_RECT
  With Buffer
    If (.hDC = 0 Or .hBmp = 0) Then Exit Sub
    r.Right = .Width
    r.Bottom = .Height
    FillPx .hDC, r, Color
  End With
End Sub

'A filled rectangle (VB's Line ..., Color, BF).
Public Sub DrawFill(Buffer As DRAW_BUFFER, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  Dim r As DR_RECT
  If (Buffer.hDC = 0 Or Buffer.hBmp = 0) Then Exit Sub
  GetPxRect X1, Y1, X2, Y2, r
  FillPx Buffer.hDC, r, Color
End Sub

'A rectangle outline, one pixel wide (VB's Line ..., Color, B).
Public Sub DrawFrame(Buffer As DRAW_BUFFER, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  Dim r As DR_RECT, e As DR_RECT
  If (Buffer.hDC = 0 Or Buffer.hBmp = 0) Then Exit Sub
  GetPxRect X1, Y1, X2, Y2, r
  e = r
  e.Bottom = (r.Top + 1)
  FillPx Buffer.hDC, e, Color
  e = r
  e.Top = (r.Bottom - 1)
  FillPx Buffer.hDC, e, Color
  e = r
  e.Right = (r.Left + 1)
  FillPx Buffer.hDC, e, Color
  e = r
  e.Left = (r.Right - 1)
  FillPx Buffer.hDC, e, Color
End Sub

'A line, one pixel wide (VB's Line (X1, Y1)-(X2, Y2), Color). As in VB, the end point is not drawn.
Public Sub DrawLine(Buffer As DRAW_BUFFER, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, ByVal Color As Long)
  Dim hPen As Long, hOldPen As Long
  If (Buffer.hDC = 0 Or Buffer.hBmp = 0) Then Exit Sub
  hPen = DR_CreatePen(PS_SOLID, 1, GetColor(Color))
  If hPen = 0 Then Exit Sub
  hOldPen = DR_SelectObject(Buffer.hDC, hPen)
  Call DR_MoveToEx(Buffer.hDC, TwToPxX(X1), TwToPxY(Y1), 0)
  Call DR_LineTo(Buffer.hDC, TwToPxX(X2), TwToPxY(Y2))
  Call DR_SelectObject(Buffer.hDC, hOldPen)
  Call DR_DeleteObject(hPen)
End Sub

'A circle around (X, Y) with a one pixel wide outline (VB's Circle). If Filled is True, the inside is
'filled with FillColor (VB's FillStyle = 0 and FillColor).
Public Sub DrawCircle(Buffer As DRAW_BUFFER, ByVal X As Long, ByVal Y As Long, ByVal Radius As Long, ByVal Color As Long, Optional ByVal Filled As Boolean = False, Optional ByVal FillColor As Long = 0)
  Dim hPen As Long, hOldPen As Long, hBrush As Long, hOldBrush As Long
  Dim cx As Long, cy As Long, rX As Long, rY As Long
  If (Buffer.hDC = 0 Or Buffer.hBmp = 0) Then Exit Sub
  cx = TwToPxX(X)
  cy = TwToPxY(Y)
  rX = TwToPxX(Radius)
  rY = TwToPxY(Radius)
  hPen = DR_CreatePen(PS_SOLID, 1, GetColor(Color))
  If hPen = 0 Then Exit Sub
  If Filled = True Then hBrush = DR_CreateSolidBrush(GetColor(FillColor))
  hOldPen = DR_SelectObject(Buffer.hDC, hPen)
  If hBrush <> 0 Then
    hOldBrush = DR_SelectObject(Buffer.hDC, hBrush)
  Else
    hOldBrush = DR_SelectObject(Buffer.hDC, DR_GetStockObject(NULL_BRUSH))
  End If
  Call DR_Ellipse(Buffer.hDC, (cx - rX), (cy - rY), (cx + rX + 1), (cy + rY + 1))
  Call DR_SelectObject(Buffer.hDC, hOldBrush)
  Call DR_SelectObject(Buffer.hDC, hOldPen)
  If hBrush <> 0 Then Call DR_DeleteObject(hBrush)
  Call DR_DeleteObject(hPen)
End Sub

'Text with its top-left corner at (X, Y), on a transparent background (VB's Print).
Public Sub DrawText(Buffer As DRAW_BUFFER, ByVal X As Long, ByVal Y As Long, Text As String, Font As StdFont, ByVal Color As Long)
  Dim hOldFont As Long
  If (Buffer.hDC = 0 Or Buffer.hBmp = 0) Then Exit Sub
  If Len(Text) = 0 Then Exit Sub
  hOldFont = DR_SelectObject(Buffer.hDC, GetFontHandle(Font))
  Call DR_SetTextColor(Buffer.hDC, GetColor(Color))
  Call DR_TextOut(Buffer.hDC, TwToPxX(X), TwToPxY(Y), Text, Len(Text))
  If hOldFont <> 0 Then Call DR_SelectObject(Buffer.hDC, hOldFont)
End Sub

'Width of Text in twips (VB's TextWidth, for one line of text).
Public Function DrawTextWidth(Text As String, Font As StdFont) As Long
  DrawTextWidth = (MeasureText(Text, Font).cx * Screen.TwipsPerPixelX)
End Function

'Height of one line of text in twips (VB's TextHeight). The same for every text, also an empty one.
Public Function DrawTextHeight(Font As StdFont) As Long
  DrawTextHeight = (MeasureText("X", Font).cy * Screen.TwipsPerPixelY)
End Function

'--- Labels ---

'Sets up a label: its own font, its color and its first caption. It starts visible at (0, 0).
Public Sub DrawLabelInit(Label As DRAW_LABEL, FontName As String, ByVal FontSize As Single, ByVal FontBold As Boolean, ByVal ForeColor As Long, Caption As String)
  With Label
    Set .Font = New StdFont
    .Font.Name = FontName
    .Font.Size = FontSize
    .Font.Bold = FontBold
    .ForeColor = ForeColor
    .Visible = True
  End With
  DrawLabelCaption Label, Caption
End Sub

'Sets a label's caption and its size (as AutoSize does). An empty label keeps the height of a line.
Public Sub DrawLabelCaption(Label As DRAW_LABEL, Caption As String)
  With Label
    .Caption = Caption
    If .Font Is Nothing Then Exit Sub
    .Width = DrawTextWidth(Caption, .Font)
    .Height = DrawTextHeight(.Font)
  End With
End Sub

'Draws a label, if it is visible. With Clip = True the text is clipped to the label's rectangle; without
'it, ClearType may color a pixel to the left of the first letter. A VB.Label showed that pixel when the
'whole control was painted, but not after its caption had changed (then only its rectangle was painted
'again). So: Clip = True for labels whose caption changes while the program runs.
Public Sub DrawLabel(Buffer As DRAW_BUFFER, Label As DRAW_LABEL, Optional ByVal Clip As Boolean = False)
  Dim hOldFont As Long, r As DR_RECT
  If (Buffer.hDC = 0 Or Buffer.hBmp = 0) Then Exit Sub
  With Label
    If (.Visible = False Or (.Font Is Nothing)) Then Exit Sub
    If Clip = False Then
      DrawText Buffer, .Left, .Top, .Caption, .Font, .ForeColor
      Exit Sub
    End If
    If (Len(.Caption) = 0 Or .Width <= 0 Or .Height <= 0) Then Exit Sub
    GetPxRect .Left, .Top, ((.Left + .Width) - Screen.TwipsPerPixelX), ((.Top + .Height) - Screen.TwipsPerPixelY), r
    hOldFont = DR_SelectObject(Buffer.hDC, GetFontHandle(.Font))
    Call DR_SetTextColor(Buffer.hDC, GetColor(.ForeColor))
    Call DR_ExtTextOutText(Buffer.hDC, r.Left, r.Top, ETO_CLIPPED, r, .Caption, Len(.Caption), 0)
    If hOldFont <> 0 Then Call DR_SelectObject(Buffer.hDC, hOldFont)
  End With
End Sub

'--- Private helpers ---

Private Function TwToPxX(ByVal Twips As Long) As Long
  TwToPxX = ((Twips + (Screen.TwipsPerPixelX \ 2)) \ Screen.TwipsPerPixelX)
End Function

Private Function TwToPxY(ByVal Twips As Long) As Long
  TwToPxY = ((Twips + (Screen.TwipsPerPixelY \ 2)) \ Screen.TwipsPerPixelY)
End Function

'Pixel rectangle (right and bottom exclusive, as GDI wants it) of an inclusive rectangle in twips.
Private Sub GetPxRect(ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, r As DR_RECT)
  Dim t As Long
  If X2 < X1 Then t = X1: X1 = X2: X2 = t
  If Y2 < Y1 Then t = Y1: Y1 = Y2: Y2 = t
  r.Left = TwToPxX(X1)
  r.Top = TwToPxY(Y1)
  r.Right = (TwToPxX(X2) + 1)
  r.Bottom = (TwToPxY(Y2) + 1)
End Sub

'Fills a pixel rectangle. ExtTextOut with ETO_OPAQUE fills with the background color and needs no brush.
Private Sub FillPx(ByVal hDC As Long, r As DR_RECT, ByVal Color As Long)
  Call DR_SetBkColor(hDC, GetColor(Color))
  Call DR_ExtTextOut(hDC, 0, 0, ETO_OPAQUE, r, 0, 0, 0)
End Sub

Private Function GetColor(ByVal Color As Long) As Long
  If Color < 0 Then
    If DR_OleTranslateColor(Color, 0, GetColor) <> 0 Then GetColor = 0
  Else
    GetColor = Color
  End If
End Function

Private Function GetFontHandle(Font As StdFont) As Long
  Dim f As IFont
  If Font Is Nothing Then Exit Function
  Set f = Font
  GetFontHandle = f.hFont
End Function

Private Function MeasureText(Text As String, Font As StdFont) As DR_SIZE
  Dim hScreen As Long, hOldFont As Long
  If m_MeasureDC = 0 Then
    hScreen = DR_GetDC(0)
    m_MeasureDC = DR_CreateCompatibleDC(hScreen)
    Call DR_ReleaseDC(0, hScreen)
    If m_MeasureDC = 0 Then Exit Function
  End If
  hOldFont = DR_SelectObject(m_MeasureDC, GetFontHandle(Font))
  Call DR_GetTextExtentPoint32(m_MeasureDC, Text, Len(Text), MeasureText)
  If hOldFont <> 0 Then Call DR_SelectObject(m_MeasureDC, hOldFont)
End Function
