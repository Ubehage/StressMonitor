VERSION 5.00
Begin VB.Form frmMain
   BackColor       =   &H00202020&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "StressMonitor"
   ClientHeight    =   9600
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   13800
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9600
   ScaleWidth      =   13800
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrUpdate
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
   Begin StressMonitor.StatusBar Status1
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   6
      Top             =   9285
      Width           =   13800
      _ExtentX        =   24342
      _ExtentY        =   556
   End
   Begin StressMonitor.CoreView cpuView
      Height          =   5400
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   7500
      _ExtentX        =   13229
      _ExtentY        =   9525
   End
   Begin StressMonitor.InfoPanel pnlMemory
      Height          =   3600
      Left            =   45
      TabIndex        =   1
      Top             =   5550
      Width           =   7500
      _ExtentX        =   13229
      _ExtentY        =   6350
   End
   Begin StressMonitor.InfoPanel pnlDisks
      Height          =   2400
      Left            =   7650
      TabIndex        =   2
      Top             =   45
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   4233
   End
   Begin StressMonitor.InfoPanel pnlNetwork
      Height          =   2400
      Left            =   7650
      TabIndex        =   3
      Top             =   2550
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   4233
   End
   Begin StressMonitor.InfoPanel pnlGPU
      Height          =   1800
      Left            =   7650
      TabIndex        =   4
      Top             =   5050
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   3175
   End
   Begin StressMonitor.InfoPanel pnlSystem
      Height          =   1800
      Left            =   7650
      TabIndex        =   5
      Top             =   6950
      Width           =   6000
      _ExtentX        =   10583
      _ExtentY        =   3175
   End
   Begin StressMonitor.CompactView cmpView
      Height          =   375
      Left            =   0
      TabIndex        =   7
      Top             =   8850
      Visible         =   0   'False
      Width           =   7500
      _ExtentX        =   13229
      _ExtentY        =   661
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'StressMonitor's main window (WORKPLAN T1.2): the CPU panel and five InfoPanels in two columns (CPU and
'memory left; disks, network, GPU and system right), a status bar, and a right-click menu that hides
'panels and sets the update interval. tmrUpdate reads the sensors (modSensors) and fills the panels.
'T1.3: the compact view (one line of bars instead of the panels), "Keep this window on top", the CSV log
'(modLog), and the settings in StressMonitor.ini (modSettings), saved when the window closes.

Private Const PANEL_CPU As Long = 0
Private Const PANEL_MEMORY As Long = 1
Private Const PANEL_DISKS As Long = 2
Private Const PANEL_NETWORK As Long = 3
Private Const PANEL_GPU As Long = 4
Private Const PANEL_SYSTEM As Long = 5
Private Const PANEL_LAST As Long = 5

Private Const MENU_PANEL As Long = 100     'menu ids: MENU_PANEL + panel, MENU_INTERVAL + index in m_Intervals
Private Const MENU_INTERVAL As Long = 200
Private Const MENU_ONTOP As Long = 300
Private Const MENU_COMPACT As Long = 301
Private Const MENU_LOG As Long = 302

Private Const MARGIN_PX As Long = 3        'from the window's edge to the panels
Private Const GAP_PX As Long = 6           'between panels
Private Const LEFT_SHARE As Single = 0.56  'the left column's share of the width
Private Const START_WIDTH_PX As Long = 920 'client area at the first start
Private Const START_HEIGHT_PX As Long = 640
Private Const COMPACT_WIDTH_PX As Long = 560 'the compact view's client width at its first use
Private Const MIN_WIDTH_PX As Long = 240
Private Const MIN_HEIGHT_PX As Long = 160
Private Const NO_POSITION As Long = -32000

Private Const SM_XVIRTUALSCREEN As Long = 76
Private Const SM_YVIRTUALSCREEN As Long = 77
Private Const SM_CXVIRTUALSCREEN As Long = 78
Private Const SM_CYVIRTUALSCREEN As Long = 79
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Const SPI_GETWORKAREA As Long = 48
Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal uAction As Long, ByVal uParam As Long, lpvParam As Any, ByVal fuWinIni As Long) As Long

Dim m_Show(0 To PANEL_LAST) As Boolean     'the user's choice (menu)
Dim m_Interval As Long                     'ms
Dim m_Intervals(1 To 5) As Long
Dim m_DiskSig As String                    'the disks and drives the disks panel was built for
Dim m_NetSig As String                     'the adapters the network panel was built for
Dim m_DiskRow(1 To MAX_DISKS) As Long      'row of a disk slot in pnlDisks (0 = none)
Dim m_DriveRow(0 To 25) As Long            'row of a drive in pnlDisks
Dim m_NetRow(1 To MAX_NETS) As Long
Dim m_HasGPURow As Boolean
Dim m_OnTop As Boolean
Dim m_Compact As Boolean
Dim m_NormalW As Long                      'client size of the normal view, pixels
Dim m_NormalH As Long
Dim m_CompactW As Long                     'client width of the compact view, pixels
Dim m_Sizing As Boolean                    'the form is setting its own size (Form_Resize does nothing)
Dim m_LogPath As String                    'the last log file chosen (the save dialog starts there)
Dim m_LogMessage As String                 'shown in the status bar until the next log action
Dim WithEvents m_Menu As frmMenu
Attribute m_Menu.VB_VarHelpID = -1

Friend Sub SetForm()
  Dim i As Long
  Me.Caption = GetApplicationName
  Me.BackColor = COLOR_BACKGROUND
  m_Intervals(1) = 250
  m_Intervals(2) = 500
  m_Intervals(3) = 1000
  m_Intervals(4) = 2000
  m_Intervals(5) = 5000
  LoadSettings
  SensorsInit
  pnlMemory.Title = "Memory"
  pnlDisks.Title = "Disks"
  pnlNetwork.Title = "Network"
  pnlGPU.Title = "GPU"
  pnlSystem.Title = "System"
  Call pnlMemory.AddRow(irBar, "RAM")
  Call pnlMemory.AddRow(irBar, "Commit")
  Call pnlMemory.AddRow(irGraph, "RAM in use", SER_RAM)
  Call pnlSystem.AddRow(irText, "Processes")
  Call pnlSystem.AddRow(irText, "Threads")
  Call pnlSystem.AddRow(irText, "Handles")
  Call SensorsUpdate  'starts the counters; the first values come with the first tick
  FillPanels
  ApplySize
  KeepInWorkArea
  UpdateStatus
  Me.Show
  If m_OnTop = True Then WindowOnTop Me.hWnd, True
  tmrUpdate.Interval = m_Interval
  tmrUpdate.Enabled = True
End Sub

'--- Settings (modSettings: StressMonitor.ini next to the EXE) ---

Private Sub LoadSettings()
  Dim i As Long, X As Long, Y As Long, ok As Boolean
  m_Interval = IniGetLong("Interval", 1000)
  For i = 1 To 5
    If m_Intervals(i) = m_Interval Then ok = True
  Next
  If ok = False Then m_Interval = 1000
  For i = 0 To PANEL_LAST
    m_Show(i) = IniGetBool(("Show" & PanelName(i)), True)
  Next
  m_OnTop = IniGetBool("OnTop", False)
  m_Compact = IniGetBool("Compact", False)
  m_NormalW = IniGetLong("Width", START_WIDTH_PX)
  m_NormalH = IniGetLong("Height", START_HEIGHT_PX)
  m_CompactW = IniGetLong("CompactWidth", COMPACT_WIDTH_PX)
  If m_NormalW < MIN_WIDTH_PX Then m_NormalW = MIN_WIDTH_PX
  If m_NormalH < MIN_HEIGHT_PX Then m_NormalH = MIN_HEIGHT_PX
  If m_CompactW < MIN_WIDTH_PX Then m_CompactW = MIN_WIDTH_PX
  m_LogPath = IniGet("LogFile", "")
  X = IniGetLong("Left", NO_POSITION)
  Y = IniGetLong("Top", NO_POSITION)
  If (X <> NO_POSITION And Y <> NO_POSITION) Then
    If IsOnScreen(X, Y) = True Then Me.Move (X * Screen.TwipsPerPixelX), (Y * Screen.TwipsPerPixelY)
  End If
End Sub

Private Sub SaveSettings()
  Dim i As Long
  If m_Compact = True Then
    m_CompactW = (Me.ScaleWidth \ Screen.TwipsPerPixelX)
  Else
    m_NormalW = (Me.ScaleWidth \ Screen.TwipsPerPixelX)
    m_NormalH = (Me.ScaleHeight \ Screen.TwipsPerPixelY)
  End If
  IniSetLong "Left", (Me.Left \ Screen.TwipsPerPixelX)
  IniSetLong "Top", (Me.Top \ Screen.TwipsPerPixelY)
  IniSetLong "Width", m_NormalW
  IniSetLong "Height", m_NormalH
  IniSetLong "CompactWidth", m_CompactW
  IniSetLong "Interval", m_Interval
  IniSetBool "OnTop", m_OnTop
  IniSetBool "Compact", m_Compact
  For i = 0 To PANEL_LAST
    IniSetBool ("Show" & PanelName(i)), m_Show(i)
  Next
  IniSet "LogFile", m_LogPath
End Sub

Private Function PanelName(ByVal Index As Long) As String
  Select Case Index
    Case PANEL_CPU: PanelName = "CPU"
    Case PANEL_MEMORY: PanelName = "Memory"
    Case PANEL_DISKS: PanelName = "Disks"
    Case PANEL_NETWORK: PanelName = "Network"
    Case PANEL_GPU: PanelName = "GPU"
    Case PANEL_SYSTEM: PanelName = "System"
  End Select
End Function

'True if a window whose top-left corner is at (X, Y) pixels would have its title bar on the screen
'(a monitor that was there last time may be gone).
Private Function IsOnScreen(ByVal X As Long, ByVal Y As Long) As Boolean
  Dim sx As Long, sy As Long, sw As Long, sh As Long
  sx = GetSystemMetrics(SM_XVIRTUALSCREEN)
  sy = GetSystemMetrics(SM_YVIRTUALSCREEN)
  sw = GetSystemMetrics(SM_CXVIRTUALSCREEN)
  sh = GetSystemMetrics(SM_CYVIRTUALSCREEN)
  If (sw <= 0 Or sh <= 0) Then Exit Function
  IsOnScreen = (((X + 100) > sx) And (X < ((sx + sw) - 100)) And (Y >= sy) And (Y < ((sy + sh) - 30)))
End Function

'Moves the window up (never resizes it) if its bottom is below the work area of the primary screen, as
'Windows' default position does with a 640-pixel window on a 1024 x 768 screen. A window on another
'monitor (left of or below the primary one) is left where it is.
Private Sub KeepInWorkArea()
  Dim r As RECT, py As Long, bottomPx As Long, topPx As Long
  If SystemParametersInfo(SPI_GETWORKAREA, 0, r, 0) = 0 Then Exit Sub
  py = Screen.TwipsPerPixelY
  topPx = (Me.Top \ py)
  If (topPx < r.Top Or topPx >= r.Bottom) Then Exit Sub
  If ((Me.Left \ Screen.TwipsPerPixelX) >= r.Right) Then Exit Sub
  bottomPx = (topPx + (Me.Height \ py))
  If bottomPx <= r.Bottom Then Exit Sub
  topPx = (r.Bottom - (Me.Height \ py))
  If topPx < r.Top Then topPx = r.Top
  Me.Top = (topPx * py)
End Sub

'Sets the window's size for the normal or the compact view and lays it out.
Private Sub ApplySize()
  Dim px As Long, py As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  m_Sizing = True
  If m_Compact = True Then
    Status1.Visible = False
    Me.Width = ((Me.Width - Me.ScaleWidth) + (m_CompactW * px))
    Me.Height = ((Me.Height - Me.ScaleHeight) + cmpView.NeededHeight())
  Else
    cmpView.Visible = False
    Status1.Visible = True
    Me.Width = ((Me.Width - Me.ScaleWidth) + (m_NormalW * px))
    Me.Height = ((Me.Height - Me.ScaleHeight) + (m_NormalH * py))
  End If
  m_Sizing = False
  MoveObjects
End Sub

Private Sub SetCompact(ByVal Compact As Boolean)
  If Compact = m_Compact Then Exit Sub
  If Compact = True Then
    m_NormalW = (Me.ScaleWidth \ Screen.TwipsPerPixelX)
    m_NormalH = (Me.ScaleHeight \ Screen.TwipsPerPixelY)
  Else
    m_CompactW = (Me.ScaleWidth \ Screen.TwipsPerPixelX)
  End If
  m_Compact = Compact
  ApplySize
  RedrawPanels
End Sub

'--- Values ---

'Puts the current values into the panels (rebuilding the rows of disks and network when they changed).
Private Sub FillPanels()
  Dim i As Long, changed As Boolean
  If BuildDisks() = True Then changed = True
  If BuildNetwork() = True Then changed = True
  If (GPUAvailable = True And m_HasGPURow = False) Then
    Call pnlGPU.AddRow(irGraph, "Busiest engine", SER_GPU)
    m_HasGPURow = True
    changed = True
  End If
  pnlMemory.SetRow 1, "RAM", (FormatBytes(MemTotal - MemFree) & " / " & FormatBytes(MemTotal)), (MemLoad / 100)
  pnlMemory.SetRow 2, "Commit", (FormatBytes(CommitUsed) & " / " & FormatBytes(CommitLimit)), (CommitLoad / 100)
  pnlMemory.SetRow 3, "RAM in use", (FormatBytes(MemFree) & " free"), -1, PercentText(MemLoad)
  For i = 1 To MAX_DISKS
    If m_DiskRow(i) > 0 Then
      With Disks(i)
        pnlDisks.SetRow m_DiskRow(i), DiskCaption(.Name), ("R " & FormatRate(.ReadBytes) & "  W " & FormatRate(.WriteBytes)), -1, PercentText(.Active)
      End With
    End If
  Next
  For i = 0 To 25
    If m_DriveRow(i) > 0 Then
      With Drives(i)
        If .Total > 0 Then pnlDisks.SetRow m_DriveRow(i), (Chr$(65 + i) & ":"), (FormatBytes(.Free) & " free of " & FormatBytes(.Total)), ((.Total - .Free) / .Total)
      End With
    End If
  Next
  For i = 1 To MAX_NETS
    If m_NetRow(i) > 0 Then
      With Nets(i)
        pnlNetwork.SetRow m_NetRow(i), .Name, ("In " & FormatRate(.RecvBytes) & "  Out " & FormatRate(.SentBytes)), -1, PercentText(.Load)
        pnlNetwork.SetRowScale m_NetRow(i), (.Bandwidth / 800#)  'bits/s -> bytes/s per 1 %
      End With
    End If
  Next
  If m_HasGPURow = True Then pnlGPU.SetRow 1, "Busiest engine", "", -1, PercentText(GPULoad)
  pnlSystem.SetRow 1, "Processes", format$(ProcessCount, "#,##0")
  pnlSystem.SetRow 2, "Threads", format$(ThreadCount, "#,##0")
  pnlSystem.SetRow 3, "Handles", format$(HandleCount, "#,##0")
  If changed = True Then MoveObjects
End Sub

'Rebuilds the disks panel's rows if the disks or drives changed. Returns True if it did.
Private Function BuildDisks() As Boolean
  Dim i As Long, s As String
  For i = 1 To MAX_DISKS
    If (Disks(i).Present = True And Len(Disks(i).Name) > 0) Then s = (s & "d" & CStr(i) & ";")
  Next
  For i = 0 To 25
    If Drives(i).Present = True Then s = (s & Chr$(65 + i))
  Next
  If (s = m_DiskSig And pnlDisks.RowCount > 0) Then Exit Function
  m_DiskSig = s
  pnlDisks.ClearRows
  For i = 1 To MAX_DISKS
    m_DiskRow(i) = 0
    If (Disks(i).Present = True And Len(Disks(i).Name) > 0) Then m_DiskRow(i) = pnlDisks.AddRow(irGraph, DiskCaption(Disks(i).Name), (SER_DISK_FIRST + i - 1))
  Next
  For i = 0 To 25
    m_DriveRow(i) = 0
    If Drives(i).Present = True Then m_DriveRow(i) = pnlDisks.AddRow(irBar, (Chr$(65 + i) & ":"))
  Next
  If pnlDisks.RowCount = 0 Then Call pnlDisks.AddRow(irText, "No disk counters")
  BuildDisks = True
End Function

'Rebuilds the network panel's rows if the adapters with traffic changed. Returns True if it did.
Private Function BuildNetwork() As Boolean
  Dim i As Long, s As String
  For i = 1 To MAX_NETS
    If (Nets(i).Present = True And Nets(i).Used = True) Then s = (s & CStr(i) & ";")
  Next
  If (s = m_NetSig And pnlNetwork.RowCount > 0) Then Exit Function
  m_NetSig = s
  pnlNetwork.ClearRows
  For i = 1 To MAX_NETS
    m_NetRow(i) = 0
    If (Nets(i).Present = True And Nets(i).Used = True) Then m_NetRow(i) = pnlNetwork.AddRow(irGraph, Nets(i).Name, (SER_NET_FIRST + i - 1))
  Next
  If pnlNetwork.RowCount = 0 Then Call pnlNetwork.AddRow(irText, "No adapter with traffic yet")
  BuildNetwork = True
End Function

'"0 C: D:" (PDH's name of a physical disk) as "Disk 0 (C: D:)".
Private Function DiskCaption(sName As String) As String
  Dim p As Long
  p = InStr(1, sName, " ")
  If p > 0 Then
    DiskCaption = ("Disk " & Left$(sName, (p - 1)) & " (" & Trim$(Mid$(sName, (p + 1))) & ")")
  Else
    DiskCaption = ("Disk " & sName)
  End If
End Function

Private Function FormatRate(ByVal BytesPerSecond As Double) As String
  FormatRate = (FormatBytes(BytesPerSecond) & "/s")
End Function

Private Function PercentText(ByVal Load As Single) As String
  PercentText = (CStr(Int(Load + 0.5)) & "%")
End Function

Private Sub RedrawPanels()
  If m_Compact = True Then
    cmpView.Redraw
    Exit Sub
  End If
  If cpuView.Visible = True Then cpuView.Redraw
  If pnlMemory.Visible = True Then pnlMemory.Redraw
  If pnlDisks.Visible = True Then pnlDisks.Redraw
  If pnlNetwork.Visible = True Then pnlNetwork.Redraw
  If pnlGPU.Visible = True Then pnlGPU.Redraw
  If pnlSystem.Visible = True Then pnlSystem.Redraw
End Sub

Private Sub UpdateStatus()
  Dim s As String, sMissing As String
  If m_Interval < 1000 Then s = (CStr(m_Interval) & " ms") Else s = (CStr(m_Interval \ 1000) & " s")
  s = ("Updates every " & s & ". Right-click for options.")
  sMissing = SensorsMissing()
  If Len(sMissing) > 0 Then s = (s & " Not available: " & sMissing & ".")
  If LogActive = True Then s = (s & " Logging to " & FileTitle(LogFile) & ".")
  If Len(m_LogMessage) > 0 Then s = (s & " " & m_LogMessage)
  Status1.Text = s
End Sub

Private Function FileTitle(sPath As String) As String
  FileTitle = Mid$(sPath, (InStrRev(sPath, "\") + 1))
End Function

'--- Layout ---

Private Function GetPanel(ByVal Index As Long) As Object
  Select Case Index
    Case PANEL_CPU: Set GetPanel = cpuView
    Case PANEL_MEMORY: Set GetPanel = pnlMemory
    Case PANEL_DISKS: Set GetPanel = pnlDisks
    Case PANEL_NETWORK: Set GetPanel = pnlNetwork
    Case PANEL_GPU: Set GetPanel = pnlGPU
    Case PANEL_SYSTEM: Set GetPanel = pnlSystem
  End Select
End Function

'A panel is shown if the user wants it and it has something to show (the GPU only with its counters).
Private Function IsShown(ByVal Index As Long) As Boolean
  IsShown = m_Show(Index)
  If Index = PANEL_GPU Then IsShown = (m_Show(Index) And m_HasGPURow)
End Function

'How much of a column's spare height a panel gets: by its number of graphs.
Private Function PanelWeight(ByVal Index As Long) As Long
  Select Case Index
    Case PANEL_CPU: PanelWeight = 5
    Case PANEL_SYSTEM: PanelWeight = 0
    Case Else: PanelWeight = GetPanel(Index).GraphCount()
  End Select
End Function

Private Sub MoveObjects()
  Dim px As Long, py As Long, W As Long, H As Long, wL As Long, i As Long
  Dim leftIds(0 To 1) As Long, rightIds(0 To 3) As Long, nL As Long, nR As Long
  px = Screen.TwipsPerPixelX
  py = Screen.TwipsPerPixelY
  If m_Compact = True Then
    For i = 0 To PANEL_LAST
      GetPanel(i).Visible = False
    Next
    cmpView.ShowItem(0) = m_Show(PANEL_CPU)
    cmpView.ShowItem(1) = m_Show(PANEL_MEMORY)
    cmpView.ShowItem(2) = m_Show(PANEL_DISKS)
    cmpView.ShowItem(3) = m_Show(PANEL_NETWORK)
    cmpView.ShowItem(4) = m_Show(PANEL_GPU)
    cmpView.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight
    cmpView.Visible = True
    Exit Sub
  End If
  W = (Me.ScaleWidth \ px)
  H = ((Me.ScaleHeight - Status1.Height) \ py)
  For i = 0 To PANEL_LAST
    If IsShown(i) = True Then
      If (i = PANEL_CPU Or i = PANEL_MEMORY) Then
        leftIds(nL) = i
        nL = (nL + 1)
      Else
        rightIds(nR) = i
        nR = (nR + 1)
      End If
    Else
      GetPanel(i).Visible = False
    End If
  Next
  If (nL > 0 And nR > 0) Then
    wL = Int((W - ((MARGIN_PX * 2) + GAP_PX)) * LEFT_SHARE)
    StackColumn leftIds, nL, MARGIN_PX, wL, H
    StackColumn rightIds, nR, (MARGIN_PX + wL + GAP_PX), ((W - MARGIN_PX) - (MARGIN_PX + wL + GAP_PX)), H
  ElseIf nL > 0 Then
    StackColumn leftIds, nL, MARGIN_PX, (W - (MARGIN_PX * 2)), H
  ElseIf nR > 0 Then
    StackColumn rightIds, nR, MARGIN_PX, (W - (MARGIN_PX * 2)), H
  End If
End Sub

'Puts Count panels on top of each other in a column (pixels): each gets its smallest height, and the height
'left over is shared by their weights.
Private Sub StackColumn(Ids() As Long, ByVal Count As Long, ByVal X As Long, ByVal W As Long, ByVal H As Long)
  Dim i As Long, y As Long, spare As Long, totalW As Long, given As Long, h1 As Long, py As Long
  Dim mins(0 To 3) As Long
  py = Screen.TwipsPerPixelY
  If W < 10 Then W = 10
  spare = (H - (MARGIN_PX * 2)) - ((Count - 1) * GAP_PX)
  For i = 0 To (Count - 1)
    mins(i) = (GetPanel(Ids(i)).MinHeight() \ py)
    spare = (spare - mins(i))
    totalW = (totalW + PanelWeight(Ids(i)))
  Next
  If spare < 0 Then spare = 0
  y = MARGIN_PX
  For i = 0 To (Count - 1)
    h1 = mins(i)
    If totalW > 0 Then
      If i = (Count - 1) Then
        h1 = (h1 + (spare - given))  'the rounding rest
      Else
        h1 = (h1 + ((spare * PanelWeight(Ids(i))) \ totalW))
        given = (given + ((spare * PanelWeight(Ids(i))) \ totalW))
      End If
    ElseIf i = (Count - 1) Then
      h1 = (h1 + spare)
    End If
    With GetPanel(Ids(i))
      .Move (X * Screen.TwipsPerPixelX), (y * py), (W * Screen.TwipsPerPixelX), (h1 * py)
      .Visible = True
    End With
    y = (y + h1 + GAP_PX)
  Next
End Sub

'--- Menu ---

Private Sub ShowMenu()
  Dim i As Long, s As String
  If m_Menu Is Nothing Then Set m_Menu = frmMenu
  m_Menu.MenuClear
  m_Menu.MenuAdd "CPU", (MENU_PANEL + PANEL_CPU), m_Show(PANEL_CPU)
  m_Menu.MenuAdd "Memory", (MENU_PANEL + PANEL_MEMORY), m_Show(PANEL_MEMORY)
  m_Menu.MenuAdd "Disks", (MENU_PANEL + PANEL_DISKS), m_Show(PANEL_DISKS)
  m_Menu.MenuAdd "Network", (MENU_PANEL + PANEL_NETWORK), m_Show(PANEL_NETWORK)
  If GPUAvailable = True Then m_Menu.MenuAdd "GPU", (MENU_PANEL + PANEL_GPU), m_Show(PANEL_GPU)
  m_Menu.MenuAdd "System", (MENU_PANEL + PANEL_SYSTEM), m_Show(PANEL_SYSTEM)
  m_Menu.MenuAddSeparator
  For i = 1 To 5
    If m_Intervals(i) < 1000 Then s = (CStr(m_Intervals(i)) & " ms") Else s = (CStr(m_Intervals(i) \ 1000) & " s")
    m_Menu.MenuAdd ("Update every " & s), (MENU_INTERVAL + i), (m_Intervals(i) = m_Interval)
  Next
  m_Menu.MenuAddSeparator
  m_Menu.MenuAdd "Keep this window on top", MENU_ONTOP, m_OnTop
  m_Menu.MenuAdd "Compact view", MENU_COMPACT, m_Compact
  m_Menu.MenuAddSeparator
  If LogActive = True Then
    m_Menu.MenuAdd ("Stop logging to " & FileTitle(LogFile)), MENU_LOG
  Else
    m_Menu.MenuAdd "Log to a CSV file...", MENU_LOG
  End If
  m_Menu.MenuShow Me
End Sub

'Starts the log (asking for the file) or stops it.
Private Sub ToggleLog()
  Dim sFile As String
  If LogActive = True Then
    LogStop
    m_LogMessage = ("Log stopped after " & CStr(LogRows) & " rows.")
    UpdateStatus
    Exit Sub
  End If
  If Len(m_LogPath) > 0 Then
    sFile = m_LogPath
  Else
    sFile = ("StressMonitor " & format$(Now, "yyyy-mm-dd hhnn") & ".csv")
  End If
  sFile = LogAskFile(Me.hWnd, sFile)
  If Len(sFile) = 0 Then Exit Sub
  m_LogPath = sFile
  If LogStart(sFile) = True Then
    m_LogMessage = ""
  Else
    m_LogMessage = ("Cannot write " & FileTitle(sFile) & ".")
  End If
  UpdateStatus
End Sub

Private Sub m_Menu_Chosen(ByVal Id As Long)
  If (Id >= MENU_PANEL And Id <= (MENU_PANEL + PANEL_LAST)) Then
    m_Show(Id - MENU_PANEL) = (Not m_Show(Id - MENU_PANEL))
    MoveObjects
  ElseIf (Id > MENU_INTERVAL And Id <= (MENU_INTERVAL + 5)) Then
    m_Interval = m_Intervals(Id - MENU_INTERVAL)
    tmrUpdate.Enabled = False
    tmrUpdate.Interval = m_Interval
    tmrUpdate.Enabled = True
    UpdateStatus
  ElseIf Id = MENU_ONTOP Then
    m_OnTop = (Not m_OnTop)
    WindowOnTop Me.hWnd, m_OnTop
  ElseIf Id = MENU_COMPACT Then
    SetCompact (Not m_Compact)
  ElseIf Id = MENU_LOG Then
    ToggleLog
  End If
End Sub

'--- Events ---

Private Sub cpuView_RightClick()
  ShowMenu
End Sub

Private Sub pnlMemory_RightClick()
  ShowMenu
End Sub

Private Sub pnlDisks_RightClick()
  ShowMenu
End Sub

Private Sub pnlNetwork_RightClick()
  ShowMenu
End Sub

Private Sub pnlGPU_RightClick()
  ShowMenu
End Sub

Private Sub pnlSystem_RightClick()
  ShowMenu
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
  If Button = vbRightButton Then ShowMenu
End Sub

Private Sub cmpView_RightClick()
  ShowMenu
End Sub

Private Sub Form_Resize()
  If m_Sizing = True Then Exit Sub
  'The compact view is one line high: the user can change only its width.
  If m_Compact = True Then
    If Me.ScaleHeight <> cmpView.NeededHeight() Then
      m_Sizing = True
      Me.Height = ((Me.Height - Me.ScaleHeight) + cmpView.NeededHeight())
      m_Sizing = False
    End If
  End If
  MoveObjects
End Sub

Private Sub Form_Unload(Cancel As Integer)
  tmrUpdate.Enabled = False
  LogStop
  SaveSettings
  SensorsClose
  Unload frmMenu
End Sub

Private Sub tmrUpdate_Timer()
  If SensorsUpdate() = False Then Exit Sub
  FillPanels
  RedrawPanels
  If LogActive = True Then
    If LogWrite() = False Then
      m_LogMessage = "Log stopped: the file cannot be written."
      UpdateStatus
    End If
  End If
End Sub
