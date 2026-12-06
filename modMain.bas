Attribute VB_Name = "modMain"
Option Explicit

Global Const APP_NAME As String = "Ubehage's StressMonitor (v%vma.%vmi.%vre)"

Global Const FONT_MAIN As String = "Segoe UI"     'headings
Global Const FONT_SECONDARY As String = "Consolas" 'everything else
Global Const FONTSIZE_MAIN As Integer = 11
Global Const FONTSIZE_SECONDARY As Integer = 9

'The PowerTools palette (Design.md, section 1).
Global Const COLOR_BACKGROUND As Long = 2105376             '#202020  window and frame background
Global Const COLOR_CONTROLS As Long = 2763306               '#2A2A2A  buttons, boxes, empty part of bars, menus
Global Const COLOR_BUTTON_HOVER As Long = 3684408           '#383838
Global Const COLOR_BUTTON_PRESSED As Long = 3289650         '#323232
Global Const COLOR_BACKGROUND_DISABLED As Long = 5263440    '#505050

Global Const COLOR_TEXT As Long = 14737632                  '#E0E0E0  all normal text
Global Const COLOR_TEXT_HOVER As Long = 15790320            '#F0F0F0
Global Const COLOR_TEXT_DISABLED As Long = 7895160          '#787878
Global Const COLOR_TEXT_ONGREEN As Long = 15463654          '#E6F4EB
Global Const COLOR_TEXT_ONRED As Long = 15395579            '#FBEAEA
Global Const COLOR_TEXT_DISABLED_ONGREEN As Long = 12571832 '#B8D4BF
Global Const COLOR_TEXT_DISABLED_ONRED As Long = 11053264   '#D0A8A8

Global Const COLOR_GREEN As Long = 5023791                  '#2FA84C
Global Const COLOR_GREEN_HOVER As Long = 6339651            '#43BC60
Global Const COLOR_GREEN_PRESSED As Long = 4033061          '#258A3D
Global Const COLOR_GREEN_DISABLED As Long = 6455130         '#5A7F62
Global Const COLOR_YELLOW As Long = 4965861                 '#E5C54B
Global Const COLOR_YELLOW_HOVER As Long = 6673645           '#EDD465
Global Const COLOR_YELLOW_PRESSED As Long = 3710156         '#CC9C38
Global Const COLOR_YELLOW_DISABLED As Long = 7112080        '#90856C
Global Const COLOR_RED As Long = 4539862                    '#D64545
Global Const COLOR_RED_HOVER As Long = 6513642              '#EA6363
Global Const COLOR_RED_PRESSED As Long = 3223992            '#B83131
Global Const COLOR_RED_DISABLED As Long = 6776730           '#9A6767
Global Const COLOR_OUTLINE As Long = 3815994                '#3A3A3A  frames, button edges
Global Const COLOR_OUTLINE_LIGHT As Long = 7368816          '#707070  bar edges, hover edges, separators

Global IsRunningInIDE As Boolean

Sub Main()
  IsRunningInIDE = IsInIDE()
  Load frmMain
  frmMain.SetForm
End Sub

Public Function IsInIDE() As Boolean
  Dim inIDE As Boolean
  inIDE = False
  On Error Resume Next
  Debug.Assert MakeIDECheck(inIDE)
  On Error GoTo 0
  IsInIDE = inIDE
End Function

Private Function MakeIDECheck(bSet As Boolean) As Boolean
  bSet = True
  MakeIDECheck = True
End Function

Public Function GetApplicationName() As String
  GetApplicationName = Replace$(Replace$(Replace$(APP_NAME, "%vma", CStr(App.Major)), "%vmi", CStr(App.Minor)), "%vre", CStr(App.Revision))
End Function
