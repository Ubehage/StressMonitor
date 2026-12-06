Attribute VB_Name = "modSettings"
Option Explicit

'StressMonitor's settings, in StressMonitor.ini next to the EXE (WORKPLAN T1.3): portable, nothing in the
'registry. When the folder cannot be written (a CD, a protected folder) the settings are simply not kept.

Private Const INI_FILE As String = "StressMonitor.ini"
Private Const INI_SECTION As String = "Settings"

Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Private Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpString As String, ByVal lpFileName As String) As Long

Public Function IniPath() As String
  Dim s As String
  s = App.Path
  If Right$(s, 1) <> "\" Then s = (s & "\")
  IniPath = (s & INI_FILE)
End Function

Public Function IniGet(Key As String, Default As String) As String
  Dim sBuf As String, n As Long
  sBuf = String$(1024, vbNullChar)
  n = GetPrivateProfileString(INI_SECTION, Key, Default, sBuf, Len(sBuf), IniPath())
  IniGet = Left$(sBuf, n)
End Function

'A whole number, or Default if the key is missing or not a number.
Public Function IniGetLong(Key As String, ByVal Default As Long) As Long
  Dim s As String
  s = Trim$(IniGet(Key, ""))
  IniGetLong = Default
  If Len(s) = 0 Then Exit Function
  If IsNumeric(s) = False Then Exit Function
  On Error Resume Next
  IniGetLong = CLng(s)
  On Error GoTo 0
End Function

Public Function IniGetBool(Key As String, ByVal Default As Boolean) As Boolean
  IniGetBool = (IniGetLong(Key, IIf(Default, 1, 0)) <> 0)
End Function

Public Sub IniSet(Key As String, Value As String)
  Call WritePrivateProfileString(INI_SECTION, Key, Value, IniPath())
End Sub

Public Sub IniSetLong(Key As String, ByVal Value As Long)
  IniSet Key, CStr(Value)
End Sub

Public Sub IniSetBool(Key As String, ByVal Value As Boolean)
  IniSet Key, IIf(Value, "1", "0")
End Sub
