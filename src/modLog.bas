Attribute VB_Name = "modLog"
Option Explicit

'The CSV log (WORKPLAN T1.3): one row per update with every value modSensors has. The columns are fixed
'when the log starts (the disks, adapters and drives present then). Each row is appended and the file
'closed again, so it can be opened while StressMonitor writes it. The separator is ";" where the decimal
'sign is a comma (as a Danish spreadsheet expects), else ",".

Private Const OFN_OVERWRITEPROMPT As Long = &H2&
Private Const OFN_HIDEREADONLY As Long = &H4&
Private Const OFN_PATHMUSTEXIST As Long = &H800&
Private Const OFN_EXPLORER As Long = &H80000

Private Type OPENFILENAME
  lStructSize As Long
  hwndOwner As Long
  hInstance As Long
  lpstrFilter As String
  lpstrCustomFilter As String
  nMaxCustFilter As Long
  nFilterIndex As Long
  lpstrFile As String
  nMaxFile As Long
  lpstrFileTitle As String
  nMaxFileTitle As Long
  lpstrInitialDir As String
  lpstrTitle As String
  flags As Long
  nFileOffset As Integer
  nFileExtension As Integer
  lpstrDefExt As String
  lCustData As Long
  lpfnHook As Long
  lpTemplateName As String
End Type

Private Declare Function GetSaveFileName Lib "comdlg32.dll" Alias "GetSaveFileNameA" (pOpenfilename As OPENFILENAME) As Long

Dim m_File As String
Dim m_Active As Boolean
Dim m_Sep As String
Dim m_Disks() As Long     'the disk slots logged
Dim m_DiskCount As Long
Dim m_Nets() As Long
Dim m_NetCount As Long
Dim m_Drives() As Long    '0 = A:
Dim m_DriveCount As Long
Dim m_Rows As Long

Public Property Get LogActive() As Boolean
  LogActive = m_Active
End Property

Public Property Get LogFile() As String
  LogFile = m_File
End Property

Public Property Get LogRows() As Long
  LogRows = m_Rows
End Property

'The Windows save dialog for the log. Returns the chosen path, "" = cancelled.
Public Function LogAskFile(ByVal hWndOwner As Long, InitialName As String) As String
  Dim ofn As OPENFILENAME, p As Long
  With ofn
    .lStructSize = Len(ofn)
    .hwndOwner = hWndOwner
    .lpstrFilter = "CSV files (*.csv)" & vbNullChar & "*.csv" & vbNullChar & "All files (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    .nFilterIndex = 1
    .lpstrFile = InitialName & String$(1024, vbNullChar)
    .nMaxFile = 1024
    .lpstrDefExt = "csv"
    .lpstrTitle = "Log StressMonitor's values to"
    .flags = (OFN_EXPLORER Or OFN_HIDEREADONLY Or OFN_PATHMUSTEXIST Or OFN_OVERWRITEPROMPT)
  End With
  If GetSaveFileName(ofn) = 0 Then Exit Function
  p = InStr(ofn.lpstrFile, vbNullChar)
  If p > 1 Then LogAskFile = Left$(ofn.lpstrFile, (p - 1))
End Function

'Starts a new log in File (an existing file is replaced) with its header row. False if it cannot be written.
Public Function LogStart(File As String) As Boolean
  Dim i As Long, s As String, f As Integer
  LogStop
  If InStr(1, format$(0.5, "0.0"), ",") > 0 Then m_Sep = ";" Else m_Sep = ","
  m_DiskCount = 0
  m_NetCount = 0
  m_DriveCount = 0
  ReDim m_Disks(1 To MAX_DISKS) As Long
  ReDim m_Nets(1 To MAX_NETS) As Long
  ReDim m_Drives(1 To 26) As Long
  For i = 1 To MAX_DISKS
    If (Len(Disks(i).Name) > 0 And Disks(i).Present = True) Then
      m_DiskCount = (m_DiskCount + 1)
      m_Disks(m_DiskCount) = i
    End If
  Next
  For i = 1 To MAX_NETS
    If (Len(Nets(i).Name) > 0 And Nets(i).Present = True) Then
      m_NetCount = (m_NetCount + 1)
      m_Nets(m_NetCount) = i
    End If
  Next
  For i = 0 To 25
    If Drives(i).Present = True Then
      m_DriveCount = (m_DriveCount + 1)
      m_Drives(m_DriveCount) = i
    End If
  Next
  s = "Time" & m_Sep & "CPU %"
  For i = 0 To (CPUCount - 1)
    s = (s & m_Sep & "CPU " & CStr(i) & " %")
  Next
  s = (s & m_Sep & "RAM used MB" & m_Sep & "RAM %" & m_Sep & "Commit MB" & m_Sep & "Commit limit MB" & m_Sep & "Commit %")
  s = (s & m_Sep & "GPU %")
  For i = 1 To m_DiskCount
    With Disks(m_Disks(i))
      s = (s & m_Sep & Field("Disk " & .Name & " active %") & m_Sep & Field("Disk " & .Name & " read KB/s") & m_Sep & Field("Disk " & .Name & " write KB/s"))
    End With
  Next
  For i = 1 To m_NetCount
    With Nets(m_Nets(i))
      s = (s & m_Sep & Field(.Name & " in KB/s") & m_Sep & Field(.Name & " out KB/s") & m_Sep & Field(.Name & " %"))
    End With
  Next
  s = (s & m_Sep & "Processes" & m_Sep & "Threads" & m_Sep & "Handles")
  For i = 1 To m_DriveCount
    s = (s & m_Sep & Chr$(65 + m_Drives(i)) & ": free GB")
  Next
  On Error GoTo Failed
  f = FreeFile
  Open File For Output As #f
  Print #f, s
  Close #f
  On Error GoTo 0
  m_File = File
  m_Active = True
  m_Rows = 0
  LogStart = True
  Exit Function
Failed:
  On Error Resume Next
  Close #f
End Function

'Appends one row with the current values. Returns False (and stops the log) if the file cannot be written.
Public Function LogWrite() As Boolean
  Dim i As Long, s As String, f As Integer
  If m_Active = False Then Exit Function
  s = format$(Now, "yyyy-mm-dd hh:nn:ss") & m_Sep & Num(CPUTotal, 1)
  For i = 0 To (CPUCount - 1)
    s = (s & m_Sep & Num(CPULoad(i), 1))
  Next
  s = (s & m_Sep & Num((MemTotal - MemFree) / 1048576#, 0) & m_Sep & Num(MemLoad, 1))
  s = (s & m_Sep & Num(CommitUsed / 1048576#, 0) & m_Sep & Num(CommitLimit / 1048576#, 0) & m_Sep & Num(CommitLoad, 1))
  If GPUAvailable = True Then s = (s & m_Sep & Num(GPULoad, 1)) Else s = (s & m_Sep)
  For i = 1 To m_DiskCount
    With Disks(m_Disks(i))
      s = (s & m_Sep & Num(.Active, 1) & m_Sep & Num(.ReadBytes / 1024#, 1) & m_Sep & Num(.WriteBytes / 1024#, 1))
    End With
  Next
  For i = 1 To m_NetCount
    With Nets(m_Nets(i))
      s = (s & m_Sep & Num(.RecvBytes / 1024#, 1) & m_Sep & Num(.SentBytes / 1024#, 1) & m_Sep & Num(.Load, 1))
    End With
  Next
  s = (s & m_Sep & CStr(ProcessCount) & m_Sep & CStr(ThreadCount) & m_Sep & CStr(HandleCount))
  For i = 1 To m_DriveCount
    s = (s & m_Sep & Num(Drives(m_Drives(i)).Free / 1073741824#, 2))
  Next
  On Error GoTo Failed
  f = FreeFile
  Open m_File For Append As #f
  Print #f, s
  Close #f
  m_Rows = (m_Rows + 1)
  LogWrite = True
  Exit Function
Failed:
  On Error Resume Next
  Close #f
  m_Active = False
End Function

Public Sub LogStop()
  m_Active = False
End Sub

Private Function Num(ByVal Value As Double, ByVal Decimals As Long) As String
  If Decimals <= 0 Then
    Num = format$(Value, "0")
  Else
    Num = format$(Value, ("0." & String$(Decimals, "0")))
  End If
End Function

'A header field, quoted if it holds the separator or a quote.
Private Function Field(Text As String) As String
  If (InStr(1, Text, m_Sep) > 0 Or InStr(1, Text, """") > 0) Then
    Field = ("""" & Replace$(Text, """", """""") & """")
  Else
    Field = Text
  End If
End Function
