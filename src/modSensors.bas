Attribute VB_Name = "modSensors"
Option Explicit

'Every value StressMonitor shows (WORKPLAN T1.1). SensorsUpdate reads them all once per update: one PDH
'query (processors, physical disks, network interfaces, GPU engines) and a few kernel32/psapi calls.
'A value with a graph is a series (SER_...): a percentage, 0-100, so the load colors mean the same for all
'of them. Each series keeps HISTORY_STORE samples in one ring buffer; nothing grows while the tool runs.
'The counters are added by their English names (PdhAddEnglishCounter), so a Danish Windows works too.
'Windows XP has no PdhAddEnglishCounter: it gets the names in its own language through their index numbers.

Global Const MAX_CPUS As Long = 64
Global Const MAX_DISKS As Long = 16
Global Const MAX_NETS As Long = 16
Global Const HISTORY_STORE As Long = 1200  'samples per series: 5 minutes at 250 ms, 20 minutes at 1 s

Global Const SER_CPU_TOTAL As Long = 0
Global Const SER_RAM As Long = 1
Global Const SER_COMMIT As Long = 2
Global Const SER_GPU As Long = 3
Global Const SER_CPU_FIRST As Long = 4                          'logical processor n (0-based): SER_CPU_FIRST + n
Global Const SER_DISK_FIRST As Long = (SER_CPU_FIRST + MAX_CPUS) 'disk slot n (1-based): SER_DISK_FIRST + n - 1
Global Const SER_NET_FIRST As Long = (SER_DISK_FIRST + MAX_DISKS)
Global Const SERIES_COUNT As Long = (SER_NET_FIRST + MAX_NETS)

Public Type SENSOR_DISK
  Name As String        'the PDH instance: disk number and drive letters, e.g. "0 C: D:"
  Present As Boolean    'in the last sample
  Active As Single      'active time, % (100 - % Idle Time, as Task Manager)
  ReadBytes As Double   'per second
  WriteBytes As Double
End Type

Public Type SENSOR_NET
  Name As String        'the PDH instance (the adapter's name, with "(" as "[")
  Present As Boolean
  Used As Boolean       'has had traffic since the start; adapters that never have (tunnels) are not shown
  RecvBytes As Double   'per second
  SentBytes As Double
  Bandwidth As Double   'bits per second, 0 = unknown
  Load As Single        'the busier direction as % of Bandwidth
End Type

Public Type SENSOR_DRIVE
  Present As Boolean    'a fixed drive has this letter
  Total As Double       'bytes
  Free As Double        'bytes the user can still use
End Type

Global CPUName As String
Global CPUCount As Long                         'logical processors with a counter (at most MAX_CPUS)
Global CoreCount As Long                        'physical cores (a processor without topology info counts as one)
Global CPUCore(0 To (MAX_CPUS - 1)) As Long     'per logical processor: its core, 1-based
Global CPULoad(0 To (MAX_CPUS - 1)) As Single
Global CPUTotal As Single

Global MemTotal As Double                       'bytes
Global MemFree As Double
Global MemLoad As Single                        '% in use
Global CommitUsed As Double                     'bytes
Global CommitLimit As Double
Global CommitLoad As Single
Global HandleCount As Long
Global ProcessCount As Long
Global ThreadCount As Long

Global GPUAvailable As Boolean                  'Windows has the GPU Engine counters and they had an instance
Global GPULoad As Single                        'the busiest engine, % (as Task Manager)

Global Disks(1 To MAX_DISKS) As SENSOR_DISK
Global Nets(1 To MAX_NETS) As SENSOR_NET
Global Drives(0 To 25) As SENSOR_DRIVE          'A: to Z:

Global History() As Single                      '(Series * HISTORY_STORE) + slot
Global HistHead As Long                         'the slot the next sample goes to
Global HistCount As Long                        'valid samples, 0 to HISTORY_STORE

Private Const PDH_FMT_DOUBLE As Long = &H200
Private Const PDH_FMT_NOCAP100 As Long = &H8000
Private Const PDH_FMT As Long = (PDH_FMT_DOUBLE Or PDH_FMT_NOCAP100)
Private Const PDH_MORE_DATA As Long = &H800007D2
Private Const PDH_CSTATUS_NEW_DATA As Long = 1
Private Const ITEM_SIZE As Long = 24            'PDH_FMT_COUNTERVALUE_ITEM_A: name pointer, padding, CStatus, padding, double
Private Const DRIVE_FIXED As Long = 3
Private Const DRIVE_CHECK_MS As Long = 2000     'free space and the drive list are read at most this often
Private Const MAX_ENGINES As Long = 256         'GPU engines (adapter + engine) summed per sample

'Index numbers of the counter names (for Windows XP, which has no PdhAddEnglishCounter).
Private Const IDX_PROCESSOR As Long = 238
Private Const IDX_PROCESSOR_TIME As Long = 6
Private Const IDX_PHYSICALDISK As Long = 234
Private Const IDX_IDLE_TIME As Long = 1482
Private Const IDX_DISK_READ As Long = 220
Private Const IDX_DISK_WRITE As Long = 222
Private Const IDX_NETWORK As Long = 510
Private Const IDX_NET_RECV As Long = 264
Private Const IDX_NET_SENT As Long = 506
Private Const IDX_NET_BANDWIDTH As Long = 520

Private Type PDH_FMT_COUNTERVALUE
  CStatus As Long
  Padding As Long
  DoubleValue As Double
End Type

Private Type MEMORYSTATUSEX
  dwLength As Long
  dwMemoryLoad As Long
  ullTotalPhys As Currency      'Currency holds a 64-bit integer divided by 10000
  ullAvailPhys As Currency
  ullTotalPageFile As Currency
  ullAvailPageFile As Currency
  ullTotalVirtual As Currency
  ullAvailVirtual As Currency
  ullAvailExtendedVirtual As Currency
End Type

Private Type PERFORMANCE_INFORMATION
  cb As Long
  CommitTotal As Long           'pages
  CommitLimit As Long
  CommitPeak As Long
  PhysicalTotal As Long
  PhysicalAvailable As Long
  SystemCache As Long
  KernelTotal As Long
  KernelPaged As Long
  KernelNonpaged As Long
  PageSize As Long
  HandleCount As Long
  ProcessCount As Long
  ThreadCount As Long
End Type

Private Type SYSTEM_INFO
  wProcessorArchitecture As Integer
  wReserved As Integer
  dwPageSize As Long
  lpMinimumApplicationAddress As Long
  lpMaximumApplicationAddress As Long
  dwActiveProcessorMask As Long
  dwNumberOfProcessors As Long
  dwProcessorType As Long
  dwAllocationGranularity As Long
  wProcessorLevel As Integer
  wProcessorRevision As Integer
End Type

Private Type SYSTEM_LOGICAL_PROCESSOR_INFORMATION
  ProcessorMask As Long
  Relationship As Long          '0 = core, 1 = NUMA node, 2 = cache, 3 = package
  Reserved(1) As Currency
End Type

Private Declare Function PdhOpenQuery Lib "pdh.dll" Alias "PdhOpenQueryA" (ByVal dataSource As String, ByVal userData As Long, query As Long) As Long
Private Declare Function PdhAddEnglishCounter Lib "pdh.dll" Alias "PdhAddEnglishCounterA" (ByVal query As Long, ByVal counterPath As String, ByVal userData As Long, ByRef Counter As Long) As Long
Private Declare Function PdhAddCounter Lib "pdh.dll" Alias "PdhAddCounterA" (ByVal query As Long, ByVal counterPath As String, ByVal userData As Long, ByRef Counter As Long) As Long
Private Declare Function PdhLookupPerfNameByIndex Lib "pdh.dll" Alias "PdhLookupPerfNameByIndexA" (ByVal szMachineName As String, ByVal dwNameIndex As Long, ByVal szNameBuffer As String, pcchNameBufferSize As Long) As Long
Private Declare Function PdhCollectQueryData Lib "pdh.dll" (ByVal query As Long) As Long
Private Declare Function PdhGetFormattedCounterValue Lib "pdh.dll" (ByVal Counter As Long, ByVal format As Long, lpdwType As Long, ByRef Value As PDH_FMT_COUNTERVALUE) As Long
Private Declare Function PdhGetFormattedCounterArray Lib "pdh.dll" Alias "PdhGetFormattedCounterArrayA" (ByVal Counter As Long, ByVal format As Long, lpdwBufferSize As Long, lpdwItemCount As Long, ItemBuffer As Any) As Long
Private Declare Function PdhCloseQuery Lib "pdh.dll" (ByVal query As Long) As Long

Private Declare Function GlobalMemoryStatusEx Lib "kernel32" (lpBuffer As MEMORYSTATUSEX) As Long
Private Declare Function GetPerformanceInfo Lib "psapi.dll" (pPerformanceInformation As PERFORMANCE_INFORMATION, ByVal cb As Long) As Long
Private Declare Sub GetSystemInfo Lib "kernel32" (lpSystemInfo As SYSTEM_INFO)
Private Declare Function GetLogicalProcessorInformation Lib "kernel32" (ByRef Buffer As Any, ByRef ReturnLength As Long) As Long
Private Declare Function GetLogicalDrives Lib "kernel32" () As Long
Private Declare Function GetDriveType Lib "kernel32" Alias "GetDriveTypeA" (ByVal nDrive As String) As Long
Private Declare Function GetDiskFreeSpaceEx Lib "kernel32" Alias "GetDiskFreeSpaceExA" (ByVal lpDirectoryName As String, lpFreeBytesAvailableToCaller As Currency, lpTotalNumberOfBytes As Currency, lpTotalNumberOfFreeBytes As Currency) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExA" (ByVal hKey As Long, ByVal lpSubKey As String, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As Long) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExA" (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, lpType As Long, lpData As Any, lpcbData As Long) As Long
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As Long) As Long

Private Const HKEY_LOCAL_MACHINE As Long = &H80000002
Private Const KEY_READ As Long = &H20019

Dim m_Query As Long
Dim m_Open As Boolean
Dim m_HasData As Boolean        'the query has been collected once (rates need two samples)
Dim m_NoEnglish As Boolean      'Windows has no PdhAddEnglishCounter (XP)
Dim m_CPUCounter(0 To (MAX_CPUS - 1)) As Long
Dim m_TotalCounter As Long
Dim m_DiskIdle As Long
Dim m_DiskRead As Long
Dim m_DiskWrite As Long
Dim m_NetRecv As Long
Dim m_NetSent As Long
Dim m_NetBandwidth As Long
Dim m_GPUEngine As Long
Dim m_LastDriveCheck As Long
Dim m_DrivesRead As Boolean
Dim m_DiskWas(1 To MAX_DISKS) As Boolean  'present in the sample before this one (a slot may be reused only if not)
Dim m_NetWas(1 To MAX_NETS) As Boolean

'The items of the last wildcard counter read (ReadArray). The arrays only grow.
Dim m_Buf() As Byte
Dim m_BufSize As Long
Dim m_ItemName() As String
Dim m_ItemValue() As Double
Dim m_ItemSize As Long
Dim m_ItemCount As Long

'GPU engines of one sample: "luid_..._phys_.._eng_.." and the sum over all processes.
Dim m_EngineKey(0 To (MAX_ENGINES - 1)) As String
Dim m_EngineSum(0 To (MAX_ENGINES - 1)) As Double

'Opens the query and reads what does not change (processor name and layout). Call once at the start.
Public Sub SensorsInit()
  Dim i As Long
  ReDim History(0 To ((SERIES_COUNT * HISTORY_STORE) - 1)) As Single
  HistHead = 0
  HistCount = 0
  CPUName = ReadCPUName()
  ReadCPULayout
  If PdhOpenQuery(vbNullString, 0, m_Query) <> 0 Then Exit Sub
  m_Open = True
  For i = 0 To (CPUCount - 1)
    Call AddCounter(IDX_PROCESSOR, "Processor", IDX_PROCESSOR_TIME, "% Processor Time", CStr(i), m_CPUCounter(i))
  Next
  Call AddCounter(IDX_PROCESSOR, "Processor", IDX_PROCESSOR_TIME, "% Processor Time", "_Total", m_TotalCounter)
  Call AddCounter(IDX_PHYSICALDISK, "PhysicalDisk", IDX_IDLE_TIME, "% Idle Time", "*", m_DiskIdle)
  Call AddCounter(IDX_PHYSICALDISK, "PhysicalDisk", IDX_DISK_READ, "Disk Read Bytes/sec", "*", m_DiskRead)
  Call AddCounter(IDX_PHYSICALDISK, "PhysicalDisk", IDX_DISK_WRITE, "Disk Write Bytes/sec", "*", m_DiskWrite)
  Call AddCounter(IDX_NETWORK, "Network Interface", IDX_NET_RECV, "Bytes Received/sec", "*", m_NetRecv)
  Call AddCounter(IDX_NETWORK, "Network Interface", IDX_NET_SENT, "Bytes Sent/sec", "*", m_NetSent)
  Call AddCounter(IDX_NETWORK, "Network Interface", IDX_NET_BANDWIDTH, "Current Bandwidth", "*", m_NetBandwidth)
  Call AddCounter(0, "GPU Engine", 0, "Utilization Percentage", "*", m_GPUEngine) 'Windows 10 1709 and later
End Sub

Public Sub SensorsClose()
  If m_Open = True Then Call PdhCloseQuery(m_Query)
  m_Open = False
  m_Query = 0
End Sub

'Reads every value and adds a sample to the history. Returns False on the first call, which only starts
'the counters (a rate needs two readings).
Public Function SensorsUpdate() As Boolean
  If m_Open = True Then Call PdhCollectQueryData(m_Query)
  ReadMemory
  ReadDrives
  If m_HasData = False Then
    m_HasData = True
    Exit Function
  End If
  If m_Open = True Then
    ReadCPUs
    ReadDisks
    ReadNets
    ReadGPU
  End If
  AddHistorySample
  SensorsUpdate = True
End Function

'The value of a series Age samples ago (0 = the newest). Age must be below HistCount.
Public Function GetHistory(Series As Long, Age As Long) As Single
  GetHistory = History((Series * HISTORY_STORE) + (((HistHead - 1) - Age + (HISTORY_STORE * 2)) Mod HISTORY_STORE))
End Function

'The counters Windows did not accept, e.g. "GPU" on Windows before 10 1709 ("" = none missing).
Public Function SensorsMissing() As String
  Dim s As String
  If m_Open = False Then
    SensorsMissing = "PDH"
    Exit Function
  End If
  If m_TotalCounter = 0 Then s = (s & ", CPU")
  If (m_DiskIdle = 0 Or m_DiskRead = 0 Or m_DiskWrite = 0) Then s = (s & ", disks")
  If (m_NetRecv = 0 Or m_NetSent = 0 Or m_NetBandwidth = 0) Then s = (s & ", network")
  If m_GPUEngine = 0 Then s = (s & ", GPU")
  If Len(s) > 0 Then SensorsMissing = Mid$(s, 3)
End Function

'Number of disk slots in use (present now or before).
Public Function DiskSlots() As Long
  Dim i As Long
  For i = 1 To MAX_DISKS
    If Len(Disks(i).Name) > 0 Then DiskSlots = i
  Next
End Function

Public Function NetSlots() As Long
  Dim i As Long
  For i = 1 To MAX_NETS
    If Len(Nets(i).Name) > 0 Then NetSlots = i
  Next
End Function

'--- Reading ---

Private Sub ReadCPUs()
  Dim i As Long
  For i = 0 To (CPUCount - 1)
    CPULoad(i) = ReadValue(m_CPUCounter(i), CPULoad(i))
  Next
  CPUTotal = ReadValue(m_TotalCounter, CPUTotal)
End Sub

Private Sub ReadMemory()
  Dim m As MEMORYSTATUSEX, p As PERFORMANCE_INFORMATION, pageSize As Double
  m.dwLength = LenB(m)
  If GlobalMemoryStatusEx(m) <> 0 Then
    MemTotal = (CDbl(m.ullTotalPhys) * 10000#)
    MemFree = (CDbl(m.ullAvailPhys) * 10000#)
    If MemTotal > 0 Then MemLoad = Clamp100(((MemTotal - MemFree) * 100#) / MemTotal)
  End If
  p.cb = LenB(p)
  On Error GoTo NoPsapi
  If GetPerformanceInfo(p, LenB(p)) = 0 Then Exit Sub
  On Error GoTo 0
  pageSize = Unsigned(p.PageSize)
  CommitUsed = (Unsigned(p.CommitTotal) * pageSize)
  CommitLimit = (Unsigned(p.CommitLimit) * pageSize)
  If CommitLimit > 0 Then CommitLoad = Clamp100((CommitUsed * 100#) / CommitLimit)
  HandleCount = p.HandleCount
  ProcessCount = p.ProcessCount
  ThreadCount = p.ThreadCount
  Exit Sub
NoPsapi:  'Windows 2000 has no GetPerformanceInfo: only RAM is shown.
End Sub

'Free space of every fixed drive. Not on every update: it changes slowly.
Private Sub ReadDrives()
  Dim mask As Long, i As Long, sRoot As String, cFree As Currency, cTotal As Currency, cAllFree As Currency
  If m_DrivesRead = True Then
    If Abs(GetTickCount() - m_LastDriveCheck) < DRIVE_CHECK_MS Then Exit Sub
  End If
  m_DrivesRead = True
  m_LastDriveCheck = GetTickCount()
  mask = GetLogicalDrives()
  For i = 0 To 25
    Drives(i).Present = False
    If (mask And (2 ^ i)) <> 0 Then
      sRoot = (Chr$(65 + i) & ":\")
      If GetDriveType(sRoot) = DRIVE_FIXED Then
        If GetDiskFreeSpaceEx(sRoot, cFree, cTotal, cAllFree) <> 0 Then
          Drives(i).Present = True
          Drives(i).Total = (CDbl(cTotal) * 10000#)
          Drives(i).Free = (CDbl(cFree) * 10000#)
        End If
      End If
    End If
  Next
End Sub

Private Sub ReadDisks()
  Dim i As Long, s As Long
  For s = 1 To MAX_DISKS
    m_DiskWas(s) = Disks(s).Present
    Disks(s).Present = False
  Next
  ReadArray m_DiskIdle
  For i = 0 To (m_ItemCount - 1)
    s = DiskSlot(m_ItemName(i))
    If s > 0 Then
      Disks(s).Present = True
      Disks(s).Active = Clamp100(100# - m_ItemValue(i))
    End If
  Next
  ReadArray m_DiskRead
  For i = 0 To (m_ItemCount - 1)
    s = DiskSlot(m_ItemName(i))
    If s > 0 Then
      Disks(s).Present = True
      Disks(s).ReadBytes = m_ItemValue(i)
    End If
  Next
  ReadArray m_DiskWrite
  For i = 0 To (m_ItemCount - 1)
    s = DiskSlot(m_ItemName(i))
    If s > 0 Then
      Disks(s).Present = True
      Disks(s).WriteBytes = m_ItemValue(i)
    End If
  Next
  For s = 1 To MAX_DISKS
    If Disks(s).Present = False Then
      Disks(s).Active = 0
      Disks(s).ReadBytes = 0
      Disks(s).WriteBytes = 0
    End If
  Next
End Sub

Private Sub ReadNets()
  Dim i As Long, s As Long, busier As Double
  For s = 1 To MAX_NETS
    m_NetWas(s) = Nets(s).Present
    Nets(s).Present = False
  Next
  ReadArray m_NetRecv
  For i = 0 To (m_ItemCount - 1)
    s = NetSlot(m_ItemName(i))
    If s > 0 Then
      Nets(s).Present = True
      Nets(s).RecvBytes = m_ItemValue(i)
    End If
  Next
  ReadArray m_NetSent
  For i = 0 To (m_ItemCount - 1)
    s = NetSlot(m_ItemName(i))
    If s > 0 Then
      Nets(s).Present = True
      Nets(s).SentBytes = m_ItemValue(i)
    End If
  Next
  ReadArray m_NetBandwidth
  For i = 0 To (m_ItemCount - 1)
    s = NetSlot(m_ItemName(i))
    If s > 0 Then Nets(s).Bandwidth = m_ItemValue(i)
  Next
  For s = 1 To MAX_NETS
    With Nets(s)
      If .Present = False Then
        .RecvBytes = 0
        .SentBytes = 0
      End If
      If (.RecvBytes + .SentBytes) > 0 Then .Used = True
      busier = .RecvBytes
      If .SentBytes > busier Then busier = .SentBytes
      If .Bandwidth > 0 Then .Load = Clamp100(((busier * 8#) * 100#) / .Bandwidth) Else .Load = 0
    End With
  Next
End Sub

'GPU load as Task Manager shows it: the engines' values are per process, so they are summed per engine
'(the instance name without its "pid_..._" part), and the busiest engine is the GPU's load.
Private Sub ReadGPU()
  Dim i As Long, k As Long, n As Long, p As Long, sKey As String, best As Double
  If m_GPUEngine = 0 Then Exit Sub
  ReadArray m_GPUEngine
  If m_ItemCount > 0 Then GPUAvailable = True
  For i = 0 To (m_ItemCount - 1)
    p = InStr(1, m_ItemName(i), "luid_", vbBinaryCompare)
    If p > 0 Then
      sKey = Mid$(m_ItemName(i), p)
      For k = 0 To (n - 1)
        If m_EngineKey(k) = sKey Then Exit For
      Next
      If k = n Then
        If n < MAX_ENGINES Then
          m_EngineKey(n) = sKey
          m_EngineSum(n) = 0
          n = (n + 1)
        Else
          k = -1
        End If
      End If
      If k >= 0 Then m_EngineSum(k) = (m_EngineSum(k) + m_ItemValue(i))
    End If
  Next
  For k = 0 To (n - 1)
    If m_EngineSum(k) > best Then best = m_EngineSum(k)
  Next
  GPULoad = Clamp100(best)
End Sub

Private Sub AddHistorySample()
  Dim i As Long, b As Long
  b = HistHead
  History((SER_CPU_TOTAL * HISTORY_STORE) + b) = CPUTotal
  History((SER_RAM * HISTORY_STORE) + b) = MemLoad
  History((SER_COMMIT * HISTORY_STORE) + b) = CommitLoad
  History((SER_GPU * HISTORY_STORE) + b) = GPULoad
  For i = 0 To (MAX_CPUS - 1)
    History(((SER_CPU_FIRST + i) * HISTORY_STORE) + b) = CPULoad(i)
  Next
  For i = 1 To MAX_DISKS
    History(((SER_DISK_FIRST + i - 1) * HISTORY_STORE) + b) = Disks(i).Active
  Next
  For i = 1 To MAX_NETS
    History(((SER_NET_FIRST + i - 1) * HISTORY_STORE) + b) = Nets(i).Load
  Next
  HistHead = ((HistHead + 1) Mod HISTORY_STORE)
  If HistCount < HISTORY_STORE Then HistCount = (HistCount + 1)
End Sub

'The slot of a disk instance; a new disk gets a free slot (or the slot of one that is gone, with its
'history cleared). 0 for "_Total" or when all slots are taken.
Private Function DiskSlot(sName As String) As Long
  Dim i As Long
  If sName = "_Total" Then Exit Function
  For i = 1 To MAX_DISKS
    If Disks(i).Name = sName Then
      DiskSlot = i
      Exit Function
    End If
  Next
  i = FreeSlot(True)
  If i = 0 Then Exit Function
  Disks(i).Name = sName
  Disks(i).Present = False
  ClearSeries (SER_DISK_FIRST + i - 1)
  DiskSlot = i
End Function

Private Function NetSlot(sName As String) As Long
  Dim i As Long
  If sName = "_Total" Then Exit Function
  If InStr(1, sName, "Loopback", vbTextCompare) > 0 Then Exit Function  'Windows XP lists "MS TCP Loopback interface"
  For i = 1 To MAX_NETS
    If Nets(i).Name = sName Then
      NetSlot = i
      Exit Function
    End If
  Next
  i = FreeSlot(False)
  If i = 0 Then Exit Function
  Nets(i).Name = sName
  Nets(i).Present = False
  Nets(i).Used = False
  Nets(i).Bandwidth = 0
  ClearSeries (SER_NET_FIRST + i - 1)
  NetSlot = i
End Function

'An empty slot, else one whose disk/adapter was neither in the last sample nor so far in this one.
Private Function FreeSlot(ForDisk As Boolean) As Long
  Dim i As Long, n As Long
  If ForDisk = True Then n = MAX_DISKS Else n = MAX_NETS
  For i = 1 To n
    If ForDisk = True Then
      If Len(Disks(i).Name) = 0 Then FreeSlot = i: Exit Function
    Else
      If Len(Nets(i).Name) = 0 Then FreeSlot = i: Exit Function
    End If
  Next
  For i = 1 To n
    If ForDisk = True Then
      If (m_DiskWas(i) = False And Disks(i).Present = False) Then FreeSlot = i: Exit Function
    Else
      If (m_NetWas(i) = False And Nets(i).Present = False) Then FreeSlot = i: Exit Function
    End If
  Next
End Function

Private Sub ClearSeries(Series As Long)
  Dim i As Long
  For i = 0 To (HISTORY_STORE - 1)
    History((Series * HISTORY_STORE) + i) = 0
  Next
End Sub

'--- PDH helpers ---

'Adds \Object(Instance)\Counter to the query. Returns False if Windows does not have the counter.
'ObjectIndex/CounterIndex: the names' index numbers, used where PdhAddEnglishCounter is missing (0 = none).
Private Function AddCounter(ObjectIndex As Long, ObjectName As String, CounterIndex As Long, CounterName As String, Instance As String, hCounter As Long) As Boolean
  Dim sObject As String, sCounter As String
  hCounter = 0
  If m_NoEnglish = False Then
    If TryAddEnglish(("\" & ObjectName & "(" & Instance & ")\" & CounterName), hCounter) = 0 Then
      AddCounter = True
      Exit Function
    End If
    If m_NoEnglish = False Then
      hCounter = 0
      Exit Function
    End If
  End If
  If (ObjectIndex = 0 Or CounterIndex = 0) Then Exit Function
  sObject = PerfName(ObjectIndex)
  sCounter = PerfName(CounterIndex)
  If (Len(sObject) = 0 Or Len(sCounter) = 0) Then
    sObject = ObjectName
    sCounter = CounterName
  End If
  If PdhAddCounter(m_Query, ("\" & sObject & "(" & Instance & ")\" & sCounter), 0, hCounter) = 0 Then
    AddCounter = True
  Else
    hCounter = 0
  End If
End Function

Private Function TryAddEnglish(sPath As String, hCounter As Long) As Long
  On Error GoTo NoFunction
  TryAddEnglish = PdhAddEnglishCounter(m_Query, sPath, 0, hCounter)
  Exit Function
NoFunction:  'Error 453: pdh.dll has no PdhAddEnglishCounterA (Windows XP).
  m_NoEnglish = True
  TryAddEnglish = -1
End Function

'A counter or object name in the system's language.
Private Function PerfName(Index As Long) As String
  Dim sBuf As String, n As Long
  n = 256
  sBuf = String$(n, vbNullChar)
  If PdhLookupPerfNameByIndex(vbNullString, Index, sBuf, n) <> 0 Then Exit Function
  n = InStr(1, sBuf, vbNullChar)
  If n > 1 Then PerfName = Left$(sBuf, (n - 1))
End Function

'The value of a single counter, or Default if it has none this time.
Private Function ReadValue(hCounter As Long, Default As Single) As Single
  Dim v As PDH_FMT_COUNTERVALUE
  ReadValue = Default
  If hCounter = 0 Then Exit Function
  If PdhGetFormattedCounterValue(hCounter, PDH_FMT, 0, v) <> 0 Then Exit Function
  If (v.CStatus = 0 Or v.CStatus = PDH_CSTATUS_NEW_DATA) Then ReadValue = Clamp100(v.DoubleValue)
End Function

'Reads all instances of a wildcard counter into m_ItemName/m_ItemValue/m_ItemCount (only valid ones).
Private Sub ReadArray(hCounter As Long)
  Dim r As Long, nSize As Long, nItems As Long, i As Long, nOff As Long
  Dim pName As Long, nStatus As Long, dValue As Double
  m_ItemCount = 0
  If hCounter = 0 Then Exit Sub
  nSize = m_BufSize
  If nSize > 0 Then
    r = PdhGetFormattedCounterArray(hCounter, PDH_FMT, nSize, nItems, m_Buf(0))
  Else
    r = PdhGetFormattedCounterArray(hCounter, PDH_FMT, nSize, nItems, ByVal 0&)
  End If
  If r = PDH_MORE_DATA Then
    m_BufSize = (nSize + 1024)  'some room, so a new process does not reallocate at once
    ReDim m_Buf(0 To (m_BufSize - 1)) As Byte
    nSize = m_BufSize
    r = PdhGetFormattedCounterArray(hCounter, PDH_FMT, nSize, nItems, m_Buf(0))
  End If
  If (r <> 0 Or nItems < 1) Then Exit Sub
  If nItems > m_ItemSize Then
    m_ItemSize = (nItems + 16)
    ReDim m_ItemName(0 To (m_ItemSize - 1)) As String
    ReDim m_ItemValue(0 To (m_ItemSize - 1)) As Double
  End If
  For i = 0 To (nItems - 1)
    nOff = (i * ITEM_SIZE)
    If (nOff + ITEM_SIZE) > m_BufSize Then Exit For
    CopyMemory pName, m_Buf(nOff), 4
    CopyMemory nStatus, m_Buf(nOff + 8), 4
    CopyMemory dValue, m_Buf(nOff + 16), 8
    If (nStatus = 0 Or nStatus = PDH_CSTATUS_NEW_DATA) Then
      m_ItemName(m_ItemCount) = BufferString(pName)
      m_ItemValue(m_ItemCount) = dValue
      m_ItemCount = (m_ItemCount + 1)
    End If
  Next
End Sub

'An ANSI string inside m_Buf, given by its address.
Private Function BufferString(pAddress As Long) As String
  Dim nStart As Long, nEnd As Long, b() As Byte
  nStart = (pAddress - VarPtr(m_Buf(0)))
  If (nStart < 0 Or nStart >= m_BufSize) Then Exit Function
  nEnd = nStart
  Do While nEnd < m_BufSize
    If m_Buf(nEnd) = 0 Then Exit Do
    nEnd = (nEnd + 1)
  Loop
  If nEnd = nStart Then Exit Function
  ReDim b(0 To (nEnd - nStart - 1)) As Byte
  CopyMemory b(0), m_Buf(nStart), (nEnd - nStart)
  BufferString = StrConv(b, vbUnicode)
End Function

'--- Processor information ---

'Logical processors and the core each belongs to. Without GetLogicalProcessorInformation (Windows XP before
'SP3) every processor is its own core. VB6 is 32-bit: Windows shows it at most 32 processors.
Private Sub ReadCPULayout()
  Dim si As SYSTEM_INFO, i As Long, b As Long
  Dim bBuffer() As Byte, cbBuffer As Long, nEntries As Long, info As SYSTEM_LOGICAL_PROCESSOR_INFORMATION
  GetSystemInfo si
  CPUCount = si.dwNumberOfProcessors
  If CPUCount < 1 Then CPUCount = 1
  If CPUCount > MAX_CPUS Then CPUCount = MAX_CPUS
  CoreCount = 0
  For i = 0 To (MAX_CPUS - 1)
    CPUCore(i) = 0
  Next
  On Error GoTo NoLayout
  Call GetLogicalProcessorInformation(ByVal 0&, cbBuffer)
  If cbBuffer > 0 Then
    ReDim bBuffer(0 To (cbBuffer - 1)) As Byte
    If GetLogicalProcessorInformation(bBuffer(0), cbBuffer) <> 0 Then
      nEntries = (cbBuffer \ LenB(info))
      For i = 0 To (nEntries - 1)
        CopyMemory info, bBuffer(i * LenB(info)), LenB(info)
        If info.Relationship = 0 Then
          CoreCount = (CoreCount + 1)
          For b = 0 To 31
            If b < CPUCount Then
              If (info.ProcessorMask And MaskBit(b)) <> 0 Then CPUCore(b) = CoreCount
            End If
          Next
        End If
      Next
    End If
  End If
NoLayout:
  On Error GoTo 0
  For i = 0 To (CPUCount - 1)
    If CPUCore(i) = 0 Then
      CoreCount = (CoreCount + 1)
      CPUCore(i) = CoreCount
    End If
  Next
End Sub

Private Function MaskBit(BitIndex As Long) As Long
  If BitIndex = 31 Then
    MaskBit = &H80000000
  Else
    MaskBit = (2 ^ BitIndex)
  End If
End Function

Private Function ReadCPUName() As String
  Dim hKey As Long, nSize As Long, sValue As String, n As Long
  ReadCPUName = "Unknown processor"
  If RegOpenKeyEx(HKEY_LOCAL_MACHINE, "HARDWARE\DESCRIPTION\System\CentralProcessor\0", 0, KEY_READ, hKey) <> 0 Then Exit Function
  Call RegQueryValueEx(hKey, "ProcessorNameString", 0, 0, ByVal 0&, nSize)
  If nSize > 0 Then
    sValue = String$(nSize, vbNullChar)
    If RegQueryValueEx(hKey, "ProcessorNameString", 0, 0, ByVal sValue, nSize) = 0 Then
      n = InStr(1, sValue, vbNullChar)
      If n > 0 Then sValue = Left$(sValue, (n - 1))
      sValue = Trim$(sValue)
      If Len(sValue) > 0 Then ReadCPUName = sValue
    End If
  End If
  Call RegCloseKey(hKey)
End Function

'--- Small helpers ---

Private Function Clamp100(ByVal Value As Double) As Single
  If Value < 0 Then
    Clamp100 = 0
  ElseIf Value > 100 Then
    Clamp100 = 100
  Else
    Clamp100 = CSng(Value)
  End If
End Function

'A DWORD/SIZE_T read into a Long, as the unsigned number it is.
Private Function Unsigned(Value As Long) As Double
  If Value < 0 Then
    Unsigned = (CDbl(Value) + 4294967296#)
  Else
    Unsigned = CDbl(Value)
  End If
End Function
