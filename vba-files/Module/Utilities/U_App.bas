'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Opens applications And files, And gracefully closes matching apps.
' ==============================================================================

Option Explicit

Private Declare PtrSafe Function ShellExecute Lib "shell32" Alias "ShellExecuteW" (Byval hwnd As LongPtr, Byval Operation As LongPtr, Byval TargetFile As LongPtr, Byval Parameters As LongPtr, Byval WorkingDirectory As LongPtr, Byval ShowCommand As Long) As LongPtr
Private Declare PtrSafe Function CreateToolhelp32Snapshot Lib "kernel32" (Byval Flags As Long, Byval ProcessID As Long) As LongPtr
Private Declare PtrSafe Function Process32First Lib "kernel32" Alias "Process32FirstW" (Byval Snapshot As LongPtr, Byref Entry As Any) As Long
Private Declare PtrSafe Function Process32Next Lib "kernel32" Alias "Process32NextW" (Byval Snapshot As LongPtr, Byref Entry As Any) As Long
Private Declare PtrSafe Function OpenProcess Lib "kernel32" (Byval Access As Long, Byval InheritHandle As Long, Byval ProcessID As Long) As LongPtr
Private Declare PtrSafe Function QueryFullProcessImageName Lib "kernel32" Alias "QueryFullProcessImageNameW" (Byval Process As LongPtr, Byval Flags As Long, Byval ExeName As LongPtr, Byref Size As Long) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (Byval Handle As LongPtr) As Long
Private Declare PtrSafe Function EnumWindows Lib "user32" (Byval Callback As LongPtr, Byval Data As LongPtr) As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (Byval hwnd As LongPtr, Byref ProcessID As Long) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (Byval hwnd As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Byref Destination As Any, Byref Source As Any, Byval Length As LongPtr)

    Private Const TH32CS_SNAPPROCESS As Long = &H2
    Private Const PROCESS_QUERY_LIMITED_INFORMATION As Long = &H1000
    Private Const ERROR_NO_MORE_FILES As Long = 18
    Private Const SW_SHOWNORMAL As Long = 1

    Private mSearchProcesses As Dictionary
    Private mSearchWindows As Collection
    Private mCallbackErrorNumber As Long
    Private mCallbackErrorSource As String
    Private mCallbackErrorDescription As String

    ' ==============================================================================
    ' DESCRIPTION: Opens an executable by name/path, Or a file With its associated app.
    ' INPUTS:      AppPath (String) - Unquoted executable name, absolute path, Or file.
    '              Arguments (String) - Command-line arguments For an executable.
    '              WorkingDirectory (String) - Optional launch working directory.
    ' RETURNS:     None.
    ' ==============================================================================
Public Sub OpenApp(Byval AppPath As String, Optional Byval Arguments As String = "", Optional Byval WorkingDirectory As String = "")
    If Len(Trim$(AppPath)) = 0 Or InStr(AppPath, vbNullChar) > 0 Or _
    InStr(Arguments, vbNullChar) > 0 Or InStr(WorkingDirectory, vbNullChar) > 0 Then
    Err.Raise vbObjectError + 620, "U_App.OpenApp", "A nonblank target And arguments without null characters are required."
    End If

    Dim verb As String: verb = "open"
    Dim argumentPointer As LongPtr
    If Len(Arguments) > 0 Then argumentPointer = StrPtr(Arguments)
    Dim directoryPointer As LongPtr
    If Len(WorkingDirectory) > 0 Then directoryPointer = StrPtr(WorkingDirectory)
    Dim result As LongPtr
    result = ShellExecute(Application.hwnd, StrPtr(verb), StrPtr(AppPath), _
    argumentPointer, directoryPointer, SW_SHOWNORMAL)
    If result <= 32 Then
    Err.Raise vbObjectError + 621, "U_App.OpenApp", "Windows could Not open the target. Shell error: " & CStr(result) & "."
    End If
End Sub

' ==============================================================================
' DESCRIPTION: Posts graceful close requests To all windows of matching processes.
' INPUTS:      AppPath (String) - Executable name Or absolute executable path.
' RETURNS:     None.
' ==============================================================================
Public Sub CloseApp(Byval AppPath As String)
    If Not mSearchProcesses Is Nothing Then
    Err.Raise vbObjectError + 622, "U_App.CloseApp", "An application window search is already in progress."
    End If

    Dim normalized As String
    normalized = NormalizeAppIdentifier(AppPath)
    Dim processes As Dictionary
    Set processes = GetMatchingProcesses(normalized)
    If processes.Count = 0 Then Exit Sub

    On Error Goto Failed
    Set mSearchProcesses = processes
    Set mSearchWindows = New Collection
    mCallbackErrorNumber = 0
    mCallbackErrorSource = ""
    mCallbackErrorDescription = ""
    Dim enumerationResult As Long
    enumerationResult = EnumWindows(AddressOf U_App_WindowCallback, 0)
    If mCallbackErrorNumber <> 0 Then
    Err.Raise mCallbackErrorNumber, mCallbackErrorSource, mCallbackErrorDescription
    End If
    If enumerationResult = 0 Then
    Err.Raise vbObjectError + 623, "U_App.CloseApp", "Windows could Not enumerate application windows."
    End If

    Dim windows As Collection
    Set windows = mSearchWindows
    Set mSearchProcesses = Nothing
    Set mSearchWindows = Nothing

    Dim item As Variant
    For Each item In windows
    Dim hwnd As LongPtr: hwnd = item(0)
    Dim processID As Long
    ' Windows may disappear after enumeration; Do Not close a reused window handle.
    If IsWindow(hwnd) <> 0 Then
    If GetWindowThreadProcessId(hwnd, processID) = 0 Then
    If IsWindow(hwnd) <> 0 Then
    Err.Raise vbObjectError + 624, "U_App.CloseApp", "Windows could Not identify a target window's process."
    End If
    Elseif processID = item(1) Then
    U_Window.CloseWindow hwnd
    End If
    End If
    Next item
    Exit Sub

 Failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.Source
    Dim errorDescription As String: errorDescription = Err.Description
    Set mSearchProcesses = Nothing
    Set mSearchWindows = Nothing
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

' ==============================================================================
' DESCRIPTION: Collects windows of matching processes without raising across Win32.
' INPUTS:      hwnd (LongPtr) - Window supplied by Windows.
'              Data (LongPtr) - Unused callback context.
' RETURNS:     Long - One To continue enumeration; zero on a captured error.
' ==============================================================================
Public Function U_App_WindowCallback(Byval hwnd As LongPtr, Byval Data As LongPtr) As Long
    On Error Goto Failed
    If mSearchProcesses Is Nothing Then
    Err.Raise vbObjectError + 625, "U_App.U_App_WindowCallback", "No application window search is active."
    End If
    Dim processID As Long
    If GetWindowThreadProcessId(hwnd, processID) = 0 Then
    If IsWindow(hwnd) <> 0 Then
    Err.Raise vbObjectError + 624, "U_App.U_App_WindowCallback", "Windows could Not identify an enumerated window's process."
    End If
    Elseif mSearchProcesses.Exists(CStr(processID)) Then
    mSearchWindows.Add Array(hwnd, processID)
    End If
    U_App_WindowCallback = 1
    Exit Function

 Failed:
    mCallbackErrorNumber = Err.Number
    mCallbackErrorSource = Err.Source
    mCallbackErrorDescription = Err.Description
    U_App_WindowCallback = 0
End Function

' ==============================================================================
' DESCRIPTION: Validates an executable name Or normalizes an absolute path.
' INPUTS:      AppPath (String) - Executable identifier supplied To CloseApp.
' RETURNS:     String - Executable name Or normalized absolute path.
' ==============================================================================
Private Function NormalizeAppIdentifier(Byval AppPath As String) As String
    If Len(Trim$(AppPath)) = 0 Or InStr(AppPath, vbNullChar) > 0 Or _
    InStr(AppPath, """") > 0 Or InStr(AppPath, "*") > 0 Or InStr(AppPath, "?") > 0 Then
    Err.Raise vbObjectError + 626, "U_App.CloseApp", "An unquoted executable name Or absolute path without wildcards is required."
    End If
    Dim normalized As String: normalized = Replace(AppPath, "/", "\")
    If StrComp(Right$(normalized, 4), ".exe", vbTextCompare) <> 0 Then
    Err.Raise vbObjectError + 626, "U_App.CloseApp", "The application identifier must end in .exe."
    End If

    If InStr(normalized, "\") > 0 Or InStr(normalized, ":") > 0 Then
    If Mid$(normalized, 2, 2) <> ":\" And Left$(normalized, 2) <> "\\" Then
    Err.Raise vbObjectError + 626, "U_App.CloseApp", "Use an absolute executable path Or an executable name without directories."
    End If
    Dim fso As New FileSystemObject
    normalized = fso.GetAbsolutePathName(normalized)
    End If
    NormalizeAppIdentifier = normalized
End Function

' ==============================================================================
' DESCRIPTION: Collects process IDs matching a Case-insensitive executable name/path.
' INPUTS:      AppPath (String) - Validated application identifier.
' RETURNS:     Dictionary - Matching process IDs keyed by their string values.
' ==============================================================================
Private Function GetMatchingProcesses(Byval AppPath As String) As Dictionary
    Dim matches As New Dictionary
    Dim fso As New FileSystemObject
    Dim exeName As String: exeName = fso.GetFileName(AppPath)
    Dim matchPath As Boolean: matchPath = (InStr(AppPath, "\") > 0)
    Dim snapshot As LongPtr
    snapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
    If snapshot = -1 Then
    Err.Raise vbObjectError + 627, "U_App.CloseApp", "Windows could Not take a process snapshot."
    End If
    On Error Goto Failed

    ' Serialize PROCESSENTRY32W explicitly To avoid VBA UDT alignment differences.
    Dim entrySize As Long
    Dim nameOffset As Long
    #If Win64 Then
    entrySize = 568
    nameOffset = 44
    #Else
    entrySize = 556
    nameOffset = 36
    #End If
    Dim entry() As Byte
    ReDim entry(0 To entrySize - 1)
    CopyMemory entry(0), entrySize, 4
    Dim hasEntry As Long
    hasEntry = Process32First(snapshot, entry(0))
    Dim lastError As Long: lastError = Err.LastDllError
    Do While hasEntry <> 0
    Dim processID As Long
    CopyMemory processID, entry(8), 4
    Dim nameBuffer As String: nameBuffer = String$(260, vbNullChar)
    CopyMemory Byval StrPtr(nameBuffer), entry(nameOffset), 520
    Dim processName As String
    processName = Left$(nameBuffer, InStr(nameBuffer, vbNullChar) - 1)
    If StrComp(processName, exeName, vbTextCompare) = 0 Then
    Dim isMatch As Boolean: isMatch = True
    If matchPath Then isMatch = (StrComp(GetProcessPath(processID), AppPath, vbTextCompare) = 0)
    If isMatch Then matches.Add CStr(processID), processID
    End If
    hasEntry = Process32Next(snapshot, entry(0))
    lastError = Err.LastDllError
    Loop
    If lastError <> ERROR_NO_MORE_FILES Then
    Err.Raise vbObjectError + 628, "U_App.CloseApp", "Windows could Not enumerate processes. Windows error: " & CStr(lastError) & "."
    End If
    If CloseHandle(snapshot) = 0 Then
    Err.Raise vbObjectError + 629, "U_App.CloseApp", "Windows could Not release the process snapshot."
    End If
    snapshot = 0
    Set GetMatchingProcesses = matches
    Exit Function

 Failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.Source
    Dim errorDescription As String: errorDescription = Err.Description
    If snapshot <> 0 Then
    If CloseHandle(snapshot) = 0 Then errorDescription = errorDescription & " Releasing the snapshot also failed."
    End If
    Err.Raise errorNumber, errorSource, errorDescription
End Function

' ==============================================================================
' DESCRIPTION: Reads a process executable's full Win32 path using a temporary handle.
' INPUTS:      ProcessID (Long) - Process whose image path is required.
' RETURNS:     String - Full executable path; raises on access Or query failure.
' ==============================================================================
Private Function GetProcessPath(Byval ProcessID As Long) As String
    Dim process As LongPtr
    process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, 0, ProcessID)
    If process = 0 Then
    Err.Raise vbObjectError + 630, "U_App.CloseApp", "Windows could Not inspect process " & CStr(ProcessID) & ". It may have exited Or access was denied."
    End If
    On Error Goto Failed
    Dim size As Long: size = 32768
    Dim path As String: path = String$(size, vbNullChar)
    If QueryFullProcessImageName(process, 0, StrPtr(path), size) = 0 Then
    Err.Raise vbObjectError + 631, "U_App.CloseApp", "Windows could Not read the executable path of process " & CStr(ProcessID) & "."
    End If
    If CloseHandle(process) = 0 Then
    Err.Raise vbObjectError + 632, "U_App.CloseApp", "Windows could Not release a process handle."
    End If
    process = 0
    GetProcessPath = Left$(path, size)
    Exit Function

 Failed:
    Dim errorNumber As Long: errorNumber = Err.Number
    Dim errorSource As String: errorSource = Err.Source
    Dim errorDescription As String: errorDescription = Err.Description
    If process <> 0 Then
    If CloseHandle(process) = 0 Then errorDescription = errorDescription & " Releasing the process handle also failed."
    End If
    Err.Raise errorNumber, errorSource, errorDescription
End Function
