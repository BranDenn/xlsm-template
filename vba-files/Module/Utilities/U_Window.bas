'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Identifies, activates, moves, snaps, and closes application windows.
' ==============================================================================

Option Explicit

Public Enum WindowPositionPreset
	WindowTopLeft = 0
	WindowTopCenter = 1
	WindowTopRight = 2
	WindowMiddleLeft = 3
	WindowCenter = 4
	WindowMiddleRight = 5
	WindowBottomLeft = 6
	WindowBottomCenter = 7
	WindowBottomRight = 8
End Enum

Public Enum WindowSnapPreset
	SnapLeft = 0
	SnapRight = 1
	SnapTopLeft = 2
	SnapTopRight = 3
	SnapBottomLeft = 4
	SnapBottomRight = 5
End Enum

Private Type WindowRect
	Left As Long
	Top As Long
	Right As Long
	Bottom As Long
End Type

Private Type MonitorInfo
	Size As Long
	Monitor As WindowRect
	Work As WindowRect
	Flags As Long
End Type

Private Type MonitorSearch
	CurrentIndex As Long
	WantedIndex As Long
	Result As LongPtr
End Type

Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowW" (ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef Rect As WindowRect) As Long
Private Declare PtrSafe Function GetAncestor Lib "user32" (ByVal hwnd As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsZoomed Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal Command As Long) As Long
Private Declare PtrSafe Function PostMessage Lib "user32" Alias "PostMessageW" (ByVal hwnd As LongPtr, ByVal Message As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal VirtualKey As Long) As Integer
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal InsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, ByVal Height As Long, ByVal Flags As Long) As Long
Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal Flags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoW" (ByVal Monitor As LongPtr, ByRef Info As MonitorInfo) As Long
Private Declare PtrSafe Function EnumDisplayMonitors Lib "user32" (ByVal DC As LongPtr, ByVal ClipRect As LongPtr, ByVal Callback As LongPtr, ByVal Data As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As LongPtr)

Private Const GA_ROOT As Long = 2
Private Const MONITOR_DEFAULTTONEAREST As Long = 2
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_NOACTIVATE As Long = &H10
Private Const SW_RESTORE As Long = 9
Private Const WM_CLOSE As Long = &H10

' ==============================================================================
' DESCRIPTION: Brings Excel and this workbook to the foreground.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub FocusExcel()
	Dim foregroundResult As Long

	' Safely turn off any active Excel copy markers (marching ants)
	Application.CutCopyMode = False

	' 1. Force the Windows OS to bring the Excel application window to the front
	foregroundResult = SetForegroundWindow(Application.hwnd)

	' 2. Tell Excel to bring this specific macro workbook into active focus
	ThisWorkbook.Activate

	If foregroundResult = 0 Then
		Err.Raise vbObjectError + 557, "U_Window.FocusExcel", "Windows did not allow Excel to become the foreground window."
	End If

	' 3. Give Windows a microsecond breather to finish rendering the window slide
	DoEvents
End Sub

' ==============================================================================
' DESCRIPTION: Returns a window handle by title; raises an error if no window matches.
' INPUTS:      WindowTitle (String) - Exact title of the window to find.
' RETURNS:     LongPtr - Handle of the matching window.
'==============================================================================
Public Function GetWindow(ByVal WindowTitle As String) As LongPtr
	If Len(WindowTitle) = 0 Then
		Err.Raise vbObjectError + 558, "U_Window.GetWindow", "A nonempty window title is required."
	End If

	Dim hwnd As LongPtr
	hwnd = FindWindow(0, StrPtr(WindowTitle))

	If hwnd = 0 Then
		Err.Raise vbObjectError + 558, "U_Window.GetWindow", "No window was found with the supplied title."
	End If

	GetWindow = hwnd
End Function

' ==============================================================================
' DESCRIPTION: Checks whether a window with the exact supplied title exists.
' INPUTS:      WindowTitle (String) - Nonempty title of the window to find.
' RETURNS:     Boolean - True if a matching window exists; otherwise False.
'==============================================================================
Public Function WindowExists(ByVal WindowTitle As String) As Boolean
	If Len(WindowTitle) = 0 Then
		Err.Raise vbObjectError + 610, "U_Window.WindowExists", "A nonempty window title is required."
	End If

	WindowExists = (FindWindow(0, StrPtr(WindowTitle)) <> 0)
End Function

' ==============================================================================
' DESCRIPTION: Posts a graceful close request without waiting for the window to exit.
' INPUTS:      hwnd (LongPtr) - Valid top-level window to close.
' RETURNS:     None.
'==============================================================================
Public Sub CloseWindow(ByVal hwnd As LongPtr)
	If IsWindow(hwnd) = 0 Or GetAncestor(hwnd, GA_ROOT) <> hwnd Then
		Err.Raise vbObjectError + 611, "U_Window.CloseWindow", "A valid top-level window is required."
	End If
	If PostMessage(hwnd, WM_CLOSE, 0, 0) = 0 Then
		Err.Raise vbObjectError + 612, "U_Window.CloseWindow", "Windows could not post the close request."
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Restores and activates a window, then sends native Windows Snap keys.
' INPUTS:      hwnd (LongPtr) - Visible top-level window to snap on its current monitor.
'              Preset (WindowSnapPreset) - Left/right half or one of four corners.
' RETURNS:     None.
'==============================================================================
Public Sub SnapWindow(ByVal hwnd As LongPtr, ByVal Preset As WindowSnapPreset)
	If Preset < SnapLeft Or Preset > SnapBottomRight Then
		Err.Raise vbObjectError + 613, "U_Window.SnapWindow", "The window Snap preset is invalid."
	End If
	If IsWindow(hwnd) = 0 Or GetAncestor(hwnd, GA_ROOT) <> hwnd Or IsWindowVisible(hwnd) = 0 Then
		Err.Raise vbObjectError + 614, "U_Window.SnapWindow", "A visible top-level window is required."
	End If

	Dim modifier As Variant
	For Each modifier In Array(&H10, &H11, &H12, &H5B, &H5C)
		If (GetAsyncKeyState(CLng(modifier)) And &H8000) <> 0 Then
			Err.Raise vbObjectError + 615, "U_Window.SnapWindow", "Release Shift, Ctrl, Alt, and Windows keys before snapping."
		End If
	Next modifier

	Dim previousVisibility As Long
	previousVisibility = ShowWindow(hwnd, SW_RESTORE)
	If IsIconic(hwnd) <> 0 Or IsZoomed(hwnd) <> 0 Then
		Err.Raise vbObjectError + 616, "U_Window.SnapWindow", "Windows could not restore the target window."
	End If
	FocusWindow hwnd
	If GetForegroundWindow() <> hwnd Then
		Err.Raise vbObjectError + 617, "U_Window.SnapWindow", "The target window did not retain foreground focus."
	End If

	Dim horizontal As String
	Select Case Preset
		Case SnapLeft, SnapTopLeft, SnapBottomLeft
			horizontal = "{LEFT}"
		Case Else
			horizontal = "{RIGHT}"
	End Select

	Dim vertical As String
	Select Case Preset
		Case SnapTopLeft, SnapTopRight
			vertical = "{UP}"
		Case SnapBottomLeft, SnapBottomRight
			vertical = "{DOWN}"
	End Select

	U_Keyboard.SendWindowsArrow horizontal, vertical
End Sub

' ==============================================================================
' DESCRIPTION: Brings the window with the specified handle to the foreground.
' INPUTS:      hwnd (LongPtr) - Handle of the window to activate.
' RETURNS:     None.
'==============================================================================
Public Sub FocusWindow(ByVal hwnd As LongPtr)
	If SetForegroundWindow(hwnd) = 0 Then
		Err.Raise vbObjectError + 559, "U_Window.FocusWindow", "Windows did not allow the requested window to become foreground."
	End If

	DoEvents
End Sub

' ==============================================================================
' DESCRIPTION: Returns the handle of the current foreground window.
' INPUTS:      None.
' RETURNS:     LongPtr - Handle of the foreground window.
'==============================================================================
Public Function GetFocusedWindow() As LongPtr
	' Returns the handle (hwnd) of the currently focused window
	GetFocusedWindow = GetForegroundWindow()
End Function

' ==============================================================================
' DESCRIPTION: Moves a restored top-level window to a screen position without resizing it.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              X (Long) - Screen coordinate of the window's left edge.
'              Y (Long) - Screen coordinate of the window's top edge.
' RETURNS:     None.
'==============================================================================
Public Sub MoveWindow(ByVal hwnd As LongPtr, ByVal X As Long, ByVal Y As Long)
	Dim Rect As WindowRect
	GetMovableWindowRect hwnd, Rect
	SetWindowPosition hwnd, X, Y, Rect
End Sub

' ==============================================================================
' DESCRIPTION: Aligns a restored window within a monitor's work area without resizing it.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              Preset (WindowPositionPreset) - One of the nine work-area positions.
'              MonitorIndex (Long) - Zero-based monitor index, or -1 for the current monitor.
' RETURNS:     None.
'==============================================================================
Public Sub MoveWindowPreset(ByVal hwnd As LongPtr, ByVal Preset As WindowPositionPreset, Optional ByVal MonitorIndex As Long = -1)
	If Preset < WindowTopLeft Or Preset > WindowBottomRight Then
		Err.Raise vbObjectError + 580, "U_Window.MoveWindowPreset", "The window position preset is invalid."
	End If
	If MonitorIndex < -1 Then
		Err.Raise vbObjectError + 581, "U_Window.MoveWindowPreset", "The monitor index must be -1 or a zero-based index."
	End If

	Dim Rect As WindowRect
	GetMovableWindowRect hwnd, Rect

	Dim monitorHandle As LongPtr
	If MonitorIndex = -1 Then
		monitorHandle = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST)
		If monitorHandle = 0 Then
			Err.Raise vbObjectError + 582, "U_Window.MoveWindowPreset", "Windows could not identify the window's monitor."
		End If
	Else
		monitorHandle = GetMonitorByIndex(MonitorIndex)
	End If

	Dim Info As MonitorInfo
	Info.Size = LenB(Info)
	If GetMonitorInfo(monitorHandle, Info) = 0 Then
		Err.Raise vbObjectError + 585, "U_Window.MoveWindowPreset", "Windows could not get the monitor work area."
	End If

	Dim windowWidth As Double: windowWidth = CDbl(Rect.Right) - CDbl(Rect.Left)
	Dim windowHeight As Double: windowHeight = CDbl(Rect.Bottom) - CDbl(Rect.Top)
	Dim availableWidth As Double: availableWidth = CDbl(Info.Work.Right) - CDbl(Info.Work.Left) - windowWidth
	Dim availableHeight As Double: availableHeight = CDbl(Info.Work.Bottom) - CDbl(Info.Work.Top) - windowHeight
	If windowWidth <= 0 Or windowHeight <= 0 Or availableWidth < 0 Or availableHeight < 0 Then
		Err.Raise vbObjectError + 586, "U_Window.MoveWindowPreset", "The window must have a positive size and fit within the monitor work area."
	End If

	Dim X As Double: X = Info.Work.Left
	Dim Y As Double: Y = Info.Work.Top
	Select Case Preset
		Case WindowTopCenter, WindowCenter, WindowBottomCenter
			X = X + Fix(availableWidth / 2)
		Case WindowTopRight, WindowMiddleRight, WindowBottomRight
			X = X + availableWidth
	End Select
	Select Case Preset
		Case WindowMiddleLeft, WindowCenter, WindowMiddleRight
			Y = Y + Fix(availableHeight / 2)
		Case WindowBottomLeft, WindowBottomCenter, WindowBottomRight
			Y = Y + availableHeight
	End Select

	SetWindowPosition hwnd, CLng(X), CLng(Y), Rect
End Sub

' ==============================================================================
' DESCRIPTION: Returns a monitor handle for a zero-based Windows enumeration index.
' INPUTS:      MonitorIndex (Long) - Zero-based monitor index.
' RETURNS:     LongPtr - Handle of the selected monitor.
'==============================================================================
Public Function GetMonitorByIndex(ByVal MonitorIndex As Long) As LongPtr
	If MonitorIndex < 0 Then
		Err.Raise vbObjectError + 592, "U_Window.GetMonitorByIndex", "The monitor index must be zero or greater."
	End If

	Dim Search As MonitorSearch
	Search.WantedIndex = MonitorIndex
	Dim enumerationResult As Long
	enumerationResult = EnumDisplayMonitors(0, 0, AddressOf U_Window_MonitorCallback, VarPtr(Search))
	If Search.Result = 0 Then
		If enumerationResult = 0 Then
			Err.Raise vbObjectError + 583, "U_Window.GetMonitorByIndex", "Windows could not enumerate monitors."
		End If
		Err.Raise vbObjectError + 584, "U_Window.GetMonitorByIndex", "The monitor index is out of range."
	End If
	GetMonitorByIndex = Search.Result
End Function

' ==============================================================================
' DESCRIPTION: Finds a monitor by its zero-based Windows enumeration index.
' INPUTS:      Monitor (LongPtr) - Handle of the enumerated monitor.
'              DC (LongPtr) - Monitor device context supplied by Windows.
'              Rect (LongPtr) - Pointer to the monitor rectangle supplied by Windows.
'              Data (LongPtr) - Pointer to the monitor search state.
' RETURNS:     Long - Zero when the requested monitor is found; otherwise one.
'==============================================================================
Public Function U_Window_MonitorCallback(ByVal Monitor As LongPtr, ByVal DC As LongPtr, ByVal Rect As LongPtr, ByVal Data As LongPtr) As Long
	Dim Search As MonitorSearch
	CopyMemory Search, ByVal Data, LenB(Search)
	If Search.CurrentIndex = Search.WantedIndex Then
		Search.Result = Monitor
		CopyMemory ByVal Data, Search, LenB(Search)
		U_Window_MonitorCallback = 0
	Else
		Search.CurrentIndex = Search.CurrentIndex + 1
		CopyMemory ByVal Data, Search, LenB(Search)
		U_Window_MonitorCallback = 1
	End If
End Function

' ==============================================================================
' DESCRIPTION: Validates a restored top-level window and reads its outer rectangle.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              Rect (WindowRect) - Receives the window's screen rectangle.
' RETURNS:     None.
'==============================================================================
Private Sub GetMovableWindowRect(ByVal hwnd As LongPtr, ByRef Rect As WindowRect)
	If hwnd = 0 Or GetWindowRect(hwnd, Rect) = 0 Or GetAncestor(hwnd, GA_ROOT) <> hwnd Then
		Err.Raise vbObjectError + 587, "U_Window.GetMovableWindowRect", "A valid top-level window is required."
	End If
	If IsIconic(hwnd) <> 0 Or IsZoomed(hwnd) <> 0 Then
		Err.Raise vbObjectError + 588, "U_Window.GetMovableWindowRect", "Restore the window before moving it."
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Moves a window and checks its resulting position and size.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              X (Long) - Desired left screen coordinate.
'              Y (Long) - Desired top screen coordinate.
'              Original (WindowRect) - Window rectangle before the move.
' RETURNS:     None.
'==============================================================================
Private Sub SetWindowPosition(ByVal hwnd As LongPtr, ByVal X As Long, ByVal Y As Long, ByRef Original As WindowRect)
	If SetWindowPos(hwnd, 0, X, Y, 0, 0, SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE) = 0 Then
		Err.Raise vbObjectError + 589, "U_Window.SetWindowPosition", "Windows could not move the window."
	End If

	Dim Result As WindowRect
	If GetWindowRect(hwnd, Result) = 0 Then
		Err.Raise vbObjectError + 590, "U_Window.SetWindowPosition", "Windows could not verify the window position."
	End If
	If Result.Left <> X Or Result.Top <> Y Or _
		CDbl(Result.Right) - CDbl(Result.Left) <> CDbl(Original.Right) - CDbl(Original.Left) Or _
		CDbl(Result.Bottom) - CDbl(Result.Top) <> CDbl(Original.Bottom) - CDbl(Original.Top) Then
		Err.Raise vbObjectError + 591, "U_Window.SetWindowPosition", "The window did not retain the requested position and size."
	End If
End Sub
