Attribute VB_Name = "U_Window"
'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Finds, waits for, activates, changes state, resizes, moves, snaps, And closes application windows.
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

Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowW" (Byval lpClassName As LongPtr, Byval lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (Byval hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (Byval hwnd As LongPtr, Byref Rect As WindowRect) As Long
Private Declare PtrSafe Function GetAncestor Lib "user32" (Byval hwnd As LongPtr, Byval Flags As Long) As LongPtr
Private Declare PtrSafe Function IsIconic Lib "user32" (Byval hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsZoomed Lib "user32" (Byval hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (Byval hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (Byval hwnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (Byval hwnd As LongPtr, Byval Command As Long) As Long
Private Declare PtrSafe Function PostMessage Lib "user32" Alias "PostMessageW" (Byval hwnd As LongPtr, Byval Message As Long, Byval wParam As LongPtr, Byval lParam As LongPtr) As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (Byval VirtualKey As Long) As Integer
Private Declare PtrSafe Function SetWindowPos Lib "user32" (Byval hwnd As LongPtr, Byval InsertAfter As LongPtr, Byval X As Long, Byval Y As Long, Byval Width As Long, Byval Height As Long, Byval Flags As Long) As Long
Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (Byval hwnd As LongPtr, Byval Flags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoW" (Byval Monitor As LongPtr, Byref Info As MonitorInfo) As Long
Private Declare PtrSafe Function EnumDisplayMonitors Lib "user32" (Byval DC As LongPtr, Byval ClipRect As LongPtr, Byval Callback As LongPtr, Byval Data As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Byref Destination As Any, Byref Source As Any, Byval Length As LongPtr)

Private Const GA_ROOT As Long = 2
Private Const MONITOR_DEFAULTTONEAREST As Long = 2
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_NOACTIVATE As Long = &H10
Private Const SW_MAXIMIZE As Long = 3
Private Const SW_MINIMIZE As Long = 6
Private Const SW_RESTORE As Long = 9
Private Const WM_CLOSE As Long = &H10

' ==============================================================================
' DESCRIPTION: Brings Excel And this workbook To the foreground.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub FocusExcel()
	Dim foregroundResult As Long

	' Safely turn off any active Excel copy markers (marching ants)
	Application.CutCopyMode = False

	' 1. Force the Windows OS To bring the Excel application window To the front
	foregroundResult = SetForegroundWindow(Application.hwnd)

	' 2. Tell Excel To bring this specific macro workbook into active focus
	ThisWorkbook.Activate

	If foregroundResult = 0 Then
		Err.Raise vbObjectError + 557, "U_Window.FocusExcel", "Windows did Not allow Excel To become the foreground window."
	End If

	' 3. Give Windows a microsecond breather To finish rendering the window slide
	DoEvents
End Sub

' ==============================================================================
' DESCRIPTION: Returns a window handle by title; raises an error If no window matches.
' INPUTS:      WindowTitle (String) - Exact title of the window To find.
' RETURNS:     LongPtr - Handle of the matching window.
' ==============================================================================
Public Function GetWindow(Byval WindowTitle As String) As LongPtr
	If Len(WindowTitle) = 0 Then
		Err.Raise vbObjectError + 558, "U_Window.GetWindow", "A nonempty window title is required."
	End If

	Dim hwnd As LongPtr
	hwnd = FindWindow(0, StrPtr(WindowTitle))

	If hwnd = 0 Then
		Err.Raise vbObjectError + 558, "U_Window.GetWindow", "No window was found With the supplied title."
	End If

	GetWindow = hwnd
End Function

' ==============================================================================
' DESCRIPTION: Checks whether a window With the exact supplied title exists.
' INPUTS:      WindowTitle (String) - Nonempty title of the window To find.
' RETURNS:     Boolean - True If a matching window exists; otherwise False.
' ==============================================================================
Public Function WindowExists(Byval WindowTitle As String) As Boolean
	If Len(WindowTitle) = 0 Then
		Err.Raise vbObjectError + 610, "U_Window.WindowExists", "A nonempty window title is required."
	End If

	WindowExists = (FindWindow(0, StrPtr(WindowTitle)) <> 0)
End Function

' ==============================================================================
' DESCRIPTION: Waits for a window with an exact title, or raises when the timeout expires.
' INPUTS:      WindowTitle (String) - Exact title of the window to find.
'              TimeoutMilliseconds (Long, Optional) - Maximum wait; defaults to 10000.
' RETURNS:     LongPtr - Handle of the matching window.
' ==============================================================================
Public Function WaitForWindow(Byval WindowTitle As String, Optional Byval TimeoutMilliseconds As Long = 10000) As LongPtr
	If Len(WindowTitle) = 0 Then
		Err.Raise vbObjectError + 653, "U_Window.WaitForWindow", "A nonempty window title is required."
	End If
	If TimeoutMilliseconds < 0 Then
		Err.Raise vbObjectError + 654, "U_Window.WaitForWindow", "TimeoutMilliseconds must be zero or greater."
	End If

	Const PollIntervalMilliseconds As Long = 50
	Dim started As Double: started = U_Time.StartTimer()
	Dim elapsedMilliseconds As Double
	Dim waitMilliseconds As Long
	Dim hwnd As LongPtr
	Do
		hwnd = FindWindow(0, StrPtr(WindowTitle))
		If hwnd <> 0 Then
			WaitForWindow = hwnd
			Exit Function
		End If
		elapsedMilliseconds = U_Time.GetTimeTaken(started) * 1000
		If elapsedMilliseconds >= TimeoutMilliseconds Then Exit Do

		DoEvents
		waitMilliseconds = PollIntervalMilliseconds
		If TimeoutMilliseconds - elapsedMilliseconds < waitMilliseconds Then
			waitMilliseconds = CLng(Fix(TimeoutMilliseconds - elapsedMilliseconds))
			If waitMilliseconds < 1 Then waitMilliseconds = 1
		End If
		U_Time.WaitMilliseconds waitMilliseconds
	Loop

	Err.Raise vbObjectError + 655, "U_Window.WaitForWindow", _
		"Timed out waiting for window: " & WindowTitle
End Function

' ==============================================================================
' DESCRIPTION: Posts a graceful close request without waiting For the window To Exit.
' INPUTS:      hwnd (LongPtr) - Valid top-level window To close.
' RETURNS:     None.
' ==============================================================================
Public Sub CloseWindow(Byval hwnd As LongPtr)
	If IsWindow(hwnd) = 0 Or GetAncestor(hwnd, GA_ROOT) <> hwnd Then
		Err.Raise vbObjectError + 611, "U_Window.CloseWindow", "A valid top-level window is required."
	End If
	If PostMessage(hwnd, WM_CLOSE, 0, 0) = 0 Then
		Err.Raise vbObjectError + 612, "U_Window.CloseWindow", "Windows could Not post the close request."
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Minimizes a visible top-level window; Windows activates another window.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
' RETURNS:     None.
' ==============================================================================
Public Sub MinimizeWindow(Byval hwnd As LongPtr)
	SetWindowState hwnd, SW_MINIMIZE, "U_Window.MinimizeWindow"
End Sub

' ==============================================================================
' DESCRIPTION: Maximizes a visible top-level window And requests activation.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
' RETURNS:     None.
' ==============================================================================
Public Sub MaximizeWindow(Byval hwnd As LongPtr)
	SetWindowState hwnd, SW_MAXIMIZE, "U_Window.MaximizeWindow"
End Sub

' ==============================================================================
' DESCRIPTION: Restores a visible top-level window To normal size And requests activation.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
' RETURNS:     None.
' ==============================================================================
Public Sub RestoreWindow(Byval hwnd As LongPtr)
	SetWindowState hwnd, SW_RESTORE, "U_Window.RestoreWindow"
End Sub

' ==============================================================================
' DESCRIPTION: Changes a visible top-level window's state And verifies the result.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              Command (Long) - Windows show command For the requested state.
'              ErrorSource (String) - Source To report If the operation fails.
' RETURNS:     None.
' ==============================================================================
Private Sub SetWindowState(Byval hwnd As LongPtr, Byval Command As Long, Byval ErrorSource As String)
	If IsWindow(hwnd) = 0 Or GetAncestor(hwnd, GA_ROOT) <> hwnd Or IsWindowVisible(hwnd) = 0 Then
		Err.Raise vbObjectError + 633, ErrorSource, "A visible top-level window is required."
	End If
	If Command <> SW_MINIMIZE And Command <> SW_MAXIMIZE And Command <> SW_RESTORE Then
		Err.Raise vbObjectError + 634, ErrorSource, "The window state command is invalid."
	End If

	Dim previousVisibility As Long
	previousVisibility = ShowWindow(hwnd, Command)
	If IsWindow(hwnd) = 0 Or IsWindowVisible(hwnd) = 0 Then
		Err.Raise vbObjectError + 634, ErrorSource, "Windows could Not verify the target window's state."
	End If

	Select Case Command
		Case SW_MINIMIZE
			If IsIconic(hwnd) = 0 Then Err.Raise vbObjectError + 634, ErrorSource, "Windows could Not minimize the target window."
		Case SW_MAXIMIZE
			If IsZoomed(hwnd) = 0 Then Err.Raise vbObjectError + 634, ErrorSource, "Windows could Not maximize the target window."
		Case SW_RESTORE
			If IsIconic(hwnd) <> 0 Or IsZoomed(hwnd) <> 0 Then
				Err.Raise vbObjectError + 634, ErrorSource, "Windows could Not restore the target window."
			End If
	End Select
End Sub

' ==============================================================================
' DESCRIPTION: Restores And activates a window, Then sends native Windows Snap keys.
' INPUTS:      hwnd (LongPtr) - Visible top-level window To snap on its current monitor.
'              Preset (WindowSnapPreset) - Left/right half Or one of four corners.
' RETURNS:     None.
' ==============================================================================
Public Sub SnapWindow(Byval hwnd As LongPtr, Byval Preset As WindowSnapPreset)
	If Preset < SnapLeft Or Preset > SnapBottomRight Then
		Err.Raise vbObjectError + 613, "U_Window.SnapWindow", "The window Snap preset is invalid."
	End If
	If IsWindow(hwnd) = 0 Or GetAncestor(hwnd, GA_ROOT) <> hwnd Or IsWindowVisible(hwnd) = 0 Then
		Err.Raise vbObjectError + 614, "U_Window.SnapWindow", "A visible top-level window is required."
	End If

	Dim modifier As Variant
	For Each modifier In Array(&H10, &H11, &H12, &H5B, &H5C)
		If (GetAsyncKeyState(CLng(modifier)) And &H8000) <> 0 Then
			Err.Raise vbObjectError + 615, "U_Window.SnapWindow", "Release Shift, Ctrl, Alt, And Windows keys before snapping."
		End If
	Next modifier

	Dim previousVisibility As Long
	previousVisibility = ShowWindow(hwnd, SW_RESTORE)
	If IsIconic(hwnd) <> 0 Or IsZoomed(hwnd) <> 0 Then
		Err.Raise vbObjectError + 616, "U_Window.SnapWindow", "Windows could Not restore the target window."
	End If
	FocusWindow hwnd
	If GetForegroundWindow() <> hwnd Then
		Err.Raise vbObjectError + 617, "U_Window.SnapWindow", "The target window did Not retain foreground focus."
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
' DESCRIPTION: Brings the window With the specified handle To the foreground.
' INPUTS:      hwnd (LongPtr) - Handle of the window To activate.
' RETURNS:     None.
' ==============================================================================
Public Sub FocusWindow(Byval hwnd As LongPtr)
	If SetForegroundWindow(hwnd) = 0 Then
		Err.Raise vbObjectError + 559, "U_Window.FocusWindow", "Windows did Not allow the requested window To become foreground."
	End If

	DoEvents
End Sub

' ==============================================================================
' DESCRIPTION: Returns the handle of the current foreground window.
' INPUTS:      None.
' RETURNS:     LongPtr - Handle of the foreground window.
' ==============================================================================
Public Function GetFocusedWindow() As LongPtr
	' Returns the handle (hwnd) of the currently focused window
	GetFocusedWindow = GetForegroundWindow()
End Function

' ==============================================================================
' DESCRIPTION: Moves a restored top-level window To a screen position without resizing it.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              X (Long) - Screen coordinate of the window's left edge.
'              Y (Long) - Screen coordinate of the window's top edge.
' RETURNS:     None.
' ==============================================================================
Public Sub MoveWindow(Byval hwnd As LongPtr, Byval X As Long, Byval Y As Long)
	Dim Rect As WindowRect
	GetMovableWindowRect hwnd, Rect
	SetWindowPosition hwnd, X, Y, Rect
End Sub

' ==============================================================================
' DESCRIPTION: Resizes a restored top-level window without moving Or activating it.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              Width (Long) - Positive outer window width in pixels.
'              Height (Long) - Positive outer window height in pixels.
' RETURNS:     None.
' ==============================================================================
Public Sub ResizeWindow(Byval hwnd As LongPtr, Byval Width As Long, Byval Height As Long)
	If Width <= 0 Or Height <= 0 Then
		Err.Raise vbObjectError + 635, "U_Window.ResizeWindow", "The window width And height must be positive."
	End If

	Dim Original As WindowRect
	GetMovableWindowRect hwnd, Original
	If SetWindowPos(hwnd, 0, 0, 0, Width, Height, SWP_NOMOVE Or SWP_NOZORDER Or SWP_NOACTIVATE) = 0 Then
		Err.Raise vbObjectError + 636, "U_Window.ResizeWindow", "Windows could Not resize the window."
	End If

	Dim Result As WindowRect
	If GetWindowRect(hwnd, Result) = 0 Then
		Err.Raise vbObjectError + 637, "U_Window.ResizeWindow", "Windows could Not verify the window size."
	End If
	If Result.Left <> Original.Left Or Result.Top <> Original.Top Or _
		CDbl(Result.Right) - CDbl(Result.Left) <> CDbl(Width) Or _
		CDbl(Result.Bottom) - CDbl(Result.Top) <> CDbl(Height) Then
		Err.Raise vbObjectError + 638, "U_Window.ResizeWindow", "The window did Not retain the requested position And size."
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Aligns a restored window within a monitor's work area without resizing it.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              Preset (WindowPositionPreset) - One of the nine work-area positions.
'              MonitorIndex (Long) - Zero-based monitor index, Or -1 For the current monitor.
' RETURNS:     None.
' ==============================================================================
Public Sub MoveWindowPreset(Byval hwnd As LongPtr, Byval Preset As WindowPositionPreset, Optional Byval MonitorIndex As Long = -1)
	If Preset < WindowTopLeft Or Preset > WindowBottomRight Then
		Err.Raise vbObjectError + 580, "U_Window.MoveWindowPreset", "The window position preset is invalid."
	End If
	If MonitorIndex < -1 Then
		Err.Raise vbObjectError + 581, "U_Window.MoveWindowPreset", "The monitor index must be -1 Or a zero-based index."
	End If

	Dim Rect As WindowRect
	GetMovableWindowRect hwnd, Rect

	Dim monitorHandle As LongPtr
	If MonitorIndex = -1 Then
		monitorHandle = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST)
		If monitorHandle = 0 Then
			Err.Raise vbObjectError + 582, "U_Window.MoveWindowPreset", "Windows could Not identify the window's monitor."
		End If
	Else
		monitorHandle = GetMonitorByIndex(MonitorIndex)
	End If

	Dim Info As MonitorInfo
	Info.Size = LenB(Info)
	If GetMonitorInfo(monitorHandle, Info) = 0 Then
		Err.Raise vbObjectError + 585, "U_Window.MoveWindowPreset", "Windows could Not Get the monitor work area."
	End If

	Dim windowWidth As Double: windowWidth = CDbl(Rect.Right) - CDbl(Rect.Left)
	Dim windowHeight As Double: windowHeight = CDbl(Rect.Bottom) - CDbl(Rect.Top)
	Dim availableWidth As Double: availableWidth = CDbl(Info.Work.Right) - CDbl(Info.Work.Left) - windowWidth
	Dim availableHeight As Double: availableHeight = CDbl(Info.Work.Bottom) - CDbl(Info.Work.Top) - windowHeight
	If windowWidth <= 0 Or windowHeight <= 0 Or availableWidth < 0 Or availableHeight < 0 Then
		Err.Raise vbObjectError + 586, "U_Window.MoveWindowPreset", "The window must have a positive size And fit within the monitor work area."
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
' DESCRIPTION: Returns a monitor handle For a zero-based Windows enumeration index.
' INPUTS:      MonitorIndex (Long) - Zero-based monitor index.
' RETURNS:     LongPtr - Handle of the selected monitor.
' ==============================================================================
Public Function GetMonitorByIndex(Byval MonitorIndex As Long) As LongPtr
	If MonitorIndex < 0 Then
		Err.Raise vbObjectError + 592, "U_Window.GetMonitorByIndex", "The monitor index must be zero Or greater."
	End If

	Dim Search As MonitorSearch
	Search.WantedIndex = MonitorIndex
	Dim enumerationResult As Long
	enumerationResult = EnumDisplayMonitors(0, 0, AddressOf U_Window_MonitorCallback, VarPtr(Search))
	If Search.Result = 0 Then
		If enumerationResult = 0 Then
			Err.Raise vbObjectError + 583, "U_Window.GetMonitorByIndex", "Windows could Not enumerate monitors."
		End If
		Err.Raise vbObjectError + 584, "U_Window.GetMonitorByIndex", "The monitor index is out of range."
	End If
	GetMonitorByIndex = Search.Result
End Function

' ==============================================================================
' DESCRIPTION: Finds a monitor by its zero-based Windows enumeration index.
' INPUTS:      Monitor (LongPtr) - Handle of the enumerated monitor.
'              DC (LongPtr) - Monitor device context supplied by Windows.
'              Rect (LongPtr) - Pointer To the monitor rectangle supplied by Windows.
'              Data (LongPtr) - Pointer To the monitor search state.
' RETURNS:     Long - Zero when the requested monitor is found; otherwise one.
' ==============================================================================
Public Function U_Window_MonitorCallback(Byval Monitor As LongPtr, Byval DC As LongPtr, Byval Rect As LongPtr, Byval Data As LongPtr) As Long
	Dim Search As MonitorSearch
	CopyMemory Search, Byval Data, LenB(Search)
	If Search.CurrentIndex = Search.WantedIndex Then
		Search.Result = Monitor
		CopyMemory Byval Data, Search, LenB(Search)
		U_Window_MonitorCallback = 0
	Else
		Search.CurrentIndex = Search.CurrentIndex + 1
		CopyMemory Byval Data, Search, LenB(Search)
		U_Window_MonitorCallback = 1
	End If
End Function

' ==============================================================================
' DESCRIPTION: Validates a restored top-level window And reads its outer rectangle.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              Rect (WindowRect) - Receives the window's screen rectangle.
' RETURNS:     None.
' ==============================================================================
Private Sub GetMovableWindowRect(Byval hwnd As LongPtr, Byref Rect As WindowRect)
	If hwnd = 0 Or GetWindowRect(hwnd, Rect) = 0 Or GetAncestor(hwnd, GA_ROOT) <> hwnd Then
		Err.Raise vbObjectError + 587, "U_Window.GetMovableWindowRect", "A valid top-level window is required."
	End If
	If IsIconic(hwnd) <> 0 Or IsZoomed(hwnd) <> 0 Then
		Err.Raise vbObjectError + 588, "U_Window.GetMovableWindowRect", "Restore the window before moving Or resizing it."
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Moves a window And checks its resulting position And size.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              X (Long) - Desired left screen coordinate.
'              Y (Long) - Desired top screen coordinate.
'              Original (WindowRect) - Window rectangle before the move.
' RETURNS:     None.
' ==============================================================================
Private Sub SetWindowPosition(Byval hwnd As LongPtr, Byval X As Long, Byval Y As Long, Byref Original As WindowRect)
	If SetWindowPos(hwnd, 0, X, Y, 0, 0, SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE) = 0 Then
		Err.Raise vbObjectError + 589, "U_Window.SetWindowPosition", "Windows could Not move the window."
	End If

	Dim Result As WindowRect
	If GetWindowRect(hwnd, Result) = 0 Then
		Err.Raise vbObjectError + 590, "U_Window.SetWindowPosition", "Windows could Not verify the window position."
	End If
	If Result.Left <> X Or Result.Top <> Y Or _
		CDbl(Result.Right) - CDbl(Result.Left) <> CDbl(Original.Right) - CDbl(Original.Left) Or _
		CDbl(Result.Bottom) - CDbl(Result.Top) <> CDbl(Original.Bottom) - CDbl(Original.Top) Then
		Err.Raise vbObjectError + 591, "U_Window.SetWindowPosition", "The window did Not retain the requested position And size."
	End If
End Sub
