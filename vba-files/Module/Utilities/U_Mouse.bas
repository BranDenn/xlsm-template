'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Moves the Windows cursor and sends mouse button clicks.
' ==============================================================================

Option Explicit

Private Type WindowRect
	Left As Long
	Top As Long
	Right As Long
	Bottom As Long
End Type

Private Type CursorPoint
	X As Long
	Y As Long
End Type

Private Type MonitorInfo
	Size As Long
	Monitor As WindowRect
	Work As WindowRect
	Flags As Long
End Type

Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, ByRef Rect As WindowRect) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function SetCursorPos Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare PtrSafe Function GetCursorPos Lib "user32" (ByRef Point As CursorPoint) As Long
Private Declare PtrSafe Function MonitorFromRect Lib "user32" (ByRef Rect As WindowRect, ByVal Flags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoW" (ByVal Monitor As LongPtr, ByRef Info As MonitorInfo) As Long
Private Declare PtrSafe Function SendInput Lib "user32" (ByVal InputCount As Long, ByRef Inputs As Any, ByVal InputSize As Long) As Long

Private Const MOUSEEVENTF_LEFTDOWN As Byte = &H2
Private Const MOUSEEVENTF_LEFTUP As Byte = &H4
Private Const MOUSEEVENTF_RIGHTDOWN As Byte = &H8
Private Const MOUSEEVENTF_RIGHTUP As Byte = &H10
Private Const MONITOR_DEFAULTTONEAREST As Long = 2

' ==============================================================================
' DESCRIPTION: Moves the cursor to a point relative to a monitor's full bounds.
' INPUTS:      X (Long) - Horizontal offset in pixels from the monitor's left edge.
'              Y (Long) - Vertical offset in pixels from the monitor's top edge.
'              MonitorIndex (Long) - Zero-based monitor index, or -1 for the cursor's monitor.
' RETURNS:     None.
'==============================================================================
Public Sub Move(ByVal X As Long, ByVal Y As Long, Optional ByVal MonitorIndex As Long = -1)
	If MonitorIndex < -1 Then
		Err.Raise vbObjectError + 593, "U_Mouse.Move", "The monitor index must be -1 or a zero-based index."
	End If

	Dim monitorHandle As LongPtr
	If MonitorIndex = -1 Then
		Dim Point As CursorPoint
		If GetCursorPos(Point) = 0 Then
			Err.Raise vbObjectError + 594, "U_Mouse.Move", "Windows could not get the cursor position."
		End If
		If Point.X = 2147483647 Or Point.Y = 2147483647 Then
			Err.Raise vbObjectError + 595, "U_Mouse.Move", "The cursor position is outside the supported coordinate range."
		End If
		Dim cursorRect As WindowRect
		cursorRect.Left = Point.X
		cursorRect.Top = Point.Y
		cursorRect.Right = Point.X + 1
		cursorRect.Bottom = Point.Y + 1
		monitorHandle = MonitorFromRect(cursorRect, MONITOR_DEFAULTTONEAREST)
		If monitorHandle = 0 Then
			Err.Raise vbObjectError + 596, "U_Mouse.Move", "Windows could not identify the cursor's monitor."
		End If
	Else
		monitorHandle = U_Window.GetMonitorByIndex(MonitorIndex)
	End If

	Dim Info As MonitorInfo
	Info.Size = LenB(Info)
	If GetMonitorInfo(monitorHandle, Info) = 0 Then
		Err.Raise vbObjectError + 597, "U_Mouse.Move", "Windows could not get the monitor bounds."
	End If
	If X < 0 Or Y < 0 Or CDbl(X) >= CDbl(Info.Monitor.Right) - CDbl(Info.Monitor.Left) Or _
		CDbl(Y) >= CDbl(Info.Monitor.Bottom) - CDbl(Info.Monitor.Top) Then
		Err.Raise vbObjectError + 598, "U_Mouse.Move", "The coordinates must be within the selected monitor."
	End If

	Dim screenX As Long: screenX = CLng(CDbl(Info.Monitor.Left) + CDbl(X))
	Dim screenY As Long: screenY = CLng(CDbl(Info.Monitor.Top) + CDbl(Y))
	SetCursorPosition screenX, screenY, "U_Mouse.Move"
End Sub

' ==============================================================================
' DESCRIPTION: Moves the cursor to a point relative to a visible window's outer rectangle.
' INPUTS:      hwnd (LongPtr) - Handle of the target window.
'              X (Long) - Horizontal offset in pixels from the window's left edge.
'              Y (Long) - Vertical offset in pixels from the window's top edge.
' RETURNS:     None.
'==============================================================================
Public Sub MoveToWindow(ByVal hwnd As LongPtr, ByVal X As Long, ByVal Y As Long)
	Dim Rect As WindowRect
	If hwnd = 0 Or GetWindowRect(hwnd, Rect) = 0 Then
		Err.Raise vbObjectError + 570, "U_Mouse.MoveToWindow", "Unable to get the target window rectangle."
	End If
	If IsWindowVisible(hwnd) = 0 Or IsIconic(hwnd) <> 0 Then
		Err.Raise vbObjectError + 571, "U_Mouse.MoveToWindow", "The target window must be visible and not minimized."
	End If
	If X < 0 Or Y < 0 Or CDbl(X) >= CDbl(Rect.Right) - CDbl(Rect.Left) Or CDbl(Y) >= CDbl(Rect.Bottom) - CDbl(Rect.Top) Then
		Err.Raise vbObjectError + 572, "U_Mouse.MoveToWindow", "The coordinates must be within the target window rectangle."
	End If

	Dim screenX As Long: screenX = CLng(CDbl(Rect.Left) + CDbl(X))
	Dim screenY As Long: screenY = CLng(CDbl(Rect.Top) + CDbl(Y))
	SetCursorPosition screenX, screenY, "U_Mouse.MoveToWindow"
End Sub

' ==============================================================================
' DESCRIPTION: Sends one left click at the current cursor position.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub LeftClick()
	SendMouseClicks MOUSEEVENTF_LEFTDOWN, MOUSEEVENTF_LEFTUP, 1
End Sub

' ==============================================================================
' DESCRIPTION: Sends one right click at the current cursor position.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub RightClick()
	SendMouseClicks MOUSEEVENTF_RIGHTDOWN, MOUSEEVENTF_RIGHTUP, 1
End Sub

' ==============================================================================
' DESCRIPTION: Sends two left clicks at the current cursor position.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub DoubleClick()
	SendMouseClicks MOUSEEVENTF_LEFTDOWN, MOUSEEVENTF_LEFTUP, 2
End Sub

' ==============================================================================
' DESCRIPTION: Moves the cursor to screen coordinates and verifies its position.
' INPUTS:      X (Long) - Horizontal screen coordinate.
'              Y (Long) - Vertical screen coordinate.
'              ErrorSource (String) - Source to report if movement fails.
' RETURNS:     None.
'==============================================================================
Private Sub SetCursorPosition(ByVal X As Long, ByVal Y As Long, ByVal ErrorSource As String)
	If SetCursorPos(X, Y) = 0 Then
		Err.Raise vbObjectError + 573, ErrorSource, "Windows could not move the cursor."
	End If

	Dim Point As CursorPoint
	If GetCursorPos(Point) = 0 Then
		Err.Raise vbObjectError + 574, ErrorSource, "Windows could not verify the cursor position."
	End If
	If Point.X <> X Or Point.Y <> Y Then
		Err.Raise vbObjectError + 575, ErrorSource, "The cursor did not reach the requested position."
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Sends mouse button events using the Windows INPUT structure layout.
' INPUTS:      DownFlag (Byte) - Mouse button down flag.
'              UpFlag (Byte) - Mouse button up flag.
'              ClickCount (Long) - Number of clicks to send.
' RETURNS:     None.
'==============================================================================
Private Sub SendMouseClicks(ByVal DownFlag As Byte, ByVal UpFlag As Byte, ByVal ClickCount As Long)
	Dim inputSize As Long
	Dim flagsOffset As Long
	' INPUT's mouse union begins at offset 8 on x64 and offset 4 on x86.
	#If Win64 Then
		inputSize = 40
		flagsOffset = 20
	#Else
		inputSize = 28
		flagsOffset = 16
	#End If

	Dim eventCount As Long: eventCount = ClickCount * 2
	Dim inputBuffer() As Byte
	ReDim inputBuffer(0 To eventCount * inputSize - 1)

	Dim i As Long
	For i = 0 To eventCount - 1
		If i Mod 2 = 0 Then
			inputBuffer(i * inputSize + flagsOffset) = DownFlag
		Else
			inputBuffer(i * inputSize + flagsOffset) = UpFlag
		End If
	Next i

	Dim sentCount As Long
	sentCount = SendInput(eventCount, inputBuffer(0), inputSize)
	If sentCount <> eventCount Then
		If sentCount Mod 2 = 1 Then
			Dim releaseBuffer() As Byte
			ReDim releaseBuffer(0 To inputSize - 1)
			releaseBuffer(flagsOffset) = UpFlag
			If SendInput(1, releaseBuffer(0), inputSize) <> 1 Then
				Err.Raise vbObjectError + 576, "U_Mouse.SendMouseClicks", "Windows did not accept all mouse events and the button release failed."
			End If
		End If
		Err.Raise vbObjectError + 577, "U_Mouse.SendMouseClicks", "Windows did not accept all mouse input events."
	End If
End Sub
