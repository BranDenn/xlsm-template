' ==============================================================================
' DESCRIPTION: Opens Notepad and Paint and uses native Snap to arrange them.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Runs the two-app Snap workflow with default English window titles.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub RunAppSnappingExample()
	OpenAndSnapApps
End Sub

' ==============================================================================
' DESCRIPTION: Opens two apps, waits for their titles, and snaps them side by side.
' INPUTS:      NotepadTitle (String) - Exact Notepad title for this Windows language.
'              PaintTitle (String) - Exact Paint title for this Windows language.
' RETURNS:     None.
'==============================================================================
Public Sub OpenAndSnapApps(Optional ByVal NotepadTitle As String = "Untitled - Notepad", Optional ByVal PaintTitle As String = "Untitled - Paint")
	U_App.OpenApp "notepad.exe"
	Dim notepadWindow As LongPtr
	notepadWindow = WaitForExampleWindow(NotepadTitle)

	U_App.OpenApp "mspaint.exe"
	Dim paintWindow As LongPtr
	paintWindow = WaitForExampleWindow(PaintTitle)

	U_Window.SnapWindow notepadWindow, SnapLeft
	WaitForSnapInput
	U_Window.SnapWindow paintWindow, SnapRight
	WaitForSnapInput
End Sub

' ==============================================================================
' DESCRIPTION: Waits up to ten seconds for a window with an exact title.
' INPUTS:      WindowTitle (String) - Exact title of the window to find.
' RETURNS:     LongPtr - Matching window handle; raises if the wait times out.
'==============================================================================
Private Function WaitForExampleWindow(ByVal WindowTitle As String) As LongPtr
	Dim started As Double: started = U_Time.StartTimer()
	Do
		If U_Window.WindowExists(WindowTitle) Then
			WaitForExampleWindow = U_Window.GetWindow(WindowTitle)
			Exit Function
		End If
		If U_Time.GetTimeTaken(started) >= 10 Then
			Err.Raise vbObjectError + 640, "AppSnappingExample.WaitForExampleWindow", "Timed out waiting for window: " & WindowTitle
		End If
		DoEvents
	Loop
End Function

' ==============================================================================
' DESCRIPTION: Allows asynchronous shell input and Snap animations to settle.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Private Sub WaitForSnapInput()
	Dim started As Double: started = U_Time.StartTimer()
	Do While U_Time.GetTimeTaken(started) < 0.5
		DoEvents
	Loop
End Sub
