' ==============================================================================
' DESCRIPTION: Opens Notepad And Paint And uses native Snap To arrange them.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Runs the two-app Snap workflow With default English window titles.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub RunAppSnappingExample()
    OpenAndSnapApps
End Sub

' ==============================================================================
' DESCRIPTION: Opens two apps, waits For their titles, And snaps them side by side.
' INPUTS:      NotepadTitle (String) - Exact Notepad title For this Windows language.
'              PaintTitle (String) - Exact Paint title For this Windows language.
' RETURNS:     None.
' ==============================================================================
Public Sub OpenAndSnapApps(Optional Byval NotepadTitle As String = "Untitled - Notepad", Optional Byval PaintTitle As String = "Untitled - Paint")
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
' DESCRIPTION: Waits up To ten seconds For a window With an exact title.
' INPUTS:      WindowTitle (String) - Exact title of the window To find.
' RETURNS:     LongPtr - Matching window handle; raises If the wait times out.
' ==============================================================================
Private Function WaitForExampleWindow(Byval WindowTitle As String) As LongPtr
    Dim started As Double: started = U_Time.StartTimer()
    Do
    If U_Window.WindowExists(WindowTitle) Then
    WaitForExampleWindow = U_Window.GetWindow(WindowTitle)
    Exit Function
    End If
    If U_Time.GetTimeTaken(started) >= 10 Then
    Err.Raise vbObjectError + 640, "AppSnappingExample.WaitForExampleWindow", "Timed out waiting For window: " & WindowTitle
    End If
    DoEvents
    Loop
End Function

' ==============================================================================
' DESCRIPTION: Allows asynchronous shell input And Snap animations To settle.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Private Sub WaitForSnapInput()
    Dim started As Double: started = U_Time.StartTimer()
    Do While U_Time.GetTimeTaken(started) < 0.5
    DoEvents
    Loop
End Sub
