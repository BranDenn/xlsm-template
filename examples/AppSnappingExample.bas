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
    notepadWindow = U_Window.WaitForWindow(NotepadTitle)

    U_App.OpenApp "mspaint.exe"
    Dim paintWindow As LongPtr
    paintWindow = U_Window.WaitForWindow(PaintTitle)

    U_Window.SnapWindow notepadWindow, SnapLeft
    U_Time.WaitMilliseconds 500
    U_Window.SnapWindow paintWindow, SnapRight
    U_Time.WaitMilliseconds 500
End Sub
