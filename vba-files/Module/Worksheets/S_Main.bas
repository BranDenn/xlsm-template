Attribute VB_Name = "S_Main"
'namespace=Modules\Worksheets

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Provides the Main worksheet accessor And primary macro workflow.
' ==============================================================================

Option Explicit

' ====================
' Worksheet accessor Function
' ====================

' ==============================================================================
' DESCRIPTION: Returns the Main worksheet.
' INPUTS:      None.
' RETURNS:     Worksheet - Main worksheet.
' ==============================================================================
Public Function WS() As Worksheet: Set WS = U_Sheet.GetSheet("Main"): End Function

' ====================
' Range accessor functions
' ====================

' ====================
' Table accessor functions
' ====================

' ====================
' Main subroutines
' ====================

' ==============================================================================
' DESCRIPTION: Runs the main workflow, restores application state, records metrics, and reports the result.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub Main()
	On Error Goto Cleanup

	' Declare title For use in Metric Object And error handling
	Const Title As String = "Main.Main"

	Dim State As C_ApplicationState
	Dim MO As New C_Metric
	Dim MetricStarted As Boolean
	Dim Errors As New C_ErrorCollection

	Call MO.Init(Title)
	MetricStarted = True

	Set State = New C_ApplicationState
	Application.ScreenUpdating = False

	' Do main processing here

Cleanup:
	If Err.Number <> 0 Then
		Errors.AddCurrent "Main workflow"
	End If

	On Error Resume Next
	Err.Clear
	If Not State Is Nothing Then State.Restore
	If Err.Number <> 0 Then Errors.AddCurrent "Restoring application state"
	Err.Clear

	If MetricStarted Then
		If Errors.HasErrors Then
			MO.Error Errors.Description
		Else
			MO.Success "Main workflow completed."
		End If
		If Err.Number <> 0 Then Errors.AddCurrent "Metric logging"
		Err.Clear
	End If
	On Error Goto 0

	If Errors.HasErrors Then
		Errors.Popup Title
	Else
		MsgBox "Search successfully completed in " & U_Time.GetFormattedSeconds(MO.TimeTaken) & ".", vbInformation, "Success: " & Title
	End If
End Sub

' ====================
' Main functions
' ====================
