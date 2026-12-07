'namespace=Modules\Worksheets

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Provides the Main worksheet accessor and primary macro workflow.
' ==============================================================================

Option Explicit

' ====================
' Worksheet accessor function
' ====================

' ==============================================================================
' DESCRIPTION: Returns the Main worksheet.
' INPUTS:      None.
' RETURNS:     Worksheet - Main worksheet.
'==============================================================================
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
' DESCRIPTION: Runs the main workflow and reports completion or an error.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub Main()
    On Error GoTo Cleanup

    Application.ScreenUpdating = False

    ' Declare title for use in Metric Object and error handling
    Const Title As String = "Main.Main"

    ' Define a metric object used to track time and push data to MS Access database
    Dim MO As New MetricObj
    Call MO.Init(Title)

    ' Do main processing here



Cleanup:
    Application.StatusBar = False
    Application.ScreenUpdating = True

    If Err Then
        Dim MyErr As New ErrorObj
        Call MyErr.Snapshot
        Call MyErr.Popup(Title)
    Else
        MsgBox "Search successfully completed in " & U_Time.GetFormattedSeconds(MO.TimeTaken) & ".", vbInformation, "Success: " & Title
    End If
End Sub

' ====================
' Main functions
' ====================