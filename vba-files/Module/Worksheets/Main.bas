'namespace=Modules\Worksheets

Option Explicit

' ####################
' Worksheet accessor function
' ####################

Public Function WS() As Worksheet: Set WS = U_Sheet.GetSheet("Main"): End Function

' ####################
' Range accessor functions
' ####################

' ####################
' Table accessor functions
' ####################

' ####################
' Main subroutines
' ####################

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

' ####################
' Main functions
' ####################