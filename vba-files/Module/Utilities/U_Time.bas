'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Measures elapsed time and formats durations and timestamps.
' ==============================================================================

Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

' ==============================================================================
' DESCRIPTION: Reads the monotonic high-resolution Windows performance counter.
' INPUTS:      None.
' RETURNS:     Double - Counter value expressed in seconds.
'==============================================================================
Private Function GetPerformanceTime() As Double
    Dim Counter As Currency
    Dim Frequency As Currency

    If QueryPerformanceFrequency(Frequency) = 0 Then
        Err.Raise vbObjectError + 1000, "U_Time.GetPerformanceTime", _
                "QueryPerformanceFrequency failed."
    End If

    If QueryPerformanceCounter(Counter) = 0 Then
        Err.Raise vbObjectError + 1001, "U_Time.GetPerformanceTime", _
                "QueryPerformanceCounter failed."
    End If

    ' Currency passes the API's 64-bit integers on both 32-bit and 64-bit VBA.
    GetPerformanceTime = CDbl(Counter) / CDbl(Frequency)
End Function

' ==============================================================================
' DESCRIPTION: Captures a high-resolution value for elapsed-time measurement.
' INPUTS:      None.
' RETURNS:     Double - Windows performance-counter time in seconds.
'==============================================================================
Public Function StartTimer() As Double
    StartTimer = GetPerformanceTime()
End Function

' ==============================================================================
' DESCRIPTION: Calculates elapsed time from a previously captured timer value.
' INPUTS:      StartTime (Double) - Value returned by StartTimer.
' RETURNS:     Double - Elapsed seconds, unaffected by system clock adjustments.
'==============================================================================
Public Function GetTimeTaken(StartTime As Double) As Double
    GetTimeTaken = GetPerformanceTime() - StartTime
End Function

' ==============================================================================
' DESCRIPTION: Rounds an elapsed time value to a specified precision.
' INPUTS:      TimeTaken (Double) - Time value to round.
'              Decimals (Integer, Optional) - Decimal places; defaults to 2.
' RETURNS:     Double - Rounded time value.
'==============================================================================
Public Function Rounded(TimeTaken As Double, Optional Decimals As Integer = 2) As Double
    Rounded = Round(TimeTaken, Decimals)
End Function

' ==============================================================================
' DESCRIPTION: Formats a duration as a seconds string.
' INPUTS:      TimeTaken (Double) - Duration to format.
'              Decimals (Integer, Optional) - Decimal places; defaults to 2.
' RETURNS:     String - Rounded duration followed by "s".
'==============================================================================
Public Function GetFormattedSeconds(TimeTaken As Double, Optional Decimals As Integer = 2) As String
    GetFormattedSeconds = Rounded(TimeTaken, Decimals) & "s"
End Function

' ==============================================================================
' DESCRIPTION: Formats the current date and time using a VBA format string.
' INPUTS:      TimestampFormat (String, Optional) - Format string for the timestamp.
' RETURNS:     String - Current timestamp in the requested format.
'==============================================================================
Public Function GetTimestamp(Optional TimestampFormat As String = "mm/dd/yyyy hh:mm AM/PM") as String
    GetTimestamp = Format(Now, TimestampFormat)
End Function
