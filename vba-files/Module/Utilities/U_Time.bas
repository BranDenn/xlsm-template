'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Measures elapsed time and formats durations and timestamps.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Captures a portable wall-clock value for elapsed-time measurement.
' INPUTS:      None.
' RETURNS:     Double - VBA date serial in seconds plus seconds since midnight.
'==============================================================================
Public Function StartTimer() As Double
    Dim CurrentDay As Date
    Dim SecondsToday As Double

    ' Retry if midnight falls between the date and time readings.
    Do
        CurrentDay = Date
        SecondsToday = Timer
    Loop Until CurrentDay = Date

    StartTimer = CDbl(CurrentDay) * 86400# + SecondsToday
End Function

' ==============================================================================
' DESCRIPTION: Calculates elapsed time from a previously captured timer value.
' INPUTS:      StartTime (Double) - Value returned by StartTimer, not raw Timer.
' RETURNS:     Double - Elapsed seconds; system clock adjustments affect this value.
'==============================================================================
Public Function GetTimeTaken(StartTime As Double) As Double
    GetTimeTaken = StartTimer() - StartTime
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
