'namespace=Modules\Utilities

Option Explicit

Public Function StartTimer() As Double
    StartTimer = Timer
End Function

Public Function GetTimeTaken(StartTime As Double) As Double
    GetTimeTaken = Timer - StartTime
End Function

Public Function Rounded(TimeTaken As Double, Optional Decimals As Integer = 2) As Double
    Rounded = Round(TimeTaken, Decimals)
End Function

Public Function GetFormattedSeconds(TimeTaken As Double, Optional Decimals As Integer = 2) As String
    GetFormattedSeconds = Rounded(TimeTaken, Decimals) & "s"
End Function

Public Function GetTimestamp(Optional TimestampFormat As String = "mm/dd/yyyy hh:mm AM/PM") as String
    GetTimestamp = Format(Now, TimestampFormat)
End Function
