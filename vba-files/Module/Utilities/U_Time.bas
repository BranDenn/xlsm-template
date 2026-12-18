Attribute VB_Name = "U_Time"
'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Measures elapsed time, waits in milliseconds, And formats durations and timestamps.
' ==============================================================================

Option Explicit

#If VBA7 Then
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (Byref lpPerformanceCount As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (Byref lpFrequency As Currency) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (Byval dwMilliseconds As Long)
#Else
Private Declare Function QueryPerformanceCounter Lib "kernel32" (Byref lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (Byref lpFrequency As Currency) As Long
Private Declare Sub Sleep Lib "kernel32" (Byval dwMilliseconds As Long)
#End If

' ==============================================================================
' DESCRIPTION: Reads the monotonic high-resolution Windows performance counter.
' INPUTS:      None.
' RETURNS:     Double - Counter value expressed in seconds.
' ==============================================================================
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

	' Currency passes the API's 64-bit integers on both 32-bit And 64-bit VBA.
	GetPerformanceTime = CDbl(Counter) / CDbl(Frequency)
End Function

' ==============================================================================
' DESCRIPTION: Captures a high-resolution value For elapsed-time measurement.
' INPUTS:      None.
' RETURNS:     Double - Windows performance-counter time in seconds.
' ==============================================================================
Public Function StartTimer() As Double
	StartTimer = GetPerformanceTime()
End Function

' ==============================================================================
' DESCRIPTION: Calculates elapsed time from a previously captured timer value.
' INPUTS:      StartTime (Double) - Value returned by StartTimer.
' RETURNS:     Double - Elapsed seconds, unaffected by system clock adjustments.
' ==============================================================================
Public Function GetTimeTaken(StartTime As Double) As Double
	GetTimeTaken = GetPerformanceTime() - StartTime
End Function

' ==============================================================================
' DESCRIPTION: Pauses execution using Windows Sleep for the requested duration.
' INPUTS:      Milliseconds (Long) - Nonnegative pause duration; Excel events are not processed.
' RETURNS:     None.
' ==============================================================================
Public Sub WaitMilliseconds(Byval Milliseconds As Long)
	If Milliseconds < 0 Then
		Err.Raise vbObjectError + 1002, "U_Time.WaitMilliseconds", "Milliseconds must be zero or greater."
	End If

	Sleep Milliseconds
End Sub

' ==============================================================================
' DESCRIPTION: Rounds an elapsed time value To a specified precision.
' INPUTS:      TimeTaken (Double) - Time value To round.
'              Decimals (Integer, Optional) - Decimal places; defaults To 2.
' RETURNS:     Double - Rounded time value.
' ==============================================================================
Public Function Rounded(TimeTaken As Double, Optional Decimals As Integer = 2) As Double
	Rounded = Round(TimeTaken, Decimals)
End Function

' ==============================================================================
' DESCRIPTION: Formats a duration As a seconds string.
' INPUTS:      TimeTaken (Double) - Duration To format.
'              Decimals (Integer, Optional) - Decimal places; defaults To 2.
' RETURNS:     String - Rounded duration followed by "s".
' ==============================================================================
Public Function GetFormattedSeconds(TimeTaken As Double, Optional Decimals As Integer = 2) As String
	GetFormattedSeconds = Rounded(TimeTaken, Decimals) & "s"
End Function

' ==============================================================================
' DESCRIPTION: Formats the current date And time using a VBA format string.
' INPUTS:      TimestampFormat (String, Optional) - Format string For the timestamp.
' RETURNS:     String - Current timestamp in the requested format.
' ==============================================================================
Public Function GetTimestamp(Optional TimestampFormat As String = "mm/dd/yyyy hh:mm AM/PM") As String
	GetTimestamp = Format(Now, TimestampFormat)
End Function
