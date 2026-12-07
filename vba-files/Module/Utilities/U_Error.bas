'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Displays standardized error messages and raises application errors.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Displays the current VBA error details in a message box.
' INPUTS:      Title (String, Optional) - Message box title; defaults to "Error".
' RETURNS:     None.
'==============================================================================
Public Sub Popup(Optional ByVal Title As String = "Error")
    ' Cache volatile error object attributes immediately before they reset in memory
    Dim ErrNum As Long:        ErrNum = Err.Number
    Dim ErrDesc As String:     ErrDesc = Err.Description
    Dim ErrSrc As String:      ErrSrc = Err.Source
    
    ' Fallback text string if no execution error is currently registered
    If ErrNum = 0 Then
        ErrDesc = "An unexpected generic system exception occurred."
        ErrSrc = "Application Module"
    End If
    
    ' Compile clean structural layout with line feeds
    Dim Msg As String
    Msg = "Error Code: " & ErrNum & vbNewLine & _
        "Source: " & ErrSrc & vbNewLine & vbNewLine & _
        "Details: " & vbNewLine & vbNewLine & ErrDesc

    ' Present a standard exclamation message prompt container
    MsgBox Msg, vbExclamation, Title
End Sub

' ==============================================================================
' DESCRIPTION: Raises a VBA error with the supplied details.
' INPUTS:      Description (String) - Error description.
'              Source (String, Optional) - Error source; defaults to "VBA_Macro".
'              ErrorNum (Long, Optional) - Error number; defaults to 513.
' RETURNS:     None.
'==============================================================================
Public Sub Throw(ByVal Description As String, Optional ByVal Source As String = "VBA_Macro", Optional ByVal ErrorNum As Long = 513)
    ' Clear prior background garbage and throw a fresh application trap
    Err.Clear
    Err.Raise Number:=ErrorNum, Source:=Source, Description:=Description
End Sub

