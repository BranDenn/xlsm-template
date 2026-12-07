'namespace=Modules\Utilities

Option Explicit

' ==============================================================================
' DESCRIPTION: Displays a standardized error message dialogue box to the user.
'              Caches the global Err object instantly to prevent loss of context.
' INPUTS:      Title (String, Optional) - Custom popup banner text. Defaults to "Error".
' ==============================================================================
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
' DESCRIPTION: Programmatically forces a runtime macro crash using custom messages.
' INPUTS:      Description (String)           - Custom problem explanation.
'              Source      (String, Optional)  - Subroutine name where crash happened.
'              CustomNum   (Long, Optional)    - Explicit error code flag modifier.
' ==============================================================================
Public Sub Throw(ByVal Description As String, Optional ByVal Source As String = "VBA_Macro", Optional ByVal ErrorNum As Long = 513)
    ' Clear prior background garbage and throw a fresh application trap
    Err.Clear
    Err.Raise Number:=ErrorNum, Source:=Source, Description:=Description
End Sub

