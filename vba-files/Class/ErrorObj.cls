'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Stores, displays, and re-raises captured VBA error details.
' ==============================================================================

Option Explicit

' Internal storage for the error details
Private m_Number As Long
Private m_Description As String
Private m_Source As String

' ==============================================================================
' DESCRIPTION: Captures the current global Err object properties.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub Snapshot()
    m_Number = Err.Number
    m_Description = Err.Description
    m_Source = Err.Source
    
    ' Fallback if called when no error actually exists
    If m_Number = 0 Then
        m_Description = "An unexpected generic system exception occurred."
        m_Source = "Application Module"
    End If
End Sub

' ==============================================================================
' DESCRIPTION: Displays the stored error details in a message box.
' INPUTS:      Title (String, Optional) - Context shown in the message box title.
' RETURNS:     None.
'==============================================================================
Public Sub Popup(Optional ByVal Title As String = "")
    Dim Msg As String
    Msg = "Error Code: " & m_Number & vbNewLine & _
        "Source: " & m_Source & vbNewLine & vbNewLine & _
        "Details: " & vbNewLine & vbNewLine & m_Description
        
    Dim FullTitle As String
    FullTitle = IIf(Title = "", "Error", "Error: " & Title)
    
    MsgBox Msg, vbExclamation, FullTitle
End Sub

' ==============================================================================
' DESCRIPTION: Raises the stored error details in the global Err system.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub ReRaise()
    Err.Raise m_Number, m_Source, m_Description
End Sub

' ==============================================================================
' DESCRIPTION: Returns the captured error number.
' INPUTS:      None.
' RETURNS:     Long - Captured VBA error number.
'==============================================================================
Public Property Get Number() As Long
    Number = m_Number
End Property

' ==============================================================================
' DESCRIPTION: Returns the captured error description.
' INPUTS:      None.
' RETURNS:     String - Captured VBA error description.
'==============================================================================
Public Property Get Description() As String
    Description = m_Description
End Property

' ==============================================================================
' DESCRIPTION: Returns the captured error source.
' INPUTS:      None.
' RETURNS:     String - Captured VBA error source.
'==============================================================================
Public Property Get Source() As String
    Source = m_Source
End Property






