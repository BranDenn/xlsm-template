Option Explicit

' Internal storage for the error details
Private m_Number As Long
Private m_Description As String
Private m_Source As String

' ==============================================================================
' METHOD: Snap
' DESCRIPTION: Instantly captures the current global Err object properties.
' ==============================================================================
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
' METHOD: Popup
' DESCRIPTION: Displays the saved error details in a standardized format.
' ==============================================================================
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
' METHOD: ReRaise
' DESCRIPTION: Reconstructs the saved error back into the global Err system.
' ==============================================================================
Public Sub ReRaise()
    Err.Raise m_Number, m_Source, m_Description
End Sub

' ==============================================================================
' READ-ONLY PROPERTIES: Allow external code to read the saved data safely
' ==============================================================================
Public Property Get Number() As Long
    Number = m_Number
End Property

Public Property Get Description() As String
    Description = m_Description
End Property

Public Property Get Source() As String
    Source = m_Source
End Property






