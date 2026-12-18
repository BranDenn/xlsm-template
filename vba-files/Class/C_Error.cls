VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "C_Error"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Stores, displays, and re-raises one captured VBA error.
' ==============================================================================

Option Explicit

' Internal storage For the error details
Private m_Number As Long
Private m_Description As String
Private m_Source As String
Private m_Context As String

' ==============================================================================
' DESCRIPTION: Captures the current global Err properties, using a fallback if no error exists.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub Snapshot()
	m_Number = Err.Number
	m_Description = Err.Description
	m_Source = Err.Source
	m_Context = vbNullString

	' Fallback If called when no error actually exists
	If m_Number = 0 Then
		m_Description = "An unexpected generic system exception occurred."
		m_Source = "Application Module"
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Captures the current error and its context.
' INPUTS:      Context (String) - Identifies the operation that failed.
' RETURNS:     None.
' ==============================================================================
Public Sub CaptureCurrent(Byval Context As String)
	If Err.Number = 0 Then
		Err.Raise vbObjectError + 656, "C_Error.CaptureCurrent", "There is no current error to capture."
	End If

	Snapshot
	m_Context = Context
End Sub

' ==============================================================================
' DESCRIPTION: Displays the stored error details in a message box.
' INPUTS:      Title (String, Optional) - Context shown in the message box title.
' RETURNS:     None.
' ==============================================================================
Public Sub Popup(Optional Byval Title As String = "")
	Dim Msg As String
	Msg = "Error Code: " & m_Number & vbNewLine & _
		"Source: " & m_Source & vbNewLine & vbNewLine & _
		"Details: " & vbNewLine & vbNewLine
	If Len(m_Context) > 0 Then Msg = Msg & m_Context & ": "
	Msg = Msg & m_Description

	Dim FullTitle As String
	FullTitle = IIf(Title = "", "Error", "Error: " & Title)

	MsgBox Msg, vbExclamation, FullTitle
End Sub

' ==============================================================================
' DESCRIPTION: Raises the stored error details in the global Err system.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub ReRaise()
	Err.Raise m_Number, m_Source, m_Description
End Sub

' ==============================================================================
' DESCRIPTION: Returns the captured error number.
' INPUTS:      None.
' RETURNS:     Long - Captured VBA error number.
' ==============================================================================
Public Property Get Number() As Long
	Number = m_Number
End Property

' ==============================================================================
' DESCRIPTION: Returns the operation context for the captured error.
' INPUTS:      None.
' RETURNS:     String - Context associated with the error.
' ==============================================================================
Public Property Get Context() As String
	Context = m_Context
End Property

' ==============================================================================
' DESCRIPTION: Returns the captured error description.
' INPUTS:      None.
' RETURNS:     String - Captured VBA error description.
' ==============================================================================
Public Property Get Description() As String
	Description = m_Description
End Property

' ==============================================================================
' DESCRIPTION: Returns the captured error source.
' INPUTS:      None.
' RETURNS:     String - Captured VBA error source.
' ==============================================================================
Public Property Get Source() As String
	Source = m_Source
End Property