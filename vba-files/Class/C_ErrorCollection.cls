VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "C_ErrorCollection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Collects captured errors and presents them as a combined report.
' ==============================================================================

Option Explicit

Private m_Errors As Collection

' ==============================================================================
' DESCRIPTION: Initializes the error collection.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Private Sub Class_Initialize()
	Set m_Errors = New Collection
End Sub

' ==============================================================================
' DESCRIPTION: Captures the current error and adds it to the collection.
' INPUTS:      Context (String) - Identifies the operation that failed.
' RETURNS:     None.
' ==============================================================================
Public Sub AddCurrent(Byval Context As String)
	Dim CapturedError As C_Error
	Set CapturedError = New C_Error
	CapturedError.CaptureCurrent Context
	m_Errors.Add CapturedError
End Sub

' ==============================================================================
' DESCRIPTION: Returns the number of captured errors.
' INPUTS:      None.
' RETURNS:     Long - Number of captured errors.
' ==============================================================================
Public Property Get Count() As Long
	Count = m_Errors.Count
End Property

' ==============================================================================
' DESCRIPTION: Indicates whether any errors have been captured.
' INPUTS:      None.
' RETURNS:     Boolean - True when the collection contains errors.
' ==============================================================================
Public Property Get HasErrors() As Boolean
	HasErrors = (m_Errors.Count > 0)
End Property

' ==============================================================================
' DESCRIPTION: Returns a captured error by its one-based index.
' INPUTS:      Index (Long) - One-based index of the error.
' RETURNS:     C_Error - Captured error at the requested index.
' ==============================================================================
Public Property Get Item(Byval Index As Long) As C_Error
	Set Item = m_Errors.Item(Index)
End Property

' ==============================================================================
' DESCRIPTION: Formats all captured errors with their context and source details.
' INPUTS:      None.
' RETURNS:     String - Combined details for all captured errors.
' ==============================================================================
Public Property Get Description() As String
	Dim Index As Long
	Dim CapturedError As C_Error
	Dim ErrorDetails As String
	Dim CombinedDescription As String

	For Index = 1 To m_Errors.Count
		Set CapturedError = m_Errors.Item(Index)
		If Index > 1 Then CombinedDescription = CombinedDescription & vbCrLf & vbCrLf
		If Len(CapturedError.Context) > 0 Then
			ErrorDetails = CapturedError.Context & " "
		Else
			ErrorDetails = vbNullString
		End If
		ErrorDetails = ErrorDetails & "(" & CStr(CapturedError.Number) & ", " & _
			CapturedError.Source & "): " & CapturedError.Description
		CombinedDescription = CombinedDescription & ErrorDetails
	Next Index

	Description = CombinedDescription
End Property

' ==============================================================================
' DESCRIPTION: Displays all captured errors in a message box.
' INPUTS:      Title (String, Optional) - Context shown in the message box title.
' RETURNS:     None.
' ==============================================================================
Public Sub Popup(Optional Byval Title As String = "")
	If Not HasErrors Then
		Err.Raise vbObjectError + 657, "C_ErrorCollection.Popup", "There are no captured errors to display."
	End If

	Dim Msg As String
	Msg = "Error count: " & CStr(Count) & vbNewLine & vbNewLine & _
		"Details: " & vbNewLine & vbNewLine & Description

	Dim FullTitle As String
	If Title = "" Then
		FullTitle = "Error"
	Else
		FullTitle = "Error: " & Title
	End If

	MsgBox Msg, vbExclamation, FullTitle
End Sub
