VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "C_Filters"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Combines column criteria For filtering two-dimensional rows.
' ==============================================================================

Option Explicit

Private m_Columns As Dictionary
Private m_MatchMode As FilterMatchMode

' ==============================================================================
' DESCRIPTION: Initializes the column filters And defaults To matching all columns.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Private Sub Class_Initialize()
	Set m_Columns = New Dictionary
	m_MatchMode = MatchAll
End Sub

' ==============================================================================
' DESCRIPTION: Returns how column criteria are combined.
' INPUTS:      None.
' RETURNS:     FilterMatchMode - MatchAll Or MatchAny.
' ==============================================================================
Public Property Get MatchMode() As FilterMatchMode
	MatchMode = m_MatchMode
End Property

' ==============================================================================
' DESCRIPTION: Sets how column criteria are combined.
' INPUTS:      Value (FilterMatchMode) - MatchAll Or MatchAny.
' RETURNS:     None.
' ==============================================================================
Public Property Let MatchMode(Byval Value As FilterMatchMode)
	If Value <> MatchAll And Value <> MatchAny Then
		Err.Raise vbObjectError + 525, "C_Filters.MatchMode", "MatchMode must be MatchAll Or MatchAny."
	End If
	m_MatchMode = Value
End Property

' ==============================================================================
' DESCRIPTION: Associates a column index With a criteria object.
' INPUTS:      ColumnIndex (Long) - Actual index in the source array.
'              Criteria (C_Criteria) - Criteria retained by reference.
' RETURNS:     None.
' ==============================================================================
Public Sub FilterColumn(Byval ColumnIndex As Long, Byval Criteria As C_Criteria)
	If Criteria Is Nothing Then
		Err.Raise vbObjectError + 526, "C_Filters.FilterColumn", "Criteria must Not be Nothing."
	End If
	If m_Columns.Exists(ColumnIndex) Then
		Err.Raise vbObjectError + 527, "C_Filters.FilterColumn", "A filter already exists For this column."
	End If
	m_Columns.Add ColumnIndex, Criteria
End Sub

' ==============================================================================
' DESCRIPTION: Validates filters against the source array's column bounds.
' INPUTS:      FirstColumn (Long) - First valid column index.
'              LastColumn (Long) - Last valid column index.
' RETURNS:     None.
' ==============================================================================
Public Sub Validate(Byval FirstColumn As Long, Byval LastColumn As Long)
	If m_Columns.Count = 0 Then
		Err.Raise vbObjectError + 528, "C_Filters.Validate", "At least one column filter is required."
	End If

	Dim ColumnIndex As Variant
	Dim Criteria As C_Criteria
	For Each ColumnIndex In m_Columns.Keys
		If ColumnIndex < FirstColumn Or ColumnIndex > LastColumn Then
			Err.Raise vbObjectError + 529, "C_Filters.Validate", "Column index is outside the source array: " & CStr(ColumnIndex)
		End If
		Set Criteria = m_Columns(ColumnIndex)
		Criteria.Validate
	Next ColumnIndex
End Sub

' ==============================================================================
' DESCRIPTION: Tests a row using the configured column criteria And match mode.
' INPUTS:      SourceArray (Variant) - Validated two-dimensional source array.
'              RowIndex (Long) - Index of the row To evaluate.
' RETURNS:     Boolean - True when the row satisfies the configured filters.
' ==============================================================================
Public Function MatchesRow(Byref SourceArray As Variant, Byval RowIndex As Long) As Boolean
	Dim ColumnIndex As Variant
	Dim Criteria As C_Criteria
	Dim ColumnMatches As Boolean
	For Each ColumnIndex In m_Columns.Keys
		Set Criteria = m_Columns(ColumnIndex)
		ColumnMatches = Criteria.Matches(SourceArray(RowIndex, CLng(ColumnIndex)))
		If m_MatchMode = MatchAll And Not ColumnMatches Then Exit Function
		If m_MatchMode = MatchAny And ColumnMatches Then
			MatchesRow = True
			Exit Function
		End If
	Next ColumnIndex

	MatchesRow = (m_MatchMode = MatchAll)
End Function
