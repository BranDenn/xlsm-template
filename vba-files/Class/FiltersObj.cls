'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Combines column criteria for filtering two-dimensional rows.
' ==============================================================================

Option Explicit

Private m_Columns As Scripting.Dictionary
Private m_MatchMode As FilterMatchMode

' ==============================================================================
' DESCRIPTION: Initializes the column filters and defaults to matching all columns.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Private Sub Class_Initialize()
    Set m_Columns = New Scripting.Dictionary
    m_MatchMode = MatchAll
End Sub

' ==============================================================================
' DESCRIPTION: Returns how column criteria are combined.
' INPUTS:      None.
' RETURNS:     FilterMatchMode - MatchAll or MatchAny.
'==============================================================================
Public Property Get MatchMode() As FilterMatchMode
    MatchMode = m_MatchMode
End Property

' ==============================================================================
' DESCRIPTION: Sets how column criteria are combined.
' INPUTS:      Value (FilterMatchMode) - MatchAll or MatchAny.
' RETURNS:     None.
'==============================================================================
Public Property Let MatchMode(ByVal Value As FilterMatchMode)
    If Value <> MatchAll And Value <> MatchAny Then
        Err.Raise vbObjectError + 525, "FiltersObj.MatchMode", "MatchMode must be MatchAll or MatchAny."
    End If
    m_MatchMode = Value
End Property

' ==============================================================================
' DESCRIPTION: Associates a column index with a criteria object.
' INPUTS:      ColumnIndex (Long) - Actual index in the source array.
'              Criteria (CriteriaObj) - Criteria retained by reference.
' RETURNS:     None.
'==============================================================================
Public Sub FilterColumn(ByVal ColumnIndex As Long, ByVal Criteria As CriteriaObj)
    If Criteria Is Nothing Then
        Err.Raise vbObjectError + 526, "FiltersObj.FilterColumn", "Criteria must not be Nothing."
    End If
    If m_Columns.Exists(ColumnIndex) Then
        Err.Raise vbObjectError + 527, "FiltersObj.FilterColumn", "A filter already exists for this column."
    End If
    m_Columns.Add ColumnIndex, Criteria
End Sub

' ==============================================================================
' DESCRIPTION: Validates filters against the source array's column bounds.
' INPUTS:      FirstColumn (Long) - First valid column index.
'              LastColumn (Long) - Last valid column index.
' RETURNS:     None.
'==============================================================================
Public Sub Validate(ByVal FirstColumn As Long, ByVal LastColumn As Long)
    If m_Columns.Count = 0 Then
        Err.Raise vbObjectError + 528, "FiltersObj.Validate", "At least one column filter is required."
    End If

    Dim ColumnIndex As Variant
    Dim Criteria As CriteriaObj
    For Each ColumnIndex In m_Columns.Keys
        If ColumnIndex < FirstColumn Or ColumnIndex > LastColumn Then
            Err.Raise vbObjectError + 529, "FiltersObj.Validate", "Column index is outside the source array: " & CStr(ColumnIndex)
        End If
        Set Criteria = m_Columns(ColumnIndex)
        Criteria.Validate
    Next ColumnIndex
End Sub

' ==============================================================================
' DESCRIPTION: Tests a row using the configured column criteria and match mode.
' INPUTS:      SourceArray (Variant) - Validated two-dimensional source array.
'              RowIndex (Long) - Index of the row to evaluate.
' RETURNS:     Boolean - True when the row satisfies the configured filters.
'==============================================================================
Public Function MatchesRow(ByRef SourceArray As Variant, ByVal RowIndex As Long) As Boolean
    Dim ColumnIndex As Variant
    Dim Criteria As CriteriaObj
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
