'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Builds and evaluates comparison criteria for individual values.
' ==============================================================================

Option Explicit

Private m_Operators As Scripting.Dictionary

' ==============================================================================
' DESCRIPTION: Initializes the criteria groups.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Private Sub Class_Initialize()
    Set m_Operators = New Scripting.Dictionary
End Sub

' ==============================================================================
' DESCRIPTION: Adds one or more alternative values for a comparison operator.
' INPUTS:      ComparisonOperator (String) - One of =, <>, !=, <, <=, >, or >=.
'              Values (Variant) - Scalar or nonempty one-dimensional array.
' RETURNS:     None.
'==============================================================================
Public Sub Add(ByVal ComparisonOperator As String, ByVal Values As Variant)
    ComparisonOperator = Trim$(ComparisonOperator)
    If ComparisonOperator = "!=" Then ComparisonOperator = "<>"
    Select Case ComparisonOperator
        Case "=", "<>", "<", "<=", ">", ">="
        Case Else
            Err.Raise vbObjectError + 520, "CriteriaObj.Add", "Unsupported comparison operator: " & ComparisonOperator
    End Select

    Dim NewValues As New Collection
    Dim Index As Long
    If IsArray(Values) Then
        If Not U_Array.IsAllocated(Values) Then
            Err.Raise vbObjectError + 521, "CriteriaObj.Add", "Criteria arrays must not be empty."
        End If

        Dim SecondBound As Long
        Dim HasSecondDimension As Boolean
        On Error Resume Next
        Err.Clear
        SecondBound = LBound(Values, 2)
        HasSecondDimension = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0
        If HasSecondDimension Then
            Err.Raise vbObjectError + 522, "CriteriaObj.Add", "Criteria arrays must be one-dimensional."
        End If

        For Index = LBound(Values) To UBound(Values)
            NewValues.Add CriteriaText(Values(Index))
        Next Index
    Else
        NewValues.Add CriteriaText(Values)
    End If

    Dim Group As Collection
    If m_Operators.Exists(ComparisonOperator) Then
        Set Group = m_Operators(ComparisonOperator)
    Else
        Set Group = New Collection
        m_Operators.Add ComparisonOperator, Group
    End If

    Dim Item As Variant
    For Each Item In NewValues
        Group.Add Item
    Next Item
End Sub

' ==============================================================================
' DESCRIPTION: Converts a supported scalar criterion to the existing filter format.
' INPUTS:      Value (Variant) - Scalar criterion value.
' RETURNS:     String - Criterion text for U_Filter.EvaluateCriteria.
'==============================================================================
Private Function CriteriaText(ByVal Value As Variant) As String
    If IsObject(Value) Or IsArray(Value) Then
        Err.Raise vbObjectError + 523, "CriteriaObj.Add", "Criteria values must be scalar."
    End If

    Select Case VarType(Value)
        Case vbString, vbBoolean, vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbDate
            CriteriaText = CStr(Value)
        Case Else
            Err.Raise vbObjectError + 523, "CriteriaObj.Add", "Unsupported criteria value."
    End Select
End Function

' ==============================================================================
' DESCRIPTION: Checks that at least one criterion has been added.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub Validate()
    If m_Operators.Count = 0 Then
        Err.Raise vbObjectError + 524, "CriteriaObj.Validate", "At least one criterion is required."
    End If
End Sub

' ==============================================================================
' DESCRIPTION: Tests a value against all operator groups and any value within each group.
' INPUTS:      Value (Variant) - Value to evaluate.
' RETURNS:     Boolean - True when every operator group matches.
'==============================================================================
Public Function Matches(ByVal Value As Variant) As Boolean
    Validate

    Dim ComparisonOperator As Variant
    Dim Item As Variant
    Dim Group As Collection
    Dim GroupMatches As Boolean
    For Each ComparisonOperator In m_Operators.Keys
        Set Group = m_Operators(ComparisonOperator)
        GroupMatches = False
        For Each Item In Group
            If U_Filter.EvaluateCriteria(Value, CStr(ComparisonOperator) & CStr(Item)) Then
                GroupMatches = True
                Exit For
            End If
        Next Item
        If Not GroupMatches Then Exit Function
    Next ComparisonOperator

    Matches = True
End Function
