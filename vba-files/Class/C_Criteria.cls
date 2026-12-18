VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "C_Criteria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Builds And evaluates comparison criteria For individual values.
' ==============================================================================

Option Explicit

Private m_Operators As Dictionary

' ==============================================================================
' DESCRIPTION: Initializes the criteria groups.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Private Sub Class_Initialize()
	Set m_Operators = New Dictionary
End Sub

' ==============================================================================
' DESCRIPTION: Adds one Or more alternative values For a comparison operator.
' INPUTS:      ComparisonOperator (String) - One of =, <>, !=, <, <=, >, Or >=.
'              Values (Variant) - Scalar Or nonempty one-dimensional array.
' RETURNS:     None.
' ==============================================================================
Public Sub Add(Byval ComparisonOperator As String, Byval Values As Variant)
	ComparisonOperator = Trim$(ComparisonOperator)
	If ComparisonOperator = "!=" Then ComparisonOperator = "<>"
	Select Case ComparisonOperator
		Case "=", "<>", "<", "<=", ">", ">="
		Case Else
		Err.Raise vbObjectError + 520, "C_Criteria.Add", "Unsupported comparison operator: " & ComparisonOperator
	End Select

	Dim NewValues As New Collection
	Dim Index As Long
	If IsArray(Values) Then
		If Not U_Array.IsAllocated(Values) Then
			Err.Raise vbObjectError + 521, "C_Criteria.Add", "Criteria arrays must Not be empty."
		End If

		Dim SecondBound As Long
		Dim HasSecondDimension As Boolean
		On Error Resume Next
		Err.Clear
		SecondBound = LBound(Values, 2)
		HasSecondDimension = (Err.Number = 0)
		Err.Clear
		On Error Goto 0
		If HasSecondDimension Then
			Err.Raise vbObjectError + 522, "C_Criteria.Add", "Criteria arrays must be one-dimensional."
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
' DESCRIPTION: Converts a supported scalar criterion To the existing filter format.
' INPUTS:      Value (Variant) - Scalar criterion value.
' RETURNS:     String - Criterion text For U_Filter.EvaluateCriteria.
' ==============================================================================
Private Function CriteriaText(Byval Value As Variant) As String
	If IsObject(Value) Or IsArray(Value) Then
		Err.Raise vbObjectError + 523, "C_Criteria.Add", "Criteria values must be scalar."
	End If

	Select Case VarType(Value)
		Case vbString, vbBoolean, vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbDate
		CriteriaText = CStr(Value)
		Case Else
		Err.Raise vbObjectError + 523, "C_Criteria.Add", "Unsupported criteria value."
	End Select
End Function

' ==============================================================================
' DESCRIPTION: Checks that at least one criterion has been added.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub Validate()
	If m_Operators.Count = 0 Then
		Err.Raise vbObjectError + 524, "C_Criteria.Validate", "At least one criterion is required."
	End If
End Sub

' ==============================================================================
' DESCRIPTION: Tests a value against all operator groups And any value within each group.
' INPUTS:      Value (Variant) - Value To evaluate.
' RETURNS:     Boolean - True when every operator group matches.
' ==============================================================================
Public Function Matches(Byval Value As Variant) As Boolean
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
