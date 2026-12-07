'namespace=Modules\Tests

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Focused checks for criteria-based one- and two-dimensional filtering.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Runs the criteria and array filtering checks in Excel.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Public Sub RunArrayFilterTests()
    TestFilterValues
    TestFilterRows
    TestInvalidFilters
    Debug.Print "Array filter tests passed."
End Sub

' ==============================================================================
' DESCRIPTION: Checks value filtering, alternatives, bounds, and empty results.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Private Sub TestFilterValues()
    Dim Values(2 To 6) As Variant
    Values(2) = 5: Values(3) = 10: Values(4) = 15: Values(5) = 20: Values(6) = 25

    Dim Criteria As New CriteriaObj
    Criteria.Add ">=", 10
    Criteria.Add "<=", 20

    Dim Result As Variant
    Result = U_Array.FilterValues(Values, Criteria)
    Check IsArray(Result), "Expected matching values."
    Check LBound(Result) = 2 And UBound(Result) = 4, "Expected original lower bound and three matches."
    Check Result(2) = 10 And Result(3) = 15 And Result(4) = 20, "Incorrect range result."

    Dim Alternatives As New CriteriaObj
    Alternatives.Add "=", Array(5, 10)
    Alternatives.Add "=", 25
    Result = U_Array.FilterValues(Values, Alternatives)
    Check UBound(Result) = 4, "Expected three alternative matches."
    Check Result(2) = 5 And Result(3) = 10 And Result(4) = 25, "Incorrect alternatives result."

    Dim NoMatch As New CriteriaObj
    NoMatch.Add ">", 100
    Result = U_Array.FilterValues(Values, NoMatch)
    Check IsEmpty(Result), "Expected Empty when no values match."
End Sub

' ==============================================================================
' DESCRIPTION: Checks row match modes, headers, bounds, and no-match behavior.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Private Sub TestFilterRows()
    Const StatusColumn As Long = 3
    Const PriorityColumn As Long = 4
    Dim Rows(0 To 4, 2 To 4) As Variant
    Rows(0, 2) = "Name": Rows(0, 3) = "Status": Rows(0, 4) = "Priority"
    Rows(1, 2) = "A": Rows(1, 3) = "Open": Rows(1, 4) = 5
    Rows(2, 2) = "B": Rows(2, 3) = "Pending": Rows(2, 4) = 3
    Rows(3, 2) = "C": Rows(3, 3) = "Closed": Rows(3, 4) = 8
    Rows(4, 2) = "D": Rows(4, 3) = "Pending": Rows(4, 4) = 7

    Dim Statuses As New CriteriaObj
    Statuses.Add "=", Array("Open", "Pending")
    Dim Priority As New CriteriaObj
    Priority.Add ">=", 5
    Dim Filters As New FiltersObj
    Filters.FilterColumn StatusColumn, Statuses
    Filters.FilterColumn PriorityColumn, Priority

    Dim Result As Variant
    Result = U_Array.FilterRows(Rows, Filters, SkipRowsCount:=1)
    Check LBound(Result, 1) = 0 And UBound(Result, 1) = 2, "Incorrect row bounds."
    Check LBound(Result, 2) = 2 And UBound(Result, 2) = 4, "Incorrect column bounds."
    Check Result(0, 2) = "Name" And Result(1, 2) = "A" And Result(2, 2) = "D", "Incorrect MatchAll rows."

    Filters.MatchMode = MatchAny
    Result = U_Array.FilterRows(Rows, Filters, SkipRowsCount:=1)
    Check UBound(Result, 1) = 4, "Expected all four rows for MatchAny."
    Check Result(1, 2) = "A" And Result(2, 2) = "B" And Result(3, 2) = "C" And Result(4, 2) = "D", "Incorrect MatchAny order."

    Dim NoMatch As New CriteriaObj
    NoMatch.Add "=", "Missing"
    Dim NoMatchFilters As New FiltersObj
    NoMatchFilters.FilterColumn StatusColumn, NoMatch
    Result = U_Array.FilterRows(Rows, NoMatchFilters, SkipRowsCount:=1)
    Check IsEmpty(Result), "Expected Empty rather than header-only rows."
    Result = U_Array.FilterRows(Rows, Filters, SkipRowsCount:=5)
    Check IsEmpty(Result), "Expected Empty when all rows are skipped."
End Sub

' ==============================================================================
' DESCRIPTION: Checks that invalid criteria, dimensions, and indexes raise errors.
' INPUTS:      None.
' RETURNS:     None.
'==============================================================================
Private Sub TestInvalidFilters()
    Dim Criteria As New CriteriaObj
    Dim ErrorNumber As Long
    On Error Resume Next
    Criteria.Add "LIKE", "A"
    ErrorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    Check ErrorNumber <> 0, "Invalid operator must raise an error."

    On Error Resume Next
    Criteria.Add "=", Array("A", Null)
    ErrorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    Check ErrorNumber <> 0, "Invalid alternative must raise an error."
    On Error Resume Next
    Criteria.Validate
    ErrorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    Check ErrorNumber <> 0, "A failed Add must not leave partial criteria."

    Criteria.Add "=", "A"
    Dim Rows(1 To 2, 1 To 1) As Variant
    Dim Filters As New FiltersObj
    Filters.FilterColumn 2, Criteria
    Dim Result As Variant
    On Error Resume Next
    Result = U_Array.FilterRows(Rows, Filters)
    ErrorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    Check ErrorNumber <> 0, "Invalid column must raise an error."

    On Error Resume Next
    Result = U_Array.FilterValues(Rows, Criteria)
    ErrorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    Check ErrorNumber <> 0, "Invalid dimensions must raise an error."

    Dim ValidFilters As New FiltersObj
    ValidFilters.FilterColumn 1, Criteria
    On Error Resume Next
    Result = U_Array.FilterRows(Rows, ValidFilters, SkipRowsCount:=-1)
    ErrorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    Check ErrorNumber <> 0, "Negative skip count must raise an error."

    On Error Resume Next
    Result = U_Array.FilterRows(Rows, ValidFilters, SkipRowsCount:=3)
    ErrorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    Check ErrorNumber <> 0, "Excessive skip count must raise an error."

    Dim Cube(1 To 1, 1 To 1, 1 To 1) As Variant
    On Error Resume Next
    Result = U_Array.FilterRows(Cube, ValidFilters)
    ErrorNumber = Err.Number
    Err.Clear
    On Error GoTo 0
    Check ErrorNumber <> 0, "A three-dimensional array must raise an error."
End Sub

' ==============================================================================
' DESCRIPTION: Raises an error when a test condition is false.
' INPUTS:      Condition (Boolean) - Test result.
'              Message (String) - Failure description.
' RETURNS:     None.
'==============================================================================
Private Sub Check(ByVal Condition As Boolean, ByVal Message As String)
    If Not Condition Then Err.Raise vbObjectError + 540, "ArrayFilterTests", Message
End Sub
