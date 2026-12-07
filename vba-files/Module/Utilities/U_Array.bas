'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Array validation, search, transformation, and filtering helpers.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Checks whether a Variant contains an initialized array.
' INPUTS:      arr (Variant) - Value to inspect.
' RETURNS:     Boolean - True when the array has valid bounds; otherwise False.
'==============================================================================
Public Function IsAllocated(arr As Variant) As Boolean
    ' Verifies it's an array and has been initialized with dimensions
    If Not IsArray(arr) Then Exit Function
    
    On Error Resume Next
    IsAllocated = (LBound(arr) <= UBound(arr))
    On Error GoTo 0
End Function

' ==============================================================================
' DESCRIPTION: Tests whether every array element equals the target value.
' INPUTS:      arr (Variant) - Array of values to inspect.
'              target (Variant) - Value each element must match.
' RETURNS:     Boolean - True when all elements match; otherwise False.
'==============================================================================
Function Every(arr As Variant, target As Variant) As Boolean
    Dim Item As Variant
    Every = True ' Assume True until proven otherwise
    If Not IsAllocated(arr) Then Exit Function
    
    For Each Item In arr
        If Not ItemsMatch(Item, target, False) Then
            Every = False
            Exit Function ' Short-circuit early
        End If
    Next Item
End Function

' ==============================================================================
' DESCRIPTION: Checks whether an array contains the target value.
' INPUTS:      arr (Variant) - Array of values to search.
'              target (Variant) - Value to find.
' RETURNS:     Boolean - True when the target is present; otherwise False.
'==============================================================================
Function Includes(arr As Variant, target As Variant) As Boolean
    Includes = FindIndex(arr, target) <> -1
End Function

' ==============================================================================
' DESCRIPTION: Finds the index of the first matching array element.
' INPUTS:      arr (Variant) - Array of values to search.
'              target (Variant) - Value to find.
' RETURNS:     Long - Index of the first match, or -1 when no match is found.
'==============================================================================
Function FindIndex(arr As Variant, target As Variant) As Long
    Dim i As Long
    
    ' Default to -1 if not found (standard convention)
    FindIndex = -1
    If Not IsAllocated(arr) Then Exit Function
    If Not IsOneDimensionalArray(arr) Then
        Error.Throw "FindIndex requires a one-dimensional array."
        Exit Function
    End If

    For i = LBound(arr) To UBound(arr)
        If ItemsMatch(arr(i), target, False) Then
            FindIndex = i
            Exit Function ' Stop immediately on first match
        End If
    Next i
End Function

' ==============================================================================
' DESCRIPTION: Returns the distinct values from an array.
' INPUTS:      arr (Variant) - Array of values to deduplicate.
' RETURNS:     Variant - Array containing the first occurrence of each value.
'==============================================================================
Public Function Unique(arr As Variant) As Variant
    If Not IsAllocated(arr) Then
        Unique = Array()
        Exit Function
    End If
    
    Dim dict As New Scripting.Dictionary
    
    Dim item As Variant
    For Each item In arr
        If Not dict.Exists(item) Then dict.Add item, Nothing
    Next item
    
    Unique = dict.Keys
End Function

' ==============================================================================
' DESCRIPTION: Compares two values, optionally ignoring case for strings.
' INPUTS:      item (Variant) - First value to compare.
'              target (Variant) - Second value to compare.
'              IgnoreCase (Boolean) - Whether string comparisons ignore case.
' RETURNS:     Boolean - True when the values match.
'==============================================================================
Private Function ItemsMatch(ByVal item As Variant, ByVal target As Variant, ByVal IgnoreCase As Boolean) As Boolean
    If IsNull(item) Or IsNull(target) Then
        ItemsMatch = IsNull(item) And IsNull(target)
        Exit Function
    End If
    If IsError(item) Or IsError(target) Then Exit Function

    If IgnoreCase And VarType(item) = vbString And VarType(target) = vbString Then
        ItemsMatch = (StrComp(item, target, vbTextCompare) = 0)
    Else
        ItemsMatch = (item = target)
    End If
End Function

' ==============================================================================
' DESCRIPTION: Checks whether an allocated array has exactly one dimension.
' INPUTS:      Values (Variant) - Array to inspect.
' RETURNS:     Boolean - True when Values is an allocated one-dimensional array.
'==============================================================================
Private Function IsOneDimensionalArray(ByVal Values As Variant) As Boolean
    If Not IsAllocated(Values) Then Exit Function

    Dim SecondDimension As Long
    On Error Resume Next
    Err.Clear
    SecondDimension = LBound(Values, 2)
    IsOneDimensionalArray = (Err.Number <> 0)
    Err.Clear
    On Error GoTo 0
End Function

' ==============================================================================
' DESCRIPTION: Keeps values matching the supplied criteria.
' INPUTS:      Values (Variant) - Allocated one-dimensional array.
'              Criteria (CriteriaObj) - Conditions to apply to each value.
' RETURNS:     Variant - One-dimensional array with the original lower bound, or Empty.
'==============================================================================
Public Function FilterValues(ByVal Values As Variant, ByVal Criteria As CriteriaObj) As Variant
    If Not IsOneDimensionalArray(Values) Then
        Err.Raise vbObjectError + 530, "U_Array.FilterValues", "Values must be an allocated one-dimensional array."
    End If
    If Criteria Is Nothing Then
        Err.Raise vbObjectError + 531, "U_Array.FilterValues", "Criteria must not be Nothing."
    End If
    Criteria.Validate

    Dim FirstIndex As Long: FirstIndex = LBound(Values)
    Dim LastIndex As Long: LastIndex = UBound(Values)
    Dim Result() As Variant
    ReDim Result(FirstIndex To LastIndex)

    Dim Index As Long
    Dim MatchCount As Long
    For Index = FirstIndex To LastIndex
        If Criteria.Matches(Values(Index)) Then
            Result(FirstIndex + MatchCount) = Values(Index)
            MatchCount = MatchCount + 1
        End If
    Next Index

    If MatchCount > 0 Then
        ReDim Preserve Result(FirstIndex To FirstIndex + MatchCount - 1)
        FilterValues = Result
    End If
End Function

' ==============================================================================
' DESCRIPTION: Keeps rows matching the supplied column filters.
' INPUTS:      SourceArray (Variant) - Allocated two-dimensional array.
'              Filters (FiltersObj) - Column criteria and match mode.
'              SkipRowsCount (Long, Optional) - Leading rows to preserve.
' RETURNS:     Variant - Two-dimensional array with original lower bounds, or Empty.
'==============================================================================
Public Function FilterRows(ByVal SourceArray As Variant, ByVal Filters As FiltersObj, Optional ByVal SkipRowsCount As Long = 0) As Variant
    If Not IsTwoDimensionalArray(SourceArray) Then
        Err.Raise vbObjectError + 532, "U_Array.FilterRows", "SourceArray must be an allocated two-dimensional array."
    End If
    If Filters Is Nothing Then
        Err.Raise vbObjectError + 533, "U_Array.FilterRows", "Filters must not be Nothing."
    End If

    Dim FirstRow As Long: FirstRow = LBound(SourceArray, 1)
    Dim LastRow As Long: LastRow = UBound(SourceArray, 1)
    Dim FirstColumn As Long: FirstColumn = LBound(SourceArray, 2)
    Dim LastColumn As Long: LastColumn = UBound(SourceArray, 2)
    If SkipRowsCount < 0 Or CDbl(SkipRowsCount) > CDbl(LastRow) - CDbl(FirstRow) + 1 Then
        Err.Raise vbObjectError + 534, "U_Array.FilterRows", "SkipRowsCount is outside the source row count."
    End If
    Filters.Validate FirstColumn, LastColumn
    If CDbl(SkipRowsCount) = CDbl(LastRow) - CDbl(FirstRow) + 1 Then Exit Function

    Dim Buffer As Variant
    ReDim Buffer(FirstRow To LastRow, FirstColumn To LastColumn)
    Dim RowIndex As Long
    Dim ColumnIndex As Long
    Dim MatchCount As Long
    For RowIndex = FirstRow To LastRow
        If CDbl(RowIndex) - CDbl(FirstRow) < SkipRowsCount Then
            For ColumnIndex = FirstColumn To LastColumn
                Buffer(RowIndex, ColumnIndex) = SourceArray(RowIndex, ColumnIndex)
            Next ColumnIndex
        ElseIf Filters.MatchesRow(SourceArray, RowIndex) Then
            For ColumnIndex = FirstColumn To LastColumn
                Buffer(FirstRow + SkipRowsCount + MatchCount, ColumnIndex) = SourceArray(RowIndex, ColumnIndex)
            Next ColumnIndex
            MatchCount = MatchCount + 1
        End If
    Next RowIndex
    If MatchCount = 0 Then Exit Function

    Dim Result As Variant
    Dim LastResultRow As Long: LastResultRow = FirstRow + SkipRowsCount + MatchCount - 1
    ReDim Result(FirstRow To LastResultRow, FirstColumn To LastColumn)
    For RowIndex = FirstRow To LastResultRow
        For ColumnIndex = FirstColumn To LastColumn
            Result(RowIndex, ColumnIndex) = Buffer(RowIndex, ColumnIndex)
        Next ColumnIndex
    Next RowIndex
    FilterRows = Result
End Function

' ==============================================================================
' DESCRIPTION: Checks whether an allocated array has exactly two dimensions.
' INPUTS:      Values (Variant) - Array to inspect.
' RETURNS:     Boolean - True when Values is an allocated two-dimensional array.
'==============================================================================
Private Function IsTwoDimensionalArray(ByVal Values As Variant) As Boolean
    If Not IsAllocated(Values) Then Exit Function

    Dim Bound As Long
    Dim HasSecondDimension As Boolean
    Dim HasThirdDimension As Boolean
    On Error Resume Next
    Err.Clear
    Bound = LBound(Values, 2)
    HasSecondDimension = (Err.Number = 0)
    Err.Clear
    Bound = LBound(Values, 3)
    HasThirdDimension = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
    IsTwoDimensionalArray = HasSecondDimension And Not HasThirdDimension
End Function


' ==============================================================================
' DESCRIPTION: Flattens a 2D array by joining non-empty values in each column.
' INPUTS:      TwoDArray (Variant) - Two-dimensional array to flatten.
'              Delimiter (String, Optional) - Separator between joined values.
' RETURNS:     Variant() - One combined string per input column.
'==============================================================================
Public Function Flatten2D(ByVal TwoDArray As Variant, Optional ByVal Delimiter As String = " ") As Variant()
    Dim ResultArray() As Variant
    Dim totalRows As Long
    Dim totalCols As Long
    Dim RowIdx As Long
    Dim colIdx As Long
    Dim CombinedValue As String
    Dim ItemValue As String
    
    ' Check if the input is a valid array
    If Not IsArray(TwoDArray) Then Exit Function
    
    ' Determine dimensions (assumes a standard 2D array)
    On Error Resume Next
    totalRows = UBound(TwoDArray, 1) - LBound(TwoDArray, 1) + 1
    totalCols = UBound(TwoDArray, 2) - LBound(TwoDArray, 2) + 1
    On Error GoTo 0
    
    ' Exit if the array is empty or improperly dimensioned
    If totalRows = 0 Or totalCols = 0 Then Exit Function
    
    ' Dimension the resulting 1D array to match the number of columns
    ReDim ResultArray(0 To totalCols - 1)
    
    ' Loop through columns first, then down the rows to concatenate vertically
    For colIdx = LBound(TwoDArray, 2) To UBound(TwoDArray, 2)
        CombinedValue = ""
        
        For RowIdx = LBound(TwoDArray, 1) To UBound(TwoDArray, 1)
            ItemValue = Trim(CStr(TwoDArray(RowIdx, colIdx)))
            
            ' Append the text if the cell isn't empty
            If ItemValue <> "" Then
                If CombinedValue = "" Then
                    CombinedValue = ItemValue
                Else
                    CombinedValue = CombinedValue & Delimiter & ItemValue
                End If
            End If
        Next RowIdx
        
        ' Map to the 0-indexed output array
        ResultArray(colIdx - LBound(TwoDArray, 2)) = CombinedValue
    Next colIdx
    
    Flatten2D = ResultArray
End Function