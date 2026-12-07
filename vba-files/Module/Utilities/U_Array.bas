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
    SecondDimension = LBound(Values, 2)
    IsOneDimensionalArray = (Err.Number <> 0)
    Err.Clear
    On Error GoTo 0
End Function

' ==============================================================================
' DESCRIPTION: Returns array values that do not match a specified target.
' INPUTS:      arr (Variant) - Array of values to filter.
'              target (Variant) - Value to exclude.
'              IgnoreCase (Boolean, Optional) - Whether string comparisons ignore case.
' RETURNS:     Variant - Array of values that did not match the target.
'==============================================================================
Public Function Filtered(arr As Variant, target As Variant, Optional IgnoreCase As Boolean = False) As Variant
    If Not IsAllocated(arr) Then
        Filtered = Array()
        Exit Function
    End If

    Dim result() As Variant
    Dim count As Long: count = 0
    Dim item As Variant

    ReDim result(0 To UBound(arr) - LBound(arr))

    For Each item In arr
        If Not ItemsMatch(item, target, IgnoreCase) Then
            result(count) = item
            count = count + 1
        End If
    Next item
    
    If count = 0 Then
        Filtered = Array()
    Else
        ReDim Preserve result(0 To count - 1)
        Filtered = result
    End If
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

' ==============================================================================
' DESCRIPTION: Filters a 2D array by row using criteria for selected columns.
' INPUTS:      SourceArray (Variant) - Two-dimensional source data.
'              Filters (Dictionary) - Column-index keys and accepted value/operator criteria.
'              SkipRowsCount (Long, Optional) - Number of leading rows to preserve.
' RETURNS:     Variant - Filtered 2D array, or Empty when no data rows match.
'==============================================================================
    Public Function Filter2D(ByVal SourceArray As Variant, ByVal Filters As Scripting.Dictionary, Optional ByVal SkipRowsCount As Long = 0) As Variant
        ' Return Empty immediately if input is not an array or dictionary is empty
        If Not IsArray(SourceArray) Then Exit Function
        If Filters Is Nothing Then
            Filter2D = SourceArray
            Exit Function
        End If
        If Filters.Count = 0 Then
            Filter2D = SourceArray
            Exit Function
        End If
        
        ' Extract array bounds
        Dim totalRows As Long: totalRows = UBound(SourceArray, 1)
        Dim totalCols As Long: totalCols = UBound(SourceArray, 2)
        Dim startRow As Long: startRow = LBound(SourceArray, 1)
        Dim startCols As Long: startCols = LBound(SourceArray, 2)
        
        ' Validate SkipRowsCount to ensure it doesn't exceed array dimensions
        If SkipRowsCount < 0 Then SkipRowsCount = 0
        If (startRow + SkipRowsCount - 1) > totalRows Then
            Filter2D = Empty
            Exit Function
        End If
        
        ' Setup destination array matching the maximum possible size
        Dim ResultArray As Variant
        ReDim ResultArray(startRow To totalRows, startCols To totalCols)
        
        Dim rSource As Long, cSource As Long, rResult As Long
        rResult = startRow - 1
        
        ' 1. Automatically copy over and preserve header rows
        If SkipRowsCount > 0 Then
            For rSource = startRow To (startRow + SkipRowsCount - 1)
                rResult = rResult + 1
                For cSource = startCols To totalCols
                    ResultArray(rResult, cSource) = SourceArray(rSource, cSource)
                Next cSource
            Next rSource
        End If
        
        Dim colIdx As Variant
        Dim criteriaList As Variant
        Dim criteriaItem As Variant
        Dim rawVal As Variant
        Dim keepRow As Boolean
        Dim matchFound As Boolean
        Dim i As Long
        
        ' 2. Main data row evaluation loop (starts right after the skipped rows)
        For rSource = (startRow + SkipRowsCount) To totalRows
            keepRow = True ' Assume row fits criteria until proven otherwise
            
            ' Evaluate each filter criteria specified in the Dictionary
            For Each colIdx In Filters.Keys
                ' Protect against out-of-bound index requests
                If CLng(colIdx) >= startCols And CLng(colIdx) <= totalCols Then
                    criteriaList = Filters(colIdx)
                    rawVal = SourceArray(rSource, CLng(colIdx))
                    matchFound = False
                    
                    ' Check if current cell value matches any item in the criteria list
                    If IsArray(criteriaList) Then
                        If IsAllocated(criteriaList) Then
                            If Not IsOneDimensionalArray(criteriaList) Then
                                Error.Throw "Filter criteria arrays must be one-dimensional."
                                Exit Function
                            End If
                            For i = LBound(criteriaList) To UBound(criteriaList)
                                criteriaItem = criteriaList(i)
                                If Not IsNull(criteriaItem) And Not IsError(criteriaItem) Then
                                    If EvaluateCriteria(rawVal, CStr(criteriaItem)) Then
                                        matchFound = True
                                        Exit For
                                    End If
                                End If
                            Next i
                        End If
                    ElseIf Not IsNull(criteriaList) And Not IsError(criteriaList) Then
                        ' Handle fallback if user passed a single string/variant instead of an array
                        If EvaluateCriteria(rawVal, CStr(criteriaList)) Then
                            matchFound = True
                        End If
                    End If
                    
                    ' If a column fails to match its criteria, reject the entire row
                    If Not matchFound Then
                        keepRow = False
                        Exit For
                    End If
                End If
            Next colIdx
            
            ' If row passed all filters, copy it to the memory results buffer
            If keepRow Then
                rResult = rResult + 1
                For cSource = startCols To totalCols
                    ResultArray(rResult, cSource) = SourceArray(rSource, cSource)
                Next cSource
            End If
        Next rSource
        
        ' 3. Slice array to exact match size or return Empty if no data records qualified
        If rResult >= (startRow + SkipRowsCount) Then
            Dim FinalArray As Variant
            ReDim FinalArray(startRow To rResult, startCols To totalCols)
            For rSource = startRow To rResult
                For cSource = startCols To totalCols
                    FinalArray(rSource, cSource) = ResultArray(rSource, cSource)
                Next cSource
            Next rSource
            Filter2D = FinalArray
        Else
            ' No data rows matched criteria; return Empty
            Filter2D = Empty
        End If
    End Function