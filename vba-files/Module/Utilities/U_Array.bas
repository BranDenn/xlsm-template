'namespace=Modules\Utilities

Option Explicit

Public Function IsAllocated(arr As Variant) As Boolean
    ' Verifies it's an array and has been initialized with dimensions
    If Not IsArray(arr) Then Exit Function
    
    On Error Resume Next
    IsAllocated = (LBound(arr) <= UBound(arr))
    On Error GoTo 0
End Function

Function Every(arr As Variant, target As Variant) As Boolean
    Dim Item As Variant
    Every = True ' Assume True until proven otherwise
    If Not IsAllocated(arr) Then Exit Function
    
    For Each Item In arr
        If Item <> target Then
            Every = False
            Exit Function ' Short-circuit early
        End If
    Next Item
End Function

Function Includes(arr As Variant, target As Variant) As Boolean
    Includes = FindIndex(arr, target) <> -1
End Function

Function FindIndex(arr As Variant, target As Variant) As Long
    Dim i As Long
    
    ' Default to -1 if not found (standard convention)
    FindIndex = -1
    If Not IsAllocated(arr) Then Exit Function

    For i = LBound(arr) To UBound(arr)
        If arr(i) = target Then
            FindIndex = i
            Exit Function ' Stop immediately on first match
        End If
    Next i
End Function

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
' DESCRIPTION: Flattens a 2D array of columns and rows into a 1D array by
'              merging vertically stacked elements using a delimiter.
' INPUTS:      TwoDArray - The 2D array (typically header values) to flatten.
'              Delimiter - Optional. The string separator between merged rows. Default is " ".
' RETURNS:     Variant - A 1D array of combined string elements for each column.
' ==============================================================================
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
    ' DESCRIPTION: Filters a 2D array by rows based on multi-column criteria defined
    '              in a Dictionary, matching against lists of acceptable values/operators.
    '              Supports: =, >, <, >=, <=, <>, !=
    ' INPUTS:      SourceArray    - The 2D array to be filtered (includes headers).
    '              Filters        - Scripting.Dictionary mapping 1-based column indices
    '                               to a 1D Array of values/operators to keep.
    '              SkipRowsCount  - Optional. Number of top rows to skip/preserve as
    '                               headers. Default is 0.
    ' RETURNS:     Variant        - A 2D array containing the preserved headers and only
    '                               the data rows that met all filter criteria. Returns
    '                               Empty if no data matches are found.
    ' ==============================================================================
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
                        For i = LBound(criteriaList) To UBound(criteriaList)
                            If EvaluateCriteria(rawVal, CStr(criteriaList(i))) Then
                                matchFound = True
                                Exit For
                            End If
                        Next i
                    Else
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