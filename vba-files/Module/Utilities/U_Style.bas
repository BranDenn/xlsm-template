'namespace=Modules\Utilities

Option Explicit

' ==============================================================================
' DESCRIPTION: Applies a continuous line border to a single specified side of a range.
' INPUTS:      DataRange  (Range)          - The targeted spreadsheet cells.
'              BorderSide (XlBordersIndex)  - The side index (e.g., xlEdgeTop, xlEdgeBottom).
'              Weight     (XlBorderWeight)  - Optional border thickness. Defaults to xlThin.
' ==============================================================================
Public Sub BorderOne(ByVal DataRange As Range, ByVal BorderSide As XlBordersIndex, Optional ByVal Weight As XlBorderWeight = xlThin)
    With DataRange.Borders(BorderSide)
        .LineStyle = xlContinuous
        .ColorIndex = 0 ' Automatic / Black color
        .TintAndShade = 0
        .Weight = Weight
    End With
End Sub

' ==============================================================================
' DESCRIPTION: Draws inside gridlines and/or outside perimeter boundaries around a range.
' INPUTS:      DataRange (Range)          - Target cells to outline.
'              Weight    (XlBorderWeight) - Border line weight. Defaults to xlThin.
'              Inside    (Boolean)        - Toggles interior gridlines. Defaults to True.
'              Outside   (Boolean)        - Toggles outer frame lines. Defaults to True.
' ==============================================================================
Public Sub CreateBorders(ByVal DataRange As Range, Optional ByVal Weight As XlBorderWeight = xlThin, Optional ByVal Inside As Boolean = True, Optional ByVal Outside As Boolean = True)
    ' Clear diagonal lines to ensure clean visual results
    DataRange.Borders(xlDiagonalDown).LineStyle = xlNone
    DataRange.Borders(xlDiagonalUp).LineStyle = xlNone
    
    Dim side As Variant
    
    ' Apply outer perimeter outline frame
    If Outside Then
        Dim OuterBorderArray As Variant
        OuterBorderArray = Array(xlEdgeLeft, xlEdgeRight, xlEdgeTop, xlEdgeBottom)
    
        For Each side In OuterBorderArray
            Call BorderOne(DataRange, side, Weight)
        Next side
    End If
    
    ' Apply internal cross gridlines
    If Inside Then
        Dim InnerBorderArray As Variant
        InnerBorderArray = Array(xlInsideVertical, xlInsideHorizontal)
    
        For Each side In InnerBorderArray
            ' Prevent runtime errors if the range is only a single cell (no interior exists)
            On Error Resume Next
            Call BorderOne(DataRange, side, Weight)
            On Error GoTo 0
        Next side
    End If
End Sub

' ==============================================================================
' DESCRIPTION: Formats the top row of a range as a bold header with a distinct bottom rule.
'              Optionally cleans header strings, applies AutoFilters, and purges blank columns.
' INPUTS:      r      (Range)   - The entire table data structure.
'              Filter (Boolean) - Toggles application of an active AutoFilter. Defaults to True.
' ==============================================================================
Public Sub CreateHeader(ByVal R As Range, Optional ByVal Filter As Boolean = True)
    Dim HeaderRow As Range
    Set HeaderRow = R.Rows(1) ' Targets the very first row of the provided dataset range
    
    ' Format headers with bold typography and a distinct medium underline accent
    Call BorderOne(HeaderRow, xlEdgeBottom, xlMedium)
    HeaderRow.Font.Bold = True
    
    Dim targetWS As Worksheet
    Set targetWS = R.Worksheet
    
    ' Safely turn off any active pre-existing data filter configurations
    If targetWS.AutoFilterMode Then targetWS.AutoFilterMode = False
    
    ' Initialize a fresh AutoFilter container across the range boundary
    If Filter Then
        HeaderRow.AutoFilter
        
        Dim FilterRange As Range
        Set FilterRange = targetWS.AutoFilter.Range
        
        Dim col As Range
        Dim i As Long
        
        ' Loop backwards through data columns to safely handle any column deletion actions
        For i = FilterRange.Columns.Count To 1 Step -1
            Set col = FilterRange.Columns(i)
            
            ' Delete empty headers completely, otherwise strip out disruptive carriage returns
            If Trim(col.Cells(1, 1).value) = "" Then
                col.EntireColumn.Delete
            Else
                col.Cells(1, 1).value = Trim(Replace(col.Cells(1, 1).value, Chr(10), ""))
            End If
        Next i
    End If
End Sub
