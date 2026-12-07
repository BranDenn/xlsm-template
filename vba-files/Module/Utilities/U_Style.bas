'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Applies border and header formatting to worksheet ranges.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Applies a continuous border to one side of a range.
' INPUTS:      DataRange (Range) - Target cells.
'              BorderSide (XlBordersIndex) - Border side to format.
'              Weight (XlBorderWeight, Optional) - Border thickness; defaults to xlThin.
' RETURNS:     None.
'==============================================================================
Public Sub BorderOne(ByVal DataRange As Range, ByVal BorderSide As XlBordersIndex, Optional ByVal Weight As XlBorderWeight = xlThin)
    With DataRange.Borders(BorderSide)
        .LineStyle = xlContinuous
        .ColorIndex = 0 ' Automatic / Black color
        .TintAndShade = 0
        .Weight = Weight
    End With
End Sub

' ==============================================================================
' DESCRIPTION: Applies interior gridlines and/or an outer border to a range.
' INPUTS:      DataRange (Range) - Target cells.
'              Weight (XlBorderWeight, Optional) - Border thickness; defaults to xlThin.
'              Inside (Boolean, Optional) - Whether to draw interior borders.
'              Outside (Boolean, Optional) - Whether to draw perimeter borders.
' RETURNS:     None.
'==============================================================================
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
' DESCRIPTION: Formats the first row as a header and optionally applies filters.
' INPUTS:      R (Range) - Dataset range whose first row is the header.
'              Filter (Boolean, Optional) - Whether to apply AutoFilter; defaults to True.
' RETURNS:     None.
'==============================================================================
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
