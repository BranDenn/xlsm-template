'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Applies border And header formatting To worksheet ranges.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Applies a continuous border To one side of a range.
' INPUTS:      DataRange (Range) - Target cells.
'              BorderSide (XlBordersIndex) - Border side To format.
'              Weight (XlBorderWeight, Optional) - Border thickness; defaults To xlThin.
' RETURNS:     None.
' ==============================================================================
Public Sub BorderOne(Byval DataRange As Range, Byval BorderSide As XlBordersIndex, Optional Byval Weight As XlBorderWeight = xlThin)
    With DataRange.Borders(BorderSide)
    .LineStyle = xlContinuous
    .ColorIndex = 0 ' Automatic / Black color
    .TintAndShade = 0
    .Weight = Weight
    End With
End Sub

' ==============================================================================
' DESCRIPTION: Applies interior gridlines And/Or an outer border To a range.
' INPUTS:      DataRange (Range) - Target cells.
'              Weight (XlBorderWeight, Optional) - Border thickness; defaults To xlThin.
'              Inside (Boolean, Optional) - Whether To draw interior borders.
'              Outside (Boolean, Optional) - Whether To draw perimeter borders.
' RETURNS:     None.
' ==============================================================================
Public Sub CreateBorders(Byval DataRange As Range, Optional Byval Weight As XlBorderWeight = xlThin, Optional Byval Inside As Boolean = True, Optional Byval Outside As Boolean = True)
    ' Clear diagonal lines To ensure clean visual results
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
    If DataRange.Columns.Count > 1 Then BorderOne DataRange, xlInsideVertical, Weight
    If DataRange.Rows.Count > 1 Then BorderOne DataRange, xlInsideHorizontal, Weight
    End If
End Sub

' ==============================================================================
' DESCRIPTION: Formats the header row And optionally labels And filters the full range.
' INPUTS:      R (Range) - Dataset range whose first row is the header.
'              Filter (Boolean, Optional) - Whether To apply AutoFilter To the full range.
' RETURNS:     None.
' ==============================================================================
Public Sub CreateHeader(Byval R As Range, Optional Byval Filter As Boolean = True)
    If R Is Nothing Then
    Error.Throw "CreateHeader requires a dataset range."
    Exit Sub
    End If

    Dim HeaderRow As Range
    Set HeaderRow = R.Rows(1) ' Targets the very first row of the provided dataset range

    Dim col As Range
    Dim i As Long
    If Filter Then
    For i = 1 To R.Columns.Count
    Set col = R.Columns(i)
    If IsError(col.Cells(1, 1).Value) Then
    Error.Throw "CreateHeader found an error value in the header at " & col.Cells(1, 1).Address(False, False) & "."
    Exit Sub
    End If
    Next i
    End If

    ' Format headers With bold typography And a distinct medium underline accent
    Call BorderOne(HeaderRow, xlEdgeBottom, xlMedium)
    HeaderRow.Font.Bold = True

    If Filter Then
    Dim targetWS As Worksheet
    Set targetWS = R.Worksheet
    If targetWS.AutoFilterMode Then targetWS.AutoFilterMode = False

    For i = 1 To R.Columns.Count
    Set col = R.Columns(i)
    If Not col.Cells(1, 1).HasFormula Then
    If Trim$(CStr(col.Cells(1, 1).Value)) = "" Then
    col.Cells(1, 1).Value = "Column " & CStr(col.Column)
    Else
    col.Cells(1, 1).Value = Trim$(Replace(CStr(col.Cells(1, 1).Value), Chr(10), ""))
    End If
    End If
    Next i

    R.AutoFilter
    End If
End Sub
