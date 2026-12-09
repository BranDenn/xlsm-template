'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Reads data from workbooks And writes arrays To worksheet ranges.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Reads worksheet values from an external workbook's current region.
' INPUTS:      FilePath (String) - Path of the workbook To open.
'              FirstAddress (String) - Top-left cell address of the data.
'              SheetName (String, Optional) - Worksheet name; blank uses the active sheet.
' RETURNS:     Variant - Two-dimensional array starting at FirstAddress And ending at
'              the current region's bottom-right cell. Protected sheets cannot be read.
' ==============================================================================
Public Function GetWorksheetDataFromFile(Byval FilePath As String, Byval FirstAddress As String, Optional Byval SheetName As String = "") As Variant
    Dim WB As Workbook
    Dim TargetSheet As Worksheet
    Dim TotalRange As Range
    Dim Data As Variant
    Dim ErrorNumber As Long
    Dim ErrorSource As String
    Dim ErrorDescription As String
    Dim PreviousSecurity As MsoAutomationSecurity
    Dim SecurityChanged As Boolean

    On Error Goto ErrorHandler
    PreviousSecurity = Application.AutomationSecurity
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    SecurityChanged = True
    Set WB = Workbooks.Open(FileName:=FilePath, ReadOnly:=True, CorruptLoad:=xlRepairFile)
    Application.AutomationSecurity = PreviousSecurity
    SecurityChanged = False

    If SheetName = "" Then
    Set TargetSheet = WB.ActiveSheet
    Else
    Set TargetSheet = WB.Sheets(SheetName)
    End If

    If TargetSheet.FilterMode Then TargetSheet.ShowAllData

    ' The current region ends at fully blank rows Or columns And requires an unprotected sheet.
    Set TotalRange = U_Range.GetDataRange(TargetSheet.Range(FirstAddress))

    If TotalRange.Cells.CountLarge = 1 Then
    ReDim Data(1 To 1, 1 To 1)
    Data(1, 1) = TotalRange.Value
    Else
    Data = TotalRange.Value
    End If

    WB.Close SaveChanges:=False
    Set WB = Nothing

    GetWorksheetDataFromFile = Data
    Exit Function

 ErrorHandler:
    ErrorNumber = Err.Number
    ErrorSource = Err.Source
    ErrorDescription = Err.Description

    On Error Resume Next
    If SecurityChanged Then
    Err.Clear
    Application.AutomationSecurity = PreviousSecurity
    If Err.Number <> 0 Then ErrorDescription = ErrorDescription & " Could Not restore automation security: " & Err.Description
    End If
    Err.Clear
    If Not WB Is Nothing Then WB.Close SaveChanges:=False
    If Err.Number <> 0 Then ErrorDescription = ErrorDescription & " Could Not close the opened workbook: " & Err.Description
    Set WB = Nothing
    On Error Goto 0
    Err.Raise ErrorNumber, ErrorSource, ErrorDescription
End Function

' ==============================================================================
' DESCRIPTION: Writes a two-dimensional array starting at a worksheet cell.
' INPUTS:      Data (Variant) - Two-dimensional array To write.
'              FirstCell (Range) - Top-left destination cell.
' RETURNS:     Range - Destination range populated by the array.
' ==============================================================================
Public Function InsertDataRange(Byval Data As Variant, Byval FirstCell As Range) As Range
    If Not IsArray(Data) Then
    Error.Throw "InsertDataRange requires a two-dimensional array."
    Exit Function
    End If
    If FirstCell Is Nothing Then
    Error.Throw "InsertDataRange requires a destination cell."
    Exit Function
    End If

    Dim RowCount As Long
    Dim ColCount As Long
    Dim ThirdDimension As Long

    On Error Resume Next
    ThirdDimension = LBound(Data, 3)
    If Err.Number = 0 Then
    On Error Goto 0
    Error.Throw "InsertDataRange requires a two-dimensional array."
    Exit Function
    End If
    Err.Clear
    On Error Goto InvalidArray

    RowCount = UBound(Data, 1) - LBound(Data, 1) + 1
    ColCount = UBound(Data, 2) - LBound(Data, 2) + 1
    On Error Goto 0

    ' Ensure only the first cell is selected
    Set FirstCell = FirstCell.Cells(1, 1)

    Dim WS As Worksheet
    Set WS = FirstCell.Worksheet

    Dim LastCell As Range
    Set LastCell = FirstCell.Offset(RowCount - 1, ColCount - 1)

    Dim TotalRange As Range
    Set TotalRange = WS.Range(FirstCell, LastCell)

    TotalRange.value = Data

    ' Returns the range in Case of wanting additional transforms
    Set InsertDataRange = TotalRange
    Exit Function

 InvalidArray:
    Error.Throw "InsertDataRange requires a non-empty, two-dimensional array."
End Function
