Attribute VB_Name = "U_Sheet"
'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Provides workbook, worksheet, And workbook-object accessors.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Returns the workbook containing this VBA project.
' INPUTS:      None.
' RETURNS:     Workbook - ThisWorkbook.
' ==============================================================================
Public Function ThisWB() As Workbook: Set ThisWB = ThisWorkbook: End Function

' ==============================================================================
' DESCRIPTION: Checks whether a worksheet exists in a workbook.
' INPUTS:      SheetName (String) - Worksheet name To check.
'              WB (Workbook, Optional) - Workbook To search; defaults To ThisWorkbook.
' RETURNS:     Boolean - True when the worksheet exists; otherwise False.
' ==============================================================================
Public Function SheetExists(SheetName As String, Optional WB As Workbook) As Boolean
	If WB Is Nothing Then Set WB = ThisWB

	Dim TargetSheet As Worksheet
	Dim LookupErrorNumber As Long
	Dim LookupErrorSource As String
	Dim LookupErrorDescription As String

	Err.Clear
	On Error Resume Next
	Set TargetSheet = WB.Worksheets(SheetName)
	LookupErrorNumber = Err.Number
	LookupErrorSource = Err.Source
	LookupErrorDescription = Err.Description
	On Error GoTo 0
	Err.Clear

	If LookupErrorNumber = 9 Then Exit Function
	If LookupErrorNumber <> 0 Then Err.Raise LookupErrorNumber, LookupErrorSource, LookupErrorDescription

	SheetExists = Not (TargetSheet Is Nothing)
End Function

' ==============================================================================
' DESCRIPTION: Checks whether a range address Or name resolves on a worksheet.
' INPUTS:      Sheet (Worksheet) - Worksheet used To resolve the range.
'              RangeName (String) - Range address Or defined name To check.
' RETURNS:     Boolean - True when the range resolves; otherwise False.
' ==============================================================================
Public Function RangeExists(Sheet As Worksheet, RangeName As String) As Boolean
	If Sheet Is Nothing Then Exit Function

	Dim TargetRange As Range
	On Error Goto LookupError
	Set TargetRange = Sheet.Range(RangeName)
	On Error Goto 0

	RangeExists = Not TargetRange Is Nothing
	Exit Function

LookupError:
	If Err.Number = 1004 Then Exit Function
	Err.Raise Err.Number, Err.Source, Err.Description
End Function

' ==============================================================================
' DESCRIPTION: Checks whether a table exists on a worksheet.
' INPUTS:      Sheet (Worksheet) - Worksheet To search.
'              TableName (String) - Table name To check.
' RETURNS:     Boolean - True when the table exists; otherwise False.
' ==============================================================================
Public Function TableExists(Sheet As Worksheet, TableName As String) As Boolean
	If Sheet Is Nothing Then Exit Function

	Dim TargetTable As ListObject
	Dim LookupErrorNumber As Long
	Dim LookupErrorSource As String
	Dim LookupErrorDescription As String

	Err.Clear
	On Error Resume Next
	Set TargetTable = Sheet.ListObjects(TableName)
	LookupErrorNumber = Err.Number
	LookupErrorSource = Err.Source
	LookupErrorDescription = Err.Description
	On Error GoTo 0
	Err.Clear

	If LookupErrorNumber = 9 Then Exit Function
	If LookupErrorNumber <> 0 Then Err.Raise LookupErrorNumber, LookupErrorSource, LookupErrorDescription

	TableExists = Not (TargetTable Is Nothing)
End Function

' ==============================================================================
' DESCRIPTION: Checks whether a PivotTable exists on a worksheet.
' INPUTS:      Sheet (Worksheet) - Worksheet To search.
'              PivotTableName (String) - PivotTable name To check.
' RETURNS:     Boolean - True when the PivotTable exists; otherwise False.
' ==============================================================================
Public Function PivotExists(Sheet As Worksheet, PivotTableName As String) As Boolean
	If Sheet Is Nothing Then Exit Function

	Dim TargetPivot As PivotTable
	For Each TargetPivot In Sheet.PivotTables
		If StrComp(TargetPivot.Name, PivotTableName, vbTextCompare) = 0 Then
			PivotExists = True
			Exit Function
		End If
	Next TargetPivot
End Function

' ==============================================================================
' DESCRIPTION: Checks whether a chart object exists on a worksheet.
' INPUTS:      Sheet (Worksheet) - Worksheet To search.
'              ChartName (String) - Chart object name To check.
' RETURNS:     Boolean - True when the chart exists; otherwise False.
' ==============================================================================
Public Function ChartExists(Sheet As Worksheet, ChartName As String) As Boolean
	If Sheet Is Nothing Then Exit Function

	Dim TargetChart As ChartObject
	Dim LookupErrorNumber As Long
	Dim LookupErrorSource As String
	Dim LookupErrorDescription As String

	Err.Clear
	On Error Resume Next
	Set TargetChart = Sheet.ChartObjects(ChartName)
	LookupErrorNumber = Err.Number
	LookupErrorSource = Err.Source
	LookupErrorDescription = Err.Description
	On Error GoTo 0
	Err.Clear

	If LookupErrorNumber = 9 Then Exit Function
	If LookupErrorNumber <> 0 Then Err.Raise LookupErrorNumber, LookupErrorSource, LookupErrorDescription

	ChartExists = Not (TargetChart Is Nothing)
End Function

' ==============================================================================
' DESCRIPTION: Retrieves a worksheet by name from the selected workbook.
' INPUTS:      SheetName (String) - Worksheet name.
'              WB (Workbook, Optional) - Workbook To search; defaults To ThisWorkbook.
' RETURNS:     Worksheet - The matching worksheet.
' ==============================================================================
Public Function GetSheet(SheetName As String, Optional WB As Workbook) As Worksheet:
	If WB Is Nothing Then Set WB = ThisWB
	If Not SheetExists(SheetName, WB) Then
		Err.Raise vbObjectError + 668, "U_Sheet.GetSheet", "The sheet """ & SheetName & """ does Not exist in the specified workbook."
	End If

	Set GetSheet = WB.Worksheets(SheetName)
End Function

' ==============================================================================
' DESCRIPTION: Retrieves a named range from a worksheet.
' INPUTS:      Sheet (Worksheet) - Worksheet containing the range.
'              RangeName (String) - Range address Or defined name.
' RETURNS:     Range - The resolved range.
' ==============================================================================
Public Function GetRange(Sheet As Worksheet, RangeName As String) As Range:
	If Sheet Is Nothing Then
		Err.Raise vbObjectError + 669, "U_Sheet.GetRange", "Cannot retrieve range """ & RangeName & """ because the worksheet reference is Nothing."
	End If
	If Not RangeExists(Sheet, RangeName) Then
		Err.Raise vbObjectError + 670, "U_Sheet.GetRange", "The range """ & RangeName & """ does Not exist on sheet """ & Sheet.Name & """."
	End If

	Set GetRange = Sheet.Range(RangeName)
End Function

' ==============================================================================
' DESCRIPTION: Retrieves a ListObject by name from a worksheet.
' INPUTS:      Sheet (Worksheet) - Worksheet containing the table.
'              TableName (String) - Table name.
' RETURNS:     ListObject - The matching table.
' ==============================================================================
Public Function GetTable(Sheet As Worksheet, TableName As String) As ListObject
	If Sheet Is Nothing Then
		Err.Raise vbObjectError + 671, "U_Sheet.GetTable", "Cannot retrieve table """ & TableName & """ because the worksheet reference is Nothing."
	End If
	If Not TableExists(Sheet, TableName) Then
		Err.Raise vbObjectError + 672, "U_Sheet.GetTable", "The table """ & TableName & """ does Not exist on sheet """ & Sheet.Name & """."
	End If

	Set GetTable = Sheet.ListObjects(TableName)
End Function

' ==============================================================================
' DESCRIPTION: Retrieves a PivotTable by name from a worksheet.
' INPUTS:      Sheet (Worksheet) - Worksheet containing the PivotTable.
'              PivotTableName (String) - PivotTable name.
' RETURNS:     PivotTable - The matching PivotTable.
' ==============================================================================
Public Function GetPivot(Sheet As Worksheet, PivotTableName As String) As PivotTable
	If Sheet Is Nothing Then
		Err.Raise vbObjectError + 673, "U_Sheet.GetPivot", "Cannot retrieve PivotTable """ & PivotTableName & """ because the worksheet reference is Nothing."
	End If
	If Not PivotExists(Sheet, PivotTableName) Then
		Err.Raise vbObjectError + 674, "U_Sheet.GetPivot", "The pivot table """ & PivotTableName & """ does Not exist on sheet """ & Sheet.Name & """."
	End If

	Set GetPivot = Sheet.PivotTables(PivotTableName)
End Function

' ==============================================================================
' DESCRIPTION: Retrieves a chart object by name from a worksheet.
' INPUTS:      Sheet (Worksheet) - Worksheet containing the chart.
'              ChartName (String) - Chart object name.
' RETURNS:     ChartObject - The matching chart object.
' ==============================================================================
Public Function GetChart(Sheet As Worksheet, ChartName As String) As ChartObject
	If Sheet Is Nothing Then
		Err.Raise vbObjectError + 675, "U_Sheet.GetChart", "Cannot retrieve chart """ & ChartName & """ because the worksheet reference is Nothing."
	End If
	If Not ChartExists(Sheet, ChartName) Then
		Err.Raise vbObjectError + 676, "U_Sheet.GetChart", "The chart """ & ChartName & """ does Not exist on sheet """ & Sheet.Name & """."
	End If

	Set GetChart = Sheet.ChartObjects(ChartName)
End Function

' ==============================================================================
' DESCRIPTION: Asks the user To confirm clearing a worksheet.
' INPUTS:      Title (String) - Worksheet title shown in the confirmation prompt.
' RETURNS:     Boolean - True when the user confirms; otherwise False.
' ==============================================================================
Public Function ConfirmClear(Title As String) As Boolean
	Dim Answer As Long
	Answer = MsgBox("Are you sure you want To clear '" & Title & "' sheet?", vbYesNo + vbExclamation, "Confirm Clear of '" & Title & "' sheet")
	If Answer = vbYes Then ConfirmClear = True
End Function

' ==============================================================================
' DESCRIPTION: Clears worksheet cells, including formatting, Or deletes worksheet cells.
' INPUTS:      WS (Worksheet) - Worksheet To clear.
'              DeleteCells (Boolean, Optional) - Deletes cells when True; otherwise clears cells.
' RETURNS:     None.
' ==============================================================================
Public Sub Clear(Byval WS As Worksheet, Optional DeleteCells As Boolean = False)
	If WS.FilterMode Then WS.ShowAllData
	If DeleteCells Then
		WS.Cells.Delete
	Else
		WS.Cells.Clear
	End If
End Sub
