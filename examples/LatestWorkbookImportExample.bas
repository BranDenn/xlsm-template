' ==============================================================================
' DESCRIPTION: Imports the newest XLSX report in a chosen folder into a New workbook.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Chooses a folder, imports its newest XLSX current region, And styles it.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub RunLatestWorkbookImportExample()
    Dim picker As FileDialog: Set picker = Application.FileDialog(msoFileDialogFolderPicker)
    picker.Title = "Choose a folder of XLSX reports With headers starting at A1"
    picker.AllowMultiSelect = False
    If picker.Show <> -1 Then Exit Sub

    Dim sourcePath As String
    sourcePath = U_File.GetLatestFileInDirectory(picker.SelectedItems(1), "*.xlsx")
    If Len(sourcePath) = 0 Then
    Err.Raise vbObjectError + 660, "LatestWorkbookImportExample", "The selected folder contains no XLSX reports."
    End If
    Dim sourceFile As File: Set sourceFile = U_File.GetFile(sourcePath)
    If Left$(sourceFile.Name, 2) = "~$" Then
    Err.Raise vbObjectError + 661, "LatestWorkbookImportExample", "The newest match is an Excel lock file. Close the source reports And retry."
    End If

    Dim openWorkbook As Workbook
    For Each openWorkbook In Application.Workbooks
    If StrComp(openWorkbook.FullName, sourcePath, vbTextCompare) = 0 Then
    Err.Raise vbObjectError + 662, "LatestWorkbookImportExample", "Close the source workbook before importing; the reader opens And closes its input."
    End If
    Next openWorkbook

    Dim started As Double: started = U_Time.StartTimer()
    Dim data As Variant: data = U_Data.GetWorksheetDataFromFile(sourcePath, "A1")
    If UBound(data, 1) = 1 And UBound(data, 2) = 1 Then
    If IsEmpty(data(1, 1)) Then
    Err.Raise vbObjectError + 663, "LatestWorkbookImportExample", "The source current region is empty."
    End If
    End If

    Dim output As Workbook: Set output = Workbooks.Add(xlWBATWorksheet)
    Dim report As Worksheet: Set report = output.Worksheets(1)
    report.Name = "Imported report"
    If UBound(data, 1) > report.Rows.Count - 4 Then
    Err.Raise vbObjectError + 664, "LatestWorkbookImportExample", "The source is too tall To fit below the report metadata."
    End If
    report.Range("A1:B1").Value = Array("Source", sourceFile.Path)
    report.Range("A2:B2").Value = Array("Source modified", sourceFile.DateLastModified)
    report.Range("A3:B3").Value = Array("Imported", Now)
    report.Range("B2:B3").NumberFormat = "yyyy-mm-dd hh:mm:ss"

    Dim imported As Range: Set imported = U_Data.InsertDataRange(data, report.Range("A5"))
    U_Style.CreateHeader imported
    U_Style.CreateBorders imported
    imported.EntireColumn.AutoFit
    Dim column As Range
    For Each column In imported.Columns
    If column.ColumnWidth > 50 Then column.ColumnWidth = 50
    Next column
    report.Columns("B").ColumnWidth = 50
    report.Range("B1").WrapText = True
    report.Rows(1).AutoFit
    MsgBox CStr(imported.Rows.Count - 1) & " data rows imported in " & _
    U_Time.GetFormattedSeconds(U_Time.GetTimeTaken(started)) & ".", vbInformation, "Latest workbook import"
End Sub
