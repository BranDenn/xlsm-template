' ==============================================================================
' DESCRIPTION: Exports a settings table To structured JSON With Optional clipboard copy.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Creates settings, converts the table To JSON, And offers To copy it.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub RunSettingsJsonExportExample()
    Dim output As Workbook: Set output = Workbooks.Add(xlWBATWorksheet)
    Dim source As Worksheet: Set source = output.Worksheets(1)
    source.Name = "Settings"
    With source
    .Range("A1:B1").Value = Array("Setting", "Value")
    .Range("A2:B2").Value = Array("Environment", "Demo")
    .Range("A3:B3").Value = Array("MaxRetries", 3)
    .Range("A4:B4").Value = Array("EnableNotifications", True)
    .Range("A5:B5").Value = Array("ExportFolder", "C:\Exports")
    End With
    Dim sourceRange As Range: Set sourceRange = U_Range.GetDataRange(source.Range("A1"))
    Dim table As ListObject
    Set table = source.ListObjects.Add(SourceType:=xlSrcRange, Source:=sourceRange, XlListObjectHasHeaders:=xlYes)
    table.Name = "ExampleSettings"
    table.TableStyle = "TableStyleMedium2"
    U_Style.CreateHeader table.Range, Filter:=False
    source.Columns("A:B").AutoFit

    Dim settings As Dictionary
    Set settings = U_Table.TableToDictionary(table, "Setting", "Value")
    Dim payload As New Dictionary
    payload.Add "exportedAt", Now
    payload.Add "settings", settings
    payload.Add "features", U_Array.Unique(Array("reports", "notes", "reports"))
    Dim json As String: json = U_Dict.DictToJson(payload)

    Dim report As Worksheet: Set report = output.Worksheets.Add(After:=source)
    report.Name = "JSON"
    report.Range("A1").Value = "JSON payload"
    report.Range("A2").NumberFormat = "@"
    report.Range("A2").Value = json
    U_Style.CreateHeader report.Range("A1:A2"), Filter:=False
    report.Columns("A").ColumnWidth = 100
    report.Range("A2").WrapText = True
    report.Rows(2).AutoFit
    report.Activate

    If MsgBox("Copy the JSON payload? This replaces the clipboard contents.", _
    vbYesNo Or vbQuestion Or vbDefaultButton2, "Settings JSON export") = vbYes Then
    U_Clipboard.SetText json
    End If
End Sub
