' ==============================================================================
' DESCRIPTION: Highlights overdue work And adds reusable, formatted review notes.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Creates a task list, highlights overdue unfinished tasks, And annotates them.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub RunOverdueTaskReviewExample()
    Dim output As Workbook: Set output = Workbooks.Add(xlWBATWorksheet)
    Dim report As Worksheet: Set report = output.Worksheets(1)
    report.Name = "Task review"
    With report
    .Range("A1:D1").Value = Array("Task", "Owner", "Due", "Status")
    .Range("A2:D2").Value = Array("Confirm stock", "Alex", Date - 3, "Open")
    .Range("A3:D3").Value = Array("Prepare forecast", "Sam", Date + 2, "Open")
    .Range("A4:D4").Value = Array("Archive invoices", "Lee", Date - 1, "Complete")
    .Range("A5:D5").Value = Array("Review supplier quote", "Sam", Date - 5, "In progress")
    .Range("A6:D6").Value = Array("Send status update", "Alex", Date, "Open")
    End With
    Dim data As Range: Set data = U_Range.GetDataRange(report.Range("A1"))
    U_Style.CreateHeader data
    U_Style.CreateBorders data
    report.Columns("C").NumberFormat = "yyyy-mm-dd"

    Dim reviewNote As New NoteObj
    reviewNote.Width = 280
    reviewNote.Padding = 10
    reviewNote.BackgroundColor = RGB(255, 248, 220)
    reviewNote.BorderColor = RGB(160, 100, 0)
    Dim body As Range: Set body = U_Range.GetBodyRange(data)
    Dim task As Range
    Dim overdueCount As Long
    For Each task In body.Rows
    If CDate(task.Cells(1, 3).Value) < Date And CStr(task.Cells(1, 4).Value) <> "Complete" Then
    task.Interior.Color = RGB(255, 235, 190)
    reviewNote.Add task.Cells(1, 3), _
    "Overdue by " & CStr(DateDiff("d", CDate(task.Cells(1, 3).Value), Date)) & " day(s)." & vbCrLf & _
    "Owner: " & CStr(task.Cells(1, 2).Value) & vbCrLf & _
    "Next step: confirm a revised due date And update the status."
    overdueCount = overdueCount + 1
    End If
    Next task

    report.Range("F1:G1").Value = Array("Overdue tasks", overdueCount)
    report.Range("F2:G2").Value = Array("Reviewed", U_Time.GetTimestamp())
    report.Range("F4").Value = "Hover over highlighted due dates To read the review notes."
    report.Columns("A:G").AutoFit
    report.Columns("F").ColumnWidth = 38
    report.Range("F4").WrapText = True
    report.Rows(4).AutoFit
End Sub
