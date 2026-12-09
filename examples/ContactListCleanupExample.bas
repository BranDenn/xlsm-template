' ==============================================================================
' DESCRIPTION: Cleans a pasted recipient list And prepares a deduplicated copy.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Trims And deduplicates sample contacts, displays them, And offers a copy.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub RunContactListCleanupExample()
    Dim rawList As String
    rawList = " alex@example.test ; SAM@example.test; ;alex@example.test;lee@example.test; sam@example.test "
    Dim addresses As Variant: addresses = Split(rawList, ";")
    Dim index As Long
    For index = LBound(addresses) To UBound(addresses)
    addresses(index) = LCase$(Trim$(CStr(addresses(index))))
    Next index

    Dim nonblank As New CriteriaObj
    nonblank.Add "<>", ""
    Dim filtered As Variant: filtered = U_Array.FilterValues(addresses, nonblank)
    If IsEmpty(filtered) Then
    MsgBox "No nonblank contacts remain after cleanup.", vbInformation, "Contact list cleanup"
    Exit Sub
    End If
    Dim contacts As Variant: contacts = U_Array.Unique(filtered)
    Dim pasteReady As String: pasteReady = Join(contacts, "; ")

    Dim output As Workbook: Set output = Workbooks.Add(xlWBATWorksheet)
    Dim report As Worksheet: Set report = output.Worksheets(1)
    report.Name = "Clean contacts"
    report.Range("A1").Value = "Original list"
    report.Range("A2").Value = rawList
    report.Range("A5").Value = "Unique contacts"
    For index = LBound(contacts) To UBound(contacts)
    report.Cells(6 + index - LBound(contacts), 1).Value = contacts(index)
    Next index
    Dim contactRange As Range: Set contactRange = U_Range.GetDataRange(report.Range("A5"))
    U_Style.CreateHeader contactRange, Filter:=False
    U_Style.CreateBorders contactRange
    report.Range("C5").Value = "Paste-ready recipient list"
    report.Range("C6").Value = pasteReady
    report.Range("C8:D8").Value = Array("Unique contacts", UBound(contacts) - LBound(contacts) + 1)
    U_Style.CreateHeader report.Range("A1:A2"), Filter:=False
    U_Style.CreateHeader report.Range("C5:C6"), Filter:=False
    report.Columns("A").ColumnWidth = 40
    report.Columns("C").ColumnWidth = 65
    report.Range("A2").WrapText = True
    report.Range("C6").WrapText = True
    report.Rows(2).AutoFit
    report.Rows(6).AutoFit

    If MsgBox("Copy the cleaned recipient list? This replaces the clipboard contents.", _
    vbYesNo Or vbQuestion Or vbDefaultButton2, "Contact list cleanup") = vbYes Then
    U_Clipboard.SetText pasteReady
    End If
End Sub
