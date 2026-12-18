VERSION 1.0 CLASS
BEGIN
MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True

' ==============================================================================
' DESCRIPTION: Handles workbook-level events.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Moves each visible worksheet To cell A1 For developer users.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Private Sub Workbook_Open()
    If Not S_Settings.isDev Then Exit Sub

    Dim SheetIndex As Long
    Dim CurrentSheet As Worksheet
    For SheetIndex = ThisWorkbook.Worksheets.Count To 1 Step -1
    Set CurrentSheet = ThisWorkbook.Worksheets(SheetIndex)
    If CurrentSheet.Visible = xlSheetVisible Then
    Application.Goto Reference:=CurrentSheet.Range("A1"), Scroll:=True
    End If
    Next SheetIndex
End Sub
