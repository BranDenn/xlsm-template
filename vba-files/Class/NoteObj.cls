'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Applies reusable formatting To legacy Excel notes.
' ==============================================================================

Option Explicit

Public Width As Single
Public Padding As Single
Public BackgroundColor As Long
Public BorderColor As Long
Public BorderWeight As Single
Public FontName As String
Public FontSize As Single
Public FontBold As Boolean
Public FontColor As Long

' ==============================================================================
' DESCRIPTION: Initializes the default note formatting.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Private Sub Class_Initialize()
    Width = 232
    Padding = 8
    BackgroundColor = RGB(255, 255, 255)
    BorderColor = RGB(0, 0, 0)
    BorderWeight = 1
    FontName = "Calibri"
    FontSize = 11
    FontBold = False
    FontColor = RGB(0, 0, 0)
End Sub

' ==============================================================================
' DESCRIPTION: Adds a formatted note, replacing any existing legacy note.
' INPUTS:      Cell (Range) - Single cell receiving the note.
'              Description (String) - Text To display in the note.
' RETURNS:     None.
' ==============================================================================
Public Sub Add(Byval Cell As Range, Byval Description As String)
    If Cell Is Nothing Then Err.Raise vbObjectError + 700, "NoteObj.Add", "A cell is required."
    If Cell.CountLarge <> 1 Then Err.Raise vbObjectError + 701, "NoteObj.Add", "The target must be a single cell."
    If Width <= 0 Or Padding < 0 Or Width <= 2 * Padding Then
    Err.Raise vbObjectError + 702, "NoteObj.Add", "Width must exceed twice the nonnegative padding."
    End If
    If FontSize <= 0 Or Len(Trim$(FontName)) = 0 Or BorderWeight <= 0 Then
    Err.Raise vbObjectError + 703, "NoteObj.Add", "Font name, font size, And border weight must be valid."
    End If
    If BackgroundColor < 0 Or BackgroundColor > &HFFFFFF Or _
    BorderColor < 0 Or BorderColor > &HFFFFFF Or _
    FontColor < 0 Or FontColor > &HFFFFFF Then
    Err.Raise vbObjectError + 704, "NoteObj.Add", "Colors must be RGB values."
    End If

    Dim noteHeight As Single
    noteHeight = MeasureHeight(Cell.Worksheet, Description)

    If Not Cell.Comment Is Nothing Then Cell.Comment.Delete

    Dim cellNote As Comment
    Set cellNote = Cell.AddComment(Description)

    With cellNote.Shape
    .Fill.Solid
    .Fill.ForeColor.RGB = BackgroundColor
    .Width = Width
    .Height = noteHeight

    With .Line
    .Visible = msoTrue
    .Weight = BorderWeight
    .ForeColor.RGB = BorderColor
    End With

    With .TextFrame
    .AutoSize = False
    .AutoMargins = False
    .MarginLeft = Padding
    .MarginRight = Padding
    .MarginTop = Padding
    .MarginBottom = Padding

    With .Characters.Font
    .Name = FontName
    .Size = FontSize
    .Bold = FontBold
    .Color = FontColor
    End With
    End With
    End With
End Sub

' ==============================================================================
' DESCRIPTION: Measures wrapped text at the configured width And font.
' INPUTS:      Sheet (Worksheet) - Sheet on which To create the measuring shape.
'              Description (String) - Note text To measure.
' RETURNS:     Single - Required height in points, including padding.
' ==============================================================================
Private Function MeasureHeight(Byval Sheet As Worksheet, Byval Description As String) As Single
    If Len(Description) = 0 Then
    MeasureHeight = FontSize + 2 * Padding + 2
    Exit Function
    End If

    Dim measureShape As Shape
    Dim savedErrorNumber As Long
    Dim savedErrorSource As String
    Dim savedErrorDescription As String
    On Error Goto Failed

    ' Legacy note shapes Do Not consistently expose TextFrame2; use a textbox For measurement.
    Set measureShape = Sheet.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, Width, 10000)
    With measureShape.TextFrame2
    .AutoSize = msoAutoSizeNone
    .WordWrap = msoTrue
    .MarginLeft = Padding
    .MarginRight = Padding
    .MarginTop = 0
    .MarginBottom = 0
    .TextRange.Text = Description
    With .TextRange.Font
    .Name = FontName
    .Size = FontSize
    If FontBold Then
    .Bold = msoTrue
    Else
    .Bold = msoFalse
    End If
    End With

    Dim textHeight As Single
    textHeight = .TextRange.BoundHeight
    If Len(Description) > 0 And (textHeight <= 0 Or textHeight >= measureShape.Height) Then
    Err.Raise vbObjectError + 705, "NoteObj.Add", "The note text could Not be measured within the supported height."
    End If
    End With

    If textHeight < FontSize Then textHeight = FontSize
    MeasureHeight = textHeight + 2 * Padding + 2
    measureShape.Delete
    Exit Function

 Failed:
    savedErrorNumber = Err.Number
    savedErrorSource = Err.Source
    savedErrorDescription = Err.Description
    On Error Resume Next
    Err.Clear
    If Not measureShape Is Nothing Then measureShape.Delete
    If Err.Number <> 0 Then savedErrorDescription = savedErrorDescription & " Could Not remove the measuring shape: " & Err.Description
    On Error Goto 0
    Err.Raise savedErrorNumber, savedErrorSource, savedErrorDescription
End Function
