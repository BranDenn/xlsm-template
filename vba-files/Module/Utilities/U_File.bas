'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Retrieves file objects And searches directories For recent files.
' ==============================================================================

Option Explicit

' ==============================================================================
' DESCRIPTION: Retrieves a File object using the FileSystemObject.
' INPUTS:      FilePath (String) - The full path To the target file.
' RETURNS:     File - FileSystemObject file object For the specified path.
' ==============================================================================
Public Function GetFile(FilePath As String) As File
    Dim FSO As New FileSystemObject
    Set GetFile = FSO.GetFile(FilePath)
End Function

' ==============================================================================
' DESCRIPTION: Finds the path of the newest modified file in a directory.
' INPUTS:      DirPath (String) - Nonblank directory path To scan.
'              FindString (String, Optional) - File pattern; defaults To "*.*".
' RETURNS:     String - Full path of the newest matching file, Or blank If none.
' ==============================================================================
Public Function GetLatestFileInDirectory(Byval DirPath As String, Optional Byval FindString As String) As String
    If Trim$(DirPath) = "" Then
    Err.Raise vbObjectError + 599, "U_File.GetLatestFileInDirectory", "DirPath must Not be blank."
    End If

    Dim FileName As String, LatestFile As String
    Dim LatestDate As Date, FileDate As Date

    ' Ensure the folder path ends With a trailing backslash
    If Right(DirPath, 1) <> "\" Then DirPath = DirPath & "\"

    ' Handle blank Optional strings safely
    If FindString = "" Then FindString = "*.*"

    ' Initialize directory search Loop
    FileName = Dir(DirPath & FindString)

    Do While Len(FileName) > 0
    FileDate = FileDateTime(DirPath & FileName)

    ' Keep track of the most recently modified file
    If FileDate > LatestDate Then
    LatestDate = FileDate
    LatestFile = FileName
    End If
    FileName = Dir() ' Move To Next file
    Loop

    ' Return the full path If a file was found
    GetLatestFileInDirectory = IIf(LatestFile <> "", DirPath & LatestFile, "")
End Function
