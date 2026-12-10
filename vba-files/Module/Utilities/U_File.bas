'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Works With file paths, folders, And directory searches.
' ==============================================================================

Option Explicit

Private Declare PtrSafe Function GetFullPathName Lib "kernel32" Alias "GetFullPathNameW" (ByVal FileName As LongPtr, ByVal BufferLength As Long, ByVal Buffer As LongPtr, ByVal FilePart As LongPtr) As Long

' ==============================================================================
' DESCRIPTION: Checks whether a path identifies an existing file.
' INPUTS:      FilePath (String) - Nonblank file path without wildcards.
' RETURNS:     Boolean - True For a file; False For a missing path Or folder.
'              Other path And access errors are propagated.
' ==============================================================================
Public Function FileExists(ByVal FilePath As String) As Boolean
	FileExists = PathExistsAs(FilePath, False)
End Function

' ==============================================================================
' DESCRIPTION: Checks whether a path identifies an existing folder.
' INPUTS:      FolderPath (String) - Nonblank folder path without wildcards.
' RETURNS:     Boolean - True For a folder; False For a missing path Or file.
'              Other path And access errors are propagated.
' ==============================================================================
Public Function FolderExists(ByVal FolderPath As String) As Boolean
	Do While Len(FolderPath) > 1 And (Right$(FolderPath, 1) = "\" Or Right$(FolderPath, 1) = "/")
		If Len(FolderPath) = 3 And Mid$(FolderPath, 2, 1) = ":" Then Exit Do
		FolderPath = Left$(FolderPath, Len(FolderPath) - 1)
	Loop
	FolderExists = PathExistsAs(FolderPath, True)
End Function

' ==============================================================================
' DESCRIPTION: Checks a path's attributes without changing Dir's search state.
' INPUTS:      Path (String) - Nonblank path without wildcards.
'              IsFolder (Boolean) - True To look For a folder; False For a file.
' RETURNS:     Boolean - True If the path exists And has the requested type.
'              Missing paths return False; other errors are propagated.
' ==============================================================================
Private Function PathExistsAs(ByVal Path As String, ByVal IsFolder As Boolean) As Boolean
	If Len(Trim$(Path)) = 0 Then
		Err.Raise 5, "U_File.PathExistsAs", "Path must Not be blank."
	End If

	On Error GoTo Failed
	Dim Attributes As Long: Attributes = GetAttr(Path)
	PathExistsAs = ((Attributes And vbDirectory) <> 0) = IsFolder
	Exit Function

Failed:
	If Err.Number = 53 Or Err.Number = 76 Then Exit Function
	Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
End Function

' ==============================================================================
' DESCRIPTION: Joins a folder path And a relative file Or folder path.
' INPUTS:      FolderPath (String) - Nonblank base folder path.
'              RelativePath (String) - Nonblank path; leading separators are removed.
' RETURNS:     String - Combined path With a single separator at the join.
'              Drive-qualified And UNC relative paths are rejected. A drive-only
'              base uses that drive's current directory.
' ==============================================================================
Public Function CombinePath(ByVal FolderPath As String, ByVal RelativePath As String) As String
	FolderPath = Replace(FolderPath, "/", "\")
	RelativePath = Replace(RelativePath, "/", "\")
	If Len(Trim$(FolderPath)) = 0 Or Len(Trim$(RelativePath)) = 0 Or _
		InStr(FolderPath, vbNullChar) > 0 Or InStr(RelativePath, vbNullChar) > 0 Then
		Err.Raise 5, "U_File.CombinePath", "Both paths must be nonblank And contain no null characters."
	End If
	If Left$(RelativePath, 2) = "\\" Or InStr(RelativePath, ":") > 0 Then
		Err.Raise 5, "U_File.CombinePath", "RelativePath must Not be drive-qualified Or a UNC path."
	End If

	Do While Left$(RelativePath, 1) = "\"
		RelativePath = Mid$(RelativePath, 2)
	Loop
	If Len(RelativePath) = 0 Then
		Err.Raise 5, "U_File.CombinePath", "RelativePath must contain a name."
	End If
	Do While Len(FolderPath) > 1 And Right$(FolderPath, 1) = "\"
		If Len(FolderPath) = 3 And Mid$(FolderPath, 2, 1) = ":" Then Exit Do
		FolderPath = Left$(FolderPath, Len(FolderPath) - 1)
	Loop
	If Len(FolderPath) = 2 And Right$(FolderPath, 1) = ":" Then
		CombinePath = FolderPath & RelativePath
		Exit Function
	End If
	If Right$(FolderPath, 1) <> "\" Then FolderPath = FolderPath & "\"
	CombinePath = FolderPath & RelativePath
End Function

' ==============================================================================
' DESCRIPTION: Extracts the final name from a file path.
' INPUTS:      FilePath (String) - Nonblank file name Or path.
' RETURNS:     String - Final name, including its extension; blank after a separator.
' ==============================================================================
Public Function GetFileName(ByVal FilePath As String) As String
	If Len(Trim$(FilePath)) = 0 Or InStr(FilePath, vbNullChar) > 0 Then
		Err.Raise 5, "U_File.GetFileName", "FilePath must be nonblank And contain no null characters."
	End If
	FilePath = Replace(FilePath, "/", "\")
	Dim Separator As Long: Separator = InStrRev(FilePath, "\")
	If Separator = 0 And Mid$(FilePath, 2, 1) = ":" Then Separator = 2
	GetFileName = Mid$(FilePath, Separator + 1)
End Function

' ==============================================================================
' DESCRIPTION: Extracts the containing folder from a file path.
' INPUTS:      FilePath (String) - Nonblank file name Or path.
' RETURNS:     String - Folder path without a trailing separator, except roots.
'              Returns blank If no folder is specified; preserves drive-relative paths.
' ==============================================================================
Public Function GetFolderPath(ByVal FilePath As String) As String
	If Len(Trim$(FilePath)) = 0 Or InStr(FilePath, vbNullChar) > 0 Then
		Err.Raise 5, "U_File.GetFolderPath", "FilePath must be nonblank And contain no null characters."
	End If
	FilePath = Replace(FilePath, "/", "\")
	Dim Separator As Long: Separator = InStrRev(FilePath, "\")
	If Separator = 0 Then
		If Mid$(FilePath, 2, 1) = ":" Then GetFolderPath = Left$(FilePath, 2)
	ElseIf Separator = 1 Or (Separator = 3 And Mid$(FilePath, 2, 1) = ":") Then
		GetFolderPath = Left$(FilePath, Separator)
	Else
		GetFolderPath = Left$(FilePath, Separator - 1)
	End If
	Do While Len(GetFolderPath) > 1 And Right$(GetFolderPath, 1) = "\"
		If Len(GetFolderPath) = 3 And Mid$(GetFolderPath, 2, 1) = ":" Then Exit Do
		GetFolderPath = Left$(GetFolderPath, Len(GetFolderPath) - 1)
	Loop
End Function

' ==============================================================================
' DESCRIPTION: Extracts the final extension from a file name Or path.
' INPUTS:      FilePath (String) - Nonblank file name Or path.
' RETURNS:     String - Extension without the dot, Or blank If none.
'              A leading dot alone does Not count as an extension.
' ==============================================================================
Public Function GetExtension(ByVal FilePath As String) As String
	Dim FileName As String: FileName = GetFileName(FilePath)
	Dim DotPosition As Long: DotPosition = InStrRev(FileName, ".")
	If DotPosition > 1 Then GetExtension = Mid$(FileName, DotPosition + 1)
End Function

' ==============================================================================
' DESCRIPTION: Creates a new folder, raising an error If it already exists.
' INPUTS:      FolderPath (String) - Folder path To create.
'              CreateParents (Boolean, Optional) - Create missing parents; default False.
' RETURNS:     None. Path, access, And creation errors are propagated.
' ==============================================================================
Public Sub CreateFolder(ByVal FolderPath As String, Optional ByVal CreateParents As Boolean = False)
	FolderPath = AbsoluteFolderPath(FolderPath)
	If FolderExists(FolderPath) Then
		Err.Raise 75, "U_File.CreateFolder", "Folder already exists: " & FolderPath
	End If
	If CreateParents Then
		Dim ParentPath As String: ParentPath = ParentFolderPath(FolderPath)
		EnsureFolderExists ParentPath, True
	End If
	MkDir FolderPath
End Sub

' ==============================================================================
' DESCRIPTION: Creates a folder only when it does Not already exist.
' INPUTS:      FolderPath (String) - Folder path To ensure.
'              CreateParents (Boolean, Optional) - Create missing parents; default False.
' RETURNS:     None. Path, access, And creation errors are propagated.
' ==============================================================================
Public Sub EnsureFolderExists(ByVal FolderPath As String, Optional ByVal CreateParents As Boolean = False)
	FolderPath = AbsoluteFolderPath(FolderPath)
	If FolderExists(FolderPath) Then Exit Sub
	If CreateParents Then
		Dim ParentPath As String: ParentPath = ParentFolderPath(FolderPath)
		EnsureFolderExists ParentPath, True
	End If
	MkDir FolderPath
End Sub

' ==============================================================================
' DESCRIPTION: Resolves a standard Windows folder path without changing directories.
' INPUTS:      FolderPath (String) - Absolute Or relative folder path.
' RETURNS:     String - Absolute path without trailing separators, except drive roots.
' ==============================================================================
Private Function AbsoluteFolderPath(ByVal FolderPath As String) As String
	FolderPath = Replace(FolderPath, "/", "\")
	If Len(Trim$(FolderPath)) = 0 Or InStr(FolderPath, vbNullChar) > 0 Or _
		InStr(FolderPath, "*") > 0 Or InStr(FolderPath, "?") > 0 Then
		Err.Raise 5, "U_File.AbsoluteFolderPath", "FolderPath must be nonblank and contain no wildcards Or null characters."
	End If
	If Left$(FolderPath, 4) = "\\.\" Then
		Err.Raise 5, "U_File.AbsoluteFolderPath", "Device paths are Not supported."
	End If

	Const BufferLength As Long = 32768
	Dim Buffer As String: Buffer = String$(BufferLength, vbNullChar)
	Dim Length As Long: Length = GetFullPathName(StrPtr(FolderPath), BufferLength, StrPtr(Buffer), 0)
	If Length = 0 Then
		Err.Raise 5, "U_File.AbsoluteFolderPath", "Could Not resolve folder path. Windows error: " & CStr(Err.LastDllError)
	End If
	If Length >= BufferLength Then
		Err.Raise 5, "U_File.AbsoluteFolderPath", "Folder path exceeds the supported length."
	End If
	AbsoluteFolderPath = Left$(Buffer, Length)
	Do While Len(AbsoluteFolderPath) > 3 And Right$(AbsoluteFolderPath, 1) = "\"
		AbsoluteFolderPath = Left$(AbsoluteFolderPath, Len(AbsoluteFolderPath) - 1)
	Loop
End Function

' ==============================================================================
' DESCRIPTION: Finds the parent of an absolute Windows folder path.
' INPUTS:      FolderPath (String) - Absolute folder path without a trailing separator.
' RETURNS:     String - Parent path. Raises an error For a missing drive Or UNC root.
' ==============================================================================
Private Function ParentFolderPath(ByVal FolderPath As String) As String
	Dim Separator As Long: Separator = InStrRev(FolderPath, "\")
	If Left$(FolderPath, 2) = "\\" Then
		Dim ServerEnd As Long: ServerEnd = InStr(3, FolderPath, "\")
		If ServerEnd = 0 Or Separator <= ServerEnd Then
			Err.Raise 76, "U_File.ParentFolderPath", "Network share does Not exist: " & FolderPath
		End If
	ElseIf Separator <= 3 Then
		If Len(FolderPath) <= 3 Then
			Err.Raise 76, "U_File.ParentFolderPath", "Drive root does Not exist: " & FolderPath
		End If
	End If
	ParentFolderPath = GetFolderPath(FolderPath)
End Function

' ==============================================================================
' DESCRIPTION: Lists files matching a pattern in one folder, including hidden files.
' INPUTS:      DirPath (String) - Absolute Or relative folder path.
'              FindString (String, Optional) - File name pattern; defaults To "*".
' RETURNS:     Collection - Unsorted absolute paths; empty If no files match.
'              Missing folders And path Or access errors are raised.
'              This search replaces any active Dir enumeration.
' ==============================================================================
Public Function GetMatchingFiles(ByVal DirPath As String, Optional ByVal FindString As String = "*") As Collection
	DirPath = AbsoluteFolderPath(DirPath)
	If Not FolderExists(DirPath) Then
		Err.Raise 76, "U_File.GetMatchingFiles", "Folder does Not exist: " & DirPath
	End If
	If Len(FindString) = 0 Or InStr(FindString, "\") > 0 Or InStr(FindString, "/") > 0 Or _
		InStr(FindString, ":") > 0 Or InStr(FindString, vbNullChar) > 0 Then
		Err.Raise 5, "U_File.GetMatchingFiles", "FindString must be a file name pattern without a path."
	End If

	Dim Matches As New Collection
	Dim FileName As String: FileName = Dir$(CombinePath(DirPath, FindString), vbDirectory Or vbHidden Or vbSystem Or vbReadOnly)
	Do While Len(FileName) > 0
		Dim FilePath As String: FilePath = CombinePath(DirPath, FileName)
		If (GetAttr(FilePath) And vbDirectory) = 0 Then Matches.Add FilePath
		FileName = Dir$()
	Loop
	Set GetMatchingFiles = Matches
End Function

' ==============================================================================
' DESCRIPTION: Finds the path of the newest modified file in a directory.
' INPUTS:      DirPath (String) - Nonblank directory path To scan.
'              FindString (String, Optional) - File pattern; defaults To "*.*".
' RETURNS:     String - Full path of the newest matching file, Or blank If none.
'              A missing folder And other path Or access errors are raised.
' ==============================================================================
Public Function GetLatestFileInDirectory(Byval DirPath As String, Optional Byval FindString As String) As String
	If Trim$(DirPath) = "" Then
		Err.Raise vbObjectError + 599, "U_File.GetLatestFileInDirectory", "DirPath must Not be blank."
	End If
	If Not FolderExists(DirPath) Then
		Err.Raise 76, "U_File.GetLatestFileInDirectory", "Folder does Not exist: " & DirPath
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
