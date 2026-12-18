VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "C_Metric"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Times operations And records metric results in the configured database.
' ==============================================================================

Option Explicit

' Private Encapsulation Fields
Private m_MetricType As String
Public metadata As New Dictionary

Private m_StartTime As Double
Private m_TimeTaken As Double

' ==============================================================================
' DESCRIPTION: Initializes the metric type And starts its timer.
' INPUTS:      MetricType_ (String) - Metric category To record.
' RETURNS:     None.
' ==============================================================================
Public Sub Init(Byval MetricType_ As String)
	m_StartTime = U_Time.StartTimer()
	m_MetricType = MetricType_
End Sub

' ==============================================================================
' DESCRIPTION: Returns the elapsed time recorded For the metric.
' INPUTS:      None.
' RETURNS:     Double - Elapsed time in seconds.
' ==============================================================================
Public Property Get TimeTaken() As Double
	TimeTaken = m_TimeTaken
End Property

' ==============================================================================
' DESCRIPTION: Records a successful operation And its Optional message.
' INPUTS:      CustomMessage (String, Optional) - Additional metric message.
' RETURNS:     None.
' ==============================================================================
Public Sub Success(Optional Byval CustomMessage As String = "")
	' Write To database As True
	Call SaveToDatabase(True, CustomMessage)
End Sub

' ==============================================================================
' DESCRIPTION: Records a failed operation And its error message.
' INPUTS:      ErrorMessage (String) - Description of the failure.
' RETURNS:     None.
' ==============================================================================
Public Sub Error(Byval ErrorMessage As String)
	' Build a clean combined string For the message column
	Dim FullMessage As String
	FullMessage = "Error: " & ErrorMessage

	' Write To database As False
	Call SaveToDatabase(False, FullMessage)
End Sub

' ==============================================================================
' DESCRIPTION: Saves the metric details And result To the configured database.
' INPUTS:      IsSuccessful (Boolean) - Whether the operation succeeded.
'              FinalMessage (String) - Message To store With the metric.
' RETURNS:     None.
' ==============================================================================
Private Sub SaveToDatabase(Byval IsSuccessful As Boolean, Byval FinalMessage As String)
	Dim SavedErrorNumber As Long
	Dim SavedErrorSource As String
	Dim SavedErrorDescription As String

	On Error Goto ErrorHandler

	m_TimeTaken = U_Time.GetTimeTaken(m_StartTime)

	Dim isProd As Boolean: isProd = Not Settings.isDev
	Dim dbPath As String: dbPath = Settings.GetProp("MetricsDB")
	Dim meta As String: meta = U_Dict.DictToJson(metadata)

	Dim FileVersion As String
	On Error Resume Next
	FileVersion = ThisWorkbook.BuiltinDocumentProperties("Document version").value
	On Error Goto ErrorHandler

	Dim password As String: password = Settings.GetProp("MetricsDBPassword")

	Dim conn As ADODB.Connection
	Set conn = New ADODB.Connection
	conn.ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;" & _
		"Data Source=" & dbPath & ";" & _
		"Jet OLEDB:Database Password=" & password & ";"
	conn.Open

	Dim cmd As ADODB.Command
	Set cmd = New ADODB.Command

	Dim sql As String
	sql = "INSERT INTO [Metrics] ([Type], [Success], [Timestamp], [Time Taken], [Message], [File], [Person], [Production], [Version], [Meta]) " & _
		"VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?);"

	With cmd
		Set .ActiveConnection = conn
		.CommandText = sql
		.CommandType = adCmdText

		.Parameters.Append .CreateParameter("@Type", adVarWChar, adParamInput, 255, m_MetricType)
		.Parameters.Append .CreateParameter("@Success", adBoolean, adParamInput, , IsSuccessful)
		.Parameters.Append .CreateParameter("@Timestamp", adDate, adParamInput, , Now)
		.Parameters.Append .CreateParameter("@TimeTaken", adDouble, adParamInput, , m_TimeTaken)
		.Parameters.Append .CreateParameter("@Message", adLongVarWChar, adParamInput, Len(FinalMessage) + 1, FinalMessage)
		.Parameters.Append .CreateParameter("@File", adVarWChar, adParamInput, 500, ThisWorkbook.FullName)
		.Parameters.Append .CreateParameter("@Person", adVarWChar, adParamInput, 100, Application.UserName)
		.Parameters.Append .CreateParameter("@Production", adBoolean, adParamInput, , isProd)
		.Parameters.Append .CreateParameter("@Version", adVarWChar, adParamInput, 50, FileVersion)
		.Parameters.Append .CreateParameter("@Meta", adLongVarWChar, adParamInput, Len(meta) + 1, meta)

		.Execute Options:=adExecuteNoRecords
	End With

Cleanup:
	On Error Resume Next
	Set cmd = Nothing
	If Not conn Is Nothing Then
		If conn.State = 1 Then conn.Close
		Set conn = Nothing
	End If
	On Error Goto 0
	If SavedErrorNumber <> 0 Then
		Err.Raise SavedErrorNumber, SavedErrorSource, SavedErrorDescription
	End If
	Exit Sub

ErrorHandler:
	SavedErrorNumber = Err.Number
	SavedErrorSource = Err.Source
	SavedErrorDescription = Err.Description
	Debug.Print "Metrics Logger Failed: " & Err.Description
	Resume Cleanup
End Sub


