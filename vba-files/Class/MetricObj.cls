' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Times operations and records metric results in the configured database.
' ==============================================================================

Option Explicit

' Private Encapsulation Fields
Private m_MetricType As String
Public metadata As New Dictionary

Private m_StartTime As Double
Private m_TimeTaken As Double

' API Declaration to prevent the Midnight Timer bug (High-precision timing)
#If VBA7 Then
' ==============================================================================
' DESCRIPTION: Declares the Windows API timer function for VBA7 environments.
' INPUTS:      None.
' RETURNS:     Long - Current Windows tick count.
'==============================================================================
    Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
#Else
' ==============================================================================
' DESCRIPTION: Declares the Windows API timer function for legacy VBA environments.
' INPUTS:      None.
' RETURNS:     Long - Current Windows tick count.
'==============================================================================
    Private Declare Function GetTickCount Lib "kernel32" () As Long
#End If

' ==============================================================================
' DESCRIPTION: Initializes the metric type and starts its timer.
' INPUTS:      MetricType_ (String) - Metric category to record.
' RETURNS:     None.
'==============================================================================
Public Sub Init(ByVal MetricType_ As String)
    m_StartTime = GetTickCount()
    m_MetricType = MetricType_
End Sub

' ==============================================================================
' DESCRIPTION: Returns the elapsed time recorded for the metric.
' INPUTS:      None.
' RETURNS:     Double - Elapsed time in seconds.
'==============================================================================
Public Property Get TimeTaken() As Double
    TimeTaken = m_TimeTaken
End Property

' ==============================================================================
' DESCRIPTION: Records a successful operation and its optional message.
' INPUTS:      CustomMessage (String, Optional) - Additional metric message.
' RETURNS:     None.
'==============================================================================
Public Sub Success(Optional ByVal CustomMessage As String = "")
    ' Write to database as TRUE
    Call SaveToDatabase(True, CustomMessage)
End Sub

' ==============================================================================
' DESCRIPTION: Records a failed operation and its error message.
' INPUTS:      ErrorMessage (String) - Description of the failure.
' RETURNS:     None.
'==============================================================================
Public Sub Error(ByVal ErrorMessage As String)
    ' Build a clean combined string for the message column
    Dim FullMessage As String
    FullMessage = "Error: " & ErrorMessage
    
    ' Write to database as FALSE
    Call SaveToDatabase(False, FullMessage)
End Sub

' ==============================================================================
' DESCRIPTION: Saves the metric details and result to the configured database.
' INPUTS:      IsSuccessful (Boolean) - Whether the operation succeeded.
'              FinalMessage (String) - Message to store with the metric.
' RETURNS:     None.
'==============================================================================
Private Sub SaveToDatabase(ByVal IsSuccessful As Boolean, ByVal FinalMessage As String)
    On Error GoTo ErrorHandler
    
    m_TimeTaken = (GetTickCount() - m_StartTime) / 1000#
    If m_TimeTaken < 0 Then m_TimeTaken = 0
    
    Dim isProd As Boolean: isProd = Not Settings.isDev
    Dim dbPath As String: dbPath = Settings.GetProp("MetricsDB")
    Dim meta As String: meta = U_Dict.DictToJson(metadata)
    
    Dim FileVersion As String
    On Error Resume Next
    FileVersion = ThisWorkbook.BuiltinDocumentProperties("Document version").value
    On Error GoTo ErrorHandler

    Dim password As String: password = "Admin"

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
    Exit Sub

ErrorHandler:
    Debug.Print "Metrics Logger Failed: " & Err.Description
    Resume Cleanup
End Sub


