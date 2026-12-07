Option Explicit

' Private Encapsulation Fields
Private m_MetricType As String
Public metadata As New Dictionary

Private m_StartTime As Double
Private m_TimeTaken As Double

' API Declaration to prevent the Midnight Timer bug (High-precision timing)
#If VBA7 Then
    Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
#Else
    Private Declare Function GetTickCount Lib "kernel32" () As Long
#End If

' ==============================================================================
' METHOD: Init
' ==============================================================================
Public Sub Init(ByVal MetricType_ As String)
    m_StartTime = GetTickCount()
    m_MetricType = MetricType_
End Sub

' ==============================================================================
' PROPERTY: TimeTaken (Read-Only)
' DESCRIPTION: Explicitly gets the final static time recorded during the log event.
' ==============================================================================
Public Property Get TimeTaken() As Double
    TimeTaken = m_TimeTaken
End Property

' ==============================================================================
' PUBLIC ACTION: Success
' DESCRIPTION: Closes the timer and records a successful operation.
' ==============================================================================
Public Sub Success(Optional ByVal CustomMessage As String = "")
    ' Write to database as TRUE
    Call SaveToDatabase(True, CustomMessage)
End Sub

' ==============================================================================
' PUBLIC ACTION: Error
' DESCRIPTION: Closes the timer and records a failed operation.
' ==============================================================================
Public Sub Error(ByVal ErrorMessage As String)
    ' Build a clean combined string for the message column
    Dim FullMessage As String
    FullMessage = "Error: " & ErrorMessage
    
    ' Write to database as FALSE
    Call SaveToDatabase(False, FullMessage)
End Sub

' ==============================================================================
' PRIVATE HELPER: SaveToDatabase
' DESCRIPTION: Shared database engine routine. Only visible inside this class.
' ==============================================================================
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


