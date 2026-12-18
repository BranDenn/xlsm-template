VERSION 1.0 CLASS
BEGIN
MultiUse = -1  'True
END
Attribute VB_Name = "C_ApplicationState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'namespace=Class

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Captures And restores Excel application settings.
' ==============================================================================

Option Explicit

Private m_Captured As Boolean
Private m_Calculation As XlCalculation
Private m_Cursor As XlMousePointer
Private m_DisplayAlerts As Boolean
Private m_DisplayStatusBar As Boolean
Private m_EnableEvents As Boolean
Private m_ScreenUpdating As Boolean
Private m_StatusBar As Variant

' ==============================================================================
' DESCRIPTION: Captures the current Excel application settings when the object is created.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Private Sub Class_Initialize()
    m_Calculation = Application.Calculation
    m_Cursor = Application.Cursor
    m_DisplayAlerts = Application.DisplayAlerts
    m_DisplayStatusBar = Application.DisplayStatusBar
    m_EnableEvents = Application.EnableEvents
    m_ScreenUpdating = Application.ScreenUpdating
    m_StatusBar = Application.StatusBar
    m_Captured = True
End Sub

' ==============================================================================
' DESCRIPTION: Restores the settings captured when the object was created.
' INPUTS:      None.
' RETURNS:     None.
' ==============================================================================
Public Sub Restore()
    If Not m_Captured Then
        Err.Raise vbObjectError + 651, "C_ApplicationState.Restore", "The captured settings have already been restored."
    End If

    Dim restoreErrorNumber As Long
    Dim restoreErrorSource As String
    Dim restoreErrorDescription As String

    On Error Resume Next
    Err.Clear
    Application.Calculation = m_Calculation
    CaptureRestoreError restoreErrorNumber, restoreErrorSource, restoreErrorDescription
    Application.Cursor = m_Cursor
    CaptureRestoreError restoreErrorNumber, restoreErrorSource, restoreErrorDescription
    Application.DisplayAlerts = m_DisplayAlerts
    CaptureRestoreError restoreErrorNumber, restoreErrorSource, restoreErrorDescription
    Application.EnableEvents = m_EnableEvents
    CaptureRestoreError restoreErrorNumber, restoreErrorSource, restoreErrorDescription
    Application.StatusBar = m_StatusBar
    CaptureRestoreError restoreErrorNumber, restoreErrorSource, restoreErrorDescription
    Application.DisplayStatusBar = m_DisplayStatusBar
    CaptureRestoreError restoreErrorNumber, restoreErrorSource, restoreErrorDescription
    Application.ScreenUpdating = m_ScreenUpdating
    CaptureRestoreError restoreErrorNumber, restoreErrorSource, restoreErrorDescription
    On Error Goto 0

        If restoreErrorNumber <> 0 Then
            Err.Raise restoreErrorNumber, restoreErrorSource, restoreErrorDescription
        End If
        m_Captured = False
End Sub

' ==============================================================================
' DESCRIPTION: Saves the first error raised While restoring application settings.
' INPUTS:      ErrorNumber (Long) - Receives the first restoration error number.
'              ErrorSource (String) - Receives the first restoration error source.
'              ErrorDescription (String) - Receives the first restoration error description.
' RETURNS:     None.
' ==============================================================================
Private Sub CaptureRestoreError(Byref ErrorNumber As Long, Byref ErrorSource As String, Byref ErrorDescription As String)
    If Err.Number <> 0 Then
        If ErrorNumber = 0 Then
            ErrorNumber = Err.Number
            ErrorSource = Err.Source
            ErrorDescription = Err.Description
        End If
        Err.Clear
    End If
End Sub
