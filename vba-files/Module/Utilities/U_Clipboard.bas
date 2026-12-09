'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Reads And writes plain text using the Windows clipboard API.
' ==============================================================================

Option Explicit

Private Declare PtrSafe Function OpenClipboard Lib "user32" (Byval hwnd As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (Byval wFormat As Long) As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" (Byval wFormat As Long) As LongPtr
Private Declare PtrSafe Function SetClipboardData Lib "user32" (Byval wFormat As Long, Byval hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (Byval wFlags As Long, Byval dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (Byval hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (Byval hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (Byval hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalSize Lib "kernel32" (Byval hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" (Byval Destination As LongPtr, Byval Source As LongPtr, Byval Length As LongPtr)

    Private Const CF_UNICODETEXT As Long = 13
    Private Const GMEM_MOVEABLE As Long = &H2
    Private Const GMEM_ZEROINIT As Long = &H40

    ' ==============================================================================
    ' DESCRIPTION: Sets the Windows clipboard To the supplied plain text.
    ' INPUTS:      Text (String) - Text To place on the clipboard.
    ' RETURNS:     None.
    ' ==============================================================================
Public Sub SetText(Byval Text As String)
    Dim hGlobalMemory As LongPtr
    Dim pGlobalMemory As LongPtr
    Dim bufferSize As LongPtr
    Dim clipboardOpened As Boolean
    Dim savedErrorNumber As Long
    Dim savedErrorSource As String
    Dim savedErrorDescription As String

    On Error Goto ErrorHandler

    Application.CutCopyMode = False

    If InStr(1, Text, vbNullChar, vbBinaryCompare) > 0 Then
    Err.Raise vbObjectError + 560, "U_Clipboard.SetText", "Clipboard text cannot contain embedded null characters."
    End If

    bufferSize = CLngPtr(LenB(Text)) + 2
    hGlobalMemory = GlobalAlloc(GMEM_MOVEABLE Or GMEM_ZEROINIT, bufferSize)
    If hGlobalMemory = 0 Then
    Err.Raise vbObjectError + 540, "U_Clipboard.SetText", "Unable To allocate clipboard memory."
    End If

    pGlobalMemory = GlobalLock(hGlobalMemory)
    If pGlobalMemory = 0 Then
    Err.Raise vbObjectError + 541, "U_Clipboard.SetText", "Unable To lock clipboard memory."
    End If

    If Len(Text) > 0 Then RtlMoveMemory pGlobalMemory, StrPtr(Text), LenB(Text)
    GlobalUnlock hGlobalMemory
    pGlobalMemory = 0

    If OpenClipboard(Application.hwnd) = 0 Then
    Err.Raise vbObjectError + 542, "U_Clipboard.SetText", "Unable To open the Windows clipboard."
    End If
    clipboardOpened = True

    If EmptyClipboard() = 0 Then
    Err.Raise vbObjectError + 543, "U_Clipboard.SetText", "Unable To clear the Windows clipboard."
    End If

    If SetClipboardData(CF_UNICODETEXT, hGlobalMemory) = 0 Then
    Err.Raise vbObjectError + 544, "U_Clipboard.SetText", "Unable To Set Windows clipboard text."
    End If
    hGlobalMemory = 0

    If CloseClipboard() = 0 Then
    Err.Raise vbObjectError + 545, "U_Clipboard.SetText", "Unable To close the Windows clipboard."
    End If
    clipboardOpened = False
    Exit Sub

 ErrorHandler:
    savedErrorNumber = Err.Number
    savedErrorSource = Err.Source
    savedErrorDescription = Err.Description

    On Error Resume Next
    If clipboardOpened Then CloseClipboard
    If pGlobalMemory <> 0 Then GlobalUnlock hGlobalMemory
    If hGlobalMemory <> 0 Then GlobalFree hGlobalMemory
    On Error Goto 0

    Err.Raise savedErrorNumber, savedErrorSource, savedErrorDescription
End Sub

' ==============================================================================
' DESCRIPTION: Returns plain text from the Windows clipboard without changing its content.
' INPUTS:      None.
' RETURNS:     String - Clipboard text, Or an empty string when no text is available.
' ==============================================================================
Public Function GetText() As String
    Dim hGlobalMemory As LongPtr
    Dim pGlobalMemory As LongPtr
    Dim bufferSize As LongPtr
    Dim copySize As LongPtr
    Dim characterCount As Long
    Dim nullPosition As Long
    Dim clipboardOpened As Boolean
    Dim memoryLocked As Boolean
    Dim Buffer As String
    Dim savedErrorNumber As Long
    Dim savedErrorSource As String
    Dim savedErrorDescription As String

    On Error Goto ErrorHandler

    DoEvents

    If OpenClipboard(Application.hwnd) = 0 Then
    Err.Raise vbObjectError + 546, "U_Clipboard.GetText", "Unable To open the Windows clipboard."
    End If
    clipboardOpened = True

    If IsClipboardFormatAvailable(CF_UNICODETEXT) = 0 Then
    If CloseClipboard() = 0 Then
    Err.Raise vbObjectError + 547, "U_Clipboard.GetText", "Unable To close the Windows clipboard."
    End If
    clipboardOpened = False
    Exit Function
    End If

    hGlobalMemory = GetClipboardData(CF_UNICODETEXT)
    If hGlobalMemory = 0 Then
    Err.Raise vbObjectError + 548, "U_Clipboard.GetText", "Unable To retrieve Windows clipboard text."
    End If

    bufferSize = GlobalSize(hGlobalMemory)
    If bufferSize < 2 Or bufferSize > 2147483646# Then
    Err.Raise vbObjectError + 549, "U_Clipboard.GetText", "Clipboard text has an unsupported size."
    End If

    pGlobalMemory = GlobalLock(hGlobalMemory)
    If pGlobalMemory = 0 Then
    Err.Raise vbObjectError + 550, "U_Clipboard.GetText", "Unable To lock Windows clipboard text."
    End If
    memoryLocked = True

    characterCount = CLng(bufferSize \ 2)
    copySize = CLngPtr(characterCount) * 2
    Buffer = String$(characterCount, vbNullChar)
    RtlMoveMemory StrPtr(Buffer), pGlobalMemory, copySize

    nullPosition = InStr(1, Buffer, vbNullChar, vbBinaryCompare)
    If nullPosition = 0 Then
    Err.Raise vbObjectError + 551, "U_Clipboard.GetText", "Clipboard text is Not null-terminated."
    End If

    GetText = Left$(Buffer, nullPosition - 1)

    GlobalUnlock hGlobalMemory
    memoryLocked = False

    If CloseClipboard() = 0 Then
    Err.Raise vbObjectError + 552, "U_Clipboard.GetText", "Unable To close the Windows clipboard."
    End If
    clipboardOpened = False
    Exit Function

 ErrorHandler:
    savedErrorNumber = Err.Number
    savedErrorSource = Err.Source
    savedErrorDescription = Err.Description

    On Error Resume Next
    If memoryLocked Then GlobalUnlock hGlobalMemory
    If clipboardOpened Then CloseClipboard
    On Error Goto 0

    Err.Raise savedErrorNumber, savedErrorSource, savedErrorDescription
End Function
