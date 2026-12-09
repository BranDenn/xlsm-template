'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Pastes text And sends keyboard input through the Windows input API.
' ==============================================================================

Option Explicit

Private Declare PtrSafe Sub Sleep Lib "kernel32" (Byval dwMilliseconds As Long)
Private Declare PtrSafe Function VkKeyScanW Lib "user32" (Byval ch As Integer) As Integer
Private Declare PtrSafe Function SendInput Lib "user32.dll" (Byval nInputs As Long, pInputs As Any, Byval cbSize As Long) As Long
Private Declare PtrSafe Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (Byval wFormat As Long) As Long

    ' Event data is serialized To the Windows INPUT layout in SendKeyboardEvents.
    Private Type KEYBDINPUT
    wVk As Integer
    wScan As Integer
    dwFlags As Long
    End Type

    Private Type KEYEVENT
    dwType As Long
    ki As KEYBDINPUT
    End Type

    ' Input Type Constant
    Private Const INPUT_KEYBOARD As Long = 1

    ' Virtual Key Constants
    Private Const VK_SHIFT As Integer = &H10
    Private Const VK_DELETE As Integer = &H2E
    Private Const VK_RIGHT As Integer = &H27
    Private Const VK_CONTROL As Integer = &H11
    Private Const VK_C As Integer = &H43
    Private Const VK_TAB As Integer = &H9
    Private Const VK_RETURN As Integer = &HD
    Private Const VK_LEFT As Integer = &H25
    Private Const VK_UP As Integer = &H26
    Private Const VK_DOWN As Integer = &H28
    Private Const VK_HOME As Integer = &H24
    Private Const VK_END As Integer = &H23
    Private Const VK_PRIOR As Integer = &H21 ' Page Up
    Private Const VK_NEXT As Integer = &H22  ' Page Down
    Private Const VK_MENU As Byte = &H12
    Private Const VK_LWIN As Integer = &H5B

    ' Function Key Codes
    Private Const VK_F1 As Byte = &H70
    Private Const VK_F2 As Byte = &H71
    Private Const VK_F3 As Byte = &H72
    Private Const VK_F4 As Byte = &H73
    Private Const VK_F5 As Byte = &H74
    Private Const VK_F6 As Byte = &H75
    Private Const VK_F7 As Byte = &H76
    Private Const VK_F8 As Byte = &H77
    Private Const VK_F9 As Byte = &H78
    Private Const VK_F10 As Byte = &H79
    Private Const VK_F11 As Byte = &H7A
    Private Const VK_F12 As Byte = &H7B

    ' Key Flag Constants
    Private Const KEYEVENTF_KEYDOWN As Long = &H0
    Private Const KEYEVENTF_KEYUP As Long = &H2
    Private Const KEYEVENTF_EXTENDEDKEY As Long = &H1
    Private Const KEYEVENTF_UNICODE As Long = &H4
    Private Const CF_UNICODETEXT As Long = 13

    ' ==============================================================================
    ' DESCRIPTION: Pastes unmodified text Or sends keys To the active window.
    ' INPUTS:      key (String) - Key token, leading modifier sequence, Or text To send.
    '              SleepDelay (Long) - Delay in milliseconds per character Or key sequence.
    '              CharacterByCharacter (Boolean) - Type text instead of replacing the clipboard.
    '              A positive SleepDelay also selects character-by-character text input.
    ' RETURNS:     None.
    ' ==============================================================================
Public Sub Send(key As String, Optional Byval SleepDelay As Long = 0, Optional Byval CharacterByCharacter As Boolean = False)
    ' --- STEP 1: PARSE MODIFIERS And SPECIAL NAVIGATION KEYS ---
    Dim vkCode As Integer
    Dim isExtended As Boolean
    Dim isSpecialTag As Boolean
    Dim baseKey As String
    Dim hasShift As Boolean
    Dim hasCtrl As Boolean
    Dim hasAlt As Boolean
    Dim char As String
    Dim i As Long
    Dim inputList() As KEYEVENT
    Dim textInputs() As KEYEVENT
    Dim totalInputs As Long
    Dim idx As Long
    Dim extFlag As Long
    Dim charCode As Integer
    Dim charVkInfo As Integer
    Dim cleanVk As Integer
    Dim shiftState As Integer
    Dim needsShift As Boolean
    Dim needsCtrl As Boolean
    Dim needsAlt As Boolean

    baseKey = key
    hasShift = False
    hasCtrl = False
    hasAlt = False
    isExtended = False
    isSpecialTag = True

    ' Extract any sequential modifier prefixes (+ ^ %)
    i = 1
    Do While i <= Len(baseKey)
    char = Mid(baseKey, i, 1)
    Select Case char
    Case "+"
    hasShift = True
    baseKey = Left(baseKey, i - 1) & Mid(baseKey, i + 1)
    Case "^"
    hasCtrl = True
    baseKey = Left(baseKey, i - 1) & Mid(baseKey, i + 1)
    Case "%"
    hasAlt = True
    baseKey = Left(baseKey, i - 1) & Mid(baseKey, i + 1)
    Case Else
    Exit Do
    End Select
    Loop

    ' Evaluate the cleaned base key
    Select Case UCase(baseKey)
    Case "{TAB}":    vkCode = VK_TAB
    Case "~":        vkCode = VK_RETURN
    Case "{LEFT}":   vkCode = VK_LEFT:  isExtended = True
    Case "{RIGHT}":  vkCode = VK_RIGHT: isExtended = True
    Case "{UP}":     vkCode = VK_UP:    isExtended = True
    Case "{DOWN}":   vkCode = VK_DOWN:  isExtended = True
    Case "{HOME}":   vkCode = VK_HOME:  isExtended = True
    Case "{END}":    vkCode = VK_END:   isExtended = True
    Case "{PGUP}":   vkCode = VK_PRIOR: isExtended = True
    Case "{PGDN}":   vkCode = VK_NEXT:  isExtended = True
    Case "{DELETE}": vkCode = VK_DELETE: isExtended = True

    ' --- Function Keys ---
    Case "{F1}":     vkCode = VK_F1
    Case "{F2}":     vkCode = VK_F2
    Case "{F3}":     vkCode = VK_F3
    Case "{F4}":     vkCode = VK_F4
    Case "{F5}":     vkCode = VK_F5
    Case "{F6}":     vkCode = VK_F6
    Case "{F7}":     vkCode = VK_F7
    Case "{F8}":     vkCode = VK_F8
    Case "{F9}":     vkCode = VK_F9
    Case "{F10}":    vkCode = VK_F10
    Case "{F11}":    vkCode = VK_F11
    Case "{F12}":    vkCode = VK_F12

    Case Else
    ' If it's Not a known navigation bracket Or combination, fall back To literal
    isSpecialTag = False
    End Select

    ' --- STEP 2: If SPECIAL TAG, FIRE IT IMMEDIATELY With MODIFIERS ---
    If isSpecialTag Then
    ' Dynamically size the array based on how many modifiers are down
    ' 2 keys For base (down/up) + 2 keys For each active modifier (down/up)
    totalInputs = 2
    If hasShift Then totalInputs = totalInputs + 2
    If hasCtrl Then totalInputs = totalInputs + 2
    If hasAlt Then totalInputs = totalInputs + 2

    ReDim inputList(0 To totalInputs - 1)
    extFlag = IIf(isExtended, KEYEVENTF_EXTENDEDKEY, 0)
    idx = 0

    ' A. MODIFIERS DOWN
    If hasShift Then
    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_SHIFT
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1
    End If
    If hasCtrl Then
    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_CONTROL
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1
    End If
    If hasAlt Then
    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_MENU
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1
    End If

    ' B. BASE KEY (DOWN / UP)
    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = vkCode
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYDOWN Or extFlag
    idx = idx + 1

    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = vkCode
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYUP Or extFlag
    idx = idx + 1

    ' C. MODIFIERS UP (Reverse sequence)
    If hasAlt Then
    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_MENU
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1
    End If
    If hasCtrl Then
    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_CONTROL
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1
    End If
    If hasShift Then
    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_SHIFT
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1
    End If

    SendKeyboardEvents inputList, totalInputs
    DoEvents

    If SleepDelay > 0 Then Sleep SleepDelay
    Exit Sub
    End If

    If Len(baseKey) = 0 Then Exit Sub

    ' --- STEP 3: PASTE UNMODIFIED TEXT Or TYPE IT As UNICODE ---
    If Not hasShift And Not hasCtrl And Not hasAlt Then
    If Not CharacterByCharacter And SleepDelay <= 0 Then
    U_Clipboard.SetText baseKey
    U_Keyboard.Send "^v"
    Exit Sub
    End If

    ReDim textInputs(0 To 1)

    For i = 1 To Len(baseKey)
    charCode = AscW(Mid$(baseKey, i, 1))

    textInputs(0).dwType = INPUT_KEYBOARD
    textInputs(0).ki.wScan = charCode
    textInputs(0).ki.dwFlags = KEYEVENTF_UNICODE

    textInputs(1).dwType = INPUT_KEYBOARD
    textInputs(1).ki.wScan = charCode
    textInputs(1).ki.dwFlags = KEYEVENTF_UNICODE Or KEYEVENTF_KEYUP

    SendKeyboardEvents textInputs, 2
    DoEvents

    If SleepDelay > 0 Then Sleep SleepDelay
    Next i

    Exit Sub
    End If

    ' Modified literal characters must map To a virtual key on the active layout.
    ReDim textInputs(0 To 7)

    For i = 1 To Len(baseKey)
    charCode = AscW(Mid$(baseKey, i, 1))

    ' Translate the character To its virtual key code And shift state
    charVkInfo = VkKeyScanW(charCode)
    If charVkInfo = -1 Then
    Err.Raise vbObjectError + 553, "U_Keyboard.Send", _
    "A modified character cannot be mapped on the active keyboard layout."
    End If

    cleanVk = charVkInfo And &HFF
    shiftState = (charVkInfo And &HFF00) \ &H100

    needsShift = hasShift Or ((shiftState And 1) = 1)
    needsCtrl = hasCtrl Or ((shiftState And 2) = 2)
    needsAlt = hasAlt Or ((shiftState And 4) = 4)
    idx = 0

    If needsShift Then
    textInputs(idx).dwType = INPUT_KEYBOARD
    textInputs(idx).ki.wVk = VK_SHIFT
    textInputs(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1
    End If
    If needsCtrl Then
    textInputs(idx).dwType = INPUT_KEYBOARD
    textInputs(idx).ki.wVk = VK_CONTROL
    textInputs(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1
    End If
    If needsAlt Then
    textInputs(idx).dwType = INPUT_KEYBOARD
    textInputs(idx).ki.wVk = VK_MENU
    textInputs(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1
    End If

    textInputs(idx).dwType = INPUT_KEYBOARD
    textInputs(idx).ki.wVk = cleanVk
    textInputs(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1

    textInputs(idx).dwType = INPUT_KEYBOARD
    textInputs(idx).ki.wVk = cleanVk
    textInputs(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1

    If needsAlt Then
    textInputs(idx).dwType = INPUT_KEYBOARD
    textInputs(idx).ki.wVk = VK_MENU
    textInputs(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1
    End If
    If needsCtrl Then
    textInputs(idx).dwType = INPUT_KEYBOARD
    textInputs(idx).ki.wVk = VK_CONTROL
    textInputs(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1
    End If
    If needsShift Then
    textInputs(idx).dwType = INPUT_KEYBOARD
    textInputs(idx).ki.wVk = VK_SHIFT
    textInputs(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1
    End If

    SendKeyboardEvents textInputs, idx
    DoEvents

    If SleepDelay > 0 Then Sleep SleepDelay
    Next i
End Sub

' ==============================================================================
' DESCRIPTION: Sends one Or two arrow presses While holding the Windows key.
' INPUTS:      Arrow (String) - {LEFT}, {RIGHT}, {UP}, Or {DOWN}.
'              NextArrow (String) - Optional second arrow in the same shortcut.
' RETURNS:     None.
' ==============================================================================
Public Sub SendWindowsArrow(Byval Arrow As String, Optional Byval NextArrow As String = "")
    Dim arrows As Variant
    arrows = Array(Arrow, NextArrow)
    Dim events(0 To 5) As KEYEVENT
    events(0).dwType = INPUT_KEYBOARD
    events(0).ki.wVk = VK_LWIN
    events(0).ki.dwFlags = KEYEVENTF_EXTENDEDKEY
    Dim count As Long: count = 1

    Dim i As Long
    For i = 0 To 1
    If i = 1 And Len(NextArrow) = 0 Then Exit For
    Dim vk As Integer
    Select Case UCase$(CStr(arrows(i)))
    Case "{LEFT}": vk = VK_LEFT
    Case "{RIGHT}": vk = VK_RIGHT
    Case "{UP}": vk = VK_UP
    Case "{DOWN}": vk = VK_DOWN
    Case Else
    Err.Raise vbObjectError + 618, "U_Keyboard.SendWindowsArrow", "A Windows shortcut requires an arrow token."
    End Select
    events(count).dwType = INPUT_KEYBOARD
    events(count).ki.wVk = vk
    events(count).ki.dwFlags = KEYEVENTF_EXTENDEDKEY
    events(count + 1).dwType = INPUT_KEYBOARD
    events(count + 1).ki.wVk = vk
    events(count + 1).ki.dwFlags = KEYEVENTF_EXTENDEDKEY Or KEYEVENTF_KEYUP
    count = count + 2
    Next i

    events(count).dwType = INPUT_KEYBOARD
    events(count).ki.wVk = VK_LWIN
    events(count).ki.dwFlags = KEYEVENTF_EXTENDEDKEY Or KEYEVENTF_KEYUP
    SendKeyboardEvents events, count + 1
End Sub

' ==============================================================================
' DESCRIPTION: Sends keyboard events using the Windows INPUT structure layout.
' INPUTS:      Events (KEYEVENT()) - Keyboard events To send.
'              EventCount (Long) - Number of initialized events.
' RETURNS:     None.
' ==============================================================================
Private Sub SendKeyboardEvents(Byref Events() As KEYEVENT, Byval EventCount As Long)
    Dim inputSize As Long
    Dim unionOffset As Long
    Dim eventOffset As Long
    Dim eventIndex As Long
    Dim inputBuffer() As Byte
    Dim virtualKey As Long
    Dim scanCode As Long

    ' The serialized INPUT buffer must fit in a Long-sized byte array on x64.
    If EventCount <= 0 Or EventCount > 2147483647 \ 40 Then
    Err.Raise vbObjectError + 554, "U_Keyboard.SendKeyboardEvents", "Invalid keyboard event count."
    End If

    If UBound(Events) - LBound(Events) + 1 < EventCount Then
    Err.Raise vbObjectError + 555, "U_Keyboard.SendKeyboardEvents", "The event array is smaller than the requested event count."
    End If

    ' Windows INPUT has a 32-byte union on x64 And a 24-byte union on x86.
    #If Win64 Then
    inputSize = 40
    unionOffset = 8
    #Else
    inputSize = 28
    unionOffset = 4
    #End If

    ReDim inputBuffer(0 To EventCount * inputSize - 1)

    For eventIndex = 0 To EventCount - 1
    eventOffset = eventIndex * inputSize
    WriteLongBytes inputBuffer, eventOffset, Events(LBound(Events) + eventIndex).dwType

    virtualKey = CLng(Events(LBound(Events) + eventIndex).ki.wVk) And &HFFFF&
    inputBuffer(eventOffset + unionOffset) = CByte(virtualKey And &HFF&)
    inputBuffer(eventOffset + unionOffset + 1) = CByte((virtualKey \ &H100) And &HFF&)

    scanCode = CLng(Events(LBound(Events) + eventIndex).ki.wScan) And &HFFFF&
    inputBuffer(eventOffset + unionOffset + 2) = CByte(scanCode And &HFF&)
    inputBuffer(eventOffset + unionOffset + 3) = CByte((scanCode \ &H100) And &HFF&)

    WriteLongBytes inputBuffer, eventOffset + unionOffset + 4, _
    Events(LBound(Events) + eventIndex).ki.dwFlags
    Next eventIndex

    Dim sentCount As Long
    sentCount = SendInput(EventCount, inputBuffer(0), inputSize)
    If sentCount <> EventCount Then
    If Not ReleaseAcceptedKeys(Events, sentCount, inputBuffer, inputSize, unionOffset) Then
    Err.Raise vbObjectError + 556, "U_Keyboard.SendKeyboardEvents", _
    "Windows did Not accept all keyboard input events And a key release failed."
    End If
    Err.Raise vbObjectError + 556, "U_Keyboard.SendKeyboardEvents", _
    "Windows did Not accept all keyboard input events."
    End If
End Sub

' ==============================================================================
' DESCRIPTION: Releases keys left down by a partially accepted input sequence.
' INPUTS:      Events (KEYEVENT()) - Original keyboard events.
'              SentCount (Long) - Number of events accepted by Windows.
'              Buffer (Byte()) - Serialized original events.
'              InputSize (Long) - Size of one Windows INPUT structure.
'              UnionOffset (Long) - Offset of the keyboard union in INPUT.
' RETURNS:     Boolean - True when every required release was accepted.
' ==============================================================================
Private Function ReleaseAcceptedKeys(Byref Events() As KEYEVENT, Byval SentCount As Long, _
    Byref Buffer() As Byte, Byval InputSize As Long, Byval UnionOffset As Long) As Boolean
    ReleaseAcceptedKeys = True
    If SentCount = 0 Then Exit Function

    Dim held() As Long
    ReDim held(0 To SentCount - 1)
    Dim heldCount As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim eventIndex As Long
    Dim heldIndex As Long

    For i = 0 To SentCount - 1
    eventIndex = LBound(Events) + i
    For j = 0 To heldCount - 1
    heldIndex = LBound(Events) + held(j)
    If Events(eventIndex).ki.wVk = Events(heldIndex).ki.wVk And _
    Events(eventIndex).ki.wScan = Events(heldIndex).ki.wScan And _
    (Events(eventIndex).ki.dwFlags And (KEYEVENTF_UNICODE Or KEYEVENTF_EXTENDEDKEY)) = _
    (Events(heldIndex).ki.dwFlags And (KEYEVENTF_UNICODE Or KEYEVENTF_EXTENDEDKEY)) Then Exit For
    Next j

    If (Events(eventIndex).ki.dwFlags And KEYEVENTF_KEYUP) = 0 Then
    If j = heldCount Then
    held(heldCount) = i
    heldCount = heldCount + 1
    End If
    Elseif j < heldCount Then
    For k = j To heldCount - 2
    held(k) = held(k + 1)
    Next k
    heldCount = heldCount - 1
    End If
    Next i

    Dim releaseBuffer() As Byte
    ReDim releaseBuffer(0 To InputSize - 1)
    For i = heldCount - 1 To 0 Step -1
    For j = 0 To InputSize - 1
    releaseBuffer(j) = Buffer(held(i) * InputSize + j)
    Next j
    WriteLongBytes releaseBuffer, UnionOffset + 4, _
    Events(LBound(Events) + held(i)).ki.dwFlags Or KEYEVENTF_KEYUP
    If SendInput(1, releaseBuffer(0), InputSize) <> 1 Then ReleaseAcceptedKeys = False
    Next i
End Function

' ==============================================================================
' DESCRIPTION: Writes a 32-bit value into a byte buffer in Windows byte order.
' INPUTS:      Buffer (Byte()) - Destination buffer.
'              Offset (Long) - First destination byte.
'              Value (Long) - Value To write.
' RETURNS:     None.
' ==============================================================================
Private Sub WriteLongBytes(Byref Buffer() As Byte, Byval Offset As Long, Byval Value As Long)
    Buffer(Offset) = CByte(Value And &HFF&)
    Buffer(Offset + 1) = CByte((Value \ &H100) And &HFF&)
    Buffer(Offset + 2) = CByte((Value \ &H10000) And &HFF&)
    Buffer(Offset + 3) = CByte((Value \ &H1000000) And &HFF&)
End Sub

' ==============================================================================
' DESCRIPTION: Reads clipboard text While allowing transient clipboard contention.
' INPUTS:      Text (String, Byref) - Receives clipboard text when available.
' RETURNS:     Boolean - True when the clipboard was read; False when it was busy.
' ==============================================================================
Private Function TryGetClipboardText(Byref Text As String) As Boolean
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    Err.Clear
    On Error Resume Next
    Text = U_Clipboard.GetText()
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    Err.Clear
    On Error Goto 0

    If errorNumber = 0 Then
    TryGetClipboardText = True
    Elseif errorNumber <> vbObjectError + 546 Then
    Err.Raise errorNumber, errorSource, errorDescription
    End If
End Function

' ==============================================================================
' DESCRIPTION: Selects And copies a fixed-width text segment from the active window.
'              Copying replaces the clipboard contents.
' INPUTS:      width (Long) - Positive number of characters To Select And copy.
' RETURNS:     String - Copied text; raises an error If copying times out Or is Not text.
' ==============================================================================
Public Function GetText(width As Long) As String
    Const CLIPBOARD_TIMEOUT_SECONDS As Double = 0.5
    Const CLIPBOARD_POLL_INTERVAL_MS As Long = 10
    Const MAX_INPUT_BUFFER_BYTES As Long = 2147483647
    Const MAX_INPUT_SIZE As Long = 40
    Const FIXED_INPUT_COUNT As Long = 6
    Const INPUTS_PER_CHARACTER As Long = 2
    Dim totalInputs As Long
    Dim inputList() As KEYEVENT
    Dim idx As Long
    Dim i As Long
    Dim startTime As Double
    Dim elapsedTime As Double
    Dim clipText As String
    Dim initialSequence As Long
    Dim currentSequence As Long

    ' Two events per character plus six fixed events must fit a Long-sized
    ' buffer using the largest Windows INPUT size (40 bytes on x64).
    If width <= 0 Or width > (MAX_INPUT_BUFFER_BYTES \ MAX_INPUT_SIZE - FIXED_INPUT_COUNT) \ INPUTS_PER_CHARACTER Then
    Err.Raise vbObjectError + 601, "U_Keyboard.GetText", "width is outside the supported range."
    End If
    initialSequence = GetClipboardSequenceNumber()
    If initialSequence = 0 Then
    Err.Raise vbObjectError + 602, "U_Keyboard.GetText", "Unable To read the clipboard sequence number."
    End If

    totalInputs = FIXED_INPUT_COUNT + width * INPUTS_PER_CHARACTER
    ReDim inputList(0 To totalInputs - 1)
    idx = 0

    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_SHIFT
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1

    For i = 1 To width
    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_RIGHT
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYDOWN Or KEYEVENTF_EXTENDEDKEY
    idx = idx + 1

    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_RIGHT
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYUP Or KEYEVENTF_EXTENDEDKEY
    idx = idx + 1
    Next i

    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_SHIFT
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1

    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_CONTROL
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1

    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_C
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYDOWN
    idx = idx + 1

    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_C
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYUP
    idx = idx + 1

    inputList(idx).dwType = INPUT_KEYBOARD
    inputList(idx).ki.wVk = VK_CONTROL
    inputList(idx).ki.dwFlags = KEYEVENTF_KEYUP

    SendKeyboardEvents inputList, totalInputs
    DoEvents

    startTime = Timer
    Do
    currentSequence = GetClipboardSequenceNumber()
    If currentSequence = 0 Then
    Err.Raise vbObjectError + 602, "U_Keyboard.GetText", "Unable To read the clipboard sequence number."
    End If
    If currentSequence <> initialSequence Then
    If TryGetClipboardText(clipText) Then
    Dim hasText As Boolean
    hasText = (IsClipboardFormatAvailable(CF_UNICODETEXT) <> 0)
    If GetClipboardSequenceNumber() = currentSequence Then
    If Not hasText Then
    Err.Raise vbObjectError + 603, "U_Keyboard.GetText", "The copied clipboard content is Not text."
    End If
    GetText = clipText
    Exit Function
    End If
    End If
    End If

    elapsedTime = Timer - startTime
    If elapsedTime < 0 Then elapsedTime = elapsedTime + 86400
    If elapsedTime >= CLIPBOARD_TIMEOUT_SECONDS Then Exit Do

    Sleep CLIPBOARD_POLL_INTERVAL_MS
    DoEvents
    Loop

    Err.Raise vbObjectError + 604, "U_Keyboard.GetText", "Timed out waiting For copied text."
End Function
