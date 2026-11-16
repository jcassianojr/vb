Attribute VB_Name = "Module1"

'- {RETURN} as an alternative to {ENTER} or ~ (like in Application.SendKeys)
'- {PRINTSCREEN} as an alternative to {PRTSC}
'- {PRINT} for vbKeyPrint
'- {SPACE} for vbKeySpace
'- {PAUSE} for vbKeyPause
'- {SLEEP n} or {DELAY n} for Sleep API (repeat is required and represents milliseconds)
'- {DOEVENTS} for DoEvents (use with caution; allows re-entrancy)
'- {NOOP} for a no-op (can be useful for dynamically generated expressions)
'- {F17} to {F24}
'- {NUMPAD0} to {NUMPAD9} for vbKeyNumpad0 to vbKeyNumpad9
'- {NUMPADENTER}, {KEYPADENTER} and {KPENTER} for vbKeyReturn with KEYEVENTF_EXTENDEDKEY
'- {ADD} and {NUMPADADD} for vbKeyAdd
'- {DIVIDE} and {NUMPADDIVIDE} for vbKeyDivider
'- {MULTIPLY} and {NUMPADMULTIPLY} for vbKeyMultiply
'- {SUBTRACT} and {NUMPADSUBTRACT} for  vbKeySubtract
'- {DECIMAL} and {NUMPADDECIMAL} for vbKeyDecimal
'- {SEPARATOR} and {NUMPADSEPARATOR} for vbKeySeparator


#Const ImplementUnicode = True ' False = Legacy byte-based VBA.SendKeys compatibility
#Const ImplementExtensions = True ' False = Strict VBA.SendKeys syntax compatibility

Private Type KEYBDINPUT
wVKey As Integer
wScan As Integer
dwFlags As Long
Time As Long
#If VBA7 Then
dwExtraInfo As LongPtr
#Else
dwExtraInfo As Long
#End If
dwPadding As Currency ' 8 extra bytes for MOUSEINPUT.
End Type
Private Type GENERALINPUT
dwType As Long
KEYBDI As KEYBDINPUT
End Type
#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function SendInput Lib "user32" (ByVal nInputs As Long, ByRef pInputs As Any, ByVal cbSize As Long) As Long
Private Declare PtrSafe Function VkKeyScan Lib "user32" Alias "VkKeyScanW" (ByVal cChar As Integer) As Integer
Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function SendInput Lib "user32" (ByVal nInputs As Long, ByRef pInputs As Any, ByVal cbSize As Long) As Long
Private Declare Function VkKeyScan Lib "user32" Alias "VkKeyScanW" (ByVal cChar As Integer) As Integer
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
#End If
#If (TWINBASIC = 0) Then
Private Const vbKeyF17 As Long = &H80, vbKeyF18 As Long = &H81, vbKeyF19 As Long = &H82, vbKeyF20 As Long = &H83, vbKeyF21 As Long = &H84, vbKeyF22 As Long = &H85, vbKeyF23 As Long = &H86, vbKeyF24 As Long = &H87
#End If
Private Const INPUT_KEYBOARD As Long = 1
Private Const KEYEVENTF_EXTENDEDKEY As Long = &H1
Private Const KEYEVENTF_KEYUP As Long = &H2
Private Const KEYEVENTF_UNICODE As Long = &H4

' (VB-Overwrite)
Public Sub SendKeys(ByVal tEXT As String, Optional ByVal Wait As Boolean)
' Wait retained for VBA.SendKeys compatibility; SendInput cannot provide the legacy WH_JOURNALPLAYBACK wait semantics.
Dim Pos As Long, CapsLock As Boolean, Success As Boolean
Pos = 1
CapsLock = CBool((GetKeyState(vbKeyCapital) And 1) <> 0)
If CapsLock = True Then
    SendKey vbKeyCapital, 0, 0
    SendKey vbKeyCapital, 0, KEYEVENTF_KEYUP
End If
Success = SendSequence(tEXT, Pos)
If CapsLock = True Then
    SendKey vbKeyCapital, 0, 0
    SendKey vbKeyCapital, 0, KEYEVENTF_KEYUP
End If
If Success = False Then Err.Raise 5
End Sub

Private Function SendSequence(ByVal tEXT As String, ByRef Pos As Long, Optional ByVal StopAtClose As Boolean, Optional ByVal LogicalShift As Boolean, Optional ByVal LogicalCtrl As Boolean, Optional ByVal LogicalAlt As Boolean) As Boolean
Dim Char As String
Do While Pos <= Len(tEXT)
    Char = Mid$(tEXT, Pos, 1)
    Select Case Char
        Case "+", "^", "%"
            If SendModifiedKey(tEXT, Pos, LogicalShift, LogicalCtrl, LogicalAlt) = False Then Exit Function
        Case "{"
            If SendNamedKey(tEXT, Pos, LogicalShift, LogicalCtrl, LogicalAlt) = False Then Exit Function
        Case "}"
            Exit Function
        Case "("
            Pos = Pos + 1
            If SendSequence(tEXT, Pos, True, LogicalShift, LogicalCtrl, LogicalAlt) = False Then Exit Function
            If Pos > Len(tEXT) Then Exit Function
            If Not Mid$(tEXT, Pos, 1) = ")" Then Exit Function
        Case ")"
            SendSequence = StopAtClose
            Exit Function
        Case "~"
            If SendNamedKey("{ENTER}", 1) = False Then Exit Function
        Case Else
            SendChar Char, LogicalShift, LogicalCtrl, LogicalAlt
    End Select
    Pos = Pos + 1
Loop
If StopAtClose = True Then Exit Function
SendSequence = True
End Function

Private Function SendModifiedKey(ByVal tEXT As String, ByRef Pos As Long, Optional ByVal LogicalShift As Boolean, Optional ByVal LogicalCtrl As Boolean, Optional ByVal LogicalAlt As Boolean) As Boolean
Dim Shift As Boolean, Ctrl As Boolean, Alt As Boolean
' Modifier key-downs follow their textual order.
Do While Pos <= Len(tEXT)
    Select Case Mid$(tEXT, Pos, 1)
        Case "+"
            If LogicalShift = True Or Shift = True Then GoTo Cancel
            Shift = True
            SendKey vbKeyShift, 0, 0
        Case "^"
            If LogicalCtrl = True Or Ctrl = True Then GoTo Cancel
            Ctrl = True
            SendKey vbKeyControl, 0, 0
        Case "%"
            If LogicalAlt = True Or Alt = True Then GoTo Cancel
            Alt = True
            SendKey vbKeyMenu, 0, 0
        Case Else
            Exit Do
    End Select
    Pos = Pos + 1
Loop
If Pos <= Len(tEXT) Then
    Select Case Mid$(tEXT, Pos, 1)
        Case "{"
            SendModifiedKey = SendNamedKey(tEXT, Pos, LogicalShift Or Shift, LogicalCtrl Or Ctrl, LogicalAlt Or Alt)
        Case "}"
            SendModifiedKey = False
        Case "("
            Pos = Pos + 1
            SendModifiedKey = SendSequence(tEXT, Pos, True, LogicalShift Or Shift, LogicalCtrl Or Ctrl, LogicalAlt Or Alt)
        Case ")"
            SendModifiedKey = False
        Case "~"
            SendModifiedKey = SendNamedKey("{ENTER}", 1)
        Case Else
            SendChar Mid$(tEXT, Pos, 1), LogicalShift Or Shift, LogicalCtrl Or Ctrl, LogicalAlt Or Alt
            SendModifiedKey = True
    End Select
Else
    SendModifiedKey = True
End If
Cancel:
' Modifier key-ups are in a fixed order.
If Shift = True Then If GetAsyncKeyState(vbKeyShift) < 0 Then SendKey vbKeyShift, 0, KEYEVENTF_KEYUP
If Ctrl = True Then If GetAsyncKeyState(vbKeyControl) < 0 Then SendKey vbKeyControl, 0, KEYEVENTF_KEYUP
If Alt = True Then If GetAsyncKeyState(vbKeyMenu) < 0 Then SendKey vbKeyMenu, 0, KEYEVENTF_KEYUP
End Function

Private Sub SendChar(ByVal Char As String, Optional ByVal LogicalShift As Boolean, Optional ByVal LogicalCtrl As Boolean, Optional ByVal LogicalAlt As Boolean, Optional ByVal Repeat As Long = 1)
Dim Code As Integer, VK As Integer, i As Long

#If ImplementUnicode = True Then

Code = AscW(Char)
VK = VkKeyScan(Code)
If VK = -1 Then
    For i = 1 To Repeat
        SendKey 0, Code, KEYEVENTF_UNICODE
        SendKey 0, Code, KEYEVENTF_UNICODE Or KEYEVENTF_KEYUP
    Next i
    Exit Sub
End If

#Else

Code = Asc(Char)
VK = VkKeyScan(Code)
If VK = -1 Then VK = Code ' Byte-as-VK fallback

#End If

Dim Modifiers As Integer
Modifiers = (VK And &HFF00) \ &H100
VK = VK And &HFF
If LogicalShift = False Then
    If (Modifiers And vbShiftMask) <> 0 Then SendKey vbKeyShift, 0, 0
End If
If LogicalCtrl = False Then
    If (Modifiers And vbCtrlMask) <> 0 Then SendKey vbKeyControl, 0, 0
End If
If LogicalAlt = False Then
    If (Modifiers And vbAltMask) <> 0 Then SendKey vbKeyMenu, 0, 0
End If
For i = 1 To Repeat
    SendKey VK, 0, 0
    SendKey VK, 0, KEYEVENTF_KEYUP
Next i
If LogicalShift = False Then
    If (Modifiers And vbShiftMask) <> 0 Then SendKey vbKeyShift, 0, KEYEVENTF_KEYUP
End If
If LogicalCtrl = False Then
    If (Modifiers And vbCtrlMask) <> 0 Then SendKey vbKeyControl, 0, KEYEVENTF_KEYUP
End If
If LogicalAlt = False Then
    If (Modifiers And vbAltMask) <> 0 Then SendKey vbKeyMenu, 0, KEYEVENTF_KEYUP
End If
End Sub

Private Function SendNamedKey(ByVal tEXT As String, ByRef Pos As Long, Optional ByVal LogicalShift As Boolean, Optional ByVal LogicalCtrl As Boolean, Optional ByVal LogicalAlt As Boolean) As Boolean
Dim ClosePos As Long, Token As String
Dim KeyName As String, RepeatPos As Long
Dim KeyCode As Long, KeyExtended As Boolean
Dim Repeat As Long, i As Long
ClosePos = InStr(Pos + 2, tEXT, "}") ' Allow {}}
If ClosePos = 0 Then Exit Function
Token = Mid$(tEXT, Pos + 1, ClosePos - Pos - 1)
If Len(Token) = 0 Then Exit Function
If Len(Token) = 1 Then
    SendChar Token, LogicalShift, LogicalCtrl, LogicalAlt
    Pos = ClosePos
    SendNamedKey = True
    Exit Function
End If
Do While InStr(2, Token, "  ") > 0
    Token = Left$(Token, 1) & Replace$(Mid$(Token, 2), "  ", " ")
Loop
RepeatPos = InStr(2, Token, " ") ' Allow {  n}
If RepeatPos > 0 Then
    If InStr(RepeatPos + 1, Token, " ") > 0 Then Exit Function
    KeyName = Left$(Token, RepeatPos - 1)
Else
    KeyName = Token
End If

#If ImplementExtensions = True Then

Select Case UCase$(KeyName)
    Case "SLEEP", "DELAY"
        ' Repeat is required and represents milliseconds.
        If RepeatPos = 0 Then Exit Function
    Case "DOEVENTS", "NOOP"
        ' Repeat must not be specified.
        If RepeatPos > 0 Then Exit Function
        If UCase$(KeyName) = "NOOP" Then
            Pos = ClosePos
            SendNamedKey = True
            Exit Function
        End If
    Case Else
        KeyCode = NamedKey(KeyName, KeyExtended)
        If KeyCode = 0 And Len(KeyName) <> 1 Then Exit Function
        Repeat = 1
End Select

#Else

KeyCode = NamedKey(KeyName, KeyExtended)
If KeyCode = 0 And Len(KeyName) <> 1 Then Exit Function
Repeat = 1

#End If

If RepeatPos > 0 Then
    Dim RepeatPart As String
    RepeatPart = Mid$(Token, RepeatPos + 1)
    If Len(RepeatPart) = 0 Then Exit Function
    For i = 1 To Len(RepeatPart)
        If Not Mid$(RepeatPart, i, 1) = "0" Then Exit For
    Next i
    If i <= Len(RepeatPart) Then
        RepeatPart = Mid$(RepeatPart, i)
        If Len(RepeatPart) > 5 Then Exit Function
        For i = 1 To Len(RepeatPart)
            Select Case Mid$(RepeatPart, i, 1)
                Case "0" To "9"
                Case Else
                    Exit For
            End Select
        Next i
        If i <= Len(RepeatPart) Then Exit Function
        Repeat = CLng(RepeatPart)
        If Repeat > 10000 Then Exit Function
    Else
        Repeat = 0
    End If
End If
If KeyCode = 0 Then
    If Len(KeyName) = 1 Then
        SendChar KeyName, LogicalShift, LogicalCtrl, LogicalAlt, Repeat
    Else
        
        #If ImplementExtensions = True Then
        
        If RepeatPos > 0 Then
            If Repeat > 0 Then Sleep Repeat
        Else
            DoEvents
        End If
        
        #End If
        
    End If
Else
    For i = 1 To Repeat
        If KeyExtended = True Then
            SendKey KeyCode, 0, KEYEVENTF_EXTENDEDKEY
            SendKey KeyCode, 0, KEYEVENTF_EXTENDEDKEY Or KEYEVENTF_KEYUP
        Else
            SendKey KeyCode, 0, 0
            SendKey KeyCode, 0, KEYEVENTF_KEYUP
        End If
    Next i
End If
Pos = ClosePos
SendNamedKey = True
End Function

Private Function NamedKey(ByVal KeyName As String, ByRef KeyExtended As Boolean) As Long
Select Case UCase$(KeyName)
    
    #If ImplementExtensions = True Then
    
    Case "ADD", "NUMPADADD"
        NamedKey = vbKeyAdd
    Case "BS", "BKSP", "BACKSPACE"
        NamedKey = vbKeyBack
    Case "BREAK"
        NamedKey = vbKeyCancel
        KeyExtended = True
    Case "CAPSLOCK"
        NamedKey = vbKeyCapital
    Case "CLEAR"
        NamedKey = vbKeyClear
    Case "DECIMAL", "NUMPADDECIMAL"
        NamedKey = vbKeyDecimal
    Case "DEL", "DELETE"
        NamedKey = vbKeyDelete
        KeyExtended = True
    Case "DIVIDE", "NUMPADDIVIDE"
        NamedKey = vbKeyDivide
        KeyExtended = True
    Case "DOWN"
        NamedKey = vbKeyDown
        KeyExtended = True
    Case "END"
        NamedKey = vbKeyEnd
        KeyExtended = True
    Case "ENTER", "RETURN"
        NamedKey = vbKeyReturn
    Case "ESC", "ESCAPE"
        NamedKey = vbKeyEscape
    Case "HELP"
        NamedKey = vbKeyHelp
    Case "HOME"
        NamedKey = vbKeyHome
        KeyExtended = True
    Case "INS", "INSERT"
        NamedKey = vbKeyInsert
        KeyExtended = True
    Case "LEFT"
        NamedKey = vbKeyLeft
        KeyExtended = True
    Case "MULTIPLY", "NUMPADMULTIPLY"
        NamedKey = vbKeyMultiply
    Case "NUMLOCK"
        NamedKey = vbKeyNumlock
        KeyExtended = True
    Case "NUMPAD0"
        NamedKey = vbKeyNumpad0
    Case "NUMPAD1"
        NamedKey = vbKeyNumpad1
    Case "NUMPAD2"
        NamedKey = vbKeyNumpad2
    Case "NUMPAD3"
        NamedKey = vbKeyNumpad3
    Case "NUMPAD4"
        NamedKey = vbKeyNumpad4
    Case "NUMPAD5"
        NamedKey = vbKeyNumpad5
    Case "NUMPAD6"
        NamedKey = vbKeyNumpad6
    Case "NUMPAD7"
        NamedKey = vbKeyNumpad7
    Case "NUMPAD8"
        NamedKey = vbKeyNumpad8
    Case "NUMPAD9"
        NamedKey = vbKeyNumpad9
    Case "NUMPADENTER", "KEYPADENTER", "KPENTER"
        NamedKey = vbKeyReturn
        KeyExtended = True
    Case "PGDN"
        NamedKey = vbKeyPageDown
        KeyExtended = True
    Case "PGUP"
        NamedKey = vbKeyPageUp
        KeyExtended = True
    Case "PAUSE"
        NamedKey = vbKeyPause
    Case "PRINT"
        NamedKey = vbKeyPrint
        KeyExtended = True
    Case "PRTSC", "PRINTSCREEN"
        NamedKey = vbKeySnapshot
        KeyExtended = True
    Case "RIGHT"
        NamedKey = vbKeyRight
        KeyExtended = True
    Case "SCROLLLOCK"
        NamedKey = vbKeyScrollLock
    Case "SELECT"
        NamedKey = vbKeySelect
    Case "SEPARATOR", "NUMPADSEPARATOR"
        NamedKey = vbKeySeparator
    Case "SPACE"
        NamedKey = vbKeySpace
    Case "SUBTRACT", "NUMPADSUBTRACT"
        NamedKey = vbKeySubtract
    Case "TAB"
        NamedKey = vbKeyTab
    Case "UP"
        NamedKey = vbKeyUp
        KeyExtended = True
    Case "F1"
        NamedKey = vbKeyF1
    Case "F2"
        NamedKey = vbKeyF2
    Case "F3"
        NamedKey = vbKeyF3
    Case "F4"
        NamedKey = vbKeyF4
    Case "F5"
        NamedKey = vbKeyF5
    Case "F6"
        NamedKey = vbKeyF6
    Case "F7"
        NamedKey = vbKeyF7
    Case "F8"
        NamedKey = vbKeyF8
    Case "F9"
        NamedKey = vbKeyF9
    Case "F10"
        NamedKey = vbKeyF10
    Case "F11"
        NamedKey = vbKeyF11
    Case "F12"
        NamedKey = vbKeyF12
    Case "F13"
        NamedKey = vbKeyF13
    Case "F14"
        NamedKey = vbKeyF14
    Case "F15"
        NamedKey = vbKeyF15
    Case "F16"
        NamedKey = vbKeyF16
    Case "F17"
        NamedKey = vbKeyF17
    Case "F18"
        NamedKey = vbKeyF18
    Case "F19"
        NamedKey = vbKeyF19
    Case "F20"
        NamedKey = vbKeyF20
    Case "F21"
        NamedKey = vbKeyF21
    Case "F22"
        NamedKey = vbKeyF22
    Case "F23"
        NamedKey = vbKeyF23
    Case "F24"
        NamedKey = vbKeyF24
    
    #Else
    
    Case "BS", "BKSP", "BACKSPACE"
        NamedKey = vbKeyBack
    Case "BREAK"
        NamedKey = vbKeyCancel
        KeyExtended = True
    Case "CAPSLOCK"
        NamedKey = vbKeyCapital
    Case "CLEAR"
        NamedKey = vbKeyClear
    Case "DEL", "DELETE"
        NamedKey = vbKeyDelete
        KeyExtended = True
    Case "DOWN"
        NamedKey = vbKeyDown
        KeyExtended = True
    Case "END"
        NamedKey = vbKeyEnd
        KeyExtended = True
    Case "ENTER"
        NamedKey = vbKeyReturn
    Case "ESC", "ESCAPE"
        NamedKey = vbKeyEscape
    Case "HELP"
        NamedKey = vbKeyHelp
    Case "HOME"
        NamedKey = vbKeyHome
        KeyExtended = True
    Case "INS", "INSERT"
        NamedKey = vbKeyInsert
        KeyExtended = True
    Case "LEFT"
        NamedKey = vbKeyLeft
        KeyExtended = True
    Case "NUMLOCK"
        NamedKey = vbKeyNumlock
        KeyExtended = True
    Case "PGDN"
        NamedKey = vbKeyPageDown
        KeyExtended = True
    Case "PGUP"
        NamedKey = vbKeyPageUp
        KeyExtended = True
    Case "PRTSC"
        NamedKey = vbKeySnapshot
        KeyExtended = True
    Case "RIGHT"
        NamedKey = vbKeyRight
        KeyExtended = True
    Case "SCROLLLOCK"
        NamedKey = vbKeyScrollLock
    Case "TAB"
        NamedKey = vbKeyTab
    Case "UP"
        NamedKey = vbKeyUp
        KeyExtended = True
    Case "F1"
        NamedKey = vbKeyF1
    Case "F2"
        NamedKey = vbKeyF2
    Case "F3"
        NamedKey = vbKeyF3
    Case "F4"
        NamedKey = vbKeyF4
    Case "F5"
        NamedKey = vbKeyF5
    Case "F6"
        NamedKey = vbKeyF6
    Case "F7"
        NamedKey = vbKeyF7
    Case "F8"
        NamedKey = vbKeyF8
    Case "F9"
        NamedKey = vbKeyF9
    Case "F10"
        NamedKey = vbKeyF10
    Case "F11"
        NamedKey = vbKeyF11
    Case "F12"
        NamedKey = vbKeyF12
    Case "F13"
        NamedKey = vbKeyF13
    Case "F14"
        NamedKey = vbKeyF14
    Case "F15"
        NamedKey = vbKeyF15
    Case "F16"
        NamedKey = vbKeyF16
    
    #End If
    
End Select
End Function

Private Sub SendKey(ByVal KeyCode As Long, ByVal ScanCode As Long, ByVal Flags As Long)
Dim GI As GENERALINPUT
GI.dwType = INPUT_KEYBOARD
With GI.KEYBDI
.wVKey = KeyCode
.wScan = ScanCode
.dwFlags = Flags
End With
If SendInput(1, GI, LenB(GI)) <> 1 Then
    If Err.LastDllError <> 0 Then
        Err.Raise 5
    Else
        Err.Raise 70
    End If
End If
End Sub
