Attribute VB_Name = "keybinds"
Private Const VK_CONTROL = &H11
Private Const VK_ALT = &H12
Private Const VK_SHIFT = &H10
Private Const VK_CAPITAL = &H14
Private Const VK_A = &H41

'used for key input
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
Private Declare Function GetParent Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer

Private Sub Timer1_Timer()
    Static LastTrigger As Single
    Static LastA As Integer, LastB As Integer, LastC As Integer
    Static LastD As Integer, LastE As Integer, LastL As Integer
    Dim fgHwnd As Long, formHwnd As Long
    Dim isCtrl As Integer, isAlt As Integer
    Dim isA As Integer, isB As Integer, isC As Integer, isD As Integer, isE As Integer, isL As Integer

    formHwnd = Me.hwnd
    fgHwnd = GetForegroundWindow()

    If fgHwnd = formHwnd Then
        lblFocus.Caption = "? FORM FOCUSED"

        If Timer - LastTrigger > 0.3 Then
            ' Cache ALL states FIRST
            isCtrl = GetKeyState(&H11)  ' Ctrl
            isAlt = GetKeyState(&H12)   ' Alt
            isA = GetKeyState(&H41)     ' A
            isB = GetKeyState(&H42)     ' B
            isC = GetKeyState(&H43)     ' C
            isD = GetKeyState(&H44)     ' D
            isE = GetKeyState(&H45)     ' E
            isL = GetKeyState(&H4C)     ' L

            ' 1. Ctrl+A
            If (isCtrl And &H8000) And (isA And &H8000) _
             And (LastA And &H8000) = 0 Then  ' A newly pressed
                Call cmdSubmit_Click
                LastTrigger = Timer
            ' 2. Ctrl+B
            ElseIf (isCtrl And &H8000) And (isB And &H8000) _
             And (LastB And &H8000) = 0 Then
                Call cmdBack_Click
                LastTrigger = Timer
            ' 3. Ctrl+L
            ElseIf (isCtrl And &H8000) And (isL And &H8000) _
             And (LastC And &H8000) = 0 Then
                Call cmdClear_Click
                LastTrigger = Timer
            ' 4. Ctrl+D
            ElseIf (isCtrl And &H8000) And (isD And &H8000) _
             And (LastD And &H8000) = 0 Then
                Call cmdDelete_Click
                LastTrigger = Timer
            ' 5. Ctrl+E
            ElseIf (isCtrl And &H8000) And (isE And &H8000) _
             And (LastE And &H8000) = 0 Then
                Call cmdEdit_Click
                LastTrigger = Timer
            End If

            ' Update last states
            LastA = isA: LastB = isB: LastC = isC
            LastD = isD: LastE = isE: LastL = isL
        End If
    Else
        lblFocus.Caption = "? Form NOT focused"
    End If
End Sub

Private Sub Timer2_Timer()
    Static LastTrigger As Single
    Static LastA As Integer, LastB As Integer, LastC As Integer
    Static LastD As Integer, LastE As Integer
    Dim fgHwnd As Long, formHwnd As Long
    Dim isCtrl As Integer, isAlt As Integer
    Dim isA As Integer, isB As Integer, isC As Integer
    Dim isD As Integer, isE As Integer

    formHwnd = Me.hwnd
    fgHwnd = GetForegroundWindow()

    If fgHwnd = formHwnd Then
        lblFocus.Caption = "? FORM FOCUSED"

        If Timer - LastTrigger > 0.3 Then
            ' Cache ALL states FIRST
            isCtrl = GetKeyState(&H11)  ' Ctrl
            isAlt = GetKeyState(&H12)   ' Alt
            isA = GetKeyState(&H41)     ' A
            isB = GetKeyState(&H42)     ' B
            isC = GetKeyState(&H43)     ' C
            isD = GetKeyState(&H44)     ' D
            isE = GetKeyState(&H45)     ' E

            ' 1. Ctrl+Alt+A triple combo)
            If (isCtrl And &H8000) And (isAlt And &H8000) And (isA And &H8000) _
             And (LastA And &H8000) = 0 Then  ' A newly pressed
                Call cmdSubmit_Click
                LastTrigger = Timer
            ' 2. Ctrl+Alt+B
            ElseIf (isCtrl And &H8000) And (isAlt And &H8000) And (isB And &H8000) _
             And (LastB And &H8000) = 0 Then
                Call cmdBack_Click
                LastTrigger = Timer
            ' 3. Ctrl+Alt+C
            'ElseIf (isCtrl And &H8000) And (isAlt And &H8000) And (isC And &H8000) _
            ' And (LastC And &H8000) = 0 Then
            '    Call cmdClear_Click
            '    LastTrigger = Timer
            ' 4. Ctrl+Alt+D
            ElseIf (isCtrl And &H8000) And (isAlt And &H8000) And (isD And &H8000) _
             And (LastD And &H8000) = 0 Then
                Call cmdDelete_Click
                LastTrigger = Timer
            ' 5. Ctrl+Alt+E
            ElseIf (isCtrl And &H8000) And (isAlt And &H8000) And (isE And &H8000) _
             And (LastE And &H8000) = 0 Then
                Call cmdEdit_Click
                LastTrigger = Timer
            End If

            ' Update last states
            LastA = isA: LastB = isB: LastC = isC
            LastD = isD: LastE = isE
        End If
    Else
        lblFocus.Caption = "? Form NOT focused"
    End If
End Sub

Private Sub Timer3_Timer()
    Static LastTrigger As Single
    Static LastA As Integer, LastB As Integer, LastC As Integer
    Static LastD As Integer, LastE As Integer
    Dim fgHwnd As Long, formHwnd As Long
    Dim isCtrl As Integer, isAlt As Integer
    Dim isA As Integer, isB As Integer, isC As Integer
    Dim isD As Integer, isE As Integer

    formHwnd = Me.hwnd
    fgHwnd = GetForegroundWindow()

    If fgHwnd = formHwnd Then
        lblFocus.Caption = "? FORM FOCUSED"

        If Timer - LastTrigger > 0.3 Then
            ' Cache ALL states FIRST
            isCtrl = GetKeyState(&H11)  ' Ctrl
            isAlt = GetKeyState(&H12)   ' Alt
            isA = GetKeyState(&H41)     ' A
            isB = GetKeyState(&H42)     ' B
            isC = GetKeyState(&H43)     ' C
            isD = GetKeyState(&H44)     ' D
            isE = GetKeyState(&H45)     ' E

            ' 1. Ctrl+Alt+A triple combo)
            If (isCtrl And &H8000) And (isAlt And &H8000) And (isA And &H8000) _
             And (LastA And &H8000) = 0 Then  ' A newly pressed
                Call cmdSubmit_Click
                LastTrigger = Timer
            ' 2. Ctrl+Alt+B
            ElseIf (isCtrl And &H8000) And (isAlt And &H8000) And (isB And &H8000) _
             And (LastB And &H8000) = 0 Then
                Call cmdBack_Click
                LastTrigger = Timer
            ' 3. Ctrl+Alt+C
            ElseIf (isCtrl And &H8000) And (isAlt And &H8000) And (isC And &H8000) _
             And (LastC And &H8000) = 0 Then
                Call cmdClear_Click
                LastTrigger = Timer
            ' 4. Ctrl+Alt+D
            ElseIf (isCtrl And &H8000) And (isAlt And &H8000) And (isD And &H8000) _
             And (LastD And &H8000) = 0 Then
                Call cmdDelete_Click
                LastTrigger = Timer
            ' 5. Ctrl+Alt+E
            ElseIf (isCtrl And &H8000) And (isAlt And &H8000) And (isE And &H8000) _
             And (LastE And &H8000) = 0 Then
                Call cmdEdit_Click
                LastTrigger = Timer
            End If

            ' Update last states
            LastA = isA: LastB = isB: LastC = isC
            LastD = isD: LastE = isE
        End If
    Else
        lblFocus.Caption = "? Form NOT focused"
    End If
End Sub
