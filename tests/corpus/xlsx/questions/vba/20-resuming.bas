' Where a program goes on after an error: in blocks, and in blocks that stand in one line. Every case runs with On Error Resume Next, with a handler that says Resume Next, and with one that
' tries the statement again first.
Dim t As String, k As Long, r As Long

Private Function Bad(ByVal n As Long) As Long
    t = t & "b" & n & " "
    Err.Raise n
End Function

Private Function Good(ByVal n As Long) As Long
    t = t & "g" & n & " "
    Good = n
End Function

Private Function Few(ByVal n As Long) As Variant
    t = t & "w" & n & " "
    k = k + 1
    If k < 3 Then Err.Raise n
    Few = 0
End Function

Private Sub Fails()
    t = t & "f "
    Err.Raise 7
End Sub

Private Sub OneThenN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then v = Bad(5) Else v = Good(1)
    v = Good(9)
End Sub

Private Sub OneThen2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then v = Bad(5) Else v = Good(1): v = Good(2)
    v = Good(9)
End Sub

Private Sub OneThen3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then v = Bad(5): v = Good(1): v = Bad(6) Else v = Good(2)
    v = Good(9)
End Sub

Private Sub OneElseN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If False Then v = Good(1) Else v = Bad(5): v = Good(2)
    v = Good(9)
End Sub

Private Sub OneAloneN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then v = Bad(5)
    v = Good(9)
End Sub

Private Sub OneAlone2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then v = Bad(5): v = Good(2)
    v = Good(9)
End Sub

Private Sub OneInnerN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then If True Then v = Bad(5) Else v = Good(1) Else v = Good(2)
    v = Good(9)
End Sub

Private Sub OneInner2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then If True Then v = Bad(5) Else v = Good(1)
    v = Good(9)
End Sub

Private Sub OneInner3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then v = Good(1): If True Then v = Bad(5)
    v = Good(9)
End Sub

Private Sub ForOneN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3: v = Bad(5): Next
    v = Good(9)
End Sub

Private Sub ForOne2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3: v = Bad(5): v = Good(i): Next
    v = Good(9)
End Sub

Private Sub ForOne3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3: v = Good(i): v = Bad(5): Next: v = Good(8)
    v = Good(9)
End Sub

Private Sub ForOne4N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3: v = Bad(5)
    Next
    v = Good(9)
End Sub

Private Sub ForOne5N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3
    v = Bad(5): Next
    v = Good(9)
End Sub

Private Sub ForOne6N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3
    v = Bad(5)
    Next: v = Good(8)
    v = Good(9)
End Sub

Private Sub ForOne7N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3: If i = 2 Then v = Bad(5) Else v = Good(i)
    Next
    v = Good(9)
End Sub

Private Sub ForTwoN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next: Next: v = Good(8)
    v = Good(9)
End Sub

Private Sub ForTwo2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next j, i
    v = Good(9)
End Sub

Private Sub ForTwo3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next: v = Good(i): Next
    v = Good(9)
End Sub

Private Sub EachOneN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For Each v In Array(1, 2, 3): w = Bad(5): Next
    w = Good(9)
End Sub

Private Sub EachOne2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For Each v In Array(1, 2, 3): w = Bad(5): w = Good(1): Next
    w = Good(9)
End Sub

Private Sub DoOneN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do While i < 3: i = i + 1: v = Bad(5): Loop
    v = Good(9)
End Sub

Private Sub DoOne2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do: i = i + 1: v = Bad(5): Loop While i < 3
    v = Good(9)
End Sub

Private Sub DoOne3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do: i = i + 1: v = Bad(5): Loop Until i = 3: v = Good(8)
    v = Good(9)
End Sub

Private Sub DoOne4N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do While i < 3: i = i + 1: v = Bad(5): v = Good(1): Loop
    v = Good(9)
End Sub

Private Sub DoOne5N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do
    i = i + 1: If i > 3 Then Exit Do
    v = Bad(5): Loop
    v = Good(9)
End Sub

Private Sub WhileOneN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    While i < 3: i = i + 1: v = Bad(5): Wend
    v = Good(9)
End Sub

Private Sub WhileOne2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    While i < 3: i = i + 1: v = Bad(5): v = Good(1): Wend: v = Good(8)
    v = Good(9)
End Sub

Private Sub WithOneN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    With Err: v = Bad(5): End With: v = Good(8)
    v = Good(9)
End Sub

Private Sub SelectOneN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1: Case 1: v = Bad(5): Case 2: v = Good(1): End Select
    v = Good(9)
End Sub

Private Sub SelectOne2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1
    Case 1: v = Bad(5)
    Case 2: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
End Sub

Private Sub SelectOne3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1
    Case 1
    v = Bad(5): v = Good(3)
    v = Bad(6)
    Case 2: v = Good(1)
    End Select: v = Good(8)
    v = Good(9)
End Sub

Private Sub SelectLastN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 3
    Case 1: v = Good(1)
    Case Else: v = Bad(5)
    End Select
    v = Good(9)
End Sub

Private Sub BlockThenN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then
    v = Bad(5)
    Else
    v = Good(1)
    End If
    v = Good(9)
End Sub

Private Sub BlockThen2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then
    v = Bad(5)
    ElseIf Good(3) = 3 Then
    v = Good(1)
    Else
    v = Good(2)
    End If
    v = Good(9)
End Sub

Private Sub BlockThen3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If False Then
    v = Good(1)
    ElseIf Good(3) = 3 Then
    v = Bad(5)
    Else
    v = Good(2)
    End If
    v = Good(9)
End Sub

Private Sub BlockElseN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then
    v = Bad(5)
    Else: v = Good(1)
    End If: v = Good(8)
    v = Good(9)
End Sub

Private Sub BlockEmptyN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then
    If Bad(5) = 1 Then
    End If
    Else
    v = Good(1)
    End If
    v = Good(9)
End Sub

Private Sub BlockLoopN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2
    If i = 1 Then
    v = Bad(5)
    Else
    v = Good(i)
    End If
    Next
    v = Good(9)
End Sub

Private Sub ThenExitN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3
    If i = 2 Then v = Bad(5): Exit For
    Next
    v = Good(i)
End Sub

Private Sub ThenGoToN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then v = Bad(5): GoTo there Else v = Good(1)
    v = Good(2)
there:
    v = Good(9)
End Sub

Private Sub CondOneN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If Bad(5) Then v = Good(1)
    v = Good(9)
End Sub

Private Sub CondOne2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If Bad(5) = 5 Then v = Good(1) Else v = Good(2)
    v = Good(9)
End Sub

Private Sub CondWhileN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do While Bad(5) = 5: i = i + 1: If i = 3 Then Exit Do
    Loop
    v = Good(9)
End Sub

Private Sub CondUntilN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do: i = i + 1: If i = 4 Then Exit Do
    Loop Until Bad(5) = 5
    v = Good(9)
End Sub

Private Sub ForBadN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To Bad(5): v = Good(i): Next
    v = Good(9)
End Sub

Private Sub ForBad2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To Bad(5)
    v = Good(i)
    Next
    v = Good(9)
End Sub

Private Sub SelBadN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case Bad(5): Case 1: v = Good(1): Case Else: v = Good(2): End Select: v = Good(8)
    v = Good(9)
End Sub

Private Sub SubLineN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Call Fails: v = Good(1)
    v = Good(9)
End Sub

Private Sub LetLineN()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    v = Bad(5): w = Bad(6): v = Good(1)
    v = Good(9)
End Sub

Private Sub S1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1: Case 1: v = Bad(5): Case 1: v = Good(1): End Select
    v = Good(9)
End Sub

Private Sub S2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case Bad(5): Case 0: v = Good(1): Case Else: v = Good(2): End Select
    v = Good(9)
End Sub

Private Sub S3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1
    Case 1: v = Bad(5): Case 1: v = Good(1)
    End Select
    v = Good(9)
End Sub

Private Sub S4N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case Bad(5): Case 0: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
End Sub

Private Sub S5N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case Bad(5)
    Case 0: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
End Sub

Private Sub S6N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1: Case Bad(5): v = Good(1): Case 1: v = Good(2): End Select
    v = Good(9)
End Sub

Private Sub S7N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1: Case Bad(5)
    v = Good(1)
    Case Else
    v = Good(2)
    End Select
    v = Good(9)
End Sub

Private Sub S9N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1: Case 1: v = Bad(5)
    Case 1: v = Good(1)
    End Select
    v = Good(9)
End Sub

Private Sub S10N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case Bad(5): Case 5: v = Good(1): Case 6: v = Good(2): End Select
    v = Good(9)
End Sub

Private Sub S11N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case Bad(5): Case Is < 9: v = Good(1): Case Else: v = Good(2): End Select
    v = Good(9)
End Sub

Private Sub S12N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1: Case 1: v = Bad(5): Case Else: v = Good(1): End Select
    v = Good(9)
End Sub

Private Sub S13N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1: Case 1: v = Good(3): v = Bad(5): Case Else: v = Good(1): End Select: v = Good(8)
    v = Good(9)
End Sub

Private Sub S14N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1
    Case 1
    v = Bad(5): Case Else: v = Good(1)
    End Select
    v = Good(9)
End Sub

Private Sub S15N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case 1
    Case 1
    v = Bad(5): Case 1
    v = Good(1)
    End Select
    v = Good(9)
End Sub

Private Sub S16N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Select Case CStr(Bad(5)): Case "": v = Good(1): Case "0": v = Good(3): Case Else: v = Good(2): End Select
    v = Good(9)
End Sub

Private Sub L1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do: i = i + 1: v = Good(i): Loop Until Bad(5) = 5: v = Good(8)
    v = Good(9)
End Sub

Private Sub L3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do While Few(5) = 5: i = i + 1: v = Good(i): Loop: v = Good(8)
    v = Good(9)
End Sub

Private Sub L4N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do While Few(5) = 5
    i = i + 1: v = Good(i)
    Loop: v = Good(8)
    v = Good(9)
End Sub

Private Sub L5N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do Until Few(5) = 0: i = i + 1: v = Good(i): Loop: v = Good(8)
    v = Good(9)
End Sub

Private Sub N1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3: If i = 2 Then v = Bad(5)
    Next
    v = Good(9)
End Sub

Private Sub N2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 3: With Err: v = Bad(5): End With: Next: v = Good(8)
    v = Good(9)
End Sub

Private Sub N3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: Do: j = j + 1: v = Bad(5): Loop While j < 4: v = Good(j): Next
    v = Good(9)
End Sub

Private Sub N4N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2
    For j = 1 To 2: v = Bad(5): Next
    Next
    v = Good(9)
End Sub

Private Sub N5N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: For j = 1 To 2
    v = Bad(5): Next: Next
    v = Good(9)
End Sub

Private Sub N6N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: For j = 1 To 2
    v = Bad(5)
    Next j, i
    v = Good(9)
End Sub

Private Sub N7N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: v = Good(i): For j = 1 To 2: v = Bad(5)
    Next: Next
    v = Good(9)
End Sub

Private Sub N8N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: v = Good(i): For j = 1 To 2: v = Bad(5): Next
    Next
    v = Good(9)
End Sub

Private Sub N9N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2
    v = Good(i): For j = 1 To 2: v = Bad(5): Next: Next
    v = Good(9)
End Sub

Private Sub N10N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: Select Case 1: Case 1: v = Bad(5): End Select: Next: v = Good(8)
    v = Good(9)
End Sub

Private Sub N11N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To 2: Select Case 1: Case 1: v = Good(1): End Select: v = Bad(5): Next: v = Good(8)
    v = Good(9)
End Sub

Private Sub I1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then For i = 1 To 2: v = Bad(5): Next: v = Good(1)
    v = Good(9)
End Sub

Private Sub I2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then For i = 1 To 2: v = Bad(5): v = Good(1): Next
    v = Good(9)
End Sub

Private Sub I3N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then
    For i = 1 To 2: v = Bad(5): Next
    Else
    v = Good(1)
    End If
    v = Good(9)
End Sub

Private Sub I4N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then
    v = Bad(5): End If: v = Good(1)
    v = Good(9)
End Sub

Private Sub I5N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then With Err: v = Bad(5): End With: v = Good(2)
    v = Good(9)
End Sub

Private Sub I6N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    If True Then With Err: v = Bad(5): End With Else v = Good(2)
    v = Good(9)
End Sub

Private Sub D1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    Do: i = i + 1
    v = Bad(5): Loop While i < 3
    v = Good(9)
End Sub

Private Sub G1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    there: v = Bad(5): v = Good(1)
    v = Good(9)
End Sub

Private Sub C1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    v = Bad(5)
    Dim q As Long
    v = Good(1)
    v = Good(9)
End Sub

Private Sub X1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    v = Bad(5): Exit Sub: v = Good(1)
    v = Good(9)
End Sub

Private Sub EE1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For Each w In Few(5): v = Good(1): Next: v = Good(8)
    v = Good(9)
End Sub

Private Sub EE2N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For Each w In Few(5)
    v = Good(1)
    Next: v = Good(8)
    v = Good(9)
End Sub

Private Sub W1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    With Few(5): v = Good(1): End With: v = Good(8)
    v = Good(9)
End Sub

Private Sub F1N()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error Resume Next
    For i = 1 To Few(5): v = Good(1): Next: v = Good(8)
    v = Good(9)
End Sub

Function Went_On() As String
    Call Begin_: OneThenN: Err.Clear: P "OneThen " & t
    Call Begin_: OneThen2N: Err.Clear: P "OneThen2 " & t
    Call Begin_: OneThen3N: Err.Clear: P "OneThen3 " & t
    Call Begin_: OneElseN: Err.Clear: P "OneElse " & t
    Call Begin_: OneAloneN: Err.Clear: P "OneAlone " & t
    Call Begin_: OneAlone2N: Err.Clear: P "OneAlone2 " & t
    Call Begin_: OneInnerN: Err.Clear: P "OneInner " & t
    Call Begin_: OneInner2N: Err.Clear: P "OneInner2 " & t
    Call Begin_: OneInner3N: Err.Clear: P "OneInner3 " & t
    Call Begin_: ForOneN: Err.Clear: P "ForOne " & t
    Call Begin_: ForOne2N: Err.Clear: P "ForOne2 " & t
    Call Begin_: ForOne3N: Err.Clear: P "ForOne3 " & t
    Call Begin_: ForOne4N: Err.Clear: P "ForOne4 " & t
    Call Begin_: ForOne5N: Err.Clear: P "ForOne5 " & t
    Call Begin_: ForOne6N: Err.Clear: P "ForOne6 " & t
    Call Begin_: ForOne7N: Err.Clear: P "ForOne7 " & t
    Call Begin_: ForTwoN: Err.Clear: P "ForTwo " & t
    Call Begin_: ForTwo2N: Err.Clear: P "ForTwo2 " & t
    Call Begin_: ForTwo3N: Err.Clear: P "ForTwo3 " & t
    Call Begin_: EachOneN: Err.Clear: P "EachOne " & t
    Call Begin_: EachOne2N: Err.Clear: P "EachOne2 " & t
    Call Begin_: DoOneN: Err.Clear: P "DoOne " & t
    Call Begin_: DoOne2N: Err.Clear: P "DoOne2 " & t
    Call Begin_: DoOne3N: Err.Clear: P "DoOne3 " & t
    Call Begin_: DoOne4N: Err.Clear: P "DoOne4 " & t
    Call Begin_: DoOne5N: Err.Clear: P "DoOne5 " & t
    Call Begin_: WhileOneN: Err.Clear: P "WhileOne " & t
    Call Begin_: WhileOne2N: Err.Clear: P "WhileOne2 " & t
    Call Begin_: WithOneN: Err.Clear: P "WithOne " & t
    Call Begin_: SelectOneN: Err.Clear: P "SelectOne " & t
    Call Begin_: SelectOne2N: Err.Clear: P "SelectOne2 " & t
    Call Begin_: SelectOne3N: Err.Clear: P "SelectOne3 " & t
    Call Begin_: SelectLastN: Err.Clear: P "SelectLast " & t
    Call Begin_: BlockThenN: Err.Clear: P "BlockThen " & t
    Call Begin_: BlockThen2N: Err.Clear: P "BlockThen2 " & t
    Call Begin_: BlockThen3N: Err.Clear: P "BlockThen3 " & t
    Call Begin_: BlockElseN: Err.Clear: P "BlockElse " & t
    Call Begin_: BlockEmptyN: Err.Clear: P "BlockEmpty " & t
    Call Begin_: BlockLoopN: Err.Clear: P "BlockLoop " & t
    Call Begin_: ThenExitN: Err.Clear: P "ThenExit " & t
    Call Begin_: ThenGoToN: Err.Clear: P "ThenGoTo " & t
    Call Begin_: CondOneN: Err.Clear: P "CondOne " & t
    Call Begin_: CondOne2N: Err.Clear: P "CondOne2 " & t
    Call Begin_: CondWhileN: Err.Clear: P "CondWhile " & t
    Call Begin_: CondUntilN: Err.Clear: P "CondUntil " & t
    Call Begin_: ForBadN: Err.Clear: P "ForBad " & t
    Call Begin_: ForBad2N: Err.Clear: P "ForBad2 " & t
    Call Begin_: SelBadN: Err.Clear: P "SelBad " & t
    Call Begin_: SubLineN: Err.Clear: P "SubLine " & t
    Call Begin_: LetLineN: Err.Clear: P "LetLine " & t
    Call Begin_: S1N: Err.Clear: P "S1 " & t
    Call Begin_: S2N: Err.Clear: P "S2 " & t
    Call Begin_: S3N: Err.Clear: P "S3 " & t
    Call Begin_: S4N: Err.Clear: P "S4 " & t
    Call Begin_: S5N: Err.Clear: P "S5 " & t
    Call Begin_: S6N: Err.Clear: P "S6 " & t
    Call Begin_: S7N: Err.Clear: P "S7 " & t
    Call Begin_: S9N: Err.Clear: P "S9 " & t
    Call Begin_: S10N: Err.Clear: P "S10 " & t
    Call Begin_: S11N: Err.Clear: P "S11 " & t
    Call Begin_: S12N: Err.Clear: P "S12 " & t
    Call Begin_: S13N: Err.Clear: P "S13 " & t
    Call Begin_: S14N: Err.Clear: P "S14 " & t
    Call Begin_: S15N: Err.Clear: P "S15 " & t
    Call Begin_: S16N: Err.Clear: P "S16 " & t
    Call Begin_: L1N: Err.Clear: P "L1 " & t
    Call Begin_: L3N: Err.Clear: P "L3 " & t
    Call Begin_: L4N: Err.Clear: P "L4 " & t
    Call Begin_: L5N: Err.Clear: P "L5 " & t
    Call Begin_: N1N: Err.Clear: P "N1 " & t
    Call Begin_: N2N: Err.Clear: P "N2 " & t
    Call Begin_: N3N: Err.Clear: P "N3 " & t
    Call Begin_: N4N: Err.Clear: P "N4 " & t
    Call Begin_: N5N: Err.Clear: P "N5 " & t
    Call Begin_: N6N: Err.Clear: P "N6 " & t
    Call Begin_: N7N: Err.Clear: P "N7 " & t
    Call Begin_: N8N: Err.Clear: P "N8 " & t
    Call Begin_: N9N: Err.Clear: P "N9 " & t
    Call Begin_: N10N: Err.Clear: P "N10 " & t
    Call Begin_: N11N: Err.Clear: P "N11 " & t
    Call Begin_: I1N: Err.Clear: P "I1 " & t
    Call Begin_: I2N: Err.Clear: P "I2 " & t
    Call Begin_: I3N: Err.Clear: P "I3 " & t
    Call Begin_: I4N: Err.Clear: P "I4 " & t
    Call Begin_: I5N: Err.Clear: P "I5 " & t
    Call Begin_: I6N: Err.Clear: P "I6 " & t
    Call Begin_: D1N: Err.Clear: P "D1 " & t
    Call Begin_: G1N: Err.Clear: P "G1 " & t
    Call Begin_: C1N: Err.Clear: P "C1 " & t
    Call Begin_: X1N: Err.Clear: P "X1 " & t
    Call Begin_: EE1N: Err.Clear: P "EE1 " & t
    Call Begin_: EE2N: Err.Clear: P "EE2 " & t
    Call Begin_: W1N: Err.Clear: P "W1 " & t
    Call Begin_: F1N: Err.Clear: P "F1 " & t
    Went_On = Done()
End Function

Private Sub OneThenH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5) Else v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub OneThen2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5) Else v = Good(1): v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub OneThen3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5): v = Good(1): v = Bad(6) Else v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub OneElseH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If False Then v = Good(1) Else v = Bad(5): v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub OneAloneH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub OneAlone2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5): v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub OneInnerH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then If True Then v = Bad(5) Else v = Good(1) Else v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub OneInner2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then If True Then v = Bad(5) Else v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub OneInner3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Good(1): If True Then v = Bad(5)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForOneH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: v = Bad(5): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForOne2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: v = Bad(5): v = Good(i): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForOne3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: v = Good(i): v = Bad(5): Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForOne4H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: v = Bad(5)
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForOne5H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3
    v = Bad(5): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForOne6H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3
    v = Bad(5)
    Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForOne7H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: If i = 2 Then v = Bad(5) Else v = Good(i)
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForTwoH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next: Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForTwo2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next j, i
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForTwo3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next: v = Good(i): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub EachOneH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For Each v In Array(1, 2, 3): w = Bad(5): Next
    w = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub EachOne2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For Each v In Array(1, 2, 3): w = Bad(5): w = Good(1): Next
    w = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub DoOneH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While i < 3: i = i + 1: v = Bad(5): Loop
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub DoOne2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1: v = Bad(5): Loop While i < 3
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub DoOne3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1: v = Bad(5): Loop Until i = 3: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub DoOne4H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While i < 3: i = i + 1: v = Bad(5): v = Good(1): Loop
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub DoOne5H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do
    i = i + 1: If i > 3 Then Exit Do
    v = Bad(5): Loop
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub WhileOneH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    While i < 3: i = i + 1: v = Bad(5): Wend
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub WhileOne2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    While i < 3: i = i + 1: v = Bad(5): v = Good(1): Wend: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub WithOneH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    With Err: v = Bad(5): End With: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub SelectOneH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Bad(5): Case 2: v = Good(1): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub SelectOne2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1: v = Bad(5)
    Case 2: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub SelectOne3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1
    v = Bad(5): v = Good(3)
    v = Bad(6)
    Case 2: v = Good(1)
    End Select: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub SelectLastH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 3
    Case 1: v = Good(1)
    Case Else: v = Bad(5)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub BlockThenH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    v = Bad(5)
    Else
    v = Good(1)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub BlockThen2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    v = Bad(5)
    ElseIf Good(3) = 3 Then
    v = Good(1)
    Else
    v = Good(2)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub BlockThen3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If False Then
    v = Good(1)
    ElseIf Good(3) = 3 Then
    v = Bad(5)
    Else
    v = Good(2)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub BlockElseH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    v = Bad(5)
    Else: v = Good(1)
    End If: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub BlockEmptyH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    If Bad(5) = 1 Then
    End If
    Else
    v = Good(1)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub BlockLoopH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2
    If i = 1 Then
    v = Bad(5)
    Else
    v = Good(i)
    End If
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ThenExitH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3
    If i = 2 Then v = Bad(5): Exit For
    Next
    v = Good(i)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ThenGoToH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5): GoTo there Else v = Good(1)
    v = Good(2)
there:
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub CondOneH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If Bad(5) Then v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub CondOne2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If Bad(5) = 5 Then v = Good(1) Else v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub CondWhileH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While Bad(5) = 5: i = i + 1: If i = 3 Then Exit Do
    Loop
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub CondUntilH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1: If i = 4 Then Exit Do
    Loop Until Bad(5) = 5
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForBadH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To Bad(5): v = Good(i): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub ForBad2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To Bad(5)
    v = Good(i)
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub SelBadH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case 1: v = Good(1): Case Else: v = Good(2): End Select: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub SubLineH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Call Fails: v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub LetLineH()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    v = Bad(5): w = Bad(6): v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Bad(5): Case 1: v = Good(1): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case 0: v = Good(1): Case Else: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1: v = Bad(5): Case 1: v = Good(1)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S4H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case 0: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S5H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5)
    Case 0: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S6H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case Bad(5): v = Good(1): Case 1: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S7H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case Bad(5)
    v = Good(1)
    Case Else
    v = Good(2)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S9H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Bad(5)
    Case 1: v = Good(1)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S10H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case 5: v = Good(1): Case 6: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S11H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case Is < 9: v = Good(1): Case Else: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S12H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Bad(5): Case Else: v = Good(1): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S13H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Good(3): v = Bad(5): Case Else: v = Good(1): End Select: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S14H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1
    v = Bad(5): Case Else: v = Good(1)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S15H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1
    v = Bad(5): Case 1
    v = Good(1)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub S16H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case CStr(Bad(5)): Case "": v = Good(1): Case "0": v = Good(3): Case Else: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub L1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1: v = Good(i): Loop Until Bad(5) = 5: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub L3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While Few(5) = 5: i = i + 1: v = Good(i): Loop: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub L4H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While Few(5) = 5
    i = i + 1: v = Good(i)
    Loop: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub L5H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do Until Few(5) = 0: i = i + 1: v = Good(i): Loop: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: If i = 2 Then v = Bad(5)
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: With Err: v = Bad(5): End With: Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: Do: j = j + 1: v = Bad(5): Loop While j < 4: v = Good(j): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N4H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2
    For j = 1 To 2: v = Bad(5): Next
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N5H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2
    v = Bad(5): Next: Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N6H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2
    v = Bad(5)
    Next j, i
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N7H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: v = Good(i): For j = 1 To 2: v = Bad(5)
    Next: Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N8H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: v = Good(i): For j = 1 To 2: v = Bad(5): Next
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N9H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2
    v = Good(i): For j = 1 To 2: v = Bad(5): Next: Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N10H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: Select Case 1: Case 1: v = Bad(5): End Select: Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub N11H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: Select Case 1: Case 1: v = Good(1): End Select: v = Bad(5): Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub I1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then For i = 1 To 2: v = Bad(5): Next: v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub I2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then For i = 1 To 2: v = Bad(5): v = Good(1): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub I3H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    For i = 1 To 2: v = Bad(5): Next
    Else
    v = Good(1)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub I4H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    v = Bad(5): End If: v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub I5H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then With Err: v = Bad(5): End With: v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub I6H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then With Err: v = Bad(5): End With Else v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub D1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1
    v = Bad(5): Loop While i < 3
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub G1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    there: v = Bad(5): v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub C1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    v = Bad(5)
    Dim q As Long
    v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub X1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    v = Bad(5): Exit Sub: v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub EE1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For Each w In Few(5): v = Good(1): Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub EE2H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For Each w In Few(5)
    v = Good(1)
    Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub W1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    With Few(5): v = Good(1): End With: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Private Sub F1H()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To Few(5): v = Good(1): Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    If Len(t) > 200 Then Exit Sub
    Resume Next
End Sub

Function Handled() As String
    Call Begin_: OneThenH: Err.Clear: P "OneThen " & t
    Call Begin_: OneThen2H: Err.Clear: P "OneThen2 " & t
    Call Begin_: OneThen3H: Err.Clear: P "OneThen3 " & t
    Call Begin_: OneElseH: Err.Clear: P "OneElse " & t
    Call Begin_: OneAloneH: Err.Clear: P "OneAlone " & t
    Call Begin_: OneAlone2H: Err.Clear: P "OneAlone2 " & t
    Call Begin_: OneInnerH: Err.Clear: P "OneInner " & t
    Call Begin_: OneInner2H: Err.Clear: P "OneInner2 " & t
    Call Begin_: OneInner3H: Err.Clear: P "OneInner3 " & t
    Call Begin_: ForOneH: Err.Clear: P "ForOne " & t
    Call Begin_: ForOne2H: Err.Clear: P "ForOne2 " & t
    Call Begin_: ForOne3H: Err.Clear: P "ForOne3 " & t
    Call Begin_: ForOne4H: Err.Clear: P "ForOne4 " & t
    Call Begin_: ForOne5H: Err.Clear: P "ForOne5 " & t
    Call Begin_: ForOne6H: Err.Clear: P "ForOne6 " & t
    Call Begin_: ForOne7H: Err.Clear: P "ForOne7 " & t
    Call Begin_: ForTwoH: Err.Clear: P "ForTwo " & t
    Call Begin_: ForTwo2H: Err.Clear: P "ForTwo2 " & t
    Call Begin_: ForTwo3H: Err.Clear: P "ForTwo3 " & t
    Call Begin_: EachOneH: Err.Clear: P "EachOne " & t
    Call Begin_: EachOne2H: Err.Clear: P "EachOne2 " & t
    Call Begin_: DoOneH: Err.Clear: P "DoOne " & t
    Call Begin_: DoOne2H: Err.Clear: P "DoOne2 " & t
    Call Begin_: DoOne3H: Err.Clear: P "DoOne3 " & t
    Call Begin_: DoOne4H: Err.Clear: P "DoOne4 " & t
    Call Begin_: DoOne5H: Err.Clear: P "DoOne5 " & t
    Call Begin_: WhileOneH: Err.Clear: P "WhileOne " & t
    Call Begin_: WhileOne2H: Err.Clear: P "WhileOne2 " & t
    Call Begin_: WithOneH: Err.Clear: P "WithOne " & t
    Call Begin_: SelectOneH: Err.Clear: P "SelectOne " & t
    Call Begin_: SelectOne2H: Err.Clear: P "SelectOne2 " & t
    Call Begin_: SelectOne3H: Err.Clear: P "SelectOne3 " & t
    Call Begin_: SelectLastH: Err.Clear: P "SelectLast " & t
    Call Begin_: BlockThenH: Err.Clear: P "BlockThen " & t
    Call Begin_: BlockThen2H: Err.Clear: P "BlockThen2 " & t
    Call Begin_: BlockThen3H: Err.Clear: P "BlockThen3 " & t
    Call Begin_: BlockElseH: Err.Clear: P "BlockElse " & t
    Call Begin_: BlockEmptyH: Err.Clear: P "BlockEmpty " & t
    Call Begin_: BlockLoopH: Err.Clear: P "BlockLoop " & t
    Call Begin_: ThenExitH: Err.Clear: P "ThenExit " & t
    Call Begin_: ThenGoToH: Err.Clear: P "ThenGoTo " & t
    Call Begin_: CondOneH: Err.Clear: P "CondOne " & t
    Call Begin_: CondOne2H: Err.Clear: P "CondOne2 " & t
    Call Begin_: CondWhileH: Err.Clear: P "CondWhile " & t
    Call Begin_: CondUntilH: Err.Clear: P "CondUntil " & t
    Call Begin_: ForBadH: Err.Clear: P "ForBad " & t
    Call Begin_: ForBad2H: Err.Clear: P "ForBad2 " & t
    Call Begin_: SelBadH: Err.Clear: P "SelBad " & t
    Call Begin_: SubLineH: Err.Clear: P "SubLine " & t
    Call Begin_: LetLineH: Err.Clear: P "LetLine " & t
    Call Begin_: S1H: Err.Clear: P "S1 " & t
    Call Begin_: S2H: Err.Clear: P "S2 " & t
    Call Begin_: S3H: Err.Clear: P "S3 " & t
    Call Begin_: S4H: Err.Clear: P "S4 " & t
    Call Begin_: S5H: Err.Clear: P "S5 " & t
    Call Begin_: S6H: Err.Clear: P "S6 " & t
    Call Begin_: S7H: Err.Clear: P "S7 " & t
    Call Begin_: S9H: Err.Clear: P "S9 " & t
    Call Begin_: S10H: Err.Clear: P "S10 " & t
    Call Begin_: S11H: Err.Clear: P "S11 " & t
    Call Begin_: S12H: Err.Clear: P "S12 " & t
    Call Begin_: S13H: Err.Clear: P "S13 " & t
    Call Begin_: S14H: Err.Clear: P "S14 " & t
    Call Begin_: S15H: Err.Clear: P "S15 " & t
    Call Begin_: S16H: Err.Clear: P "S16 " & t
    Call Begin_: L1H: Err.Clear: P "L1 " & t
    Call Begin_: L3H: Err.Clear: P "L3 " & t
    Call Begin_: L4H: Err.Clear: P "L4 " & t
    Call Begin_: L5H: Err.Clear: P "L5 " & t
    Call Begin_: N1H: Err.Clear: P "N1 " & t
    Call Begin_: N2H: Err.Clear: P "N2 " & t
    Call Begin_: N3H: Err.Clear: P "N3 " & t
    Call Begin_: N4H: Err.Clear: P "N4 " & t
    Call Begin_: N5H: Err.Clear: P "N5 " & t
    Call Begin_: N6H: Err.Clear: P "N6 " & t
    Call Begin_: N7H: Err.Clear: P "N7 " & t
    Call Begin_: N8H: Err.Clear: P "N8 " & t
    Call Begin_: N9H: Err.Clear: P "N9 " & t
    Call Begin_: N10H: Err.Clear: P "N10 " & t
    Call Begin_: N11H: Err.Clear: P "N11 " & t
    Call Begin_: I1H: Err.Clear: P "I1 " & t
    Call Begin_: I2H: Err.Clear: P "I2 " & t
    Call Begin_: I3H: Err.Clear: P "I3 " & t
    Call Begin_: I4H: Err.Clear: P "I4 " & t
    Call Begin_: I5H: Err.Clear: P "I5 " & t
    Call Begin_: I6H: Err.Clear: P "I6 " & t
    Call Begin_: D1H: Err.Clear: P "D1 " & t
    Call Begin_: G1H: Err.Clear: P "G1 " & t
    Call Begin_: C1H: Err.Clear: P "C1 " & t
    Call Begin_: X1H: Err.Clear: P "X1 " & t
    Call Begin_: EE1H: Err.Clear: P "EE1 " & t
    Call Begin_: EE2H: Err.Clear: P "EE2 " & t
    Call Begin_: W1H: Err.Clear: P "W1 " & t
    Call Begin_: F1H: Err.Clear: P "F1 " & t
    Handled = Done()
End Function

Private Sub OneThenR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5) Else v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub OneThen2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5) Else v = Good(1): v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub OneThen3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5): v = Good(1): v = Bad(6) Else v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub OneElseR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If False Then v = Good(1) Else v = Bad(5): v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub OneAloneR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub OneAlone2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5): v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub OneInnerR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then If True Then v = Bad(5) Else v = Good(1) Else v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub OneInner2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then If True Then v = Bad(5) Else v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub OneInner3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Good(1): If True Then v = Bad(5)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForOneR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: v = Bad(5): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForOne2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: v = Bad(5): v = Good(i): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForOne3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: v = Good(i): v = Bad(5): Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForOne4R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: v = Bad(5)
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForOne5R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3
    v = Bad(5): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForOne6R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3
    v = Bad(5)
    Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForOne7R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: If i = 2 Then v = Bad(5) Else v = Good(i)
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForTwoR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next: Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForTwo2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next j, i
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForTwo3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2: v = Bad(5): Next: v = Good(i): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub EachOneR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For Each v In Array(1, 2, 3): w = Bad(5): Next
    w = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub EachOne2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For Each v In Array(1, 2, 3): w = Bad(5): w = Good(1): Next
    w = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub DoOneR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While i < 3: i = i + 1: v = Bad(5): Loop
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub DoOne2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1: v = Bad(5): Loop While i < 3
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub DoOne3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1: v = Bad(5): Loop Until i = 3: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub DoOne4R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While i < 3: i = i + 1: v = Bad(5): v = Good(1): Loop
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub DoOne5R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do
    i = i + 1: If i > 3 Then Exit Do
    v = Bad(5): Loop
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub WhileOneR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    While i < 3: i = i + 1: v = Bad(5): Wend
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub WhileOne2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    While i < 3: i = i + 1: v = Bad(5): v = Good(1): Wend: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub WithOneR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    With Err: v = Bad(5): End With: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub SelectOneR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Bad(5): Case 2: v = Good(1): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub SelectOne2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1: v = Bad(5)
    Case 2: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub SelectOne3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1
    v = Bad(5): v = Good(3)
    v = Bad(6)
    Case 2: v = Good(1)
    End Select: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub SelectLastR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 3
    Case 1: v = Good(1)
    Case Else: v = Bad(5)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub BlockThenR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    v = Bad(5)
    Else
    v = Good(1)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub BlockThen2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    v = Bad(5)
    ElseIf Good(3) = 3 Then
    v = Good(1)
    Else
    v = Good(2)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub BlockThen3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If False Then
    v = Good(1)
    ElseIf Good(3) = 3 Then
    v = Bad(5)
    Else
    v = Good(2)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub BlockElseR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    v = Bad(5)
    Else: v = Good(1)
    End If: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub BlockEmptyR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    If Bad(5) = 1 Then
    End If
    Else
    v = Good(1)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub BlockLoopR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2
    If i = 1 Then
    v = Bad(5)
    Else
    v = Good(i)
    End If
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ThenExitR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3
    If i = 2 Then v = Bad(5): Exit For
    Next
    v = Good(i)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ThenGoToR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then v = Bad(5): GoTo there Else v = Good(1)
    v = Good(2)
there:
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub CondOneR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If Bad(5) Then v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub CondOne2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If Bad(5) = 5 Then v = Good(1) Else v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub CondWhileR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While Bad(5) = 5: i = i + 1: If i = 3 Then Exit Do
    Loop
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub CondUntilR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1: If i = 4 Then Exit Do
    Loop Until Bad(5) = 5
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForBadR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To Bad(5): v = Good(i): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub ForBad2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To Bad(5)
    v = Good(i)
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub SelBadR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case 1: v = Good(1): Case Else: v = Good(2): End Select: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub SubLineR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Call Fails: v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub LetLineR()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    v = Bad(5): w = Bad(6): v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Bad(5): Case 1: v = Good(1): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case 0: v = Good(1): Case Else: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1: v = Bad(5): Case 1: v = Good(1)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S4R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case 0: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S5R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5)
    Case 0: v = Good(1)
    Case Else: v = Good(2)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S6R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case Bad(5): v = Good(1): Case 1: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S7R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case Bad(5)
    v = Good(1)
    Case Else
    v = Good(2)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S9R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Bad(5)
    Case 1: v = Good(1)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S10R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case 5: v = Good(1): Case 6: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S11R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case Bad(5): Case Is < 9: v = Good(1): Case Else: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S12R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Bad(5): Case Else: v = Good(1): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S13R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1: Case 1: v = Good(3): v = Bad(5): Case Else: v = Good(1): End Select: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S14R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1
    v = Bad(5): Case Else: v = Good(1)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S15R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case 1
    Case 1
    v = Bad(5): Case 1
    v = Good(1)
    End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub S16R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Select Case CStr(Bad(5)): Case "": v = Good(1): Case "0": v = Good(3): Case Else: v = Good(2): End Select
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub L1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1: v = Good(i): Loop Until Bad(5) = 5: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub L3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While Few(5) = 5: i = i + 1: v = Good(i): Loop: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub L4R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do While Few(5) = 5
    i = i + 1: v = Good(i)
    Loop: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub L5R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do Until Few(5) = 0: i = i + 1: v = Good(i): Loop: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: If i = 2 Then v = Bad(5)
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 3: With Err: v = Bad(5): End With: Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: Do: j = j + 1: v = Bad(5): Loop While j < 4: v = Good(j): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N4R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2
    For j = 1 To 2: v = Bad(5): Next
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N5R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2
    v = Bad(5): Next: Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N6R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: For j = 1 To 2
    v = Bad(5)
    Next j, i
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N7R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: v = Good(i): For j = 1 To 2: v = Bad(5)
    Next: Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N8R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: v = Good(i): For j = 1 To 2: v = Bad(5): Next
    Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N9R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2
    v = Good(i): For j = 1 To 2: v = Bad(5): Next: Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N10R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: Select Case 1: Case 1: v = Bad(5): End Select: Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub N11R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To 2: Select Case 1: Case 1: v = Good(1): End Select: v = Bad(5): Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub I1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then For i = 1 To 2: v = Bad(5): Next: v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub I2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then For i = 1 To 2: v = Bad(5): v = Good(1): Next
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub I3R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    For i = 1 To 2: v = Bad(5): Next
    Else
    v = Good(1)
    End If
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub I4R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then
    v = Bad(5): End If: v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub I5R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then With Err: v = Bad(5): End With: v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub I6R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    If True Then With Err: v = Bad(5): End With Else v = Good(2)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub D1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    Do: i = i + 1
    v = Bad(5): Loop While i < 3
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub G1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    there: v = Bad(5): v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub C1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    v = Bad(5)
    Dim q As Long
    v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub X1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    v = Bad(5): Exit Sub: v = Good(1)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub EE1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For Each w In Few(5): v = Good(1): Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub EE2R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For Each w In Few(5)
    v = Good(1)
    Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub W1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    With Few(5): v = Good(1): End With: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Private Sub F1R()
    Dim i As Long, j As Long, v As Variant, w As Variant
    On Error GoTo fault
    For i = 1 To Few(5): v = Good(1): Next: v = Good(8)
    v = Good(9)
    Exit Sub
fault:
    t = t & "! "
    r = r + 1
    If r > 12 Then Exit Sub
    If r = 1 Then Resume
    Resume Next
End Sub

Function Tried_Again() As String
    Call Begin_: OneThenR: Err.Clear: P "OneThen " & t
    Call Begin_: OneThen2R: Err.Clear: P "OneThen2 " & t
    Call Begin_: OneThen3R: Err.Clear: P "OneThen3 " & t
    Call Begin_: OneElseR: Err.Clear: P "OneElse " & t
    Call Begin_: OneAloneR: Err.Clear: P "OneAlone " & t
    Call Begin_: OneAlone2R: Err.Clear: P "OneAlone2 " & t
    Call Begin_: OneInnerR: Err.Clear: P "OneInner " & t
    Call Begin_: OneInner2R: Err.Clear: P "OneInner2 " & t
    Call Begin_: OneInner3R: Err.Clear: P "OneInner3 " & t
    Call Begin_: ForOneR: Err.Clear: P "ForOne " & t
    Call Begin_: ForOne2R: Err.Clear: P "ForOne2 " & t
    Call Begin_: ForOne3R: Err.Clear: P "ForOne3 " & t
    Call Begin_: ForOne4R: Err.Clear: P "ForOne4 " & t
    Call Begin_: ForOne5R: Err.Clear: P "ForOne5 " & t
    Call Begin_: ForOne6R: Err.Clear: P "ForOne6 " & t
    Call Begin_: ForOne7R: Err.Clear: P "ForOne7 " & t
    Call Begin_: ForTwoR: Err.Clear: P "ForTwo " & t
    Call Begin_: ForTwo2R: Err.Clear: P "ForTwo2 " & t
    Call Begin_: ForTwo3R: Err.Clear: P "ForTwo3 " & t
    Call Begin_: EachOneR: Err.Clear: P "EachOne " & t
    Call Begin_: EachOne2R: Err.Clear: P "EachOne2 " & t
    Call Begin_: DoOneR: Err.Clear: P "DoOne " & t
    Call Begin_: DoOne2R: Err.Clear: P "DoOne2 " & t
    Call Begin_: DoOne3R: Err.Clear: P "DoOne3 " & t
    Call Begin_: DoOne4R: Err.Clear: P "DoOne4 " & t
    Call Begin_: DoOne5R: Err.Clear: P "DoOne5 " & t
    Call Begin_: WhileOneR: Err.Clear: P "WhileOne " & t
    Call Begin_: WhileOne2R: Err.Clear: P "WhileOne2 " & t
    Call Begin_: WithOneR: Err.Clear: P "WithOne " & t
    Call Begin_: SelectOneR: Err.Clear: P "SelectOne " & t
    Call Begin_: SelectOne2R: Err.Clear: P "SelectOne2 " & t
    Call Begin_: SelectOne3R: Err.Clear: P "SelectOne3 " & t
    Call Begin_: SelectLastR: Err.Clear: P "SelectLast " & t
    Call Begin_: BlockThenR: Err.Clear: P "BlockThen " & t
    Call Begin_: BlockThen2R: Err.Clear: P "BlockThen2 " & t
    Call Begin_: BlockThen3R: Err.Clear: P "BlockThen3 " & t
    Call Begin_: BlockElseR: Err.Clear: P "BlockElse " & t
    Call Begin_: BlockEmptyR: Err.Clear: P "BlockEmpty " & t
    Call Begin_: BlockLoopR: Err.Clear: P "BlockLoop " & t
    Call Begin_: ThenExitR: Err.Clear: P "ThenExit " & t
    Call Begin_: ThenGoToR: Err.Clear: P "ThenGoTo " & t
    Call Begin_: CondOneR: Err.Clear: P "CondOne " & t
    Call Begin_: CondOne2R: Err.Clear: P "CondOne2 " & t
    Call Begin_: CondWhileR: Err.Clear: P "CondWhile " & t
    Call Begin_: CondUntilR: Err.Clear: P "CondUntil " & t
    Call Begin_: ForBadR: Err.Clear: P "ForBad " & t
    Call Begin_: ForBad2R: Err.Clear: P "ForBad2 " & t
    Call Begin_: SelBadR: Err.Clear: P "SelBad " & t
    Call Begin_: SubLineR: Err.Clear: P "SubLine " & t
    Call Begin_: LetLineR: Err.Clear: P "LetLine " & t
    Call Begin_: S1R: Err.Clear: P "S1 " & t
    Call Begin_: S2R: Err.Clear: P "S2 " & t
    Call Begin_: S3R: Err.Clear: P "S3 " & t
    Call Begin_: S4R: Err.Clear: P "S4 " & t
    Call Begin_: S5R: Err.Clear: P "S5 " & t
    Call Begin_: S6R: Err.Clear: P "S6 " & t
    Call Begin_: S7R: Err.Clear: P "S7 " & t
    Call Begin_: S9R: Err.Clear: P "S9 " & t
    Call Begin_: S10R: Err.Clear: P "S10 " & t
    Call Begin_: S11R: Err.Clear: P "S11 " & t
    Call Begin_: S12R: Err.Clear: P "S12 " & t
    Call Begin_: S13R: Err.Clear: P "S13 " & t
    Call Begin_: S14R: Err.Clear: P "S14 " & t
    Call Begin_: S15R: Err.Clear: P "S15 " & t
    Call Begin_: S16R: Err.Clear: P "S16 " & t
    Call Begin_: L1R: Err.Clear: P "L1 " & t
    Call Begin_: L3R: Err.Clear: P "L3 " & t
    Call Begin_: L4R: Err.Clear: P "L4 " & t
    Call Begin_: L5R: Err.Clear: P "L5 " & t
    Call Begin_: N1R: Err.Clear: P "N1 " & t
    Call Begin_: N2R: Err.Clear: P "N2 " & t
    Call Begin_: N3R: Err.Clear: P "N3 " & t
    Call Begin_: N4R: Err.Clear: P "N4 " & t
    Call Begin_: N5R: Err.Clear: P "N5 " & t
    Call Begin_: N6R: Err.Clear: P "N6 " & t
    Call Begin_: N7R: Err.Clear: P "N7 " & t
    Call Begin_: N8R: Err.Clear: P "N8 " & t
    Call Begin_: N9R: Err.Clear: P "N9 " & t
    Call Begin_: N10R: Err.Clear: P "N10 " & t
    Call Begin_: N11R: Err.Clear: P "N11 " & t
    Call Begin_: I1R: Err.Clear: P "I1 " & t
    Call Begin_: I2R: Err.Clear: P "I2 " & t
    Call Begin_: I3R: Err.Clear: P "I3 " & t
    Call Begin_: I4R: Err.Clear: P "I4 " & t
    Call Begin_: I5R: Err.Clear: P "I5 " & t
    Call Begin_: I6R: Err.Clear: P "I6 " & t
    Call Begin_: D1R: Err.Clear: P "D1 " & t
    Call Begin_: G1R: Err.Clear: P "G1 " & t
    Call Begin_: C1R: Err.Clear: P "C1 " & t
    Call Begin_: X1R: Err.Clear: P "X1 " & t
    Call Begin_: EE1R: Err.Clear: P "EE1 " & t
    Call Begin_: EE2R: Err.Clear: P "EE2 " & t
    Call Begin_: W1R: Err.Clear: P "W1 " & t
    Call Begin_: F1R: Err.Clear: P "F1 " & t
    Tried_Again = Done()
End Function

Private Sub Begin_()
    t = "": k = 0: r = 0
End Sub
