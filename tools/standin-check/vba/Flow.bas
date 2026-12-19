Attribute VB_Name = "Flow"
Option Explicit

' GoTo in every direction, GoSub / Return and On ... GoTo.
Public Sub Jumps()
    Dim i As Long, n As Long, s As String
Again:
    n = n + 1
    If n < 3 Then GoTo Again
    Debug.Print "n=" & n
    For i = 1 To 6
        If i Mod 3 = 0 Then GoTo NextI
        s = s & i
NextI:
    Next i
    Debug.Print s
    s = ""
    For i = 1 To 5
        If i = 2 Then GoTo Skip
        Do
            n = n + 1
            If n > 7 Then Exit For
        Loop While n Mod 2 = 1
        s = s & "<" & i & ":" & n & ">"
Skip:
        s = s & "."
    Next i
    Debug.Print s & " i=" & i
    GoTo Inside
    If n > 100 Then
        Debug.Print "never"
Inside:
        Debug.Print "inside"
    Else
        Debug.Print "else"
    End If
    GoSub Hello
    n = 2
    GoSub Hello
    On n GoTo L1, L2, L3
    Debug.Print "none"
L1: Debug.Print "L1"
L2: Debug.Print "L2"
L3: Debug.Print "L3"
    n = 7
    On n GoSub Hello, Hello
    Debug.Print "after On GoSub"
    Exit Sub
Hello:
    Debug.Print "hello " & n
    Return
End Sub

' Loops and Select Case.
Public Sub Loops()
    Dim i As Long, k As Long, s As String, v As Variant
    For i = 10 To 1 Step -3
        s = s & i & ","
    Next
    Debug.Print s & " after=" & i
    s = ""
    For Each v In Array("a", 1, True, 2.5)
        s = s & TypeName(v) & ";"
    Next
    Debug.Print s
    i = 0
    Do Until i >= 3
        i = i + 1
    Loop
    Debug.Print "until " & i
    i = 0
    While i < 4
        i = i + 2
    Wend
    Debug.Print "wend " & i
    Select Case "b"
        Case "a", "b": Debug.Print "ab"
        Case Else: Debug.Print "else"
    End Select
    For k = 1 To 3
        Select Case k
            Case 1 To 2
                If k = 2 Then Exit For
                Debug.Print "k" & k
        End Select
    Next k
    Debug.Print "k=" & k
End Sub
