Attribute VB_Name = "Errors"
Option Explicit

Private Function SafeDiv(ByVal a As Double, ByVal b As Double) As Double
    On Error GoTo Failed
    SafeDiv = a / b
Done:
    Debug.Print "cleanup " & a
    Exit Function
Failed:
    Debug.Print "error " & Err.Number
    SafeDiv = -1
    Resume Done
End Function

' On Error GoTo, Resume, Resume Next, Resume <label>, On Error Resume Next, Err.
Public Sub Handlers()
    Dim x As Double, k As Long, tries As Long
    Debug.Print SafeDiv(6, 3)
    Debug.Print SafeDiv(1, 0)
    Debug.Print "after the call " & Err.Number
    On Error Resume Next
    x = 1 / k
    Debug.Print "skipped " & Err.Number
    Err.Clear
    Debug.Print "cleared " & Err.Number
    x = CLng("abc")
    Debug.Print "mismatch " & Err.Number
    On Error GoTo 0
    Debug.Print "after GoTo 0 " & Err.Number
    On Error GoTo Failed
    x = 1 / k
    Debug.Print "after Resume Next"
    k = 2
    x = 8 / (k - 2 + tries)
    Debug.Print "x=" & x
    Err.Raise vbObjectError + 7, "Mine", "custom failure"
    Debug.Print "after Raise"
    Exit Sub
Failed:
    Debug.Print "handler " & Err.Number
    If k = 0 Then
        Resume Next
    ElseIf tries = 0 Then
        tries = 4
        Resume
    ElseIf Err.Number = vbObjectError + 7 Then
        Debug.Print Err.Source & ": " & Err.Description
        Resume Next
    End If
End Sub

Private Sub Inner()
    Dim a(1 To 2) As Long
    a(3) = 1
End Sub

Private Sub Middle()
    Inner
    Debug.Print "not reached"
End Sub

' An error goes up to the caller's handler; one raised in a handler goes on to the caller.
Public Sub Propagation()
    On Error GoTo Caught
    Middle
    Exit Sub
Caught:
    Debug.Print "caught " & Err.Number
    On Error GoTo 0
    Err.Raise 5
End Sub
