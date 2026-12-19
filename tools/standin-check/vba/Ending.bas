Attribute VB_Name = "Ending"
Option Explicit

Private Count As Long

' End ends the whole program: no handler takes it, nothing after it runs.
Public Sub Ends()
    Count = Count + 1
    Debug.Print "count " & Count
    On Error GoTo Handler
    Inner
    Debug.Print "not reached"
    Exit Sub
Handler:
    Debug.Print "handler " & Err.Number
End Sub

Private Sub Inner()
    On Error Resume Next
    Debug.Print "inner"
    If Count > 0 Then End
    Debug.Print "not reached either"
End Sub
