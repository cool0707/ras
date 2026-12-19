Attribute VB_Name = "Lifetimes"
Option Explicit

' When Class_Terminate runs: at the end of the procedure of a local, when another object
' or Nothing takes its place, at End With of With New, when an error leaves the procedure.
Public Sub Lives()
    Debug.Print "start"
    Scoped
    Debug.Print "after scoped"
    Dim g As Guard
    Set g = New Guard
    g.Tag = "a"
    Set g = New Guard
    g.Tag = "b"
    Set g = Nothing
    Debug.Print "after nothing"
    With New Guard
        .Tag = "w"
    End With
    Debug.Print "after with"
    Failing
    Debug.Print "end"
End Sub

Private Sub Scoped()
    Dim g As New Guard
    g.Tag = "s"
    Debug.Print "in scoped"
End Sub

Private Sub Failing()
    On Error GoTo Handler
    Inner
    Exit Sub
Handler:
    Debug.Print "handled " & Err.Number
End Sub

Private Sub Inner()
    Dim g As Guard
    Set g = New Guard
    g.Tag = "e"
    Err.Raise 5
End Sub
