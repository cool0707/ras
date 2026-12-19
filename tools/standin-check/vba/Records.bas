Attribute VB_Name = "Records"
Option Explicit

' A Type with arrays of fixed size: their bounds, their elements, and a copy of its own.
Private Type Row3
    vals(1 To 3) As Long
    grid(2, 1 To 2) As String
    tag As String
End Type

Public Sub Fixed()
    Dim r As Row3, copied As Row3, i As Long
    For i = 1 To 3
        r.vals(i) = i * 10
    Next i
    r.grid(2, 1) = "x"
    r.tag = "t"
    copied = r
    copied.vals(2) = 99
    Debug.Print LBound(r.vals) & " " & UBound(r.vals) & " " & r.vals(2) & " " & copied.vals(2)
    Debug.Print UBound(r.grid, 1) & " " & LBound(r.grid, 2) & " [" & r.grid(2, 1) & "][" & r.grid(0, 2) & "] " & copied.tag
End Sub
