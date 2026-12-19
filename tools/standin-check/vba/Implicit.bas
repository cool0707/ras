Attribute VB_Name = "Implicit"

' A module without Option Explicit: a name nothing declares is a variable of the procedure,
' Empty at first (`Case Unset` meets an Empty value), whatever another procedure did to
' a variable of the same name.
Public Sub Undeclared()
    total = 0
    For i = 1 To 3
        total = total + i
    Next i
    Debug.Print "total " & total
    Select Case Empty
        Case 1: Debug.Print "one"
        Case Unset: Debug.Print "unset " & IsEmpty(Unset)
    End Select
    Other
    Debug.Print "after " & total
End Sub

Private Sub Other()
    Debug.Print "other " & IsEmpty(total)
    total = 99
End Sub
