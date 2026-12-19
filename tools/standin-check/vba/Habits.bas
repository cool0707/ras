Attribute VB_Name = "Habits"
Option Explicit

' What real workbooks write: a date compared with a number, a procedure with a description,
' a function of another module called as a statement through its module, an array that a
' procedure replaces (ByRef), a variable named like the result of a function, and
' Optional ByRef arguments, given and left out.
Public Sub Seen()
Attribute Seen.VB_Description = "Runs the habits of real workbooks."
    Dim d As Date, flags() As Boolean, n As Long
    If d = 0 Then Debug.Print "no date"
    d = DateSerial(2024, 3, 5)
    If d > 0 And d < 50000 Then Debug.Print "a date"
    Habits.Counted
    n = Flagged(flags)
    Debug.Print n & " " & UBound(flags) & " " & flags(2)
    Debug.Print Twice(4) & " " & Spelled()
    Dim got As Long, note As String
    Debug.Print Found("a") & " " & Found("b", got, note) & " " & got & " " & note
End Sub

Public Function Counted() As Boolean
    Debug.Print "counted"
    Counted = True
End Function

Private Function Flagged(ByRef rowsOut() As Boolean) As Long
    ReDim rowsOut(1 To 3)
    rowsOut(2) = True
    Flagged = 3
End Function

Private Function Found(ByVal key As String, Optional ByRef count As Long = 5, Optional ByRef note As String) As Boolean
    count = count + 1
    note = "n" & count
    Found = (key = "b")
End Function

Private Function Twice(ByVal x As Long) As Long
    Twice = x * 2
End Function

Private Function Spelled() As String
    Dim Result As String
    Result = "kept"
    Spelled = Result
End Function
