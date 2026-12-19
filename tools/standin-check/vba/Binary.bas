Attribute VB_Name = "Binary"
Option Explicit

' A module without Option Compare Text compares as it is, whoever calls it.
Public Function Same(ByVal a As String, ByVal b As String) As String
    Same = "binary " & (a = b) & " " & InStr(a, "B")
End Function
