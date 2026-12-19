Attribute VB_Name = "Compare"
Option Explicit
Option Compare Text

' Option Compare Text: what compares strings without case (and width) in the module.
Public Sub Texts()
    Debug.Print ("abc" = "ABC") & " " & ("a" < "B") & " " & ("b" > "A") & " " & ("abc" <> "ABC")
    Debug.Print InStr("xABc", "b") & " " & InStr(1, "xABc", "b") & " " & InStr(1, "xABc", "b", vbBinaryCompare)
    Debug.Print InStrRev("xAbB", "b") & " " & StrComp("abc", "ABC") & " " & StrComp("abc", "ABC", vbBinaryCompare)
    Debug.Print ("ABC" Like "a*") & " " & ("ABC" Like "[a-c]BC")
    Debug.Print Replace("aAbB", "a", "x") & " " & UBound(Split("1a2A3", "a")) & " " & UBound(Filter(Array("Ab", "ab", "cd"), "AB"))
    Select Case "Yes"
        Case "YES": Debug.Print "select text"
        Case Else: Debug.Print "select binary"
    End Select
    Debug.Print (ChrW(&HFF41) = "a") & " " & (ChrW(&H30A2) = ChrW(&HFF71)) & " " & (ChrW(&H3042) = ChrW(&H30A2))
    Debug.Print Others()
End Sub

Private Function Others() As String
    Others = Binary.Same("abc", "ABC")
End Function
