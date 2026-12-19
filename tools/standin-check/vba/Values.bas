Attribute VB_Name = "Values"
Option Explicit
Option Base 1

Private Totals(3) As Long

' Arrays (Option Base 1), strings, dates and numbers.
Public Sub Values()
    Dim a() As Variant, b(2) As String, s As String, t As String, d As Date
    Totals(3) = 7
    Debug.Print LBound(Totals) & " " & UBound(Totals) & " " & Totals(3)
    Debug.Print LBound(b) & " " & UBound(b)
    a = Array(1, 2)
    Debug.Print LBound(a) & " " & UBound(a)
    ReDim a(2 To 4)
    a(4) = "x"
    ReDim Preserve a(2 To 5)
    Debug.Print LBound(a) & " " & UBound(a) & " " & a(4)
    s = Join(Split("a,b,c", ","), "-")
    Debug.Print s
    t = "abcdef"
    LSet t = "xy"
    Debug.Print "[" & t & "]"
    RSet t = "z"
    Debug.Print "[" & t & "]"
    d = #3/5/2024 1:30:00 PM#
    Debug.Print Year(d) & "-" & Month(d) & "-" & Day(d) & " " & Hour(d)
    Debug.Print Format(#12/31/1999#, "yyyy-mm-dd")
    Debug.Print 7 \ 2 & " " & -7 Mod 3 & " " & Round(2.5) & " " & CInt(3.5)
    Debug.Print IIf(Len("ab") = 2, "two", "other")
    Debug.Print TypeName(1.5) & " " & TypeName("s") & " " & TypeName(Totals(1))
    Debug.Print InStr(1, "Hello", "l") & " " & Mid("Hello", 2, 3) & " " & UCase("ab")
    Debug.Print Val("12abc") + 1
End Sub
