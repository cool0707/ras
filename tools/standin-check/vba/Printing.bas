Attribute VB_Name = "Printing"
Option Explicit

' How Debug.Print writes its items: the spaces around numbers, `;`, the columns of `,`,
' Spc and Tab, and values of each type.
Public Sub Items()
    Dim i As Integer, l As Long, d As Double, c As Currency, v As Variant, s As String
    i = 5: l = -12: d = 0.5: c = 1.25
    Debug.Print i
    Debug.Print l
    Debug.Print d
    Debug.Print -d
    Debug.Print c
    Debug.Print 1E+20
    Debug.Print 1 / 3
    Debug.Print i; l; d
    Debug.Print "a"; i; "b"
    Debug.Print "a" & i & "b"
    Debug.Print True; False
    Debug.Print Null
    Debug.Print v; "|"
    s = "7"
    Debug.Print s; "|"
    v = 7
    Debug.Print v; "|"
    v = CVErr(2042)
    Debug.Print v
    Debug.Print DateSerial(2024, 3, 5)
    Debug.Print
    Debug.Print "end"
End Sub

' Columns: `,` goes to the next column of 14 characters, Spc(n) writes n spaces, Tab(n)
' goes to the column n (the next line when the line is past it), Tab to the next column.
Public Sub Columns()
    Debug.Print "a", "b", "c"
    Debug.Print 1, 2, -3
    Debug.Print "abcdefghijklm", "x"
    Debug.Print "abcdefghijklmn", "x"
    Debug.Print , "second"
    Debug.Print "a"; Spc(3); "b"
    Debug.Print "a"; Tab(6); "b"
    Debug.Print "abcdefgh"; Tab(4); "b"
    Debug.Print "a"; Tab; "b"
    Debug.Print ChrW(&H3042) & ChrW(&H3044), "x"
    Debug.Print "a", "b",
    Debug.Print "c"
    Debug.Print "a";
    Debug.Print "b"; 1;
    Debug.Print "c"
End Sub
