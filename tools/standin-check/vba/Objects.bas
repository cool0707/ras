Attribute VB_Name = "Objects"
Option Explicit

' Dictionary (with `!`), Collection, TypeOf ... Is, the cells of a sheet.
Public Sub Objects()
    Dim d As Object, c As Collection, o As Object, k As Variant
    Set d = CreateObject("Scripting.Dictionary")
    d("one") = 1
    d.Add "two", 2
    Debug.Print d!one + d!two & " " & d.Count
    Set c = New Collection
    c.Add "a": c.Add "b", "kb"
    Debug.Print c(1) & c("kb") & c.Count
    Set o = ThisWorkbook.Worksheets(1)
    If TypeOf o Is Worksheet Then Debug.Print "sheet " & o.Name
    If Not TypeOf o Is Range Then Debug.Print "not a range"
    For Each k In d.Keys
        Debug.Print k & "=" & d(k)
    Next
End Sub

Public Sub Cells()
    Dim ws As Worksheet, r As Long, total As Double, c As Range
    Set ws = ThisWorkbook.Worksheets("Sheet1")
    With ws
        For r = 1 To 4
            .Cells(r, 1).Value = "K" & (r Mod 2)
            .Cells(r, 2).Value = r * 1.5
        Next r
        .Range("C1").Formula = "=SUM(B1:B4)"
    End With
    For Each c In ws.Range("B1:B4")
        If c.Value > 3 Then GoTo NextC
        total = total + c.Value
NextC:
    Next c
    Debug.Print "total " & total & " sum " & ws.Range("C1").Value
    ws.Range("D1:D2").Value = "x"
    ws.Range("A1").Offset(5, 1).Value = ws.Cells(1, 1).Value & "!"
End Sub
