Attribute VB_Name = "OfficeParts"
Option Explicit

' What macros use from Office and MSForms: text in a DataObject, the
' forms loaded (UserForms) and a shortcut menu made and taken away (CommandBars).
Public Sub Parts()
    Dim d As Object, back As Object, bar As Object, btn As Object
    Set d = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    ' (Not through the clipboard: Windows can refuse it to Excel run from outside, -2147221040.)
    Set back = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    Debug.Print "text " & back.GetFormat(1)
    d.SetText "copied text"
    Debug.Print d.GetText & " " & d.GetFormat(1)
    Debug.Print "forms " & VBA.UserForms.Count
    On Error Resume Next
    Application.CommandBars("RasCheckPopup").Delete
    On Error GoTo 0
    Set bar = Application.CommandBars.Add(Name:="RasCheckPopup", Position:=msoBarPopup, Temporary:=True)
    Set btn = bar.Controls.Add(Type:=msoControlButton)
    btn.Caption = "Copy"
    btn.OnAction = "OfficeParts.Parts"
    Debug.Print bar.Name & " " & bar.Controls.Count & " " & bar.Controls(1).Caption & " " & msoBarPopup & " " & msoControlButton
    bar.Delete
    On Error Resume Next
    Set bar = Application.CommandBars("RasCheckPopup")
    Debug.Print "after delete " & Err.Number
End Sub
