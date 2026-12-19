VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Guard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' What a class with Class_Terminate says when it is made and when it ends.
Public Tag As String

Private Sub Class_Initialize()
    Debug.Print "init"
End Sub

Private Sub Class_Terminate()
    Debug.Print "terminate " & Tag
End Sub
