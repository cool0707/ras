'@@ module RAS_Test
' The test runtime of the test files that ras test runs as VBA in the copy of the workbook
' (spec 14.12.7). A test file's Main records its tests with Describe / Test / Hook; RAS_TestRun
' runs one of them (the hooks of the describes around it, then the test) and returns its result.
' expect(actual).not.toBe(x) is Match "toBe", True, actual, file, line, x. The messages are those
' of the JavaScript test runtime (test.js).
' Nothing raises an error out of a class here: the arrow functions of a test file record theirs
' with Trap (an error that leaves a class module unhandled stops there with the VBE's default
' "Break in Class Module", and Application.Run then fails with error 40040).
Option Explicit
Option Compare Binary

Private Const RAS_EXPECT_ERR As Long = vbObjectError + 7301

' The describes (kind 1, index 0 = the file) and tests (kind 2) in the order they were recorded.
Private ras_nKind() As Long
Private ras_nName() As String
Private ras_nParent() As Long
Private ras_nMode() As String
Private ras_nBody() As Object
Private ras_nArgs() As Variant
Private ras_nCount As Long
' The hooks: kind ("beforeAll" ...), describe, function.
Private ras_hKind() As String
Private ras_hSuite() As Long
Private ras_hFn() As Object
Private ras_hCount As Long
' The tests in the order the JavaScript side numbers them (depth first).
Private ras_suite As Long
Private ras_projectDir As String
Private ras_tempDir As String
' The first failure of the running test: kind, matcher, message, expected, actual, file, line,
' code, hook.
Private ras_failed As Boolean
Private ras_fKind As String
Private ras_fMatcher As String
Private ras_fMessage As String
Private ras_fExpected As String
Private ras_fActual As String
Private ras_fFile As String
Private ras_fLine As Long
Private ras_fCode As Long
Private ras_fHook As String
' While toThrow runs its function: the error the function's Trap caught (number 0: none).
Private ras_catching As Long
Private ras_thrownNumber As Long
Private ras_thrownDescription As String
' The matcher that is checking: actual, negated, file, line.
Private mActual As Variant
Private mNegated As Boolean
Private mFile As String
Private mLine As Long

Private Sub RAS_TReset()
    ras_nCount = 0
    ras_hCount = 0
    ReDim ras_nKind(0 To 15)
    ReDim ras_nName(0 To 15)
    ReDim ras_nParent(0 To 15)
    ReDim ras_nMode(0 To 15)
    ReDim ras_nBody(0 To 15)
    ReDim ras_nArgs(0 To 15)
    ReDim ras_hKind(0 To 15)
    ReDim ras_hSuite(0 To 15)
    ReDim ras_hFn(0 To 15)
    ras_suite = RAS_TAdd(1, "", -1, "", Nothing, Empty)
    ras_failed = False
    ras_catching = 0
End Sub

Private Function RAS_TAdd(ByVal kind As Long, ByVal name As String, ByVal parent As Long, ByVal mode As String, ByVal body As Object, ByVal args As Variant) As Long
    If ras_nCount > UBound(ras_nKind) Then
        ReDim Preserve ras_nKind(0 To ras_nCount * 2)
        ReDim Preserve ras_nName(0 To ras_nCount * 2)
        ReDim Preserve ras_nParent(0 To ras_nCount * 2)
        ReDim Preserve ras_nMode(0 To ras_nCount * 2)
        ReDim Preserve ras_nBody(0 To ras_nCount * 2)
        ReDim Preserve ras_nArgs(0 To ras_nCount * 2)
    End If
    ras_nKind(ras_nCount) = kind
    ras_nName(ras_nCount) = name
    ras_nParent(ras_nCount) = parent
    ras_nMode(ras_nCount) = mode
    Set ras_nBody(ras_nCount) = body
    ras_nArgs(ras_nCount) = args
    RAS_TAdd = ras_nCount
    ras_nCount = ras_nCount + 1
End Function

' describe(name, body) / describe.skip / describe.only
Public Sub Describe(ByVal name As String, ByVal body As Object, ByVal mode As String)
    Dim prev As Long
    prev = ras_suite
    ras_suite = RAS_TAdd(1, name, prev, mode, Nothing, Empty)
    If Not body Is Nothing Then body.Apply
    ras_suite = prev
End Sub

' describe.each(table)(name, body)
Public Sub DescribeEach(ByVal table As Variant, ByVal name As String, ByVal body As Object, ByVal mode As String)
    Dim rows As Variant
    Dim i As Long
    Dim prev As Long
    rows = RAS_TRows(table)
    For i = 0 To UBound(rows)
        prev = ras_suite
        ras_suite = RAS_TAdd(1, name, prev, mode, Nothing, Empty)
        RAS_TApply body, rows(i)
        ras_suite = prev
    Next
End Sub

' test(name, body) / test.skip / test.only / test.todo
Public Sub Test(ByVal name As String, ByVal body As Object, ByVal mode As String)
    RAS_TAdd 2, name, ras_suite, mode, body, Array()
End Sub

' test.each(table)(name, body)
Public Sub TestEach(ByVal table As Variant, ByVal name As String, ByVal body As Object, ByVal mode As String)
    Dim rows As Variant
    Dim i As Long
    rows = RAS_TRows(table)
    For i = 0 To UBound(rows)
        RAS_TAdd 2, name, ras_suite, mode, body, rows(i)
    Next
End Sub

' beforeAll / afterAll / beforeEach / afterEach
Public Sub Hook(ByVal kind As String, ByVal fn As Object)
    If ras_hCount > UBound(ras_hKind) Then
        ReDim Preserve ras_hKind(0 To ras_hCount * 2)
        ReDim Preserve ras_hSuite(0 To ras_hCount * 2)
        ReDim Preserve ras_hFn(0 To ras_hCount * 2)
    End If
    ras_hKind(ras_hCount) = kind
    ras_hSuite(ras_hCount) = ras_suite
    Set ras_hFn(ras_hCount) = fn
    ras_hCount = ras_hCount + 1
End Sub

Public Function TempDir() As String
    TempDir = ras_tempDir
End Function

Public Function ProjectDir() As String
    ProjectDir = ras_projectDir
End Function

' The rows of the table of an each: a two-dimensional array is one row a first index; in a
' one-dimensional array, an element that is an array is a row of its elements, any other a row
' of itself.
Private Function RAS_TRows(ByVal table As Variant) As Variant
    Dim out() As Variant
    Dim row() As Variant
    Dim i As Long
    Dim j As Long
    Dim n As Long
    If Not IsArray(table) Then
        RAS_TRows = Array()
        Exit Function
    End If
    If RAS_TDims(table) = 2 Then
        ReDim out(0 To UBound(table, 1) - LBound(table, 1))
        For i = LBound(table, 1) To UBound(table, 1)
            ReDim row(0 To UBound(table, 2) - LBound(table, 2))
            For j = LBound(table, 2) To UBound(table, 2)
                RAS_TSet row(j - LBound(table, 2)), table(i, j)
            Next
            out(i - LBound(table, 1)) = row
        Next
    Else
        If RAS_TCount(table) = 0 Then
            RAS_TRows = Array()
            Exit Function
        End If
        ReDim out(0 To UBound(table) - LBound(table))
        For i = LBound(table) To UBound(table)
            If IsArray(table(i)) Then
                n = UBound(table(i)) - LBound(table(i))
                ReDim row(0 To n)
                For j = 0 To n
                    RAS_TSet row(j), table(i)(LBound(table(i)) + j)
                Next
                out(i - LBound(table)) = row
            Else
                ReDim row(0 To 0)
                RAS_TSet row(0), table(i)
                out(i - LBound(table)) = row
            End If
        Next
    End If
    RAS_TRows = out
End Function

Private Sub RAS_TSet(ByRef target As Variant, ByVal v As Variant)
    If IsObject(v) Then
        Set target = v
    Else
        target = v
    End If
End Sub

' The number of elements of a one-dimensional array: 0 for an empty one, also an unallocated
' dynamic array (what an empty RAS array often is in VBA: it has no bounds).
Private Function RAS_TCount(ByVal v As Variant) As Long
    If RAS_TDims(v) <> 1 Then Exit Function
    If UBound(v) >= LBound(v) Then RAS_TCount = UBound(v) - LBound(v) + 1
End Function

Private Function RAS_TDims(ByVal v As Variant) As Long
    Dim n As Long
    Dim b As Long
    On Error GoTo Done
    Do
        b = UBound(v, n + 1)
        n = n + 1
    Loop
Done:
    RAS_TDims = n
End Function

' Calls fn.Apply with the elements of args.
Private Sub RAS_TApply(ByVal fn As Object, ByVal args As Variant)
    Dim n As Long
    If IsArray(args) Then n = UBound(args) - LBound(args) + 1
    Select Case n
    Case 0: fn.Apply
    Case 1: fn.Apply args(0)
    Case 2: fn.Apply args(0), args(1)
    Case 3: fn.Apply args(0), args(1), args(2)
    Case 4: fn.Apply args(0), args(1), args(2), args(3)
    Case 5: fn.Apply args(0), args(1), args(2), args(3), args(4)
    Case 6: fn.Apply args(0), args(1), args(2), args(3), args(4), args(5)
    Case 7: fn.Apply args(0), args(1), args(2), args(3), args(4), args(5), args(6)
    Case 8: fn.Apply args(0), args(1), args(2), args(3), args(4), args(5), args(6), args(7)
    Case Else: Err.Raise 450, "RAS_Test", "{{each の行の値が多すぎます（8 個まで）@@a row of each has too many values (up to 8)}}"
    End Select
End Sub

' Calls fn with args, recording an error that ends it. True when it ended normally.
Private Function RAS_TCall(ByVal fn As Object, ByVal args As Variant, ByVal hook As String) As Boolean
    Dim before As Boolean
    before = ras_failed
    On Error GoTo Failed
    RAS_TApply fn, args
    ' (The function's Trap recorded an error that ended it.)
    RAS_TCall = before Or Not ras_failed
    If Not RAS_TCall And Len(ras_fHook) = 0 Then ras_fHook = hook
    Exit Function
Failed:
    RAS_TError Err.Number, Err.Description, hook, "", 0
End Function

' An error that ended a test or a hook (a failed matcher has recorded itself already).
Private Sub RAS_TError(ByVal number As Long, ByVal description As String, ByVal hook As String, ByVal file As String, ByVal line As Long)
    Dim e As Object
    If ras_failed Then
        If Len(ras_fHook) = 0 Then ras_fHook = hook
        Exit Sub
    End If
    ras_failed = True
    ras_fKind = "error"
    ras_fCode = number
    ras_fMessage = description
    ras_fHook = hook
    ras_fFile = file
    ras_fLine = line
    ' Where in the .ras files, when a function with error handling saw it.
    On Error Resume Next
    Set e = RAS_CaughtError()
    If Not e Is Nothing Then
        If e.code = number And e.rasLine > 0 Then
            ras_fFile = e.rasFile
            ras_fLine = e.rasLine
        End If
    End If
End Sub

' A failed matcher (RAS_Expect): the first failure of the test is kept, whatever the program
' catches afterwards; raises an error that ends the test.
Public Sub Fail(ByVal matcher As String, ByVal message As String, ByVal expected As String, ByVal actual As String, ByVal file As String, ByVal line As Long)
    If Not ras_failed Then
        ras_failed = True
        ras_fKind = "expect"
        ras_fMatcher = matcher
        ras_fMessage = message
        ras_fExpected = expected
        ras_fActual = actual
        ras_fFile = file
        ras_fLine = line
        ras_fCode = 0
        ras_fHook = ""
    End If
    Err.Raise RAS_EXPECT_ERR, "RAS_Test", message
End Sub

' An error that ended an arrow function of the test file (its RAS_TestTrap): the test fails with
' it, unless toThrow is running the function (it then is what toThrow looks at). A failed
' matcher has recorded itself already.
Public Sub Trap(ByVal number As Long, ByVal description As String, ByVal erlLine As Long, ByVal file As String)
    If number = RAS_EXPECT_ERR Then Exit Sub
    If ras_catching > 0 Then
        If ras_thrownNumber = 0 Then
            ras_thrownNumber = number
            ras_thrownDescription = description
        End If
        Exit Sub
    End If
    RAS_TError number, description, "", file, erlLine
End Sub

' Runs the hooks of kind of describe suite; False when one ended with an error.
Private Function RAS_THooks(ByVal kind As String, ByVal suite As Long, ByVal reverse As Boolean) As Boolean
    Dim i As Long
    RAS_THooks = True
    If reverse Then
        For i = ras_hCount - 1 To 0 Step -1
            If ras_hSuite(i) = suite And ras_hKind(i) = kind Then
                If Not RAS_TCall(ras_hFn(i), Array(), kind) Then RAS_THooks = False: Exit Function
            End If
        Next
    Else
        For i = 0 To ras_hCount - 1
            If ras_hSuite(i) = suite And ras_hKind(i) = kind Then
                If Not RAS_TCall(ras_hFn(i), Array(), kind) Then RAS_THooks = False: Exit Function
            End If
        Next
    End If
End Function

' Runs test number ordinal (0-based, depth first as the JavaScript side numbers them) of the test
' file whose Main is mainProc, in a workbook just opened: records the tests (Main), runs the
' beforeAll and beforeEach hooks of the describes around it from the outermost, the test, the
' afterEach and afterAll hooks from the innermost. count: the number of tests the JavaScript
' side recorded. Returns Array(status, kind, hook, message, file, line, matcher, expected,
' actual, code): status "passed" or "failed", kind "expect" or "error". startDir: when not "",
' the open workbooks are copied there (as "<n>-<name>") after the beforeAll hooks, if the test
' has any: what the test started from (spec 14.12.8).
Public Function RAS_TestRun(ByVal mainProc As String, ByVal ordinal As Long, ByVal count As Long, ByVal projDir As String, ByVal tmpDir As String, ByVal startDir As String) As Variant
    Dim e As Variant
    Dim chain() As Long
    Dim depth As Long
    Dim t As Long
    Dim n As Long
    Dim i As Long
    Dim s As Long
    Dim ran As Boolean
    RAS_TReset
    ras_projectDir = projDir
    ras_tempDir = tmpDir
    ' Errors come back here, not as dialogs nobody answers (spec 12.4.1).
    RAS_ErrorDialogs False
    e = RAS_LastError()
    On Error Resume Next
    Application.Run "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & mainProc
    If Err.Number <> 0 Then
        RAS_TError Err.Number, Err.Description, "", "", 0
        On Error GoTo 0
        RAS_TestRun = RAS_TResult()
        Exit Function
    End If
    On Error GoTo 0
    e = RAS_LastError()
    If Not IsEmpty(e) Then
        ras_failed = True
        ras_fKind = "error"
        ras_fCode = e(0)
        ras_fMessage = e(1)
        ras_fFile = e(3)
        ras_fLine = e(4)
        RAS_TestRun = RAS_TResult()
        Exit Function
    End If
    ' The test: the ordinal-th test node.
    t = -1
    For i = 0 To ras_nCount - 1
        If ras_nKind(i) = 2 Then
            If n = ordinal Then t = i
            n = n + 1
        End If
    Next
    If t < 0 Or n <> count Then
        ras_failed = True
        ras_fKind = "error"
        ras_fCode = 5
        ras_fMessage = "{{VBA で記録したテストの数（@@the number of tests recorded in VBA (}}" & n & "{{）が、JavaScript で記録した数（@@) differs from the number recorded in JavaScript (}}" & count & "{{）と違います。テストの数が、実行するたびに変わらないようにしてください@@). Keep the number of tests the same from run to run}}"
        RAS_TestRun = RAS_TResult()
        Exit Function
    End If
    ' The describes around it, from the outermost.
    ReDim chain(0 To ras_nCount)
    s = ras_nParent(t)
    Do While s >= 0
        chain(depth) = s
        depth = depth + 1
        s = ras_nParent(s)
    Loop
    ran = True
    For i = depth - 1 To 0 Step -1
        If Not RAS_THooks("beforeAll", chain(i), False) Then ran = False: Exit For
    Next
    If ran And startDir <> "" And RAS_THasBeforeAll(chain, depth) Then RAS_TSaveStart startDir
    If ran Then
        For i = depth - 1 To 0 Step -1
            If Not RAS_THooks("beforeEach", chain(i), False) Then ran = False: Exit For
        Next
    End If
    If ran Then RAS_TCall ras_nBody(t), ras_nArgs(t), ""
    For i = 0 To depth - 1
        RAS_THooks "afterEach", chain(i), True
    Next
    For i = 0 To depth - 1
        RAS_THooks "afterAll", chain(i), False
    Next
    RAS_TestRun = RAS_TResult()
End Function

' Whether one of the describes chain(0 To depth - 1) has a beforeAll hook.
Private Function RAS_THasBeforeAll(chain() As Long, ByVal depth As Long) As Boolean
    Dim i As Long
    Dim j As Long
    For i = 0 To ras_hCount - 1
        If ras_hKind(i) = "beforeAll" Then
            For j = 0 To depth - 1
                If ras_hSuite(i) = chain(j) Then RAS_THasBeforeAll = True: Exit Function
            Next
        End If
    Next
End Function

' Copies the open workbooks into dir as "<n>-<name>". A copy that fails is left out.
Private Sub RAS_TSaveStart(ByVal dir As String)
    Dim i As Long
    On Error Resume Next
    For i = 1 To Workbooks.Count
        Workbooks(i).SaveCopyAs dir & "\" & i & "-" & Workbooks(i).Name
    Next
    On Error GoTo 0
End Sub

Private Function RAS_TResult() As Variant
    If ras_failed Then
        RAS_TResult = Array("failed", ras_fKind, ras_fHook, ras_fMessage, ras_fFile, ras_fLine, ras_fMatcher, ras_fExpected, ras_fActual, ras_fCode)
    Else
        RAS_TResult = Array("passed", "", "", "", "", 0&, "", "", "", 0&)
    End If
End Function

' ------------------------------------------------------------------ values

' A value as the failure of a matcher shows it.
Public Function Show(ByVal v As Variant) As String
    Dim parts() As String
    Dim i As Long
    Dim j As Long
    Dim k As Variant
    Dim s As String
    If IsObject(v) Then
        If v Is Nothing Then
            Show = "Nothing"
        ElseIf TypeName(v) = "Dictionary" Then
            s = ""
            For Each k In v.Keys
                If Len(s) > 0 Then s = s & ", "
                s = s & Show(k) & " => " & Show(v.Item(k))
            Next
            Show = "Map {" & s & "}"
        ElseIf TypeName(v) = "Range" Then
            Show = "Range " & v.Address(False, False)
        Else
            Show = TypeName(v)
        End If
        Exit Function
    End If
    If IsArray(v) Then
        If RAS_TDims(v) = 2 Then
            ReDim parts(0 To UBound(v, 1) - LBound(v, 1))
            For i = LBound(v, 1) To UBound(v, 1)
                s = ""
                For j = LBound(v, 2) To UBound(v, 2)
                    If j > LBound(v, 2) Then s = s & ", "
                    s = s & Show(v(i, j))
                Next
                parts(i - LBound(v, 1)) = "[" & s & "]"
            Next
            Show = "[" & Join(parts, ", ") & "]"
        ElseIf RAS_TDims(v) = 1 Then
            If RAS_TCount(v) = 0 Then
                Show = "[]"
                Exit Function
            End If
            ReDim parts(0 To UBound(v) - LBound(v))
            For i = LBound(v) To UBound(v)
                parts(i - LBound(v)) = Show(v(i))
            Next
            Show = "[" & Join(parts, ", ") & "]"
        Else
            Show = "[]"
        End If
        Exit Function
    End If
    Select Case VarType(v)
    Case vbEmpty, vbNull
        Show = "Empty"
    Case vbString
        s = Replace(v, "\", "\\")
        s = Replace(s, """", "\""")
        s = Replace(s, vbCr, "\r")
        s = Replace(s, vbLf, "\n")
        s = Replace(s, vbTab, "\t")
        Show = """" & s & """"
    Case vbBoolean
        If v Then Show = "true" Else Show = "false"
    Case vbDate
        Show = "#" & Format$(v, "yyyy/mm/dd hh:nn:ss") & "#"
    Case vbError
        Select Case CLng(v)
        Case 2000&: Show = "#NULL!"
        Case 2007&: Show = "#DIV/0!"
        Case 2015&: Show = "#VALUE!"
        Case 2023&: Show = "#REF!"
        Case 2029&: Show = "#NAME?"
        Case 2036&: Show = "#NUM!"
        Case 2042&: Show = "#N/A"
        Case Else: Show = "#ERR" & CLng(v)
        End Select
    Case Else
        Show = RAS_NumStr(v)
    End Select
End Function

' RAS's == (spec 2.5): numbers by value, text with case, objects the same object.
Public Function Same(ByVal a As Variant, ByVal b As Variant) As Boolean
    On Error GoTo NotSame
    If IsObject(a) Or IsObject(b) Then
        If IsObject(a) And IsObject(b) Then Same = (a Is b)
        Exit Function
    End If
    If IsArray(a) Or IsArray(b) Then Exit Function
    If IsEmpty(a) Or IsNull(a) Or IsEmpty(b) Or IsNull(b) Then
        Same = (IsEmpty(a) Or IsNull(a)) And (IsEmpty(b) Or IsNull(b))
        Exit Function
    End If
    If IsError(a) Or IsError(b) Then
        If IsError(a) And IsError(b) Then Same = (CLng(a) = CLng(b))
        Exit Function
    End If
    If (VarType(a) = vbString) <> (VarType(b) = vbString) Then Exit Function
    If (VarType(a) = vbBoolean) <> (VarType(b) = vbBoolean) Then Exit Function
    Same = (a = b)
NotSame:
End Function

' toEqual: arrays element by element, maps key by key, anything else as Same.
Public Function DeepEqual(ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim i As Long
    Dim j As Long
    Dim k As Variant
    If IsArray(a) Or IsArray(b) Then
        If Not (IsArray(a) And IsArray(b)) Then Exit Function
        If RAS_TDims(a) <= 1 And RAS_TDims(b) <= 1 Then
            If RAS_TCount(a) = 0 And RAS_TCount(b) = 0 Then
                DeepEqual = True
                Exit Function
            End If
        End If
        If RAS_TDims(a) <> RAS_TDims(b) Then Exit Function
        If RAS_TDims(a) = 2 Then
            If UBound(a, 1) - LBound(a, 1) <> UBound(b, 1) - LBound(b, 1) Then Exit Function
            If UBound(a, 2) - LBound(a, 2) <> UBound(b, 2) - LBound(b, 2) Then Exit Function
            For i = 0 To UBound(a, 1) - LBound(a, 1)
                For j = 0 To UBound(a, 2) - LBound(a, 2)
                    If Not DeepEqual(a(LBound(a, 1) + i, LBound(a, 2) + j), b(LBound(b, 1) + i, LBound(b, 2) + j)) Then Exit Function
                Next
            Next
        ElseIf RAS_TDims(a) = 1 Then
            If RAS_TCount(a) <> RAS_TCount(b) Then Exit Function
            For i = 0 To RAS_TCount(a) - 1
                If Not DeepEqual(a(LBound(a) + i), b(LBound(b) + i)) Then Exit Function
            Next
        End If
        DeepEqual = True
        Exit Function
    End If
    If IsObject(a) And IsObject(b) Then
        If Not a Is Nothing And Not b Is Nothing Then
            If TypeName(a) = "Dictionary" And TypeName(b) = "Dictionary" Then
                If a.Count <> b.Count Then Exit Function
                For Each k In a.Keys
                    If Not b.Exists(k) Then Exit Function
                    If Not DeepEqual(a.Item(k), b.Item(k)) Then Exit Function
                Next
                DeepEqual = True
                Exit Function
            End If
        End If
    End If
    DeepEqual = Same(a, b)
End Function

' The first place two arrays differ, as text; "" when they do not (or are no arrays).
Public Function Difference(ByVal a As Variant, ByVal b As Variant, ByVal at As String) As String
    Dim i As Long
    Dim d As String
    Dim what As String
    If IsArray(a) And IsArray(b) Then
        If RAS_TDims(a) <= 1 And RAS_TDims(b) <= 1 Then
            what = at
            If Len(what) = 0 Then what = "{{配列@@the array}}"
            If RAS_TCount(a) <> RAS_TCount(b) Then
                Difference = "{{@@length of }}" & what & "{{ の長さ: 期待値 @@: expected }}" & RAS_TCount(b) & "{{、実際の値 @@, actual }}" & RAS_TCount(a)
                Exit Function
            End If
            For i = 0 To RAS_TCount(a) - 1
                d = Difference(a(LBound(a) + i), b(LBound(b) + i), at & "[" & i & "]")
                If Len(d) > 0 Then
                    Difference = d
                    Exit Function
                End If
            Next
            Exit Function
        End If
    End If
    If DeepEqual(a, b) Then Exit Function
    If Len(at) > 0 Then Difference = at & "{{: 期待値 @@: expected }}" & Show(b) & "{{、実際の値 @@, actual }}" & Show(a)
End Function

' Whether a value counts as true (toBeTruthy).
Public Function Truthy(ByVal v As Variant) As Boolean
    If IsObject(v) Then
        Truthy = Not v Is Nothing
        Exit Function
    End If
    If IsArray(v) Then
        Truthy = True
        Exit Function
    End If
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then Exit Function
    On Error GoTo NotBool
    Truthy = CBool(v)
    Exit Function
NotBool:
    ' Text that is no number: as the JavaScript side reads it.
    Truthy = (VarType(v) = vbString And Len(v) > 0)
End Function

' a compared with b: -1, 0, 1; 2 when they cannot be compared.
Public Function CompareValues(ByVal a As Variant, ByVal b As Variant) As Long
    On Error GoTo Cannot
    If IsObject(a) Or IsObject(b) Or IsArray(a) Or IsArray(b) Then GoTo Cannot
    If IsEmpty(a) Or IsNull(a) Or IsEmpty(b) Or IsNull(b) Or IsError(a) Or IsError(b) Then GoTo Cannot
    If (VarType(a) = vbString) <> (VarType(b) = vbString) Then GoTo Cannot
    If a < b Then
        CompareValues = -1
    ElseIf a > b Then
        CompareValues = 1
    Else
        CompareValues = 0
    End If
    Exit Function
Cannot:
    CompareValues = 2
End Function

' ------------------------------------------------------------------ matchers

' expect(actual)[.not].matcher(a1, a2): matcher "toBe" ..., negated for .not (spec 14.12.6).
Public Sub Match(ByVal matcher As String, ByVal negated As Boolean, ByVal actual As Variant, ByVal file As String, ByVal line As Long, Optional ByVal a1 As Variant, Optional ByVal a2 As Variant)
    If IsObject(actual) Then
        Set mActual = actual
    Else
        mActual = actual
    End If
    mNegated = negated
    mFile = file
    mLine = line
    Select Case matcher
    Case "toBe": Check "toBe", Same(mActual, a1), Show(a1), True, ""
    Case "toEqual": Check "toEqual", DeepEqual(mActual, a1), Show(a1), True, Difference(mActual, a1, "")
    Case "toBeCloseTo": CloseTo a1, a2
    Case "toBeGreaterThan": Order "toBeGreaterThan", a1, ">"
    Case "toBeGreaterThanOrEqual": Order "toBeGreaterThanOrEqual", a1, ">="
    Case "toBeLessThan": Order "toBeLessThan", a1, "<"
    Case "toBeLessThanOrEqual": Order "toBeLessThanOrEqual", a1, "<="
    Case "toBeTruthy": Check "toBeTruthy", Truthy(mActual), "", False, ""
    Case "toBeFalsy": Check "toBeFalsy", Not Truthy(mActual), "", False, ""
    Case "toBeEmpty": Check "toBeEmpty", RAS_TIsEmpty(mActual, False), "", False, ""
    Case "toBeNothing": Check "toBeNothing", RAS_TIsEmpty(mActual, True), "", False, ""
    Case "toContain": Contain a1
    Case "toHaveLength": HaveLength a1
    Case "toMatch": MatchPattern a1
    Case "toThrow": Throws a1
    Case Else: Err.Raise 438, "RAS_Test", matcher
    End Select
End Sub

Private Function RAS_TIsEmpty(ByVal v As Variant, ByVal orNothing As Boolean) As Boolean
    If IsObject(v) Then
        If orNothing Then RAS_TIsEmpty = v Is Nothing
    ElseIf Not IsArray(v) Then
        RAS_TIsEmpty = IsEmpty(v) Or IsNull(v)
    End If
End Function

Private Sub Check(ByVal matcher As String, ByVal pass As Boolean, ByVal expected As String, ByVal hasExpected As Boolean, ByVal detail As String)
    Dim text As String
    Dim shownExpected As String
    Dim name As String
    If pass <> mNegated Then Exit Sub
    name = matcher
    If mNegated Then name = "not." & matcher
    If hasExpected Then
        shownExpected = expected
        If mNegated Then shownExpected = "not " & expected
        text = "{{期待値 @@expected }}" & shownExpected & "{{、実際の値 @@, actual }}" & Show(mActual)
    Else
        text = "expect(" & Show(mActual) & ")." & name & "{{() が成り立ちません@@() does not hold}}"
    End If
    If Len(detail) > 0 And Not mNegated Then text = text & vbLf & detail
    Fail name, text, shownExpected, Show(mActual), mFile, mLine
End Sub

Private Sub CloseTo(ByVal expected As Variant, ByVal digits As Variant)
    Dim d As Long
    Dim ok As Boolean
    d = 2
    If Not IsMissing(digits) Then
        If Not IsEmpty(digits) Then d = CLng(digits)
    End If
    If Not IsObject(mActual) And Not IsArray(mActual) Then
        If VarType(mActual) <> vbString And IsNumeric(mActual) Then ok = Abs(CDbl(mActual) - CDbl(expected)) < (10 ^ -d) / 2
    End If
    Check "toBeCloseTo", ok, Show(expected) & "{{（小数第 @@ (to }}" & d & "{{ 位まで）@@ decimal places)}}", True, ""
End Sub

Private Sub Order(ByVal matcher As String, ByVal expected As Variant, ByVal op As String)
    Dim c As Long
    Dim ok As Boolean
    c = CompareValues(mActual, expected)
    If c <> 2 Then
        Select Case op
        Case ">": ok = (c > 0)
        Case ">=": ok = (c >= 0)
        Case "<": ok = (c < 0)
        Case "<=": ok = (c <= 0)
        End Select
    End If
    Check matcher, ok, op & " " & Show(expected), True, ""
End Sub

Private Sub Contain(ByVal item As Variant)
    Dim ok As Boolean
    Dim i As Long
    If IsArray(mActual) Then
        For i = 0 To RAS_TCount(mActual) - 1
            If DeepEqual(mActual(LBound(mActual) + i), item) Then ok = True: Exit For
        Next
    ElseIf Not IsObject(mActual) Then
        If VarType(mActual) = vbString Then ok = InStr(1, mActual, CStr(item), vbBinaryCompare) > 0
    End If
    Check "toContain", ok, Show(item) & "{{ を含む@@}}", True, ""
End Sub

Private Sub HaveLength(ByVal n As Variant)
    Dim length As Variant
    Dim shown As String
    If IsObject(mActual) Then
        If Not mActual Is Nothing Then
            If TypeName(mActual) = "Dictionary" Then length = mActual.Count
        End If
    ElseIf IsArray(mActual) Then
        length = RAS_TCount(mActual)
    ElseIf VarType(mActual) = vbString Then
        length = Len(mActual)
    End If
    If IsEmpty(length) Then shown = "undefined" Else shown = CStr(length)
    Check "toHaveLength", Not IsEmpty(length) And length = n, "{{長さ @@length }}" & n & "{{（実際の長さ @@ (actual length }}" & shown & "{{）@@)}}", True, ""
End Sub

Private Sub MatchPattern(ByVal pattern As Variant)
    Dim re As Object
    Dim ok As Boolean
    If Not IsObject(mActual) And Not IsArray(mActual) Then
        If VarType(mActual) = vbString Then
            Set re = CreateObject("VBScript.RegExp")
            re.Pattern = CStr(pattern)
            ok = re.Test(mActual)
        End If
    End If
    Check "toMatch", ok, "{{/@@matching /}}" & pattern & "{{/ に一致@@/}}", True, ""
End Sub

Private Sub Throws(ByVal expected As Variant)
    Dim thrown As Boolean
    Dim code As Long
    Dim description As String
    Dim ok As Boolean
    Dim want As String
    Dim got As String
    Dim none As String
    If Not IsObject(mActual) Then Err.Raise 5, "RAS_Test", "{{`toThrow` は `expect(() => ...)` のように、引数なしのラムダに対して使います@@Use `toThrow` on a lambda without parameters, as in `expect(() => ...)`}}"
    ' The function records an error with Trap (an arrow function of the test file) or raises it.
    ras_catching = ras_catching + 1
    ras_thrownNumber = 0
    ras_thrownDescription = ""
    On Error Resume Next
    mActual.Apply
    If Err.Number <> 0 And ras_thrownNumber = 0 Then
        ras_thrownNumber = Err.Number
        ras_thrownDescription = Err.Description
    End If
    On Error GoTo 0
    ras_catching = ras_catching - 1
    code = ras_thrownNumber
    description = ras_thrownDescription
    ' A matcher that failed inside goes on failing the test.
    If code = RAS_EXPECT_ERR Then Err.Raise code, "RAS_Test", description
    thrown = (code <> 0)
    ok = thrown
    want = "{{エラー@@an error}}"
    If Not IsMissing(expected) Then
        If VarType(expected) = vbString Then
            ok = ok And InStr(1, description, expected, vbBinaryCompare) > 0
            want = "{{説明に @@an error whose description contains }}" & Show(expected) & "{{ を含むエラー@@}}"
        ElseIf IsNumeric(expected) Then
            ok = ok And code = CLng(expected)
            want = "{{エラー @@error }}" & expected
        End If
    End If
    If ok = mNegated Then
        If thrown Then
            got = "{{エラー @@error }}" & code & ": " & description
        Else
            got = "{{エラーは起きませんでした@@no error was raised}}"
        End If
        none = "{{エラーなし@@no error}}"
        If mNegated Then
            Fail "not.toThrow", "{{期待値 @@expected }}" & none & "{{、実際は @@, actual: }}" & got, none, got, mFile, mLine
        Else
            Fail "toThrow", "{{期待値 @@expected }}" & want & "{{、実際は @@, actual: }}" & got, want, got, mFile, mLine
        End If
    End If
End Sub
