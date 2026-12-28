' Lesson 06: Arrays & String Functions (Split, Join, UCase, Trim, Len)

Sub ArrayAndStringsDemo()
    Dim rawNames As String
    Dim students() As String
    Dim i As Integer
    Dim report As String

    rawNames = "  aashish, manisha, murari, priya  "
    students = Split(Trim(rawNames), ",")

    report = "Total Students: " & (UBound(students) + 1) & Chr(10)
    For i = 0 To UBound(students)
        report = report & (i + 1) & ". " & UCase(Trim(students(i))) & _
                 " (Len: " & Len(Trim(students(i))) & ")" & Chr(10)
    Next i

    MsgBox report, 64, "Arrays & Strings"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub GreetStudents() below looping over an Array of 3 names with UCase().
