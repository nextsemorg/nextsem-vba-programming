' Lesson 02: Variables, Data Types & InputBox

Sub StudentDetails()
    Dim studentName As String
    Dim rollNo As Integer
    Dim percentage As Double
    Dim isPassed As Boolean

    studentName = InputBox("Enter Student Name:", "BCA-2023 Entry", "Aashish")
    rollNo = Val(InputBox("Enter Roll Number:", "BCA-2023 Entry", "101"))
    percentage = 84.5
    isPassed = (percentage >= 40)

    MsgBox "Name: " & studentName & Chr(10) & _
           "Roll No: " & rollNo & Chr(10) & _
           "Percentage: " & percentage & "%" & Chr(10) & _
           "Passed: " & isPassed, 64, "Student Result"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub MyProfileBox() below using InputBox for name/marks and MsgBox to show result.
