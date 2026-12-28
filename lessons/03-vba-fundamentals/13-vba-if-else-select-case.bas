' Lesson 03: Conditional Statements (If...ElseIf & Select Case)

Sub CalculateGrade()
    Dim marks As Integer
    Dim grade As String

    marks = Val(InputBox("Enter Marks (0-100):", "Grade Calculator", "78"))

    If marks >= 75 Then
        grade = "Distinction (A+)"
    ElseIf marks >= 60 Then
        grade = "First Division (A)"
    ElseIf marks >= 40 Then
        grade = "Pass (B)"
    Else
        grade = "Needs Improvement (F)"
    End If

    Select Case marks \ 10
        Case 10, 9, 8
            MsgBox "Excellent! " & grade, 64, "Result"
        Case 7, 6
            MsgBox "Good Job! " & grade, 64, "Result"
        Case Else
            MsgBox "Result: " & grade, 48, "Result"
    End Select
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub GradeChecker() below using If/Else or Select Case to print Grade A/B/C.
