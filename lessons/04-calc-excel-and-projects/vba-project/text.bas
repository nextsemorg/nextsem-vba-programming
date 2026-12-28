Sub Name()
    MsgBox "Hello, World!"
End Sub


Sub Add()
    Dim n As Integer
    n = InputBox("Enter a number:")
    MsgBox "Added Number is" & n+1  
End Sub




Sub CharacterCertification()
Dim Student, Grade As String
Dim Marks As Integer

Student = InputBox("Enter your Name:")
Marks = InputBox("Enter your Marks:")
if Marks >= 90 Then
    Grade = "A"
ElseIf Marks >= 80 Then
    Grade = "B" 
ElseIf Marks >= 70 Then
    Grade = "C"
ElseIf Marks >= 60 Then
    Grade = "D"
ElseIf Marks >= 50 Then
    Grade = "E"
    Else 
    Grade = " Fail"
    End If
MsgBox "Student Name is: " & Student & " Marks are: " & Marks & " Grade is: " & Grade
 End Sub 




    Sub CheckResult()
    Dim marks As Integer
    marks = InputBox("Enter your Marks:")
    If marks >= 50 Then

    MsgBox "PASS! Good job."
    Eles 
    MsgBox " Fail! Try Again." 
    End If
    End Sub  

