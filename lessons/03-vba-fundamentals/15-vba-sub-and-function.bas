' Lesson 05: Sub vs Function (ByVal vs ByRef)

Function SquareNumber(ByVal x As Double) As Double
    SquareNumber = x * x
End Function

Sub SwapValues(ByRef a As Integer, ByRef b As Integer)
    Dim temp As Integer
    temp = a
    a = b
    b = temp
End Sub

Sub TestProcedures()
    Dim num As Double
    Dim p As Integer, q As Integer

    num = 9
    p = 10: q = 25
    Call SwapValues(p, q)

    MsgBox "Square of 9 = " & SquareNumber(num) & Chr(10) & _
           "After Swap: p = " & p & ", q = " & q, 64, "Sub & Function"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub TestSquare() and Function SquareNum(n As Integer) As Integer below.
