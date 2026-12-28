' Lesson 04: Loops (For...Next & Do While) in LibreOffice Writer

Sub PrintMultiplicationTable()
    Dim oDoc As Object, oText As Object, oCursor As Object
    Dim n As Integer, i As Integer
    Dim lineText As String

    n = Val(InputBox("Enter a number for table:", "Table Generator", "5"))
    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    oText.insertString(oCursor, "--- Table of " & n & " ---" & Chr(10), False)
    For i = 1 To 10
        lineText = n & " x " & i & " = " & (n * i) & Chr(10)
        oText.insertString(oCursor, lineText, False)
    Next i
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub PrintTableOf5() below using a For loop from 1 to 10.
