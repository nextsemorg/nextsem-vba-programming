' Lesson 07 (Easy-Medium): Format Text in Writer (Bold, Font Size & Color)
' Steps: Open a blank Writer document -> Run this macro (F5)

Sub FormatWriterText()
    Dim oDoc As Object
    Dim oText As Object
    Dim oCursor As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    ' Set Bold (150), Font Size (18pt), and NextSem Purple color
    oCursor.CharWeight = 150
    oCursor.CharHeight = 18
    oCursor.CharColor = RGB(119, 25, 170)
    oText.insertString(oCursor, "BCA-2023 Practical Assignment" & Chr(10), False)

    ' Reset back to Normal (100), 12pt, Dark Gray
    oCursor.CharWeight = 100
    oCursor.CharHeight = 12
    oCursor.CharColor = RGB(30, 30, 30)
    oText.insertString(oCursor, "Formatted automatically with LibreOffice Basic." & Chr(10), False)

    MsgBox "Formatted heading and body text inserted!", 64, "Lesson 07"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub StyleHeadingBlue() below setting CharWeight=150, CharHeight=18, CharColor=RGB(0,102,204).
