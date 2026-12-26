' Lesson 07: LibreOffice Writer Formatting Automation (Bold, Font Size, Color)

Sub InsertFormattedHeading()
    Dim oDoc As Object
    Dim oText As Object
    Dim oCursor As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    oCursor.CharWeight = 150 ' Bold
    oCursor.CharHeight = 18
    oCursor.CharColor = RGB(119, 25, 170) ' NextSem Purple
    oText.insertString(oCursor, "BCA-2023 Practical Assignment" & Chr(10), False)

    oCursor.CharWeight = 100 ' Normal
    oCursor.CharHeight = 12
    oCursor.CharColor = RGB(20, 20, 20)
    oText.insertString(oCursor, "Submitted using LibreOffice Writer Basic Macro." & Chr(10), False)
End Sub
