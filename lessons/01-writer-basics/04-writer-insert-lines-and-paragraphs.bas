' Lesson 04 (Easy): Insert Multiple Lines & New Paragraphs in Writer
' Steps: Open a blank Writer document -> Run this macro (F5)

Sub InsertLinesAndParagraphs()
    Dim oDoc As Object
    Dim oText As Object
    Dim oCursor As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    ' Chr(10) adds a new line / paragraph break after each sentence
    oText.insertString(oCursor, "Line 1: Welcome to NextSem VBA." & Chr(10), False)
    oText.insertString(oCursor, "Line 2: We are learning LibreOffice Writer Basic." & Chr(10), False)

    ' Use com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK for an explicit paragraph break
    oText.insertControlCharacter(oCursor, com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK, False)
    oText.insertString(oCursor, "Paragraph 2: Started after an explicit paragraph break!", False)

    MsgBox "Inserted multiple lines and paragraphs!", 64, "Lesson 04"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub WriteTwoParagraphs() below using Chr(10) and ControlCharacter.PARAGRAPH_BREAK.
