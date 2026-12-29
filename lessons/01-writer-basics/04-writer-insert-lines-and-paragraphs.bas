' Lesson 04 (Easy): Insert Multiple Lines & New Paragraphs in Writer
' Steps: Open a blank Writer document -> Run this macro (F5)

Sub InsertLinesAndParagraphs()
    ' [D] Dim - Prepare empty variable boxes on one line (write As Type for every variable)
    Dim oDoc As Object, oText As Object, oCursor As Object

    ' [T] ThisComponent - Grab the active Writer document
    oDoc = ThisComponent

    ' [C] Cursor - Pick up your invisible writing pen
    oText = oDoc.Text
    oCursor = oText.createTextCursor()

    ' [A] Action - Move to End (False = no selection), insert lines with Chr(10), add PARAGRAPH_BREAK, show MsgBox
    oCursor.gotoEnd(False)
    oText.insertString(oCursor, "Line 1: Welcome to NextSem VBA." & Chr(10), False)
    oText.insertString(oCursor, "Line 2: We are learning LibreOffice Writer Basic." & Chr(10), False)
    oText.insertControlCharacter(oCursor, com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK, False)
    oText.insertString(oCursor, "Paragraph 2: Started after an explicit paragraph break!", False)

    MsgBox "Inserted multiple lines and paragraphs!", 64, "Lesson 04"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub WriteTwoParagraphs() below using Chr(10) and ControlCharacter.PARAGRAPH_BREAK.
Sub WriteTwoParagraphs()
    ' [D] Dim
    Dim oDoc As Object, oText As Object, oCursor As Object

    ' [T] ThisComponent
    oDoc = ThisComponent

    ' [C] Cursor
    oText = oDoc.Text
    oCursor = oText.createTextCursor()

    ' [A] Action
    oCursor.gotoEnd(False)
    oText.insertString(oCursor, "paragraph-1 line 1 started here " & Chr(10), False)
    oText.insertString(oCursor, "line 2 of paragraph 1 inserted " & Chr(10), False)

    oText.insertControlCharacter(oCursor, com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK, False)
    oText.insertString(oCursor, "paragraph 2 line 1 inserted here after paragraph break " & Chr(10), False)

    MsgBox "Inserted two paragraphs with multiple lines!", 64, "practice lesson 4 completed"
End Sub
