' Lesson 04 (Easy): Insert Multiple Lines & New Paragraphs in Writer
' Steps: Open a blank Writer document -> Run this macro (F5)

Sub InsertLinesAndParagraphs()
    ' Tip: In VBA/Basic, always write As Type for every variable (otherwise earlier variables become Variant)
    Dim oDoc As Object, oText As Object, oCursor As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    ' 1. Move the cursor to the end of the document (False = move without selecting text)
    oCursor.gotoEnd(False)

    ' 2. Chr(10) = New Line (Enter) character. "&" joins the new line to the text.
    '    False = do not keep the inserted text selected.
    oText.insertString(oCursor, "Line 1: Welcome to NextSem VBA." & Chr(10), False)
    oText.insertString(oCursor, "Line 2: We are learning LibreOffice Writer Basic." & Chr(10), False)

    ' 3. insertControlCharacter(cursorPosition, controlChar, keepSelected)
    '    - com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK = starts a clean New Paragraph
    '    - False = do not keep anything selected after the break
    oText.insertControlCharacter(oCursor, com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK, False)
    oText.insertString(oCursor, "Paragraph 2: Started after an explicit paragraph break!", False)

    ' 4. MsgBox(Message, 64=InfoIcon, "PopupTitle")
    MsgBox "Inserted multiple lines and paragraphs!", 64, "Lesson 04"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub WriteTwoParagraphs() below using Chr(10) and ControlCharacter.PARAGRAPH_BREAK.
Sub WritetwoParagraphs()
Dim oDoc As Object , Otext As Object , oCusror As Object
oDoc = ThisComponent
otext = oDoc.Text
oCursor =otext.createtextCursor()

oCursor.gotoEnd(false)
oText.insertString(oCursor , "paragraph-1 line 1 started here " & Chr(10) , false)
otext.insertString(oCursor , "line 2 of paragraph  1 inserted " & Chr(10) , false)

oText.insertControlCharacter(oCursor , com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK , false)
oText.insertString(oCursor , "paragraph 2 line 1 inserted here after paragraph break " & Chr(10) , false)

MsgBox "Inserted two paragraphs with multiple lines!" , 64 , "practice lesson 4 completed"
End Sub
