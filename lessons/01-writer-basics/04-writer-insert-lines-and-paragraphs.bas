' Lesson 04 (Easy): Insert Multiple Lines & New Paragraphs in Writer
' Steps: Open a blank Writer document -> Run this macro (F5)

Sub InsertLinesAndParagraphs()
    ' Tip: VBA/Basic mein har variable ke saath As Type likhna zaroori hai (sirf end mein likhne se pehle variables Variant ban jate hain)
    Dim oDoc As Object, oText As Object, oCursor As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    ' 1. Cursor ko end par le jao (False = bina select kiye move karo)
    oCursor.gotoEnd(False)

    ' 2. Chr(10) = New Line (Enter) character. "&" se text ke peeche new line judti hai.
    '    False = insert karne ke baad text ko select mat rakho.
    oText.insertString(oCursor, "Line 1: Welcome to NextSem VBA." & Chr(10), False)
    oText.insertString(oCursor, "Line 2: We are learning LibreOffice Writer Basic." & Chr(10), False)

    ' 3. insertControlCharacter(Kahan, KaunsaControlChar, SelectRakhnaHaiYaNahi)
    '    - com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK = ek pakka Naya Paragraph start karta hai
    '    - False = break ke baad select mat rakho
    oText.insertControlCharacter(oCursor, com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK, False)
    oText.insertString(oCursor, "Paragraph 2: Started after an explicit paragraph break!", False)

    ' 4. MsgBox(Message, 64=InfoIcon, "PopupTitle")
    MsgBox "Inserted multiple lines and paragraphs!", 64, "Lesson 04"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub WriteTwoParagraphs() below using Chr(10) and ControlCharacter.PARAGRAPH_BREAK.
