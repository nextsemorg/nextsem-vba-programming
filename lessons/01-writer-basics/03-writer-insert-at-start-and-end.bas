' Lesson 03 (Easy): Insert Text at Start or End (Without Erasing Old Text)
' Steps: Type a few words in Writer -> Run this macro (F5)

Sub InsertAtStartAndEnd()
    Dim oDoc As Object, oText As Object, oCursor As Object

    ' 1. Connect to the document and its main text area
    oDoc = ThisComponent
    oText = oDoc.Text

    ' 2. Create an invisible cursor so we can place text without erasing old text
    oCursor = oText.createTextCursor()

    ' 3. Move cursor to the very TOP (Start)
    '    False = sirf cursor move karo, text select/highlight mat karo (True = Shift+Home ki tarah select karega)
    oCursor.gotoStart(False)

    '    insertString(KahanDalnaHai, KyaDalnaHai, SelectRakhnaHaiYaNahi)
    '    - oCursor = cursor ki jagah par daalo
    '    - & Chr(10) = text ke baad ek New Line (Enter) jodo
    '    - False = insert karne ke baad text ko selected mat rakho
    oText.insertString(oCursor, "=== START OF DOCUMENT ===" & Chr(10), False)

    ' 4. Move cursor to the very BOTTOM (End) (False = bina select kiye move) and insert footer
    oCursor.gotoEnd(False)
    oText.insertString(oCursor, Chr(10) & "=== END OF DOCUMENT ===", False)

    MsgBox "Added text at start and end without erasing existing text!", 64, "Lesson 03"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub AddHeaderFooterNote() below using createTextCursor(), gotoStart(False), gotoEnd(False) & insertString().
Sub AddheaderFooterNote()
Dim oDoc As Object, oText As Object, oCursor As Object
 
 oDoc = thisComponent
 oText = oDoc.Text
 oCursor = oText.createTextCursor()

 oCursor.gotoStart(false)
 oText.insertString(oCursor , "=== this is my header note ===" & Chr(10) , false)

 oCursor.gotoEnd(false)
 oText.insertString(oCursor , Chr(10) & "=== this is end of my footer note ===" , false)

 MsgBox "Added header and footer note without erasing existing text!" , 64, lesson3

 End Sub





