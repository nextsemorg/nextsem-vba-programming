' Lesson 03 (Easy): Insert Text at Start or End (Without Erasing Old Text)
' Steps: Type a few words in Writer -> Run this macro (F5)

Sub InsertAtStartAndEnd()
    ' [D] Dim - Prepare empty variable boxes on one line
    Dim oDoc As Object, oText As Object, oCursor As Object

    ' [T] ThisComponent - Grab the active Writer document
    oDoc = ThisComponent

    ' [C] Cursor - Pick up your invisible writing pen
    oText = oDoc.Text
    oCursor = oText.createTextCursor()

    ' [A] Action - Move to Start (False = move without selecting), insert header, move to End, insert footer
    oCursor.gotoStart(False)
    oText.insertString(oCursor, "=== START OF DOCUMENT ===" & Chr(10), False)

    oCursor.gotoEnd(False)
    oText.insertString(oCursor, Chr(10) & "=== END OF DOCUMENT ===", False)

    MsgBox "Added text at start and end without erasing existing text!", 64, "Lesson 03"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub AddHeaderFooterNote() below using createTextCursor(), gotoStart(False), gotoEnd(False) & insertString().
Sub AddHeaderFooterNote()
    ' [D] Dim
    Dim oDoc As Object, oText As Object, oCursor As Object

    ' [T] ThisComponent
    oDoc = ThisComponent

    ' [C] Cursor
    oText = oDoc.Text
    oCursor = oText.createTextCursor()

    ' [A] Action
    oCursor.gotoStart(False)
    oText.insertString(oCursor, "=== this is my header note ===" & Chr(10), False)

    oCursor.gotoEnd(False)
    oText.insertString(oCursor, Chr(10) & "=== this is end of my footer note ===", False)

    MsgBox "Added header and footer note without erasing existing text!", 64, "Practice Lesson 03"
End Sub





