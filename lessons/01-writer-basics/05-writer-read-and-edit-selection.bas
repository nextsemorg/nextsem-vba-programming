' Lesson 05 (Easy): Read & Edit Only the Selected Text in Writer
' Steps: Type a sentence in Writer -> Highlight one word -> Run this macro (F5)

Sub ReadAndEditSelection()
    ' [D] Dim - Prepare empty variable boxes on one line
    Dim oDoc As Object, oViewCursor As Object, selectedText As String

    ' [T] ThisComponent - Grab the active Writer document
    oDoc = ThisComponent

    ' [C] Cursor - Grab the user's visible cursor / highlighted selection on screen
    oViewCursor = oDoc.CurrentController.getViewCursor()

    ' [A] Action - Read selected text, convert to UPPERCASE if selected, or insert text at cursor, then show MsgBox
    selectedText = oViewCursor.getString()
    If selectedText = "" Then
        oViewCursor.setString("[Inserted Here] ")
        MsgBox "No text was selected, so text was inserted at the cursor.", 64, "Lesson 05"
    Else
        oViewCursor.setString("[" & UCase(selectedText) & "]")
        MsgBox "Updated selected text: " & selectedText, 64, "Lesson 05"
    End If
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub ShoutSelectedText() below using getViewCursor() to convert selected text to UCase().
Sub ShoutSelectedText()
    ' [D] Dim
    Dim oDoc As Object, oViewCursor As Object, selectedText As String

    ' [T] ThisComponent
    oDoc = ThisComponent

    ' [C] Cursor
    oViewCursor = oDoc.CurrentController.getViewCursor()

    ' [A] Action
    selectedText = oViewCursor.getString()
    If selectedText = "" Then
        oViewCursor.setString("Nothing was selected to shout!")
    Else
        oViewCursor.setString("[" & UCase(selectedText) & "]")
        MsgBox "Shouted selected text: " & selectedText, 64, "lesson 05 completed"
    End If
End Sub
