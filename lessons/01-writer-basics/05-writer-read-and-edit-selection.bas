' Lesson 05 (Easy): Read & Edit Only the Selected Text in Writer
' Steps: Type a sentence in Writer -> Highlight one word -> Run this macro (F5)

Sub ReadAndEditSelection()
    Dim oDoc As Object
    ' ViewCursor represents what the user's mouse/keyboard currently selected on screen
    Dim oViewCursor As Object
    Dim selectedText As String

    oDoc = ThisComponent
    oViewCursor = oDoc.CurrentController.getViewCursor()

    ' Read the highlighted text
    selectedText = oViewCursor.getString()

    If selectedText = "" Then
        ' Nothing was selected: insert text right at the blinking cursor
        oViewCursor.setString("[Inserted Here] ")
        MsgBox "No text was selected, so text was inserted at the cursor.", 64, "Lesson 05"
    Else
        ' Replace only the selected word with uppercase inside brackets
        oViewCursor.setString("[" & UCase(selectedText) & "]")
        MsgBox "Updated selected text: " & selectedText, 64, "Lesson 05"
    End If
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub ShoutSelectedText() below using getViewCursor() to convert selected text to UCase().
