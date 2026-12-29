' Lesson 05 (Easy): Read & Edit Only the Selected Text in Writer
' Steps: Type a sentence in Writer -> Highlight one word -> Run this macro (F5)

Sub ReadAndEditSelection()
    ' Tip: Declare all variables on a single line with As Type for each one
    Dim oDoc As Object, oViewCursor As Object, selectedText As String

    ' 1. Connect to the active Writer document
    oDoc = ThisComponent

    ' 2. CurrentController = visible Writer window; getViewCursor() = text currently selected by the user
    oViewCursor = oDoc.CurrentController.getViewCursor()

    ' 3. getString() = read the highlighted/selected text into selectedText
    selectedText = oViewCursor.getString()

    If selectedText = "" Then
        ' If nothing is selected (""), insert "[Inserted Here] " at the blinking cursor
        oViewCursor.setString("[Inserted Here] ")
        MsgBox "No text was selected, so text was inserted at the cursor.", 64, "Lesson 05"
    Else
        ' UCase(text) = converts all letters to CAPITAL LETTERS (UPPERCASE)
        ' setString(...) = replaces only the selected text (the rest of the document stays safe!)
        oViewCursor.setString("[" & UCase(selectedText) & "]")
        MsgBox "Updated selected text: " & selectedText, 64, "Lesson 05"
    End If
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub ShoutSelectedText() below using getViewCursor() to convert selected text to UCase().
Sub ShoutSelectedText()
Dim oDoc As Object , oViewCursor As Object , selectedText As String

oDoc = thisComponent
oViewCursor = oDoc.CurrentController.getViewCursor()

selectedText = oViewCursor.getString()

if selectedText = "" Then 
oViewCursor.setString("Nothing was selected to shout!")

else
oViewCursor.setString("[" & UCase(selectedText) & "]")
MsgBox "Shouted seleted texT: " & selectedText , 64 , "lesson 05 completed"
End If
End Sub
