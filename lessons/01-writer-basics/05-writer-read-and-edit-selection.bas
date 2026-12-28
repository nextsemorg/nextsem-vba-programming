' Lesson 05 (Easy): Read & Edit Only the Selected Text in Writer
' Steps: Type a sentence in Writer -> Highlight one word -> Run this macro (F5)

Sub ReadAndEditSelection()
    ' Tip: Ek hi line mein har variable ke saath As Type likhein (Rule #24)
    Dim oDoc As Object, oViewCursor As Object, selectedText As String

    ' 1. Active Writer window ko oDoc mein liya
    oDoc = ThisComponent

    ' 2. CurrentController = dikhne wali Writer window; getViewCursor() = mouse/keyboard se jo text user ne select kiya hai
    oViewCursor = oDoc.CurrentController.getViewCursor()

    ' 3. getString() = jo text highlight/select hai use read karke selectedText mein rakha
    selectedText = oViewCursor.getString()

    If selectedText = "" Then
        ' Agar kuch select nahi hai (""), toh jahan blinking cursor hai wahan "[Inserted Here] " likh dega
        oViewCursor.setString("[Inserted Here] ")
        MsgBox "No text was selected, so text was inserted at the cursor.", 64, "Lesson 05"
    Else
        ' UCase(text) = poore text ko CAPITAL LETTERS (UPPERCASE) mein badalta hai
        ' setString(...) = sirf selected hisse ko naye text se replace karta hai (baaki document safe rehta hai!)
        oViewCursor.setString("[" & UCase(selectedText) & "]")
        MsgBox "Updated selected text: " & selectedText, 64, "Lesson 05"
    End If
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub ShoutSelectedText() below using getViewCursor() to convert selected text to UCase().
