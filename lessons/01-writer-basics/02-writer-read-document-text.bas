' Lesson 02 (Super Easy): How to Read Text from a LibreOffice Writer Document
' Steps: Type any sentence in Writer -> Run this macro (F5)

Sub ReadWriterText()
    ' Hold the active Writer document
    Dim oDoc As Object
    ' Store all text read from the document
    Dim allText As String

    ' Connect to the open Writer document
    oDoc = ThisComponent

    ' Read the entire text of the document into a String variable
    allText = oDoc.Text.String

    ' Check if the document is empty or has text
    If allText = "" Then
        MsgBox "The Writer document is currently empty!", 48, "Read Writer"
    Else
        MsgBox "Text inside Writer:" & Chr(10) & Chr(10) & allText, 64, "Read Writer"
    End If
End Sub

Sub CheckMyDoc()

' === YOUR PRACTICE TASK ===
' Write Sub CheckMyDoc() below: read ThisComponent.Text.String into myText,
' if empty show 'Please write something first!', else show 'You wrote: ' & myText.
Dim oDoc As Object
oDoc = ThisComponent
Dim myText As String
myText = oDoc.text.String
If myText = "" Then
MsgBox "Please write something first!"
Else
MsgBox "You wrote: " & myText
End If
End Sub
