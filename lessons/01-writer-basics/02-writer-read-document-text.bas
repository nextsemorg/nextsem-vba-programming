' Lesson 02 (Super Easy): How to Read Text from a LibreOffice Writer Document
' Steps: Type any sentence in Writer -> Run this macro (F5)

Sub ReadWriterText()
    ' [D] Dim - Prepare empty variable boxes on one line
    Dim oDoc As Object, allText As String

    ' [T] ThisComponent - Grab the active Writer document
    oDoc = ThisComponent

    ' [C] Cursor - Not needed here because .Text.String reads the entire body directly

    ' [A] Action - Read the full text and show a popup (48 = Warning, 64 = Info)
    allText = oDoc.Text.String
    If allText = "" Then
        MsgBox "The Writer document is currently empty!", 48, "Read Writer"
    Else
        MsgBox "Text inside Writer:" & Chr(10) & Chr(10) & allText, 64, "Read Writer"
    End If
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub CheckMyDoc() below: read ThisComponent.Text.String into myText,
' if empty show 'Please write something first!', else show 'You wrote: ' & myText.
Sub CheckMyDoc()
    ' [D] Dim
    Dim oDoc As Object, myText As String

    ' [T] ThisComponent
    oDoc = ThisComponent

    ' [A] Action
    myText = oDoc.Text.String
    If myText = "" Then
        MsgBox "Please write something first!", 48, "Practice Lesson 02"
    Else
        MsgBox "You wrote: " & myText, 64, "Practice Lesson 02"
    End If
End Sub
