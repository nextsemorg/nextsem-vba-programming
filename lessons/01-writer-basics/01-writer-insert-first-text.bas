' Lesson 01 (Super Easy): Connect to LibreOffice Writer & Insert Your First Text
' Steps: Open a blank Writer document -> Tools -> Macros -> Organize Macros -> Basic -> Edit -> Paste & Press F5

Sub InsertFirstText()
    ' [D] Dim - Prepare empty variable boxes
    Dim oDoc As Object

    ' [T] ThisComponent - Grab the active Writer document
    oDoc = ThisComponent

    ' [C] Cursor - Not needed here because .Text.String writes directly to the body

    ' [A] Action - Insert text into the document body and show MsgBox
    ' Note: Setting .Text.String replaces any existing text in the document
    oDoc.Text.String = "Hello BCA-2023! This is my first LibreOffice Writer macro."
    MsgBox "Text inserted into Writer!", 64, "Lesson 01"
End Sub

' my code

Sub MyFirstWriterNote()
Dim oDoc As Object
oDoc = ThisComponent
oDoc.text.String = "Welcome to Nextsem! My Name is Manoj."
MsgBox "Done! My first macro worked!"
End Sub

