' Lesson 01 (Super Easy): Connect to LibreOffice Writer & Insert Your First Text
' Steps: Open a blank Writer document -> Tools -> Macros -> Organize Macros -> Basic -> Edit -> Paste & Press F5

Sub InsertFirstText()
    ' Hold the currently open LibreOffice Writer document
    Dim oDoc As Object

    ' Connect oDoc to the active Writer window
    oDoc = ThisComponent

    ' Put simple text directly into the document body
    ' Note: Setting .Text.String replaces any existing text in the document
    oDoc.Text.String = "Hello BCA-2023! This is my first LibreOffice Writer macro."

    ' Show a confirmation popup message box
    MsgBox "Text inserted into Writer!", 64, "Lesson 01"
End Sub

' my code

Sub MyFirstWriterNote()
Dim oDoc As Object
oDoc = ThisComponent
oDoc.text.String = "Welcome to Nextsem! My Name is Manoj."
MsgBox "Done! My first macro worked!"
End Sub

