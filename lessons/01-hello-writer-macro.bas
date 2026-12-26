' Lesson 01: First Macro in LibreOffice Writer (LibreOffice Basic)
' Steps: Tools -> Macros -> Organize Macros -> Basic -> New -> Paste & Press F5

Sub HelloWriter()
    Dim oDoc As Object
    Dim oText As Object
    Dim oCursor As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    oText.insertString(oCursor, "Hello BCA-2023! Welcome to VBA & LibreOffice Basic." & Chr(10), False)
    MsgBox "Text inserted into LibreOffice Writer!", 64, "NextSem VBA"
End Sub
