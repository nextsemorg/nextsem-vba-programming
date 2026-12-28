' Lesson 10 (Medium): Create & Fill a Table in LibreOffice Writer
' Steps: Open a blank Writer document -> Run this macro (F5)

Sub CreateAndFillWriterTable()
    Dim oDoc As Object
    Dim oText As Object
    Dim oCursor As Object
    Dim oTable As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    oText.insertString(oCursor, "Student Marks Table:" & Chr(10), False)

    ' Create a TextTable object with 4 rows and 3 columns
    oTable = oDoc.createInstance("com.sun.star.text.TextTable")
    oTable.initialize(4, 3)
    oText.insertTextContent(oCursor, oTable, False)

    ' Fill Header Row
    oTable.getCellByName("A1").setString("Roll No")
    oTable.getCellByName("B1").setString("Student Name")
    oTable.getCellByName("C1").setString("Marks")

    ' Fill Data Rows
    oTable.getCellByName("A2").setString("101")
    oTable.getCellByName("B2").setString("Aashish")
    oTable.getCellByName("C2").setValue(92)

    oTable.getCellByName("A3").setString("102")
    oTable.getCellByName("B3").setString("Manisha")
    oTable.getCellByName("C3").setValue(95)

    oTable.getCellByName("A4").setString("103")
    oTable.getCellByName("B4").setString("Murari")
    oTable.getCellByName("C4").setValue(89)

    MsgBox "4x3 Table created and filled in Writer!", 64, "Lesson 10"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub MakeStudentTable() below creating a 2x2 TextTable and filling cells A1, B1, A2, B2.
