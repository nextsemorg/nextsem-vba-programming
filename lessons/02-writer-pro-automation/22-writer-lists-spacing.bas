' Lesson 22: LibreOffice Writer — Bullet Lists & Paragraph Spacing

Sub CreateBulletList()
    Dim oDoc As Object, oText As Object, oCursor As Object
    Dim items As Variant, i As Integer

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    items = Array("Learn Writer Macros", "Build Auto Reports", "Export to PDF")

    For i = LBound(items) To UBound(items)
        oCursor.NumberingStyleName = "List 1"
        oCursor.ParaBottomMargin = 200
        oText.insertString(oCursor, items(i), False)
        oText.insertControlCharacter(oCursor, com.sun.star.text.ControlCharacter.PARAGRAPH_BREAK, False)
    Next i

    oCursor.NumberingStyleName = ""
    MsgBox "Bullet list created!", 64, "Lesson 22"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub MyTodoBullets() below creating a 3-item bullet list using List 1.
