' Lesson 20: LibreOffice Writer — Insert & Resize Image

Sub InsertWriterImage()
    Dim oDoc As Object, oText As Object, oCursor As Object, oGraphic As Object
    Dim oSize As New com.sun.star.awt.Size

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    oGraphic = oDoc.createInstance("com.sun.star.text.TextGraphicObject")
    oGraphic.GraphicURL = ConvertToURL("C:\NextSem\logo.png")
    oGraphic.AnchorType = com.sun.star.text.TextContentAnchorType.AS_CHARACTER

    ' Width & Height in 1/100 mm (4000 = 4 cm)
    oSize.Width = 4000
    oSize.Height = 4000
    oGraphic.setSize(oSize)

    oText.insertTextContent(oCursor, oGraphic, False)
    MsgBox "Image inserted into Writer!", 64, "Lesson 20"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub AddMyLogo() below inserting a TextGraphicObject of size 3000x3000.
