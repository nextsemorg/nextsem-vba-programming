' Lesson 18: LibreOffice Writer — Add Header, Footer & Page Number

Sub AddHeaderFooterPageNumber()
    Dim oDoc As Object, oStyles As Object, oPageStyle As Object
    Dim oHeaderText As Object, oFooterText As Object, oPageNumField As Object

    oDoc = ThisComponent
    oStyles = oDoc.StyleFamilies.getByName("PageStyles")
    oPageStyle = oStyles.getByName("Standard")

    ' Enable Header and Footer
    oPageStyle.HeaderIsOn = True
    oPageStyle.FooterIsOn = True

    oHeaderText = oPageStyle.HeaderText
    oHeaderText.String = "NextSem BCA-2023 • LibreOffice Writer Automation"

    oFooterText = oPageStyle.FooterText
    oFooterText.String = "Page "
    oPageNumField = oDoc.createInstance("com.sun.star.text.TextField.PageNumber")
    oPageNumField.NumberingType = com.sun.star.style.NumberingType.ARABIC
    oFooterText.insertTextContent(oFooterText.End, oPageNumField, False)

    MsgBox "Header, Footer & Page Number added!", 64, "Lesson 18"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub MyPageFooter() below enabling FooterIsOn and inserting PageNumber field.
