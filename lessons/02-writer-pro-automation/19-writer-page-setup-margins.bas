' Lesson 19: LibreOffice Writer — Page Setup (A4, Margins & Landscape)

Sub SetA4MarginsAndOrientation()
    Dim oDoc As Object, oPageStyle As Object
    oDoc = ThisComponent
    oPageStyle = oDoc.StyleFamilies.getByName("PageStyles").getByName("Standard")

    ' Margins are in 1/100 mm (2000 = 20 mm = 2 cm)
    oPageStyle.LeftMargin = 2000
    oPageStyle.RightMargin = 2000
    oPageStyle.TopMargin = 1500
    oPageStyle.BottomMargin = 1500

    ' Set Landscape A4 (29.7 cm x 21.0 cm)
    oPageStyle.IsLandscape = True
    oPageStyle.Width = 29700
    oPageStyle.Height = 21000

    MsgBox "Page set to A4 Landscape with clean margins!", 64, "Lesson 19"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub SetPortraitMargins() below setting 2500 (2.5 cm) margins and IsLandscape=False.
