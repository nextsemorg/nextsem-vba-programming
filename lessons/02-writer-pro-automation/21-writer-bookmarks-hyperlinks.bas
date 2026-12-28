' Lesson 21: LibreOffice Writer — Bookmarks & Clickable Hyperlinks

Sub AddBookmarkAndHyperlink()
    Dim oDoc As Object, oText As Object, oCursor As Object, oBookmark As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    ' Insert a clickable web hyperlink
    oCursor.HyperLinkURL = "https://ai.nextsem.online"
    oText.insertString(oCursor, "Visit NextSem AI Portal" & Chr(10), False)
    oCursor.HyperLinkURL = ""

    ' Insert a Bookmark at the current cursor position
    oBookmark = oDoc.createInstance("com.sun.star.text.Bookmark")
    oBookmark.Name = "SectionOne"
    oText.insertTextContent(oCursor, oBookmark, False)

    MsgBox "Hyperlink and Bookmark 'SectionOne' added!", 64, "Lesson 21"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub AddMyLink() below inserting a clickable HyperLinkURL to https://nextsem.online.
