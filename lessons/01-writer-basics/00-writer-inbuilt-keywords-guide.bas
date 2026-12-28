' Lesson 00: LibreOffice Writer Inbuilt Keywords & Objects Cheat Sheet
' Run ShowWriterKeywords() (F5) to insert this complete reference table directly into Writer!

' ==============================================================================
' 1. CORE LIBREOFFICE WRITER OBJECTS & KEYWORDS
' ------------------------------------------------------------------------------
' ThisComponent                  -> Refers to the currently open Writer document
' oDoc.Text                      -> Main writable text body of the document
' oDoc.Text.String               -> Reads or replaces ALL text in the document
' oDoc.WordCount                 -> Returns total word count in the document
' oDoc.CharacterCount            -> Returns total character count
' oDoc.CurrentController         -> Controls the visible Writer window/view
' .getViewCursor()               -> Visible cursor / user-selected text on screen
'
' 2. CURSOR & TEXT EDITING KEYWORDS
' ------------------------------------------------------------------------------
' oText.createTextCursor()       -> Creates an invisible cursor to edit safely
' oCursor.gotoStart(False)       -> Moves cursor to the very top of document
' oCursor.gotoEnd(False)         -> Moves cursor to the very bottom of document
' oText.insertString(oCursor, s, False) -> Inserts text without erasing old text
' oCursor.getString()            -> Reads text at cursor / selection
' oCursor.setString(s)           -> Replaces text at cursor / selection
' Chr(10)                        -> Inserts a new line (Line Break)
'
' 3. FORMATTING & LAYOUT KEYWORDS
' ------------------------------------------------------------------------------
' oCursor.CharWeight             -> 150 = Bold, 100 = Normal
' oCursor.CharHeight             -> Font size in points (e.g., 12, 16, 18)
' oCursor.CharColor              -> Text color using RGB(red, green, blue)
' oCursor.ParaAdjust             -> 0 = Left, 1 = Right, 2 = Justify, 3 = Center
' oCursor.ParaBottomMargin       -> Space below paragraph (in 1/100 mm)
' oCursor.BreakType = 4          -> Inserts a Page Break before paragraph
'
' 4. ADVANCED WRITER KEYWORDS (LOOPS, FIND/REPLACE, TABLES, SAVE)
' ------------------------------------------------------------------------------
' oText.createEnumeration()      -> Loops through all paragraphs in Writer
' oDoc.createReplaceDescriptor() -> Creates Find & Replace settings object
' oDoc.replaceAll(oReplace)      -> Replaces all matching words in document
' oDoc.createInstance("com.sun.star.text.TextTable") -> Creates a Writer table
' ConvertToURL("C:\path\a.odt")  -> Converts Windows path to LibreOffice URL
' oDoc.storeAsURL(url, Array())  -> Saves the Writer document (.odt)
'
' 5. COMMON INBUILT BASIC KEYWORDS
' ------------------------------------------------------------------------------
' Sub ... End Sub                -> Defines a runnable macro procedure
' Dim a As Object, b As Object  -> Har variable ke saath As Type likhna zaroori hai!
'                                  (Sirf end mein As Object likhne par pehle variables Variant ban jate hain)
' MsgBox "text", 64, "title"     -> Shows a popup message box (64 = Info icon)
' InputBox("prompt", "title")    -> Asks the user for input text
' UCase(s) / LCase(s) / Trim(s)  -> Uppercase / Lowercase / Remove extra spaces
' ==============================================================================

Sub ShowWriterKeywords()
    Dim oDoc As Object, oText As Object, oCursor As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    oCursor.CharWeight = 150
    oCursor.CharHeight = 14
    oText.insertString(oCursor, "=== LIBREOFFICE WRITER INBUILT KEYWORDS ===" & Chr(10), False)

    oCursor.CharWeight = 100
    oCursor.CharHeight = 11
    oText.insertString(oCursor, "1. ThisComponent -> Active Writer Document" & Chr(10), False)
    oText.insertString(oCursor, "2. oDoc.Text / .String -> Main Text Body & Full Text" & Chr(10), False)
    oText.insertString(oCursor, "3. createTextCursor() -> Invisible Editing Cursor" & Chr(10), False)
    oText.insertString(oCursor, "4. gotoStart(False) / gotoEnd(False) -> Jump Top / Bottom" & Chr(10), False)
    oText.insertString(oCursor, "5. insertString() -> Add Text Safely" & Chr(10), False)
    oText.insertString(oCursor, "6. getViewCursor() -> Read/Edit Selected Text" & Chr(10), False)
    oText.insertString(oCursor, "7. CharWeight / CharHeight / CharColor -> Bold, Size, Color" & Chr(10), False)
    oText.insertString(oCursor, "8. ParaAdjust / BreakType -> Alignment & Page Break" & Chr(10), False)
    oText.insertString(oCursor, "9. createReplaceDescriptor() -> Find & Replace" & Chr(10), False)
    oText.insertString(oCursor, "10. storeAsURL(ConvertToURL(path), Array()) -> Save .odt" & Chr(10), False)

    MsgBox "Writer Inbuilt Keywords inserted into your document!", 64, "Lesson 00: Keywords"
End Sub
