' Lesson 08 (Medium): Paragraph Alignment, Spacing & Page Break in Writer
' Steps: Open a blank Writer document -> Run this macro (F5)

Sub FormatParagraphsAndPageBreak()
    Dim oDoc As Object
    Dim oText As Object
    Dim oCursor As Object

    oDoc = ThisComponent
    oText = oDoc.Text
    oCursor = oText.createTextCursor()
    oCursor.gotoEnd(False)

    ' 1. Center-aligned title (ParaAdjust: 0=Left, 1=Right, 2=Justify, 3=Center)
    oCursor.ParaAdjust = 3
    oCursor.CharWeight = 150
    oCursor.CharHeight = 16
    oCursor.ParaBottomMargin = 300 ' 3 mm gap below paragraph
    oText.insertString(oCursor, "NEXTSEM PRACTICAL REPORT" & Chr(10), False)

    ' 2. Justified body paragraph
    oCursor.ParaAdjust = 2
    oCursor.CharWeight = 100
    oCursor.CharHeight = 12
    oText.insertString(oCursor, "This paragraph is justified and spaced cleanly using LibreOffice Basic." & Chr(10), False)

    ' 3. Right-aligned signature
    oCursor.ParaAdjust = 1
    oText.insertString(oCursor, "Submitted by: BCA-2023 Student" & Chr(10), False)

    ' 4. Insert a Page Break (BreakType: 4 = PAGE_BEFORE)
    oCursor.BreakType = 4
    oCursor.ParaAdjust = 0
    oText.insertString(oCursor, "Page 2: Continuation Section" & Chr(10), False)

    MsgBox "Paragraphs formatted and Page 2 added!", 64, "Lesson 08"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub CenterTitleAndBreak() below setting ParaAdjust=3 (Center) and BreakType=4 (Page Break).
