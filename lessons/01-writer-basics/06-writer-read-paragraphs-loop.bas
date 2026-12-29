' Lesson 06 (Easy): Read a Writer Document Paragraph by Paragraph
' Steps: Type 2 or 3 separate paragraphs in Writer -> Run this macro (F5)

Sub ReadParagraphByParagraph()
    ' Declare all variables on a single line with As Type for each variable
    Dim oDoc As Object, oEnum As Object, oPara As Object, count As Integer, summary As String

    ' 1. Connect to the active Writer document
    oDoc = ThisComponent

    ' 2. createEnumeration() creates a list/loop object for every block (paragraph/table) in the document
    oEnum = oDoc.Text.createEnumeration()
    count = 0
    summary = ""

    ' 3. hasMoreElements() returns True while there are still more paragraphs left to read
    While oEnum.hasMoreElements()
        ' nextElement() moves to the next paragraph or table in the document
        oPara = oEnum.nextElement()

        ' supportsService("com.sun.star.text.Paragraph") checks that this block is a Paragraph (and not a Table)
        If oPara.supportsService("com.sun.star.text.Paragraph") Then
            count = count + 1
            ' oPara.getString() reads the text of this single paragraph; Chr(10) adds a new line
            summary = summary & "Para " & count & ": " & oPara.getString() & Chr(10)
        End If
    Wend

    ' 4. MsgBox(message, 64=InfoIcon, "PopupTitle")
    MsgBox summary, 64, "Paragraph Reader (" & count & " found)"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub CountMyParagraphs() below using createEnumeration() loop to count paragraphs.
