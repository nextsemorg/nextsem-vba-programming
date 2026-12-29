' Lesson 06 (Easy): Read a Writer Document Paragraph by Paragraph
' Steps: Type 2 or 3 separate paragraphs in Writer -> Run this macro (F5)

Sub ReadParagraphByParagraph()
    ' [D] Dim - Prepare empty variable boxes on one line
    Dim oDoc As Object, oEnum As Object, oPara As Object, count As Integer, summary As String

    ' [T] ThisComponent - Grab the active Writer document
    oDoc = ThisComponent

    ' [C] Cursor / Enumerator - Create a paragraph loop object across the document text
    oEnum = oDoc.Text.createEnumeration()
    count = 0
    summary = ""

    ' [A] Action - Loop through each paragraph, read its text, and show summary in MsgBox (64 = Info icon)
    While oEnum.hasMoreElements()
        oPara = oEnum.nextElement()
        If oPara.supportsService("com.sun.star.text.Paragraph") Then
            count = count + 1
            summary = summary & "Para " & count & ": " & oPara.getString() & Chr(10)
        End If
    Wend

    MsgBox summary, 64, "Paragraph Reader (" & count & " found)"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub CountMyParagraphs() below using createEnumeration() loop to count paragraphs.
