' Lesson 06 (Easy): Read a Writer Document Paragraph by Paragraph
' Steps: Type 2 or 3 separate paragraphs in Writer -> Run this macro (F5)

Sub ReadParagraphByParagraph()
    Dim oDoc As Object
    Dim oEnum As Object
    Dim oPara As Object
    Dim count As Integer
    Dim summary As String

    oDoc = ThisComponent
    ' createEnumeration lets us loop through every paragraph in the document
    oEnum = oDoc.Text.createEnumeration()
    count = 0
    summary = ""

    While oEnum.hasMoreElements()
        oPara = oEnum.nextElement()
        ' Make sure the element is a Paragraph (not a Table)
        If oPara.supportsService("com.sun.star.text.Paragraph") Then
            count = count + 1
            summary = summary & "Para " & count & ": " & oPara.getString() & Chr(10)
        End If
    Wend

    MsgBox summary, 64, "Paragraph Reader (" & count & " found)"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub CountMyParagraphs() below using createEnumeration() loop to count paragraphs.
