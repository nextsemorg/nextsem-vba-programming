' Lesson 11 (Medium): Count Words/Paragraphs & Save Writer Document (.odt)
' Steps: Open a Writer document with some text -> Run this macro (F5)

Sub CountStatsAndSaveWriter()
    Dim oDoc As Object
    Dim oEnum As Object
    Dim oPara As Object
    Dim paraCount As Integer
    Dim savePath As String

    oDoc = ThisComponent
    oEnum = oDoc.Text.createEnumeration()
    paraCount = 0

    While oEnum.hasMoreElements()
        oPara = oEnum.nextElement()
        If oPara.supportsService("com.sun.star.text.Paragraph") Then
            paraCount = paraCount + 1
        End If
    Wend

    MsgBox "Paragraphs: " & paraCount & Chr(10) & _
           "Words: " & oDoc.WordCount & Chr(10) & _
           "Characters: " & oDoc.CharacterCount, 64, "Lesson 11: Writer Stats"

    savePath = InputBox("Save copy to path (leave blank to skip):", "Save Writer (.odt)", "C:\Users\Public\BCA-Writer-Edited.odt")
    If Trim(savePath) <> "" Then
        oDoc.storeAsURL(ConvertToURL(savePath), Array())
        MsgBox "Saved successfully to:" & Chr(10) & savePath, 64, "Saved"
    End If
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub SaveWithWordCount() below displaying WordCount and saving to C:\NextSem\my_doc.odt.
