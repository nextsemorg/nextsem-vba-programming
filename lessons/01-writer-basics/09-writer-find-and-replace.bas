' Lesson 09 (Medium): Find & Replace Text Across a Writer Document
' Steps: Type a paragraph containing "BCA" -> Run this macro (F5)

Sub FindAndReplaceInWriter()
    Dim oDoc As Object
    Dim oReplace As Object
    Dim findWord As String
    Dim replaceWord As String
    Dim totalReplaced As Long

    oDoc = ThisComponent
    findWord = InputBox("Enter word to FIND:", "Writer Find & Replace", "BCA")
    If findWord = "" Then Exit Sub

    replaceWord = InputBox("Enter word to REPLACE with:", "Writer Find & Replace", "BCA-2023")

    ' Create a ReplaceDescriptor on the Writer document
    oReplace = oDoc.createReplaceDescriptor()
    oReplace.SearchString = findWord
    oReplace.ReplaceString = replaceWord
    oReplace.SearchCaseSensitive = False
    oReplace.SearchWords = False

    ' Replace all matches in the document
    totalReplaced = oDoc.replaceAll(oReplace)

    MsgBox "Replaced " & totalReplaced & " occurrence(s).", 64, "Lesson 09"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub ReplaceWordInDoc() below using createReplaceDescriptor() and replaceAll().
