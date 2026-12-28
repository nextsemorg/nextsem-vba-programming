' Lesson 25: LibreOffice Writer — Batch Stamp & Export All .odt Files in Folder

Sub BatchStampFolder()
    Dim folderPath As String, fileName As String
    Dim oDoc As Object, oText As Object, oCur As Object
    Dim loadArgs(0) As New com.sun.star.beans.PropertyValue
    loadArgs(0).Name = "Hidden"
    loadArgs(0).Value = True

    folderPath = "C:\NextSem\docs\"
    fileName = Dir(folderPath & "*.odt")

    Do While fileName <> ""
        oDoc = StarDesktop.loadComponentFromURL(ConvertToURL(folderPath & fileName), "_blank", 0, loadArgs())
        oText = oDoc.Text
        oCur = oText.createTextCursor()
        oCur.gotoEnd(False)
        oText.insertString(oCur, Chr(10) & "Verified by NextSem Batch Macro", False)
        oDoc.store()
        oDoc.close(True)
        fileName = Dir()
    Loop

    MsgBox "All .odt files in folder updated!", 64, "Lesson 25"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub CountOdtInFolder() below looping over *.odt files with Dir().
