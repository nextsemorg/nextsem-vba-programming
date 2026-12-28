' Lesson 08: LibreOffice Calc & Excel VBA Cells/Range Automation

' --- LibreOffice Calc Version ---
Sub FillCalcCells()
    Dim oSheet As Object
    oSheet = ThisComponent.Sheets(0)
    oSheet.getCellByPosition(0, 0).String = "Subject"
    oSheet.getCellByPosition(1, 0).String = "Marks"
    oSheet.getCellByPosition(0, 1).String = "VBA Programming"
    oSheet.getCellByPosition(1, 1).Value = 95
    MsgBox "Calc cells updated!", 64, "NextSem Calc"
End Sub

' --- Microsoft Excel VBA Equivalent ---
' Sub FillExcelCells()
'     Range("A1").Value = "Subject"
'     Range("B1").Value = "Marks"
'     Range("A2").Value = "VBA Programming"
'     Range("B2").Value = 95
' End Sub

' === YOUR PRACTICE TASK ===
' Write Sub FillMyMarks() below writing 2 subjects & marks into ThisComponent.Sheets(0).
