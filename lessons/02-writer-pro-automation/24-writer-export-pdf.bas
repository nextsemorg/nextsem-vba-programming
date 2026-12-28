' Lesson 24: LibreOffice Writer — Export Document Directly to PDF

Sub ExportWriterToPDF()
    Dim oDoc As Object, pdfPath As String
    Dim props(0) As New com.sun.star.beans.PropertyValue

    oDoc = ThisComponent
    props(0).Name = "FilterName"
    props(0).Value = "writer_pdf_Export"

    pdfPath = "C:\NextSem\output_report.pdf"
    oDoc.storeToURL(ConvertToURL(pdfPath), props())

    MsgBox "Exported PDF to: " & pdfPath, 64, "Lesson 24"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub ExportMyPDF() below exporting the active Writer doc using writer_pdf_Export.
