' Lesson 23: LibreOffice Writer — Auto-Generate Personalized Certificates

Sub GenerateCertificates()
    Dim oDoc As Object, students As Variant, i As Integer
    Dim sName As String, outPath As String

    oDoc = ThisComponent
    students = Array("Aashish", "Manisha", "Rohan")

    For i = LBound(students) To UBound(students)
        sName = students(i)
        oDoc.Text.String = "CERTIFICATE OF COMPLETION" & Chr(10) & Chr(10) & _
                           "Awarded to: " & sName & Chr(10) & _
                           "Course: NextSem VBA & LibreOffice Automation"
        outPath = "C:\NextSem\cert_" & sName & ".odt"
        oDoc.storeToURL(ConvertToURL(outPath), Array())
    Next i

    MsgBox "Generated 3 certificates in C:\NextSem\!", 64, "Lesson 23"
End Sub

' === YOUR PRACTICE TASK ===
' Write Sub MakeTwoCerts() below generating 2 personalized .odt files via storeToURL().
