Attribute VB_Name = "Module1"
Sub MailMergeWithAttachment()
    Dim olApp As Object
    Dim olMail As Object
    Dim xlApp As Object
    Dim xlSheet As Object
    Dim i As Integer
    Dim participantName As String
    Dim attachmentPath As String
    Dim folderPath As String

    folderPath = "C:\Users\Praneeth Jain\Desktop\megathon\participation_certificates\" ' Adjust to your folder path

    Set xlApp = CreateObject("Excel.Application")
    Set xlSheet = xlApp.Workbooks.Open("C:\Users\Praneeth Jain\Desktop\megathon\participants.xlsx").Sheets(1)

    Set olApp = CreateObject("Outlook.Application")

    i = 1 ' Assuming no headers
    Do While xlSheet.Cells(i, 1).Value <> ""
        ' Create a new email
        Set olMail = olApp.CreateItem(0)
        
        participantName = xlSheet.Cells(i, 1).Value
        attachmentPath = folderPath & participantName & " Participation Certificate.pdf"

        With olMail
            .To = Replace(xlSheet.Cells(i, 2).Value, "'", "")
            .Subject = "Megathon 2024 Certificate of Participation"
            .Body = "Dear Participant," & vbCrLf & vbCrLf & _
                    "Thank you for joining us at Megathon, E-Cell IIIT Hyderabad's largest 24-hour hackathon. Your participation made a big impact!" & vbCrLf & vbCrLf & _
                    "Attached is your certificate. We�d love for you to share your experience on social media and tag us at E-Cell IIIT Hyderabad." & vbCrLf & vbCrLf & _
                    "We look forward to seeing your future achievements." & vbCrLf & vbCrLf & _
                    "Best Regards," & vbCrLf & "Entrepreneurship Cell," & vbCrLf & "IIIT Hyderabad"
            
            If Dir(attachmentPath) <> "" Then
                .Attachments.Add attachmentPath
            Else
                MsgBox "Attachment not found: " & attachmentPath
            End If
        
            .Send
        End With
        
        i = i + 1
    Loop

    ' Clean up
    xlApp.Quit
    Set xlSheet = Nothing
    Set xlApp = Nothing
    Set olMail = Nothing
    Set olApp = Nothing
End Sub

