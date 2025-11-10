Attribute VB_Name = "Module22"
Sub Send_Payslips2()

    Dim OutApp As Object
    Dim OutAppli As Outlook.Application
    Dim OutMail As Outlook.MailItem
    Dim cell As Range
    Dim i As Integer
    Dim j As Integer
    If MsgBox("Confirmer l'envoi des mails en cliquant sur Oui!", vbYesNo) = vbNo Then Exit Sub
    Application.ScreenUpdating = False
    Set OutApp = CreateObject("Outlook.Application")
    For i = 1 To OutApp.Session.accounts.count
    If (OutApp.Session.accounts.Item(i).DisplayName = "info@spitup.be") Then
    j = i
    End If
    Next i
    On Error GoTo cleanup
    For Each cell In ActiveWorkbook.Sheets(2).Columns("I").Cells.SpecialCells(xlCellTypeConstants)
        If cell.Value Like "?*@?*.?*" Then
            
            With OutApp.CreateItem(olMailItem)
            
                Set .SendUsingAccount = OutApp.Session.accounts.Item(j)
                .To = cell.Value
                .Subject = "Facture Spitup nouvelle période"
                .Body = "Cher Client," _
                      & vbNewLine & vbNewLine & _
                        "Vous trouverez en fichier attaché la facture Spitup de la période écoulée. " & _
                    vbNewLine & vbNewLine & _
                    "Nous vous en souhaitons une excellente réception et nous tenons à votre disposition pour tout renseignement complémentaire. " & _
                    vbNewLine & vbNewLine & _
                        "Très cordialement," & _
                vbNewLine & vbNewLine & _
                "Votre équipe Spitup."
                .Attachments.Add (ActiveWorkbook.Sheets(2).Cells(cell.Row, "J").Value)
                If (ActiveWorkbook.Sheets(2).Cells(cell.Row, "K").Value <> "") Then
                .Attachments.Add (ActiveWorkbook.Sheets(2).Cells(cell.Row, "K").Value)
                End If
                
                .Send  'à remplacer par Send
                Application.Wait (Now + TimeValue("00:01:00"))
            End With
            On Error GoTo 0
            Set OutMail = Nothing
            
        End If
    Next cell

cleanup:
    Set OutApp = Nothing
    Application.ScreenUpdating = True
End Sub




