Attribute VB_Name = "Module14"
Sub Send_Payslips()

    Dim OutApp As Object
    Dim OutMail As Object
    Dim cell As Range
    If MsgBox("Confirmer l'envoi des mails en cliquant sur Oui!", vbYesNo) = vbNo Then Exit Sub
    Application.ScreenUpdating = False
    Set OutApp = CreateObject("Outlook.Application")

    On Error GoTo cleanup
    For Each cell In ActiveWorkbook.Sheets(2).Columns("I").Cells.SpecialCells(xlCellTypeConstants)
        If cell.Value Like "?*@?*.?*" Then

            Set OutMail = OutApp.CreateItem(0)
            On Error Resume Next
            With OutMail
                .To = cell.Value
                .Subject = "Facture Spitup nouvelle période"
                .Body = "Cher Client," _
                      & vbNewLine & vbNewLine & _
                        "Vous trouverez en fichier attaché la facture Spitup de la période écoulée. " & _
                    vbNewLine & vbNewLine & _
                    "Je vous en souhaite une excellente réception et me tiens à votre disposition pour tout renseignement complémentaire. " & _
                    vbNewLine & vbNewLine & _
                        "Très cordialement," & _
                vbNewLine & vbNewLine & _
                "Vincent Sancinito"
                .Attachments.Add (ActiveWorkbook.Sheets(2).Cells(cell.Row, "J").Value)
                If (ActiveWorkbook.Sheets(2).Cells(cell.Row, "K").Value <> "") Then
                .Attachments.Add (ActiveWorkbook.Sheets(2).Cells(cell.Row, "K").Value)
                End If
                
                .Send  'à remplacer par Send
            End With
            On Error GoTo 0
            Set OutMail = Nothing
        End If
    Next cell

cleanup:
    Set OutApp = Nothing
    Application.ScreenUpdating = True
End Sub



