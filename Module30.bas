Attribute VB_Name = "Module30"
Sub RechercherFeuille()
    Dim nomFeuille As String
    Dim feuille As Worksheet
    Dim trouvée As Boolean

    nomFeuille = InputBox("Entrez le nom de la feuille à chercher :")
    trouvée = False

    For Each feuille In ThisWorkbook.Sheets
        If feuille.Name = nomFeuille Then
            feuille.Activate
            trouvée = True
            Exit For
        End If
    Next feuille

    If Not trouvée Then
        MsgBox "Feuille non trouvée.", vbExclamation
    End If
End Sub
