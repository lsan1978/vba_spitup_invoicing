Attribute VB_Name = "Module29"
Sub GenererTransfertFinance2()
    
    Dim saveLocation1 As String
    Dim saveLocation2 As String
    Dim saveLocation3 As String
    Dim saveLocation As String
    Dim medecin As String
    Dim count As Variant
    Dim count2 As Variant
    Dim Total_App_Entrants As Variant
    Dim Total_App_Sortants As Variant
    
    Dim wb As Workbook
    Dim Original As Workbook
    Dim CurWorksheet As Worksheet
    
    
    saveLocation1 = "C:\spitup\TransfertFinance.xlsx"
    
    Set Original = ActiveWorkbook
    Set wb = Workbooks.Add
    
    
    
    wb.Sheets(1).Cells(1, 1).Value = "Client"
    wb.Sheets(1).Cells(1, 2).Value = "Date Facture"
    wb.Sheets(1).Cells(1, 3).Value = "Numéro de Facture"
    
    wb.Sheets(1).Cells(1, 5).Value = "Facturé Agenda €"
    wb.Sheets(1).Cells(1, 6).Value = "Nom Agenda"
    wb.Sheets(1).Cells(1, 7).Value = "Facturé forfait fixe app ent €"
    wb.Sheets(1).Cells(1, 8).Value = "Appels inclus Forfait"
    wb.Sheets(1).Cells(1, 9).Value = "Appels Entrants Total"
    wb.Sheets(1).Cells(1, 10).Value = "Facturés appels dépassement €"
    wb.Sheets(1).Cells(1, 11).Value = "Nombre Appels sortants"
    wb.Sheets(1).Cells(1, 12).Value = "Facturé appels sortants €"
    wb.Sheets(1).Cells(1, 13).Value = "Facturé Total €"
    wb.Sheets(1).Cells(1, 14).Value = "Facturé moyenne/appel ent €"
    wb.Sheets(1).Cells(1, 15).Value = "Facturé moyenne/app sortant €"
    wb.Sheets(1).Cells(1, 16).Value = "Facturé moyenne total/appel €"
    wb.Sheets(1).Cells(1, 17).Value = "Temps moyen appel traité"
    wb.Sheets(1).Cells(1, 18).Value = "Taux horaire moyen facturé"
    
    count2 = 2
    
    
    For Each CurWorksheet In Original.Worksheets
    If CurWorksheet.Index > 4 Then
        ' valeur_test = CurWorksheet.Cells(23, 2).Value
        ' Debug.Print valeur_test
        
        Original.Activate
        medecin = Original.Sheets(3).Cells(count2 + 1, 1).Value
        ' Debug.Print medecin
        Total_App_Entrants = Module5.NbreTotalAppelsMedecin(medecin)
        Total_App_Sortants = Module26.NbreAppelsSortants(medecin)
        
        
     
        wb.Sheets(1).Cells(count2, 1).Value = CurWorksheet.Name
        wb.Sheets(1).Cells(count2, 2).Value = CurWorksheet.Cells(11, 3).Value
        wb.Sheets(1).Cells(count2, 3).Value = CurWorksheet.Cells(11, 2).Value
        
        wb.Sheets(1).Cells(count2, 5).Value = CurWorksheet.Cells(25, 5).Value
        wb.Sheets(1).Cells(count2, 5).NumberFormat = "#,##0.00 €"
        
        wb.Sheets(1).Cells(count2, 7).Value = CurWorksheet.Cells(21, 5).Value
        wb.Sheets(1).Cells(count2, 7).NumberFormat = "#,##0.00 €"
        
        wb.Sheets(1).Cells(count2, 8).Value = Original.Sheets(2).Cells(count2 + 1, 7).Value
        wb.Sheets(1).Cells(count2, 9).Value = Total_App_Entrants
        
        wb.Sheets(1).Cells(count2, 10).Value = CurWorksheet.Cells(23, 5).Value
        wb.Sheets(1).Cells(count2, 10).NumberFormat = "#,##0.00 €"
        
        wb.Sheets(1).Cells(count2, 11).Value = Total_App_Sortants
        
        wb.Sheets(1).Cells(count2, 12).Value = CurWorksheet.Cells(27, 5).Value
        wb.Sheets(1).Cells(count2, 12).NumberFormat = "#,##0.00 €"
        
        wb.Sheets(1).Cells(count2, 13).Value = CurWorksheet.Cells(35, 2).Value
        wb.Sheets(1).Cells(count2, 13).NumberFormat = "#,##0.00 €"
        
        If Total_App_Entrants <> 0 Then
        wb.Sheets(1).Cells(count2, 14).Value = (wb.Sheets(1).Cells(count2, 7).Value + wb.Sheets(1).Cells(count2, 10).Value) / Total_App_Entrants
        wb.Sheets(1).Cells(count2, 14).NumberFormat = "#,##0.000000000 €"
        End If
        
        If Total_App_Sortants <> 0 Then
        wb.Sheets(1).Cells(count2, 15).Value = wb.Sheets(1).Cells(count2, 12).Value / Total_App_Sortants
        wb.Sheets(1).Cells(count2, 15).NumberFormat = "#,##0.00 €"
        End If
        
        If (Total_App_Sortants + Total_App_Entrants) <> 0 Then
        wb.Sheets(1).Cells(count2, 16).Value = (wb.Sheets(1).Cells(count2, 7).Value + wb.Sheets(1).Cells(count2, 10).Value + wb.Sheets(1).Cells(count2, 12).Value) / (Total_App_Entrants + Total_App_Sortants)
        wb.Sheets(1).Cells(count2, 16).NumberFormat = "#,##0.000000000 €"
        End If
        
        count2 = count2 + 1
     End If
     
    
    
    Original.Activate
    Next CurWorksheet
    wb.Sheets(1).Cells.EntireColumn.AutoFit
    wb.SaveAs saveLocation1
    wb.Close

End Sub


