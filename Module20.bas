Attribute VB_Name = "Module20"
Sub GenererTransfertFinance()
    
    Dim saveLocation1 As String
    Dim saveLocation2 As String
    Dim saveLocation3 As String
    Dim saveLocation As String
    Dim medecin As String
    Dim count As Variant
    Dim count2 As Variant
    
    
    Dim wb As Workbook
    Dim Original As Workbook
    Dim CurWorksheet As Worksheet
    
    
    saveLocation1 = "C:\spitup\TransfertFinance.xlsx"
    
    Set Original = ActiveWorkbook
    Set wb = Workbooks.Add
    count2 = 1
    
    
    For Each CurWorksheet In Original.Worksheets
    If CurWorksheet.Index > 4 Then
     
        wb.Sheets(1).Cells(count2, 1).Value = CurWorksheet.Name
        wb.Sheets(1).Cells(count2, 2).Value = CurWorksheet.Cells(11, 3).Value
        wb.Sheets(1).Cells(count2, 3).Value = CurWorksheet.Cells(11, 2).Value
        wb.Sheets(1).Cells(count2, 5).Value = CurWorksheet.Cells(35, 2).Value
        count2 = count2 + 1
     End If
     
    
    
    Original.Activate
    Next CurWorksheet
    wb.SaveAs saveLocation1
    wb.Close

End Sub
