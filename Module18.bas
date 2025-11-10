Attribute VB_Name = "Module18"
Sub SaveDepassement()
    
    Dim saveLocation1 As String
    Dim saveLocation2 As String
    Dim saveLocation3 As String
    Dim saveLocation As String
    Dim medecin As String
    Dim count As Variant
    Dim count2 As Variant
    Dim n As Variant
    Dim m As Variant
    Dim wb As Workbook
    Dim Original As Workbook
    Dim CurWorksheet As Worksheet
    Dim AppelSheet As Worksheet
    Set AppelSheet = ActiveWorkbook.Sheets(1)
    Dim SortantSheet As Worksheet
    Set SortantSheet = ActiveWorkbook.Sheets(4)
    n = AppelSheet.Range("A:A").Cells.SpecialCells(xlCellTypeConstants).count
    m = SortantSheet.Range("A:A").Cells.SpecialCells(xlCellTypeConstants).count
    saveLocation1 = "C:\spitup\"
    If (Month(Now) - 1 = 0) Then
    saveLocation3 = "_12-" & Year(Now) - 1
    ElseIf (Month(Now) - 1 < 10) Then
    
    saveLocation3 = "_0" & Month(Now) - 1 & "-" & Year(Now)
    Else
    saveLocation3 = "_" & Month(Now) - 1 & "-" & Year(Now)
    End If
    Set Original = ActiveWorkbook
    
    count = 3
    
    For Each CurWorksheet In Original.Worksheets
    If CurWorksheet.Index > 4 Then
    
        medecin = Original.Worksheets(3).Cells(count, 1).Value
        
        
        count2 = 2
        
        saveLocation2 = CurWorksheet.Cells(3, 5).Value & saveLocation3 & ".xlsx"
        saveLocation = saveLocation1 & saveLocation2
        
        Set wb = Workbooks.Add
        wb.Sheets(1).Name = "Appels Entrants"
        wb.Sheets(1).Cells(1, 1).Value = AppelSheet.Cells(1, 1).Value
        wb.Sheets(1).Cells(1, 2).Value = AppelSheet.Cells(1, 2).Value
        wb.Sheets(1).Cells(1, 3).Value = AppelSheet.Cells(1, 3).Value
        wb.Sheets(1).Cells(1, 4).Value = AppelSheet.Cells(1, 4).Value
        wb.Sheets(1).Cells(1, 5).Value = AppelSheet.Cells(1, 5).Value
        For i = 2 To n
        If (InStr(1, AppelSheet.Cells(i, 4).Value, medecin, vbTextCompare) <> 0) Then
        wb.Sheets(1).Cells(count2, 1).Value = AppelSheet.Cells(i, 1).Value
        wb.Sheets(1).Cells(count2, 2).Value = AppelSheet.Cells(i, 2).Value
        wb.Sheets(1).Cells(count2, 3).NumberFormat = "hh:mm:ss"
        wb.Sheets(1).Cells(count2, 3).Value = AppelSheet.Cells(i, 3).Value
        wb.Sheets(1).Cells(count2, 4).Value = AppelSheet.Cells(i, 4).Value
        wb.Sheets(1).Cells(count2, 5).Value = AppelSheet.Cells(i, 5).Value
        wb.Sheets(1).Columns(1).AutoFit
        wb.Sheets(1).Columns(2).AutoFit
        wb.Sheets(1).Columns(3).AutoFit
        wb.Sheets(1).Columns(4).AutoFit
        wb.Sheets(1).Columns(5).AutoFit
        count2 = count2 + 1
        
        End If
        Next i
        wb.Sheets.Add After:=Worksheets("Appels Entrants")
        wb.Sheets(2).Name = "Appels Sortants"
        wb.Sheets(2).Cells(1, 1).Value = AppelSheet.Cells(1, 1).Value
        wb.Sheets(2).Cells(1, 2).Value = AppelSheet.Cells(1, 2).Value
        wb.Sheets(2).Cells(1, 3).Value = AppelSheet.Cells(1, 3).Value
        wb.Sheets(2).Cells(1, 4).Value = AppelSheet.Cells(1, 4).Value
        wb.Sheets(2).Cells(1, 5).Value = AppelSheet.Cells(1, 5).Value
        
        count2 = 2
        For i = 2 To m
        If (InStr(1, SortantSheet.Cells(i, 4).Value, medecin, vbTextCompare) <> 0) Then
        wb.Sheets(2).Cells(count2, 1).Value = SortantSheet.Cells(i, 1).Value
        wb.Sheets(2).Cells(count2, 2).Value = SortantSheet.Cells(i, 2).Value
        wb.Sheets(2).Cells(count2, 3).NumberFormat = "hh:mm:ss"
        wb.Sheets(2).Cells(count2, 3).Value = SortantSheet.Cells(i, 3).Value
        wb.Sheets(2).Cells(count2, 4).Value = SortantSheet.Cells(i, 4).Value
        wb.Sheets(2).Cells(count2, 5).Value = SortantSheet.Cells(i, 5).Value
        wb.Sheets(2).Columns(1).AutoFit
        wb.Sheets(2).Columns(2).AutoFit
        wb.Sheets(2).Columns(3).AutoFit
        wb.Sheets(2).Columns(4).AutoFit
        wb.Sheets(2).Columns(5).AutoFit
        count2 = count2 + 1
        
        End If
        Next i
        
        wb.SaveAs saveLocation
        wb.Close
        
        
        

        
        count = count + 1
        
     End If
     
        
    Original.Activate
    Next CurWorksheet

End Sub


