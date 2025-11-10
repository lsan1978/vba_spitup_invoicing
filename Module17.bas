Attribute VB_Name = "Module17"
Sub DateMoisPrecedent()
Dim CurWorksheet As Worksheet
Dim NumFacture As String
Dim counter As Variant



For Each CurWorksheet In ActiveWorkbook.Worksheets
        If CurWorksheet.Index > 4 Then
        
        
        CurWorksheet.Cells(11, 3) = WorksheetFunction.Choose(Month(Date), DateSerial(Year(Date) - 1, 12, 31), DateSerial(Year(Date), Month(Date) - 1, 31), DateSerial(Year(Date), Month(Date) - 1, 28), DateSerial(Year(Date), Month(Date) - 1, 31), DateSerial(Year(Date), Month(Date) - 1, 30), DateSerial(Year(Date), Month(Date) - 1, 31), DateSerial(Year(Date), Month(Date) - 1, 30), DateSerial(Year(Date), Month(Date) - 1, 31), DateSerial(Year(Date), Month(Date) - 1, 31), DateSerial(Year(Date), Month(Date) - 1, 30), DateSerial(Year(Date), Month(Date) - 1, 31), DateSerial(Year(Date), Month(Date) - 1, 30))
        
        End If
    Next CurWorksheet
End Sub

