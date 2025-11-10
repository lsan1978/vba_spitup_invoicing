Attribute VB_Name = "Module16"
Sub DateMoisCourant()
Dim CurWorksheet As Worksheet
Dim NumFacture As String
Dim counter As Variant



For Each CurWorksheet In ActiveWorkbook.Worksheets
        If CurWorksheet.Index > 4 Then
        
        
        CurWorksheet.Cells(11, 3) = WorksheetFunction.Choose(Month(Date), DateSerial(Year(Date), Month(Date), 31), DateSerial(Year(Date), Month(Date), 28), DateSerial(Year(Date), Month(Date), 31), DateSerial(Year(Date), Month(Date), 30), DateSerial(Year(Date), Month(Date), 31), DateSerial(Year(Date), Month(Date), 30), DateSerial(Year(Date), Month(Date), 31), DateSerial(Year(Date), Month(Date), 31), DateSerial(Year(Date), Month(Date), 30), DateSerial(Year(Date), Month(Date), 31), DateSerial(Year(Date), Month(Date), 30), DateSerial(Year(Date), Month(Date), 31))
        
        End If
    Next CurWorksheet
End Sub

