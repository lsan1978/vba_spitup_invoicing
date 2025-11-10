Attribute VB_Name = "Module15"
Sub NumerodeFacture()
Dim CurWorksheet As Worksheet
Dim NumFacture As String
Dim counter As Variant
Dim r As Variant
counter = 0

r = Application.InputBox("Introduire les 3 (ou 4) chiffres du premier numéro de facture libre (Sans Année/):", Type:=1)
For Each CurWorksheet In ActiveWorkbook.Worksheets
        If CurWorksheet.Index > 4 Then
        If (Month(Now) = 1) Then
        NumFacture = Year(Now) - 1 & "/" & r + counter
        Else
        
        NumFacture = Year(Now) & "/" & r + counter
        End If
        
        CurWorksheet.Cells(11, 2) = NumFacture
        counter = counter + 1
        End If
    Next CurWorksheet
End Sub
