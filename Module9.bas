Attribute VB_Name = "Module9"
Function ChangeNumFacture(numero As Variant)

Dim NumFacture As String
Dim NumFeuille As Variant
Dim rng As Range
Dim NbreFactures As Variant
Dim Test As String



With Application.Caller
NumFeuille = .Worksheet.Index
End With







NumFacture = Year(Date) & "/" & numero + NumFeuille - 3

ChangeNumFacture = NumFacture

End Function

