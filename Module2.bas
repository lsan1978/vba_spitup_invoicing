Attribute VB_Name = "Module2"
Function FactureMedecin(medecin As Variant)


Dim ListeMedecin As Variant
Dim LigneMedecin As Variant
Dim NbreMedecin As Variant
Dim Formule As Variant
Dim Forfait As Variant
Dim PrixAgenda As Variant
Dim AppelsInclus As Variant
Dim Depassement As Variant
Dim NbreAppelsMedecin As Variant
Dim NbreTotalAppels As Variant
Dim rng As Range
Dim incoming As Variant
Dim NbreDepassement As Variant
Dim MyRange As Range
Set MyRange = Worksheets(1).Range("A:A")
Set rng = Worksheets(2).Range("B:B")

NbreMedecin = Application.WorksheetFunction.CountA(rng) - 1



ListeMedecin = Worksheets(2).Range("B3:B" & NbreMedecin + 2).Value


LigneMedecin = 1
While (InStr(1, ListeMedecin(LigneMedecin, 1), medecin, vbTextCompare) = 0)
LigneMedecin = LigneMedecin + 1
Wend
LigneMedecin = LigneMedecin + 2

Formule = Worksheets(2).Cells(LigneMedecin, 4).Value
Forfait = Worksheets(2).Cells(LigneMedecin, 5).Value
PrixAgenda = Worksheets(2).Cells(LigneMedecin, 6).Value
AppelsInclus = Worksheets(2).Cells(LigneMedecin, 7).Value
Depassement = Worksheets(2).Cells(LigneMedecin, 8).Value


incoming = Worksheets(1).Range("D:D").Value

NbreTotalAppels = Application.WorksheetFunction.CountA(MyRange)

NbreAppelsMedecin = 0
For i = 1 To NbreTotalAppels
If (InStr(1, incoming(i, 1), medecin, vbTextCompare) <> 0) Then
NbreAppelsMedecin = NbreAppelsMedecin + 1
End If
Next
Debug.Print Formule; Forfait; PrixAgenda; AppelsInclus, Depassement; NbreAppelsMedecin

If (InStr(1, Formule, "forfait", vbTextCompare) <> 0) Then

FactureMedecin = Forfait + PrixAgenda


Else

If (NbreAppelsMedecin <= AppelsInclus) Then


FactureMedecin = Forfait + PrixAgenda

Else

FactureMedecin = Forfait + PrixAgenda + ((NbreAppelsMedecin - AppelsInclus) * Depassement)

End If

End If







End Function
