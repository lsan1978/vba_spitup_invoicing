Attribute VB_Name = "Module26"
Function NbreAppelsSortants(medecin As Variant)


Dim ListeMedecin As Variant
Dim LigneMedecin As Variant
Dim NbreMedecin As Variant
Dim Sortant As Variant
Dim Forfait As Variant
Dim PrixAppelSortant As Variant
Dim AppelsInclus As Variant
Dim Depassement As Variant
Dim NbreAppelsSortantsMedecin As Variant
Dim NbreTotalAppelsSortants As Variant
Dim rng As Range
Dim outgoing As Variant
Dim NbreDepassement As Variant
Dim MyRange As Range

Debug.Print medecin
Set MyRange = Worksheets(4).Range("A:A")
Set rng = Worksheets(2).Range("B:B")


Debug.Print medecin
NbreMedecin = Application.WorksheetFunction.CountA(rng) - 1



ListeMedecin = Worksheets(2).Range("B3:B" & NbreMedecin + 2).Value


LigneMedecin = 1
While (InStr(1, ListeMedecin(LigneMedecin, 1), medecin, vbTextCompare) = 0)
LigneMedecin = LigneMedecin + 1
Wend
LigneMedecin = LigneMedecin + 2

Sortant = Worksheets(2).Cells(LigneMedecin, 3).Value

PrixAppelSortant = Worksheets(2).Cells(1, 3).Value


outgoing = Worksheets(4).Range("D:D").Value

NbreTotalAppelsSortants = Application.WorksheetFunction.CountA(MyRange)



NbreAppelsSortantsMedecin = 0
For i = 1 To NbreTotalAppelsSortants
If (InStr(1, outgoing(i, 1), medecin, vbTextCompare) <> 0) Then
NbreAppelsSortantsMedecin = NbreAppelsSortantsMedecin + 1
End If
Next


NbreAppelsSortants = NbreAppelsSortantsMedecin









End Function


