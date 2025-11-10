Attribute VB_Name = "Module24"
Function SortantOuiNon(medecin As Variant)


Dim ListeMedecin As Variant
Dim LigneMedecin As Variant
Dim LigneMedecin2 As Variant
Dim plage As Range
Dim NbreMedecin As Variant
Dim Formule As Variant
Dim Forfait As Variant
Dim PrixAgenda As Variant
Dim AppelsInclus As Variant
Dim Sortant As Variant
Dim NbreAppelsMedecin As Variant
Dim NbreTotalAppels As Variant
Dim rng As Range
Dim incoming As Variant
Dim NbreDepassement As Variant

ListeMedecin = Worksheets(2).Range("B:B").Value




LigneMedecin = 1
While (InStr(1, ListeMedecin(LigneMedecin, 1), medecin, vbTextCompare) = 0)
LigneMedecin = LigneMedecin + 1
Wend

Sortant = Worksheets(2).Cells(LigneMedecin, 3).Value





If (Sortant <> "") Then

SortantOuiNon = 1

Else

SortanttOuiNon = 0

End If

End Function




