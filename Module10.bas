Attribute VB_Name = "Module10"
Function DepassementOuiNon(medecin As Variant)


Dim ListeMedecin As Variant
Dim LigneMedecin As Variant
Dim LigneMedecin2 As Variant
Dim plage As Range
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

ListeMedecin = Worksheets(2).Range("B:B").Value




LigneMedecin = 1
While (InStr(1, ListeMedecin(LigneMedecin, 1), medecin, vbTextCompare) = 0)
LigneMedecin = LigneMedecin + 1
Wend

Depassement = Worksheets(2).Cells(LigneMedecin, 8).Value





If (Depassement <> 0) Then

DepassementOuiNon = 1

Else

DepassementOuiNon = 0

End If

End Function



