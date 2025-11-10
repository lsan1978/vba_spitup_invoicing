Attribute VB_Name = "Module7"
Function AgendaOuiNon(medecin As Variant)


Dim ListeMedecin As Variant
Dim LigneMedecin As Variant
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

PrixAgenda = Worksheets(2).Cells(LigneMedecin, 6).Value

If (PrixAgenda <> 0) Then

AgendaOuiNon = 1

Else

AgendaOuiNon = 0

End If

End Function


