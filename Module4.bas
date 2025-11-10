Attribute VB_Name = "Module4"
Function PrixForfait(medecin As Variant)

Dim ListeMedecin As Variant
Dim LigneMedecin As Variant
Dim NbreMedecin As Variant
Dim Forfait As Variant
Dim rng As Range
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

Forfait = Worksheets(2).Cells(LigneMedecin, 5).Value


If (Forfait <> 0) Then

PrixForfait = Forfait

Else

PrixForfait = 0

End If

End Function

