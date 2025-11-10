Attribute VB_Name = "Module5"
Function NbreTotalAppelsMedecin(medecin As Variant)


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

incoming = Worksheets(1).Range("D:D").Value

NbreTotalAppels = Application.WorksheetFunction.CountA(MyRange)

NbreAppelsMedecin = 0
For i = 1 To NbreTotalAppels
If (InStr(1, incoming(i, 1), medecin, vbTextCompare) <> 0) Then
NbreAppelsMedecin = NbreAppelsMedecin + 1
End If
Next




NbreTotalAppelsMedecin = NbreAppelsMedecin












End Function

