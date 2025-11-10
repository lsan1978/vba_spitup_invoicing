Attribute VB_Name = "Module25"
Sub CleanOutgoingHistory()
Dim x As Variant
Dim y As Variant
Dim z As Variant
Dim t As Variant
Dim appelant As Variant


Dim heure As Variant
Dim Minute As Variant
Sheets(4).Activate
ActiveSheet.Range("A2").Select

      
      Do Until IsEmpty(ActiveCell)
      
      
      
     
      
      
      
      x = ActiveCell.Offset(0, 3).Value
      
      
      If (InStr(1, x, "Bucci", vbTextCompare) <> 0) Then
      y = Replace(x, "Bucci", "Bucci Deleu")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      
      If (InStr(1, x, "Nonnon", vbTextCompare) <> 0) Then
      y = Replace(x, "Nonnon", "Nonnon - Loodts")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      If (InStr(1, x, "Lambert", vbTextCompare) <> 0) Then
      y = Replace(x, "Lambert", "Lambert Charline")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      If (InStr(1, x, "villette", vbTextCompare) <> 0) Then
      y = Replace(x, "villette", "Villette - Geurinckx")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      If (InStr(1, x, "Paro Liège", vbTextCompare) <> 0) Then
      y = Replace(x, "Paro Liège", "Paroliege")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      If (InStr(1, x, "Calicis Edgard", vbTextCompare) <> 0) Then
      y = Replace(x, "Calicis Edgard", "Edgard C.")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      If (InStr(1, x, "Edgard Calicis", vbTextCompare) <> 0) Then
      y = Replace(x, "Edgard Calicis", "Edgard C.")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      If (InStr(1, x, "Châtaignier", vbTextCompare) <> 0) Then
      y = Replace(x, "Châtaignier", "Châtaignier (Vuidar - Van Meenen - Werbrouck)")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      If (InStr(1, x, "Cle2web", vbTextCompare) <> 0) Then
      y = Replace(x, "Cle2web", "Clef2web")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      If (InStr(1, x, "Médinam", vbTextCompare) <> 0) Then
      y = Replace(x, "Médinam", "Medinam")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      If (InStr(1, x, "Régé", vbTextCompare) <> 0) Then
      y = Replace(x, "Régé", "Rege")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      
      
      If (InStr(1, x, "Dubois Lucie", vbTextCompare) <> 0) Then
      y = Replace(x, "Dubois Lucie", "Dubois Lucie ECCM")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      If (InStr(1, x, "Kenderesi Ferenc", vbTextCompare) <> 0) Then
      y = Replace(x, "Kenderesi Ferenc", "Kenderesi Ferenc - Bredart Catherine")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      If (InStr(1, x, "Bredart Catherine", vbTextCompare) <> 0) Then
      y = Replace(x, "Bredart Catherine", "Kenderesi Ferenc - Bredart Catherine")
      ActiveCell.Offset(0, 3).Value = y
      End If
      
      
      
      
      
      
      
      If (InStr(1, x, "Support SPITUP", vbTextCompare) <> 0) Then
      appelant = ActiveCell.Offset(0, 2).Value
      Debug.Print appelant
      If (InStr(1, appelant, "ENERGREEN", vbTextCompare) <> 0) Then
      y = Replace(x, "Support SPITUP", "Support Energreen")
      Debug.Print "Coucou", y
      ActiveCell.Offset(0, 3).Value = y
      End If
      End If
      
      
      
      ActiveCell.Offset(1, 0).Select
      
      
         
      Loop
End Sub


