Attribute VB_Name = "Module19"
Sub listofxlsfiles()
Dim CurWorksheet As Worksheet
Dim saveLocation1 As String
    Dim saveLocation2 As String
    Dim saveLocation As String
    Dim saveLocation3 As String
    Dim l As Variant
    Dim Original As Workbook
    Dim cnt As Variant
    Set Original = ActiveWorkbook
    saveLocation1 = "C:\spitup\"
    If (Month(Now) - 1 = 0) Then
    saveLocation3 = "_12-" & Year(Now) - 1
    ElseIf (Month(Now) - 1 < 10) Then
    
    saveLocation3 = "_0" & Month(Now) - 1 & "-" & Year(Now)
    Else
    saveLocation3 = "_" & Month(Now) - 1 & "-" & Year(Now)
    End If
'Ouverture du fichier
    Set r = Application.InputBox("sélectionner la première cellule qui doit recevoir un nom de fichier", Type:=8)
    If r.count > 1 Then Exit Sub
    l = 1
    cnt = 3
    For Each CurWorksheet In ActiveWorkbook.Worksheets
        If CurWorksheet.Index > 4 Then
        Debug.Print CurWorksheet.Index
        
        medecin = ActiveWorkbook.Worksheets(3).Cells(cnt, 1).Value
        
       
        saveLocation2 = CurWorksheet.Cells(3, 5).Value & saveLocation3 & ".xlsx"
        saveLocation = saveLocation1 & saveLocation2
        r.Cells(l, 1) = saveLocation
        
        
        
        
        l = l + 1
        cnt = cnt + 1
        End If
        
        
    Next CurWorksheet

End Sub
