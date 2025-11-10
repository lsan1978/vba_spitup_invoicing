Attribute VB_Name = "Module12"
Sub SaveAsPDF()
    
    Dim saveLocation1 As String
    Dim saveLocation2 As String
    Dim saveLocation3 As String
    Dim saveLocation As String
    Dim CurWorksheet As Worksheet
    saveLocation1 = "C:\spitup\"
    If (Month(Now) - 1 = 0) Then
    saveLocation3 = "_12-" & Year(Now) - 1
    ElseIf (Month(Now) - 1 < 10) Then
    
    saveLocation3 = "_0" & Month(Now) - 1 & "-" & Year(Now)
    Else
    saveLocation3 = "_" & Month(Now) - 1 & "-" & Year(Now)
    End If
    
    For Each CurWorksheet In ActiveWorkbook.Worksheets
    If CurWorksheet.Index > 4 Then
        saveLocation2 = CurWorksheet.Cells(3, 5).Value & saveLocation3 & ".pdf"
        saveLocation = saveLocation1 & saveLocation2
        CurWorksheet.ExportAsFixedFormat Type:=xlTypePDF, _
        Filename:=saveLocation, _
        IgnorePrintAreas:=True
     End If
     
        

    Next CurWorksheet

End Sub

