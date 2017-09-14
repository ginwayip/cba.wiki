Private Sub Workbook_Open()
    'Application.DisplayAlerts = False
    Sheet1.Unprotect
    Sheet1.Range("A1:c3").ClearContents
    Sheet1.Cells(4, 2).Value = 0
    Sheet1.CommandButton1.Enabled = False
    Sheet1.CommandButton2.Enabled = False
    Sheet1.CommandButton3.Enabled = False
    Sheet1.CommandButton4.Enabled = False
    Sheet1.Protect
End Sub
