Attribute VB_Name = "ExportPDS"
Sub ExportAllPDS()
    Call LogMessage.SendLogMessage("ExportPDS")

    Dim fileDiag As FileDialog
    Set fileDiag = Application.FileDialog(msoFileDialogFolderPicker)
    With fileDiag
        .AllowMultiSelect = False
        .Title = "Select a folder "
        .InitialFileName = GetLocalPath(ThisWorkbook.Path) & Application.PathSeparator
        If .Show = -1 Then outputPath = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1) & Application.PathSeparator Else Exit Sub
    End With
    
    Dim Sheet As Worksheet
    
    On Error Resume Next
    
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ProgressBar_Form.Show vbModeless
    
    ProgressBar_Form.Label1.caption = "Exporting Pole Detail Sheets... Please wait..."
    ProgressBar_Form.Repaint

    Application.ScreenUpdating = True
    
    Dim project As project: Set project = New project
    
    Dim sheetTotal As Integer: sheetTotal = 0
    For Each Sheet In ThisWorkbook.sheets
        If Sheet.name <> "4 Spans" And Sheet.name <> "8 Spans" And Sheet.name <> "12 Spans" Then
            If Sheet.cells(2, 2).value = "Notification:" Then
                sheetTotal = sheetTotal + 1
                Sheet.Activate
                Sheet.Range("A1").Select
            End If
        End If
    Next Sheet
    
    ThisWorkbook.sheets("Control").Activate
    
    Application.ScreenUpdating = False

    Dim sheetCount As Integer: sheetCount = 0
    Dim tempWb As Workbook
    Dim fileName As String
    Dim fullPath As String
    For Each Sheet In ThisWorkbook.sheets
        If Sheet.name <> "4 Spans" And Sheet.name <> "8 Spans" And Sheet.name <> "12 Spans" And Sheet.cells(2, 2).value = "Notification:" Then
            fullPath = "": fileName = ""
            If Sheet.Range("DL") <> "" And project.mode = "SYSTEM IMPROVEMENT" Then
                fileName = "PDS LOC " & fixIllegalCharacters(Sheet.Range("DL"))
            Else
                fileName = "M1P" & fixIllegalCharacters(Sheet.Range("POLENUM").text) & "_" & fixIllegalCharacters(Sheet.Range("CEID").text) & "_" & fixIllegalCharacters(Sheet.Range("PERMIT").text)
            End If
            fullPath = outputPath & fileName & ".xlsx"
            Call Figures.clearSheetFigures(Sheet)
            Sheet.Copy
            
            For Each wb In Application.Workbooks
                If wb.fullName = fullPath Then wb.Close savechanges:=True
            Next wb
            
            Set tempWb = ActiveWorkbook
            Call addSensitivityLabel(tempWb)
            
            tempWb.SaveAs fileName:=fullPath, FileFormat:=xlOpenXMLWorkbook
            tempWb.Close savechanges:=True
            
            sheetCount = sheetCount + 1
            ProgressBar_Form.Label1.caption = "Exporting Pole Detail Sheets... " & sheetCount & " sheets exported.."
            ProgressBar_Form.Repaint
            
        End If
    Next Sheet
    
    ProgressBar_Form.Hide
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
End Sub

Private Function fixIllegalCharacters(str As String) As String
    str = Replace(str, "<", "")
    str = Replace(str, ">", "")
    str = Replace(str, ":", "")
    str = Replace(str, """", "")
    str = Replace(str, "/", "")
    str = Replace(str, "\", "")
    str = Replace(str, "|", "")
    str = Replace(str, "?", "")
    str = Replace(str, "*", "")
    
    fixIllegalCharacters = str
End Function

Sub ExportSinglePDS()

    Dim Sheet As Worksheet

    Call LogMessage.SendLogMessage("ExportSinglePDS")
    
    Set Sheet = Application.ActiveSheet()
    If Sheet.name = "4 Spans" Or Sheet.name = "8 Spans" Or Sheet.name = "12 Spans" Or Sheet.cells(2, 2).value <> "Notification:" Then
        MsgBox "You need to have a pole detail sheet active to run this script."
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Exit Sub
    End If

    Dim fileDiag As FileDialog
    Set fileDiag = Application.FileDialog(msoFileDialogFolderPicker)
    With fileDiag
        .AllowMultiSelect = False
        .Title = "Select a folder "
        .InitialFileName = GetLocalPath(ThisWorkbook.Path) & Application.PathSeparator
        If .Show = -1 Then outputPath = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1) & Application.PathSeparator Else Exit Sub
    End With
    
    On Error Resume Next
    
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ProgressBar_Form.Show vbModeless
    
    ProgressBar_Form.Label1.caption = "Exporting Pole Detail Sheet... Please wait..."
    ProgressBar_Form.Repaint

    Application.ScreenUpdating = True
    Sheet.Range("A1").Select
    Application.ScreenUpdating = False

    Dim project As project: Set project = New project

    Dim tempWb As Workbook
    Dim fileName As String
    Dim fullPath As String
    If Sheet.name <> "4 Spans" And Sheet.name <> "8 Spans" And Sheet.name <> "12 Spans" And Sheet.cells(2, 2).value = "Notification:" Then
        If Sheet.Range("DL") <> "" And project.mode = "SYSTEM IMPROVEMENT" Then
            fileName = "PDS LOC " & fixIllegalCharacters(Sheet.Range("DL"))
        Else
            fileName = "M1P" & fixIllegalCharacters(Sheet.Range("POLENUM").text) & "_" & fixIllegalCharacters(Sheet.Range("CEID").text) & "_" & fixIllegalCharacters(Sheet.Range("PERMIT").text)
        End If
        fullPath = outputPath & fileName & ".xlsx"
        
        For Each wb In Application.Workbooks
            If wb.fullName = fullPath Then wb.Close savechanges:=True
        Next wb
        
        Call Figures.clearSheetFigures(Sheet)
        Sheet.Copy
        Set tempWb = ActiveWorkbook
        
        tempWb.SaveAs fileName:=fullPath, FileFormat:=xlOpenXMLWorkbook
        tempWb.Close savechanges:=True
        
    End If
    
    'ThisWorkbook.sheets("Control").Activate
    
    ProgressBar_Form.Hide
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
End Sub


