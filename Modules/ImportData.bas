Attribute VB_Name = "ImportData"
Public Sub ImportJSONData()
    Call LogMessage.SendLogMessage("ImportData")

    Dim Path, msg As String: Path = "": msg = ""
    Dim fileDiag As FileDialog: Set fileDiag = Application.FileDialog(msoFileDialogFilePicker)
    Dim json As Object
    
    
    With fileDiag
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add description:="Import Files", Extensions:="*.json"
        .Title = "Select the File ... "
        .InitialFileName = GetLocalPath(ThisWorkbook.Path) & Application.PathSeparator
        If .Show = -1 Then Path = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1) Else Exit Sub
    End With
    
    On Error Resume Next
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    
    ProgressBar_Form.Show vbModeless
    
    ProgressBar_Form.Label1.caption = "Importing Project data... Please wait..."
    ProgressBar_Form.Repaint
    
    If InStr(Path, ".json") Then
        Set fso = CreateObject("Scripting.FileSystemObject")
        Set tso = fso.OpenTextFile(Path)
        If tso Is Nothing Then
            MsgBox "Sometimes theres an issue importing the json from the onedrive when the Control file is also on the onedrive, try again after moving the project json to a local directory (like downloads)"
            ProgressBar_Form.Hide
            Application.ScreenUpdating = True
            Application.EnableEvents = True
            Exit Sub
        End If
        Set json = JsonConverter.ParseJson(tso.ReadAll)
        tso.Close
        Set tso = Nothing
        Set fso = Nothing
        
        If TypeName(json) = "Collection" Then
            MsgBox "Please select a spidacalc project json, you can find this by going to ""Project>Export>Project Json..."" on your spidacalc file."
            ProgressBar_Form.Hide
            Application.ScreenUpdating = True
            Application.EnableEvents = True
            Exit Sub
        End If
        
        Dim jsonType As String: jsonType = ""
        
        If json.exists("date") Then
            jsonType = "Spida"
        ElseIf json.exists("connections") Then
            jsonType = "Katapult"
        Else
            MsgBox "Please select a spidacalc project json, you can find this by going to ""Project>Export>Project Json..."" on your spidacalc file."
            ProgressBar_Form.Hide
            Application.ScreenUpdating = True
            Application.EnableEvents = True
            Exit Sub
        End If
    
        Call ClearData
        
        Dim wire As wire
        Dim project As project:
        
        If (jsonType = "Spida") Then
            Set project = UtilitiesSpidaCalc.InitProjectFromSpidaJson(json)
            Call project.fillImportDataFormat
        ElseIf jsonType = "Katapult" Then
            Set project = UtilitiesKatapult.InitProjectFromKatapultJson(json)
            Call project.fillImportDataFormat
        End If
    End If
    
    
    If Utilities.isMKRPermit(project.Permit) Then
        ThisWorkbook.sheets("Control").Range("MODE").value = "MAKE READY"
        ThisWorkbook.sheets("MKR SAP").visible = True
        ThisWorkbook.sheets("SI SAP").visible = False
    Else
        ThisWorkbook.sheets("Control").Range("MODE").value = "SYSTEM IMPROVEMENT"
        ThisWorkbook.sheets("MKR SAP").visible = False
        ThisWorkbook.sheets("SI SAP").visible = True
    End If
    
    ProgressBar_Form.Hide
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
End Sub

Public Sub ClearData()

    ThisWorkbook.sheets("Collection").cells.Clear
    ThisWorkbook.sheets("Job Info").cells.Clear
    ThisWorkbook.sheets("Span").cells.Clear
    ThisWorkbook.sheets("Span.Power Circuit").cells.Clear
    ThisWorkbook.sheets("Span.Communication").cells.Clear
    ThisWorkbook.sheets("Anchor").cells.Clear
    ThisWorkbook.sheets("Anchor.Guys").cells.Clear
    ThisWorkbook.sheets("Equipment").cells.Clear
    ThisWorkbook.sheets("Control").Range("PHOTODIR").value = ""
    
End Sub
