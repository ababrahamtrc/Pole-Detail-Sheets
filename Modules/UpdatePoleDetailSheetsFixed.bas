Attribute VB_Name = "UpdatePoleDetailSheetsFixed"
'hi
Public Sub FixedUpdatePDS()
    Dim http As Object: Set http = CreateObject("MSXML2.XMLHTTP")
    Dim url As String: url = "https://api.github.com/repos/ababrahamtrc/Pole-Detail-Sheets/contents/"
    Dim folder As Variant
    Dim file As Object
    Dim fileName As String, sheetName As String, newCode As String
    Dim visible As Boolean
    Dim temp As Worksheet
    
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    On Error Resume Next
    Set vbProj = ThisWorkbook.VBProject
    On Error GoTo 0

    If vbProj Is Nothing Then
        MsgBox _
            "Access to the VBA project is disabled." & vbCrLf & vbCrLf & _
            "To enable it:" & vbCrLf & _
            "1. Open Excel Options" & vbCrLf & _
            "2. Select Trust Center" & vbCrLf & _
            "3. Click Trust Center Settings" & vbCrLf & _
            "4. Select Macro Settings" & vbCrLf & _
            "5. Enable 'Trust access to the VBA project object model'" & vbCrLf & _
            "6. Restart Excel" & vbCrLf & vbCrLf & _
            "Then run this again.", _
            vbCritical, _
            "VBA Project Access Required"
        Exit Sub
    End If
    
    Folders = Array("UserForms", "Modules", "ClassModules")
    Call LoadingBar_Form.InitProgress(0, True)
    For Each folder In Folders
        http.Open "GET", url & folder, False
        http.SetRequestHeader "User-Agent", "ExcelVBA"
        http.Send
 
        If http.status = 200 Then
            Set Files = JsonConverter.ParseJson(http.ResponseText)
            Call LoadingBar_Form.InitProgress(Files.count)
            For Each file In Files
                fileName = CStr(file("name"))
                Call LoadingBar_Form.UpdateProgress(fileName, "Downloading")
                SleepMS 100
                If Not DownloadFile(file) Then
                    Call LoadingBar_Form.FinishProgress
                    Exit Sub
                End If
                If LoadingBar_Form.gTotal = 0 Then Exit Sub
            Next file
 
            Call LoadingBar_Form.InitProgress(Files.count)
            For Each file In Files
                fileName = CStr(file("name"))
                Call LoadingBar_Form.UpdateProgress(fileName, "Syncing")
                If InStr(fileName, ".frm") > 0 Or InStr(fileName, ".bas") > 0 Or InStr(fileName, ".cls") > 0 Then
                    Call RemoveComponent(fileName)
                    SleepMS 100
                    Call ImportModuleFile(fileName)
                End If
                If LoadingBar_Form.gTotal = 0 Then Exit Sub
            Next file
        Else
            MsgBox "Updated failed: " & http.status & vbLf & JsonConverter.ParseJson(http.ResponseText)("message")
            Call LoadingBar_Form.FinishProgress
            Exit Sub
        End If
    Next folder
    http.Open "GET", url & "SheetModules", False
    http.SetRequestHeader "User-Agent", "ExcelVBA"
    http.Send
    If http.status = 200 Then
        Set Files = JsonConverter.ParseJson(http.ResponseText)
        Call LoadingBar_Form.InitProgress(Files.count)
        For Each file In Files
            fileName = CStr(file("name"))
            Call LoadingBar_Form.UpdateProgress(fileName, "Downloading")
            If LoadingBar_Form.gTotal = 0 Then Exit Sub
            SleepMS 100
            If Not DownloadFile(file) Then
                Call LoadingBar_Form.FinishProgress
                Exit Sub
            End If
        Next file
        Call LoadingBar_Form.InitProgress(Files.count)
        For Each file In Files
            fileName = CStr(file("name"))
            Call LoadingBar_Form.UpdateProgress(fileName, "Syncing")
            newCode = StripClassHeader(ReadFile(fileName))
            sheetName = Left(fileName, InStr(fileName, ".") - 1)
            Call ReplaceThisWorkbookCode(sheetName, newCode)
            If LoadingBar_Form.gTotal = 0 Then Exit Sub
        Next file
    Else
        MsgBox "Updated failed: " & http.status & vbLf & JsonConverter.ParseJson(http.ResponseText)("message")
        Exit Sub
    End If
    Dim manifest As Object
    http.Open "GET", url & "Sheets", False
    http.SetRequestHeader "User-Agent", "ExcelVBA"
    http.Send
    If http.status = 200 Then
        Set Files = JsonConverter.ParseJson(http.ResponseText)
        Call LoadingBar_Form.InitProgress(Files.count)
        For Each file In Files
            fileName = CStr(file("name"))
            Call LoadingBar_Form.UpdateProgress(fileName, "Downloading")
            SleepMS 100
            If Not DownloadFile(file) Then
                Call LoadingBar_Form.FinishProgress
                Exit Sub
            End If
            If fileName = "manifest.json" Then
                Set manifest = JsonConverter.ParseJson(ReadFile(fileName))
            End If
            If LoadingBar_Form.gTotal = 0 Then Exit Sub
        Next file
        Call LoadingBar_Form.InitProgress(Files.count)
        Set temp = ThisWorkbook.sheets.Add()
        temp.name = "Temp"
        For Each file In Files
            fileName = CStr(file("name"))
            Call LoadingBar_Form.UpdateProgress(fileName, "Syncing")
            If fileName <> "manifest.json" Then
                visible = manifest(Left(fileName, InStr(fileName, ".") - 1))("visible")
                Call ImportExcelFile(fileName, visible)
            End If
            If LoadingBar_Form.gTotal = 0 Then Exit Sub
        Next file
        temp.Delete
    Else
        MsgBox "Updated failed: " & http.status & vbLf & JsonConverter.ParseJson(http.ResponseText)("message")
        Exit Sub
    End If
 
    Links = ThisWorkbook.LinkSources(Type:=xlLinkTypeExcelLinks)
    If Not isEmpty(Links) Then
        For i = LBound(Links) To UBound(Links)
            ThisWorkbook.BreakLink name:=Links(i), Type:=xlLinkTypeExcelLinks
        Next i
    End If

    Call ThisWorkbook.fixWorkbook

    ThisWorkbook.Worksheets("Control").Activate
 
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Debug.Print "Finished updating!"
End Sub
 
Public Function FixedDownloadFile(file As Object) As Boolean
    Dim http As Object, stream As Object
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", file("download_url"), False
    http.SetRequestHeader "User-Agent", "ExcelVBA"
    http.Send
    If http.status = 200 Then
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 1
        stream.Open
        stream.Write http.responseBody
        stream.saveToFile Environ("TEMP") & "\" & file("name"), 2
        stream.Close
        DownloadFile = True
        Debug.Print "successfully downloaded " & file("name")
    Else
        DownloadFile = False
        Debug.Print "failed to download " & file("name") & " " & http.status & vbLf & JsonConverter.ParseJson(http.ResponseText)("message")
    End If
End Function
 
Private Sub FixedImportModuleFile(fileName As String)
    Dim filepath As String
    filepath = Environ("TEMP") & "\" & fileName
    ThisWorkbook.VBProject.VBComponents.Import filepath
End Sub
 
Private Sub FixedImportExcelFile(fileName As String, visible As Boolean)
    Dim srcWb As Workbook
    Dim srcWs As Worksheet
    Dim oldWs As Worksheet
    Set srcWb = Workbooks.Open(Environ("TEMP") & "\" & fileName, UpdateLinks:=0)
    For Each srcWs In srcWb.sheets
        On Error Resume Next
        Set oldWs = ThisWorkbook.Worksheets(srcWs.name)
        
        If srcWs.name = "MKR SAP" Or srcWs.name = "SI SAP" Then
            srcWs.cells.Find("# of Poles:").offSet(0, 1).value = oldWs.cells.Find("# of Poles:").offSet(0, 1).value
            srcWs.cells.Find("Address:").offSet(0, 1).value = oldWs.cells.Find("Address:").offSet(0, 1).value
            srcWs.cells.Find("Due Date:").offSet(0, 1).value = oldWs.cells.Find("Due Date:").offSet(0, 1).value
            For i = 0 To 3
                Set cell1 = srcWs.cells.Find("JUC/PC:").offSet(i, 0)
                Set cell2 = oldWs.cells.Find("JUC/PC:").offSet(i, 0)
                For j = 0 To 2
                    Set cell1 = cell1.offSet(0, 1)
                    Set cell2 = cell2.offSet(0, 1)
                    cell1.value = cell2.value
                Next j
            Next i

            Dim sourceCell As Range
            Dim targetCell As Range
            Dim sourceValue As Range
            Dim targetValue As Range
            LastRow = oldWs.cells(oldWs.Rows.count, "A").End(xlUp).row
            For Each sourceCell In oldWs.Range("A1:A" & LastRow)
                If Not sourceCell.offSet(0, 1).HasFormula Then
                    If Len(sourceCell.value) > 0 Then
                        Set targetCell = srcWs.cells.Find( _
                            What:=sourceCell.value, _
                            LookIn:=xlValues, _
                            LookAt:=xlWhole, _
                            MatchCase:=False)
            
                        If Not targetCell Is Nothing Then
                            targetCell.offSet(0, 1).value = sourceCell.offSet(0, 1).value
                        End If
                    End If
                End If
            Next sourceCell
            
            If RangeNameExists(oldWs, "EMPTYCOLOR") And RangeNameExists(srcWs, "EMPTYCOLOR") Then
                Set sourceValue = oldWs.Range("EMPTYCOLOR")
                Set targetValue = srcWs.Range("EMPTYCOLOR")
                    
                Call CopyCellValueAndFormat(sourceValue, targetValue)

                For i = 1 To srcWs.cells.FormatConditions.count
                    Set fc = srcWs.cells.FormatConditions(i)
                    fc.Interior.color = srcWs.Range("EMPTYCOLOR").Interior.color
                Next i
            End If
            
            For i = 1 To 100
                If RangeNameExists(oldWs, "COLOR" & i) And RangeNameExists(srcWs, "COLOR" & i) Then
                    Set sourceValue = oldWs.Range("COLOR" & i).offSet(0, 1)
                    Set targetValue = srcWs.Range("COLOR" & i).offSet(0, 1)
                    
                    Call CopyCellValueAndFormat(sourceValue, targetValue)
                Else
                    Exit For
                End If
            Next i
            
            If srcWs.name = "MKR SAP" Then
                LastRow = oldWs.cells(oldWs.Rows.count, "P").End(xlUp).row
                For Each sourceCell In oldWs.Range("P26:P" & LastRow)
                    If Not sourceCell.offSet(0, 1).HasFormula Then
                        If Len(sourceCell.value) > 0 Then
                            Set targetCell = srcWs.cells.Find( _
                                What:=sourceCell.value, _
                                LookIn:=xlValues, _
                                LookAt:=xlWhole, _
                                MatchCase:=False)
                
                            If Not targetCell Is Nothing Then
                                targetCell.offSet(0, 1).value = sourceCell.offSet(0, 1).value
                            End If
                        End If
                    End If
                Next sourceCell
            ElseIf srcWs.name = "SI SAP" Then
                LastRow = oldWs.cells(oldWs.Rows.count, "P").End(xlUp).row
                For Each sourceCell In oldWs.Range("P25:P" & LastRow)
                    If Not sourceCell.offSet(0, 1).HasFormula Then
                        If Len(sourceCell.value) > 0 Then
                            Set targetCell = srcWs.cells.Find( _
                                What:=sourceCell.value, _
                                LookIn:=xlValues, _
                                LookAt:=xlWhole, _
                                MatchCase:=False)
                
                            If Not targetCell Is Nothing Then
                                targetCell.offSet(0, 1).value = sourceCell.offSet(0, 1).value
                            End If
                        End If
                    End If
                Next sourceCell
            End If
        ElseIf srcWs.name = "Control" Then
            If RangeNameExists(oldWs, "MODE") And RangeNameExists(srcWs, "MODE") Then
                Set sourceValue = oldWs.Range("MODE")
                Set targetValue = srcWs.Range("MODE")
                    
                Call CopyCellValueAndFormat(sourceValue, targetValue)
            End If
        
            If RangeNameExists(oldWs, "NAME") And RangeNameExists(srcWs, "NAME") Then
                Set sourceValue = oldWs.Range("NAME")
                Set targetValue = srcWs.Range("NAME")
                    
                Call CopyCellValueAndFormat(sourceValue, targetValue)
            End If
            
            If RangeNameExists(oldWs, "PHONE") And RangeNameExists(srcWs, "PHONE") Then
                Set sourceValue = oldWs.Range("PHONE")
                Set targetValue = srcWs.Range("PHONE")
                    
                Call CopyCellValueAndFormat(sourceValue, targetValue)
            End If
            
            If RangeNameExists(oldWs, "EMAIL") And RangeNameExists(srcWs, "EMAIL") Then
                Set sourceValue = oldWs.Range("EMAIL")
                Set targetValue = srcWs.Range("EMAIL")
                    
                Call CopyCellValueAndFormat(sourceValue, targetValue)
            End If
            
            If RangeNameExists(oldWs, "CCEMAILS") And RangeNameExists(srcWs, "CCEMAILS") Then
                Set sourceValue = oldWs.Range("CCEMAILS")
                Set targetValue = srcWs.Range("CCEMAILS")
                    
                Call CopyCellValueAndFormat(sourceValue, targetValue)
            End If
            
            If RangeNameExists(oldWs, "Default_Color" & i) And RangeNameExists(srcWs, "Default_Color" & i) Then
                Set sourceValue = oldWs.Range("Default_Color").offSet(0, 1)
                Set targetValue = srcWs.Range("Default_Color").offSet(0, 1)
                    
                Call CopyCellValueAndFormat(sourceValue, targetValue)
            End If
            
            
            If RangeNameExists(oldWs, "NJUNSCODES") And RangeNameExists(srcWs, "NJUNSCODES") Then
                For i = 0 To 26
                    For j = 0 To 1
                        Set sourceValue = oldWs.Range("NJUNSCODES").offSet(i, j)
                        Set targetValue = srcWs.Range("NJUNSCODES").offSet(i, j)
                        
                        Call CopyCellValueAndFormat(sourceValue, targetValue)
                    Next j
                Next i
            End If
            
            For i = 1 To 100
                If RangeNameExists(oldWs, "COLOR" & i) And RangeNameExists(srcWs, "COLOR" & i) Then
                    Set sourceValue = oldWs.Range("COLOR" & i).offSet(0, 1)
                    Set targetValue = srcWs.Range("COLOR" & i).offSet(0, 1)
                    
                    Call CopyCellValueAndFormat(sourceValue, targetValue)
                Else
                    Exit For
                End If
            Next i
        ElseIf srcWs.name = "Tree ROW" Then
            If RangeNameExists(oldWs, "PERMIT") And RangeNameExists(srcWs, "PERMIT") Then
                Set sourceValue = oldWs.Range("PERMIT")
                Set targetValue = srcWs.Range("PERMIT")
                    
                targetValue.value = sourceValue.value
            End If
            
            If RangeNameExists(oldWs, "NOTIF") And RangeNameExists(srcWs, "NOTIF") Then
                Set sourceValue = oldWs.Range("NOTIF")
                Set targetValue = srcWs.Range("NOTIF")
                    
                targetValue.value = sourceValue.value
            End If
            
            If RangeNameExists(oldWs, "FS") And RangeNameExists(srcWs, "FS") Then
                Set sourceValue = oldWs.Range("FS")
                Set targetValue = srcWs.Range("FS")
                    
                targetValue.value = sourceValue.value
            End If
            
            If RangeNameExists(oldWs, "DATE") And RangeNameExists(srcWs, "DATE") Then
                Set sourceValue = oldWs.Range("DATE")
                Set targetValue = srcWs.Range("DATE")
                    
                targetValue.value = sourceValue.value
            End If
            
            If RangeNameExists(oldWs, "FTC") And RangeNameExists(srcWs, "FTC") Then
                Set sourceValue = oldWs.Range("FTC")
                Set targetValue = srcWs.Range("FTC")
                
                targetValue.value = sourceValue.value
            End If
        End If
        
        If Not oldWs Is Nothing Then oldWs.Delete
        On Error GoTo 0
        srcWs.Copy Before:=ThisWorkbook.sheets(1)
        Set srcWs = ThisWorkbook.Worksheets(Left(fileName, InStr(fileName, ".") - 1))
        Application.Calculation = xlCalculationAutomatic
        For Each c In srcWs.UsedRange.cells
            If c.HasFormula Then
                c.Formula = c.Formula
            End If
        Next c
        Application.CalculateFullRebuild
        If Not visible Then srcWs.visible = xlSheetHidden
        srcWs.Protect _
            Password:="", _
            DrawingObjects:=False, _
            Contents:=True, _
            Scenarios:=False, _
            AllowFormattingCells:=True, _
            AllowFormattingColumns:=True, _
            AllowFormattingRows:=True, _
            AllowInsertingColumns:=False, _
            AllowInsertingRows:=False, _
            AllowDeletingColumns:=False, _
            AllowDeletingRows:=False
    Next srcWs
    srcWb.Close False
End Sub

Private Sub FixedCopyCellValueAndFormat(sourceCell As Range, targetCell As Range)

    sourceCell.Copy
    targetCell.PasteSpecial Paste:=xlPasteFormats

    targetCell.value = sourceCell.value

    Application.CutCopyMode = False

End Sub

Public Function FixedRangeNameExists(sheet As Worksheet, rngAddress As String) As Boolean
    Dim v As Variant
    
    v = sheet.Evaluate("ISREF(" & rngAddress & ")")
    
    RangeNameExists = (VarType(v) = vbBoolean And v = True)
End Function
 
Private Sub FixedRemoveComponent(compName As String)
    Dim vbComp As Object
    On Error Resume Next
    Set vbComp = ThisWorkbook.VBProject.VBComponents(Left(compName, InStr(compName, ".") - 1))
    On Error GoTo 0
 
    If Not vbComp Is Nothing Then
        ThisWorkbook.VBProject.VBComponents.Remove vbComp
    End If
End Sub
 
Private Function FixedStripClassHeader(codeText As String) As String
    Dim lines() As String
    Dim i As Long
    Dim result As String
    lines = Split(codeText, vbCrLf)
    For i = 0 To UBound(lines)
        If Left(lines(i), 10) <> "Attribute " And _
           Left(lines(i), 7) <> "VERSION" And _
           Left(lines(i), 5) <> "BEGIN" And _
           Left(Trim(lines(i)), 21) <> "MultiUse = -1  'True" And _
           Left(lines(i), 3) <> "END" Then
            result = result & lines(i) & vbCrLf
        End If
    Next i
    StripClassHeader = result
End Function
 
Private Sub FixedReplaceThisWorkbookCode(sheetName As String, newCode As String)
    Dim cm As Object
    Set cm = ThisWorkbook.VBProject.VBComponents(sheetName).CodeModule
    cm.DeleteLines 1, cm.CountOfLines
    cm.AddFromString newCode
End Sub
 
Public Function FixedReadFile(fileName As String) As String
    With CreateObject("Scripting.FileSystemObject")
        filepath = Environ("TEMP") & "\" & fileName
        ReadFile = .OpenTextFile(filepath, 1).ReadAll
    End With
End Function
 
Public Sub FixedSleepMS(ms As Long)
    Dim endTime As Double
    endTime = Timer + ms / 1000
    Do While Timer < endTime
        DoEvents
    Loop
End Sub
 
Public Function FixedgetVersion() As Variant
    Dim url As String: url = "https://api.github.com/repos/ababrahamtrc/Pole-Detail-Sheets/contents/manifest.json"
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", url, False
    http.SetRequestHeader "Accept", "application/vnd.github+json"
    http.Send
    If http.status <> 200 Then
        MsgBox "Failed to download manifest: " & http.status & vbLf & JsonConverter.ParseJson(http.ResponseText)("message")
        Exit Function
    End If
    Set manifest = JsonConverter.ParseJson(http.ResponseText)
    sha = manifest("sha")
    base64Content = manifest("content")
    decoded = Base64Decode(base64Content)
    Set manifest = JsonConverter.ParseJson(decoded)
    getVersion = Array(manifest("version"), manifest("versionChanges"))
End Function
 
Public Sub FixedCheckVersion(Optional ignore As Boolean)
    Dim workBookVersion As String
    Dim workBookVersionCell As Range
    Dim version() As Variant
    version = getVersion()
 
    ThisWorkbook.sheets("Control").Unprotect
    Set workBookVersionCell = ThisWorkbook.sheets("Control").cells(1, 2)
    workBookVersion = Replace(workBookVersionCell, "Version ", "")
    If version(0) = workBookVersion Then
        workBookVersionCell.Interior.color = RGB(146, 208, 80)
        workBookVersionCell.offSet(0, -1).Interior.color = RGB(146, 208, 80)
        If Not ignore Then MsgBox "Version up to date!"
    Else
        workBookVersionCell.Interior.color = RGB(255, 0, 0)
        workBookVersionCell.offSet(0, -1).Interior.color = RGB(255, 0, 0)
        answer = MsgBox _
            ("=== OUTDATED POLE DETAIL SHEETS ===" & vbCrLf & vbCrLf & _
            "Your version:       Version " & workBookVersion & vbCrLf & _
            "Current version:  Version " & version(0) & vbCrLf & vbCrLf & _
            "Version changes: " & vbCrLf & version(1) & vbCrLf & vbCrLf & _
            "Do you wish to update to the current version?", _
            vbYesNoCancel + vbQuestion, "Update?")
        If answer = vbYes Then
            Call UpdatePoleDetailSheets.UpdatePDS
        Else
            workBookVersionCell.Interior.color = RGB(255, 0, 0)
            workBookVersionCell.offSet(0, -1).Interior.color = RGB(255, 0, 0)
        End If
    End If
    ThisWorkbook.sheets("Control").Protect _
        Password:="", _
        DrawingObjects:=False, _
        Contents:=True, _
        Scenarios:=False, _
        AllowFormattingCells:=True, _
        AllowFormattingColumns:=True, _
        AllowFormattingRows:=True, _
        AllowInsertingColumns:=False, _
        AllowInsertingRows:=False, _
        AllowDeletingColumns:=False, _
        AllowDeletingRows:=False
End Sub
 
Public Function FixedBase64Decode(ByVal base64String As String) As String
    Dim xml As Object
    Dim node As Object
    base64String = Replace(base64String, vbCr, "")
    base64String = Replace(base64String, vbLf, "")
    Set xml = CreateObject("MSXML2.DOMDocument.3.0")
    Set node = xml.createElement("b64")
    node.DataType = "bin.base64"
    node.text = base64String
    Base64Decode = StrConv(node.nodeTypedValue, vbUnicode)
End Function
 
Public Function FixedBase64Encode(text As String) As String
    Dim arrData() As Byte
    Dim xml As Object
    Dim node As Object
 
    arrData = StrConv(text, vbFromUnicode)
    Set xml = CreateObject("MSXML2.DOMDocument.3.0")
    Set node = xml.createElement("b64")
    node.DataType = "bin.base64"
    node.nodeTypedValue = arrData
 
    Base64Encode = Replace(node.text, vbLf, "")
End Function






