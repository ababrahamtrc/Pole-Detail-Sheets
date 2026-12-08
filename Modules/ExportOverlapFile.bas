Attribute VB_Name = "ExportOverlapFile"
Sub GenerateOverlapFile()
    Dim token As String: token = GetToken
    If Not testToken(token) Then
        MsgBox "Invalid token, get an up to date one from GIS."
        Exit Sub
    End If

    On Error Resume Next

    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    Dim project As project: Set project = New project
    Call project.extractFromSheets
    
    filePath = GetLocalPath(ThisWorkbook.Path) & "\overlap.xlsx"
    If InStr(filePath, "sharepoint") > 0 Then filePath = Environ("USERPROFILE") & "\Downloads\overlap.xlsx"

    Dim statuses As New Collection
    With statuses
        .Add "Planned"
        .Add "Designed"
        .Add "Released for Construction"
        .Add "In Progress Construction"
        .Add "Field Complete"
        .Add "Completed"
        .Add "In Design"
    End With

    Dim statusColors As New Collection
    With statusColors
        .Add RGB(255, 255, 0), "planned"                        ' Yellow
        .Add RGB(112, 48, 160), "designed"                      ' Dark purple
        .Add RGB(173, 216, 230), "released for construction"    ' Light blue
        .Add RGB(0, 112, 192), "in progress construction"       ' Dark blue
        .Add RGB(144, 238, 144), "field complete"               ' Light green
        .Add RGB(0, 128, 0), "completed"                        ' Dark green
        .Add RGB(200, 160, 255), "in design"                    ' Light purple
    End With

    Dim wb As Workbook: Set wb = Workbooks.Add(xlWBATWorksheet)
    Dim ws As Worksheet: Set ws = wb.Worksheets(1)
    
    Dim jobAppearanceCounts As New scripting.Dictionary
    Dim poleJobs As New scripting.Dictionary
    
    Dim pole As pole
    Dim row As Integer, col As Integer
    For row = 1 To project.poles.count
        Set pole = project.poles(row)
        Set overlapJSON = getOverlapJSON(pole, token)
        ws.cells(row, 1).value = pole.poleNumber & vbLf & pole.existingCEID

        poleJobs.Add pole.poleNumber, New scripting.Dictionary
        For Each jsonFeature In overlapJSON("features")
            If jsonFeature.exists("attributes") Then
                If jsonFeature("attributes").exists("notification_number") Then
                    If jsonFeature("attributes")("notification_number") <> project.notification Then
                        If jsonFeature("attributes")("notification_number") <> "" Then
                            Dim jobCellValue As Collection: Set jobCellValue = New Collection
                            jobCellValue.Add jsonFeature("attributes")("projectcategory") & vbLf & statuses(jsonFeature("attributes")("status")) & vbLf & jsonFeature("attributes")("notification_number") & vbLf & "Planned " & jsonFeature("attributes")("plannedyear")
                            jobCellValue.Add statusColors(statuses(jsonFeature("attributes")("status")))
                        
                            poleJobs(pole.poleNumber).Add jsonFeature("attributes")("notification_number"), jobCellValue
                            
                            If Not jobAppearanceCounts.exists(jsonFeature("attributes")("notification_number")) Then jobAppearanceCounts.Add jsonFeature("attributes")("notification_number"), 0
                            jobAppearanceCounts(jsonFeature("attributes")("notification_number")) = jobAppearanceCounts(jsonFeature("attributes")("notification_number")) + 1
                        End If
                    End If
                End If
            End If
        Next jsonFeature
    Next row
    
    Set jobAppearanceCounts = SortDictionaryByValues(jobAppearanceCounts)
    
    row = 1
    For Each poleNumber In poleJobs
        col = 2
        For Each notification In jobAppearanceCounts
            If poleJobs(poleNumber).exists(notification) Then
                ws.cells(row, col).value = poleJobs(poleNumber)(notification)(1)
                ws.cells(row, col).Interior.color = poleJobs(poleNumber)(notification)(2)
                col = col + 1
            End If
        Next notification
        
        row = row + 1
    Next poleNumber
    
    With ws.UsedRange
        .Columns.ColumnWidth = 100
        .Columns.AutoFit
        .Rows.AutoFit
    End With
    
    For Each cell In ws.UsedRange.cells
        If cell.value <> "" Then
            With cell.Borders
                .LineStyle = xlContinuous
                .Weight = xlThin
                .color = vbBlack
            End With
        End If
    Next cell
    
    wb.SaveAs fileName:=filePath
    wb.Close
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "Finished Exporting Overlap Excel"
End Sub

Function SortDictionaryByValues(dict As Object) As Object

    Dim Values As Variant
    Dim i As Long, j As Long
    Dim temp As Variant
    Dim sorted As Object

    Set sorted = CreateObject("Scripting.Dictionary")
    sorted.CompareMode = dict.CompareMode

    If dict.count = 0 Then
        Set SortDictionaryByKeys = sorted
        Exit Function
    End If

    Values = dict.Values

    For i = LBound(Values) To UBound(Values) - 1
        For j = i + 1 To UBound(Values)

            If (StrComp(CStr(Values(i)), CStr(Values(j)), vbTextCompare) > 0) Then

                temp = Values(i)
                Values(i) = Values(j)
                Values(j) = temp

            End If

        Next j
    Next i

    For i = LBound(Values) To UBound(Values)
        sorted.Add Values(i), dict(Values(i))
    Next i

    Set SortDictionaryByValues = sorted

End Function

Function getOverlapJSON(pole As pole, token As String) As Object
    On Error GoTo errorHandler
    
    x1 = pole.x - 1
    y1 = pole.y - 1
    
    x2 = pole.x + 1
    y2 = pole.y + 1
    
    Dim bbox1 As String: bbox1 = x1 & "," & y1
    Dim bbox2 As String: bbox2 = x2 & "," & y2
    Dim bbox As String: bbox = bbox1 & "," & bbox2
    
    Dim url As String: url = "https://gis.consumersenergy.com/hosting/rest/services/Hosted/Electric_Work_Locations/FeatureServer/0/query?&outFields=*&returnGeometry=true&geometryType=esriGeometryEnvelope&geometry=" & bbox & "&spatialRel=esriSpatialRelIntersects&inSR=2253&outSR=2253+&f=json&token=" & token
    Debug.Print url

    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.Open "POST", url, False
    http.SetRequestHeader "Authorization", "Bearer " & token
    http.SetRequestHeader "Content-Type", "application/json"
    http.Send
    
    If http.status = 200 Then
        Set getOverlapJSON = JsonConverter.ParseJson(http.ResponseText)
    Else
        Set getOverlapJSON = Nothing
        Debug.Print "Error: " & http.status & " - " & http.StatusText
    End If
    
    Exit Function
    
errorHandler:
    MsgBox "HTTP Request Failed or Timed Out!" & vbCrLf & _
           "Error Number: " & Err.Number & vbCrLf & _
           "Description: " & Err.description, vbCritical
    
End Function

