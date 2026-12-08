Attribute VB_Name = "TreeROW"
Public Sub ExportTree()
    On Error Resume Next
    
    Call SendLogMessage("Tree ExportTree")
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Dim tree_ws As Worksheet
    Dim newWorkBook As Workbook
    Dim project As project: Set project = New project
    
    Call project.extractFromSheets
    
    Dim fileSaveName As Variant
    fileSaveName = Application.GetSaveAsFilename( _
        InitialFileName:=project.notification & " - Tree Work ROW Control Form", _
        filefilter:="Excel Files (*.xlsx), *.xlsx", _
        Title:="Select Location To Save Tree Work ROW Control Form")
        
    If fileSaveName = "False" Then
        MsgBox "Save operation was canceled."
        Exit Sub
    End If
    
    If Right(fileSaveName, 5) <> ".xlsx" Then
        fileSaveName = fileSaveName & ".xlsx"
    End If
    
    Set tree_ws = ThisWorkbook.sheets("Tree ROW")
    
    Dim lastRow, lastCol As Long
    
    lastRow = 200
    lastCol = 16
    
    Set newWorkBook = Workbooks.Add
    Set destWs = newWorkBook.Worksheets(1)
    Set copyRange = tree_ws.Range(tree_ws.cells(1, 1), tree_ws.cells(lastRow, lastCol))
    
    copyRange.Copy
    With destWs.Range("A1")
        .PasteSpecial xlPasteAll
        .PasteSpecial xlPasteColumnWidths
    End With
    
    For i = 1 To lastRow
        destWs.Rows(i).RowHeight = tree_ws.Rows(i).RowHeight
    Next i
    
    newWorkBook.SaveAs fileSaveName
    newWorkBook.Close savechanges:=True

    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    
    MsgBox "Finished Exporting Tree Work ROW Control Form"
End Sub

Public Sub clipboardPPRRParcelNumbers()
    On Error Resume Next
    
    Call SendLogMessage("Tree clipboardPPRRParcelNumbers")
    
    Dim tree_ws As Worksheet
    Set tree_ws = ThisWorkbook.sheets("Tree ROW")
    Dim lastRow As Long
    lastRow = tree_ws.cells(tree_ws.Rows.count, 1).End(xlUp).row
    
    Set parcels = New scripting.Dictionary
    Set poleNumbers = New scripting.Dictionary
    
    For Each cell In tree_ws.Range(tree_ws.cells(6, 18), tree_ws.cells(lastRow, 18))
        If SanitizeString(cell.value) <> "" Then
            If Not parcels.exists(SanitizeString(cell.value)) Then
                Set parcels(SanitizeString(cell.value)) = New Collection
            End If
            If Not poleNumbers.exists(Trim(tree_ws.cells(cell.row, 2)) & SanitizeString(cell.value)) Then
                poleNumbers.Add Trim(tree_ws.cells(cell.row, 2)) & SanitizeString(cell.value), Nothing
                parcels(SanitizeString(cell.value)).Add Trim(tree_ws.cells(cell.row, 2))
            End If
        End If
    Next cell
    
    pprrParcelNumbers = ""
    For Each parcel In parcels
        If pprrParcelNumbers <> "" Then pprrParcelNumbers = pprrParcelNumbers & vbLf
        pprrParcelNumbers = pprrParcelNumbers & parcel & " (for Pole " & parcels(parcel)(1)
        For i = 2 To parcels(parcel).count
            pprrParcelNumbers = pprrParcelNumbers & ", " & parcels(parcel)(i)
        Next i
        pprrParcelNumbers = pprrParcelNumbers & ")"
    Next parcel
    
    Dim DataObj As DataObject
    Set DataObj = New DataObject
    DataObj.SetText pprrParcelNumbers
    DataObj.PutInClipboard
    
    MsgBox ("Copied PPRR Parcel Numbers to clipboard.")
    
End Sub

Public Sub clipboardPPRRDetails()
    On Error Resume Next
    
    Call SendLogMessage("Tree clipboardPPRRDetails")
    
    Dim tree_ws As Worksheet
    Set tree_ws = ThisWorkbook.sheets("Tree Row")
    Dim lastRow As Long
    lastRow = tree_ws.cells(tree_ws.Rows.count, 1).End(xlUp).row
    
    Set poleNumbers = New scripting.Dictionary
    
    For Each cell In tree_ws.Range(tree_ws.cells(6, 18), tree_ws.cells(lastRow, 18))
        If SanitizeString(cell.value) <> "" Then
            If Not poleNumbers.exists(Trim(tree_ws.cells(cell.row, 2))) Then
                poleNumbers.Add Trim(tree_ws.cells(cell.row, 2)), Nothing
            End If
        End If
    Next cell
    
    pprrDetails = ""
    For Each pole In poleNumbers
        If pprrDetails <> "" Then pprrDetails = pprrDetails & vbLf
        pprrDetails = pprrDetails & "Pole " & pole & ") Tree trimming."
    Next pole
    
    pprrDetails = "Please see Document Warehouse for maps and pole numbers." & vbLf & "Do we have rights to do the following;" & vbLf & pprrDetails
    
    Dim DataObj As DataObject
    Set DataObj = New DataObject
    DataObj.SetText pprrDetails
    DataObj.PutInClipboard
    
    MsgBox ("Copied PPRR Details to clipboard.")
End Sub



Public Sub GetTreeWork()
    Call SendLogMessage("Tree GetTreeWork")
    
    Dim project As ProjectData: Set project = New ProjectData
    project.ExtractExcel
    
    Dim cell As Range
    Dim hourcost As Long
    Dim locations As Object
    Dim sap_ws As Worksheet
    Dim tree_ws As Worksheet
    Dim output As String
    Dim totalhours As Long
    Dim travelcost As Long
    
    Set sap_ws = ThisWorkbook.sheets("SAP MKR")
    Set data_ws = ThisWorkbook.sheets("DATA")
    Set tree_ws = ThisWorkbook.sheets("Tree Row")
    Set locations = CreateObject("Scripting.Dictionary")
    
    Set cell = data_ws.cells.Find("Cost/hr of tree work:")
    hourcost = data_ws.cells(cell.row, cell.Column + 1).value
    
    Dim forester As Boolean
    Dim row As Long
    row = 6
    Do While tree_ws.cells(row, 4).value <> ""
        hours = CDbl(tree_ws.cells(row, 17).value)
        If InStr(1, tree_ws.cells(row, 9).value, "Y", vbTextCompare) > 0 Then
            forester = True
        End If
        
        If locations.exists(tree_ws.cells(row, 4).value) Then
            locations(tree_ws.cells(row, 4).value) = locations(tree_ws.cells(row, 4).value) + hours
        Else
            locations.Add tree_ws.cells(row, 4).value, hours
        End If
        totalhours = totalhours + hours
        row = row + 1
    Loop
    
    If Not forester Then
        travelcost = hourcost
        If totalhours > 6 Then travelcost = hourcost + hourcost
    Else
        hourcost = data_ws.cells(cell.row + 1, cell.Column + 1).value
        If IsNumeric(tree_ws.cells.Range("Q4").value) Then travelcost = tree_ws.cells.Range("Q4").value * hourcost
    End If
    
    Dim total_cost As Double
    total_cost = 0
    Dim key As Variant
    For Each key In locations.keys
        Dim location_cost As Double
        location_cost = Round((hourcost * locations(key)) + (travelcost / locations.count), 2)
        total_cost = total_cost + location_cost
        If totalhours > 0 Then
            output = output & "LOC " & key & ": $" & Format(location_cost, "#,##0.00") & vbLf
        Else
            output = output & "LOC " & key & ":" & vbLf
        End If
    Next key
    
    If totalhours > 0 Then
        output = output & "Total Amount: $" & Format(total_cost, "#,##0") & ".00" & vbLf
    Else
        output = output & "Total Amount:" & vbLf
    End If
    
    If Len(output) > 0 Then
        Set cell = sap_ws.cells.Find("Designed by:")
        If forester Then
            output = output & "Per: " + "Forester" + "(" + GetForester() + ")"
        Else
            output = output & "Per: " + "Designer"
        End If
    End If

    If output = "" Then output = "N/A"
    
    Dim DataObj As DataObject
    Set DataObj = New DataObject
    DataObj.SetText output
    DataObj.PutInClipboard
    
    sap_ws.cells.Find("TREE WORK:").offSet(0, 1).value = output
    
    MsgBox ("Copied Tree Work to clipboard and to the SAP excel sheet.")
End Sub

Public Function GetForester() As String
    Dim sap_ws As Worksheet: Set sap_ws = ThisWorkbook.sheets("SAP MKR")
 
    If Not IsError(Application.match("HDQ:", sap_ws.Rows(30), 0)) Then
        Headquarter = Left(sap_ws.cells.Find("HDQ:", LookAt:=xlWhole).offSet(0, 1).value, 3)
    Else
        MsgBox ("HDQ Header not found." & vbLf & "Make sure You filled the value to the right of ""HDQ:"" and left no whitespace after the ':'.")
        End
    End If

    Dim data_ws As Worksheet: Set data_ws = ThisWorkbook.sheets("DATA")

    Set findHDQ = data_ws.cells.Find(Headquarter, LookAt:=xlWhole)
 
    If Not findHDQ Is Nothing Then
        GetForester = Application.WorksheetFunction.Proper(findHDQ.offSet(0, 3).value)
    Else
        GetForester = "{Forester}"
    End If
End Function
 
Public Sub FORCDescription()
    On Error Resume Next

    Call SendLogMessage("Tree FORCDescription")

    desc = CopyFORCDescription()
    
    Dim DataObj As DataObject
    Set DataObj = New DataObject
    DataObj.SetText desc
    DataObj.PutInClipboard
    MsgBox ("Copied FORC Description to clipboard.")
End Sub

Public Function CopyFORCDescription(Optional lineBreak As String)
    On Error Resume Next
    
    If lineBreak <> "<br>" Then lineBreak = vbLf
    
    Dim tree_ws As Worksheet: Set tree_ws = ThisWorkbook.sheets("Tree Row")
    Dim lastRow As Long: lastRow = tree_ws.cells(tree_ws.Rows.count, 1).End(xlUp).row
    
    Set poleNumbers = New scripting.Dictionary
    
    For Each cell In tree_ws.Range(tree_ws.cells(6, 9), tree_ws.cells(lastRow, 9))
        If InStr(UCase(SanitizeString(cell.value)), "Y") > 0 Then
            If Not poleNumbers.exists(Trim(tree_ws.cells(cell.row, 2))) Then
                poleNumbers.Add Trim(tree_ws.cells(cell.row, 2)), Nothing
            End If
        End If
    Next cell
    
    Dim project As ProjectData: Set project = New ProjectData
    project.ExtractExcel
    
    forcDesc = ""
    Dim poleNumber As Variant
    For Each poleNumber In poleNumbers
        Dim pole As pole
        Set pole = project.Find(poleNumber)
        If Not pole Is Nothing Then
            If forcDesc <> "" Then forcDesc = forcDesc & lineBreak
            forcDesc = forcDesc & "LOC " & pole.location & ", POLE " & poleNumber & ", CE ID " & pole.id
            If pole.ReplacePole Then
                forcDesc = forcDesc & ", TREE WORK FOR POLE REPLACEMENT" & lineBreak
            Else
                forcDesc = forcDesc & ", TREE WORK FOR [WORK DONE]" & lineBreak
            End If
            forcDesc = forcDesc & pole.address & lineBreak
        End If
    Next poleNumber
    
    CopyFORCDescription = forcDesc
End Function




