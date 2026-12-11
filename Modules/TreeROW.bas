Attribute VB_Name = "TreeROW"
Public Sub ExportTree()
    On Error Resume Next
    
    Call SendLogMessage("ExportTree")
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Dim tree_ws As Worksheet
    Dim newWorkBook As Workbook
    Dim project As project: Set project = New project
    
    Call project.extractFromSheets
    
    jobFolderPath = Utilities.GetJobDirectory(project.notification)
    If jobFolderPath <> "" And Dir(jobFolderPath & "\Design Related Materials\") <> "" Then
        filepath = jobFolderPath & "\Design Related Materials\" & project.notification & " - Tree Work ROW Control Form.xlsx"
    Else
        filepath = GetLocalPath(ThisWorkbook.Path) & "\" & project.notification & " - Tree Work ROW Control Form.xlsx"
        If InStr(filepath, "sharepoint") > 0 Then filepath = Environ("USERPROFILE") & "\Downloads\" & project.notification & " - Tree Work ROW Control Form.xlsx"
    End If
    
    Set tree_ws = ThisWorkbook.sheets("Tree ROW")
    
    Dim LastRow, lastCol As Long
    
    LastRow = 200
    lastCol = 16
    
    Set newWorkBook = Workbooks.Add
    Set destWs = newWorkBook.Worksheets(1)
    Set copyRange = tree_ws.Range(tree_ws.cells(1, 1), tree_ws.cells(LastRow, lastCol))
    
    copyRange.Copy
    With destWs.Range("A1")
        .PasteSpecial xlPasteAll
        .PasteSpecial xlPasteColumnWidths
    End With
    
    For i = 1 To LastRow
        destWs.Rows(i).RowHeight = tree_ws.Rows(i).RowHeight
    Next i
    
    newWorkBook.SaveAs filepath
    newWorkBook.Close savechanges:=True

    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    
    MsgBox "Finished Exporting Tree Work ROW Control Form"
End Sub

Public Sub clipboardPPRRParcelNumbers()
    On Error Resume Next
    
    Call SendLogMessage("clipboardPPRRParcelNumbers")
    
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    
    Dim tree_ws As Worksheet
    Set tree_ws = ThisWorkbook.sheets("Tree ROW")
    Dim LastRow As Long
    LastRow = tree_ws.cells(tree_ws.Rows.count, 1).End(xlUp).row
    
    Set parcels = New scripting.Dictionary
    Set poleNumbers = New scripting.Dictionary
    
    Dim pole As pole
    
    For Each cell In tree_ws.Range(tree_ws.cells(6, 18), tree_ws.cells(LastRow, 18))
        If cell.value <> "" Then
            poleNumber = tree_ws.cells(cell.row, 2)
            For Each pole In project.poles
                If pole.poleNumber <= poleNumber Then
                    For Each stakingParcel In pole.stakingParcels
                        If Not parcels.exists(stakingParcel) Then
                            Set parcels(stakingParcel) = New Collection
                            parcels(stakingParcel).Add pole.poleNumber
                        End If
                    Next stakingParcel
                End If
            Next pole
            If Not parcels.exists(cell.value) Then
                Set parcels(cell.value) = New Collection
            End If
            If Not poleNumbers.exists(poleNumber & cell.value) Then
                poleNumbers.Add poleNumber & cell.value, Nothing
                parcels(cell.value).Add poleNumber
            End If
        End If
    Next cell
    
    For Each pole In project.poles
        For Each stakingParcel In pole.stakingParcels
            If Not parcels.exists(stakingParcel) Then
                Set parcels(stakingParcel) = New Collection
                parcels(stakingParcel).Add pole.poleNumber
            End If
        Next stakingParcel
    Next pole
    
    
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
    
    Call SendLogMessage("clipboardPPRRDetails")
    
    Dim project As project: Set project = New project
    Dim pole As pole
    Call project.extractFromSheets
    
    Dim tree_ws As Worksheet
    Set tree_ws = ThisWorkbook.sheets("Tree ROW")
    Dim LastRow As Long
    LastRow = tree_ws.cells(tree_ws.Rows.count, 1).End(xlUp).row
    
    Set poleNumbers = New scripting.Dictionary
    
    For Each cell In tree_ws.Range(tree_ws.cells(6, 18), tree_ws.cells(LastRow, 18))
        If cell.value <> "" Then
            poleNumber = tree_ws.cells(cell.row, 2)
            For Each pole In project.poles
                If pole.poleNumber <= poleNumber Then
                    If pole.stakingParcels.count > 0 Then
                        If Not poleNumbers.exists(pole.poleNumber) Then
                            poleNumbers.Add pole.poleNumber, "Stake"
                        End If
                    End If
                End If
            Next pole
            If Not poleNumbers.exists(poleNumber) Then
                poleNumbers.Add poleNumber, "Tree"
            Else
                If poleNumbers(poleNumber) = "Stake" Then poleNumbers(poleNumber) = "TreeStake"
            End If
        End If
    Next cell
    
    For Each pole In project.poles
        If pole.stakingParcels.count > 0 Then
            If Not poleNumbers.exists(pole.poleNumber) Then
                poleNumbers.Add pole.poleNumber, "Stake"
            End If
        End If
    Next pole

    Dim brackets As Boolean
    
    pprrDetails = ""
    For Each poleNumber In poleNumbers
        If pprrDetails <> "" Then pprrDetails = pprrDetails & vbLf
        pprrDetails = pprrDetails & "Pole " & poleNumber & ") "
        If InStr(poleNumbers(poleNumber), "Tree") > 0 Then pprrDetails = pprrDetails & "Tree work. "
        If InStr(poleNumbers(poleNumber), "Stake") > 0 Then
            Set pole = project.findPole(CStr(poleNumber))
            brackets = True
            If pole.InstallAnchor Then
                pprrDetails = pprrDetails & "[INSTALL ANCHOR WORK]"
            ElseIf pole.ReplaceAnchor Then
                pprrDetails = pprrDetails & "[EXTEND ANCHOR WORK]"
            Else
                pprrDetails = pprrDetails & "[ANCHOR WORK]"
            End If
        End If
    Next poleNumber
    
    pprrDetails = "Please see Document Warehouse for maps and pole numbers." & vbLf & "Do we have rights to do the following;" & vbLf & pprrDetails
    
    Dim DataObj As DataObject
    Set DataObj = New DataObject
    DataObj.SetText pprrDetails
    DataObj.PutInClipboard
    
    If brackets Then
        MsgBox ("Copied PPRR Details to clipboard. Remove [] from anchor PPRR details and fill in the correct information.")
    Else
        MsgBox ("Copied PPRR Details to clipboard.")
    End If
End Sub

Public Sub GetTreeWork()
    Call SendLogMessage("GetTreeWork")
    
    Dim sap As sap: Set sap = New sap
    
    Dim cell As Range
    Dim hourcost As Long
    Dim locations As Object
    Dim sap_ws As Worksheet
    Dim tree_ws As Worksheet
    Dim output As String
    Dim totalhours As Long
    Dim travelcost As Long
    
    Set data_ws = ThisWorkbook.sheets("DATA")
    Set tree_ws = ThisWorkbook.sheets("Tree ROW")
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
    
    If totalhours > 10 Then forester = True
    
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
        If forester And sap.mode = "MAKE READY" Then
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
    
    sap.treeWork = output
    Call sap.fillSheet
    
    MsgBox ("Copied Tree Work to clipboard and to the SAP excel sheet.")
End Sub

Public Function GetForester() As String
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet

    Dim data_ws As Worksheet: Set data_ws = ThisWorkbook.sheets("DATA")
    Dim headquarters As String
    
    If InStr(sap.hdq, "-") > 0 Then headquarters = Trim(Split(sap.hdq, "-")(0))
    
    Set findHDQ = data_ws.cells.Find(headquarters, LookAt:=xlWhole)
 
    If Not findHDQ Is Nothing Then
        GetForester = Application.WorksheetFunction.Proper(findHDQ.offSet(0, 3).value)
    Else
        GetForester = "{Forester}"
    End If
End Function
 
Public Sub FORCDescription()
    On Error Resume Next

    Call SendLogMessage("FORCDescription")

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
    Dim LastRow As Long: LastRow = tree_ws.cells(tree_ws.Rows.count, 1).End(xlUp).row
    
    Set poleNumbers = New scripting.Dictionary
    
    For Each cell In tree_ws.Range(tree_ws.cells(6, 9), tree_ws.cells(LastRow, 9))
        If InStr(UCase(cell.value), "Y") > 0 Then
            If Not poleNumbers.exists(Trim(tree_ws.cells(cell.row, 2))) Then
                poleNumbers.Add Trim(tree_ws.cells(cell.row, 2)), Nothing
            End If
        End If
    Next cell
    
    Dim project As project: Set project = New project
    project.extractFromSheets
    
    forcDesc = ""
    Dim poleNumber As Variant
    For Each poleNumber In poleNumbers
        Dim pole As pole
        Set pole = project.findPole(CStr(poleNumber))
        If Not pole Is Nothing Then
            If forcDesc <> "" Then forcDesc = forcDesc & lineBreak
            forcDesc = forcDesc & "LOC " & pole.location & ", POLE " & poleNumber & ", CE ID " & pole.existingCEID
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




