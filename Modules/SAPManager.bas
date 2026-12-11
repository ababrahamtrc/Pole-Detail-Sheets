Attribute VB_Name = "SAPManager"
Public Sub exportSAPTxt()
    Call LogMessage.SendLogMessage("exportSAPTxt")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    Set fso = VBA.CreateObject("Scripting.FileSystemObject")
    Dim oFile As Object
    
    Dim SapTxt As String
    
    SapTxt = "Job Info:" & vbLf
    SapTxt = SapTxt & "APPLICANT: " & sap.applicant & vbLf
    SapTxt = SapTxt & "#OF POLES: " & sap.numPoles & vbLf
    SapTxt = SapTxt & "ADDRESS: " & sap.address & vbLf
    SapTxt = SapTxt & "DUE DATE: " & sap.dueDate & vbLf
    SapTxt = SapTxt & "NAS/PHONE#: " & sap.coordinatorName & Chr(32) & sap.coordinatorNumber
    If sap.coordinatorEmails.count > 0 Then SapTxt = SapTxt & Chr(32) & sap.coordinatorEmails(1)
    SapTxt = SapTxt & vbLf & vbLf
    
    SapTxt = SapTxt & "Designed by: " & sap.designerName & IIf(sap.designerNumber <> "", ", " & sap.designerNumber, "") & vbLf
    SapTxt = SapTxt & "Notification: " & sap.notification & vbLf
    SapTxt = SapTxt & "Construction Measure: " & sap.constructionMeasure & vbLf
    SapTxt = SapTxt & "Permit Number: " & sap.Permit & vbLf
    
    If sap.mode = "MAKE READY" Then
        SapTxt = SapTxt & vbLf
        SapTxt = SapTxt & "Alt1:" & vbLf
        SapTxt = SapTxt & "Design Document: " & sap.alt1DesDoc & vbLf
        SapTxt = SapTxt & "Order: " & sap.alt1Order & vbLf
        SapTxt = SapTxt & "Alt2:" & vbLf
        SapTxt = SapTxt & "Design Document: " & sap.alt2DesDoc & vbLf
        SapTxt = SapTxt & "Order: " & sap.alt2Order & vbLf
        SapTxt = SapTxt & "Alt3:" & vbLf
        SapTxt = SapTxt & "Design Document: " & sap.alt3DesDoc & vbLf
        SapTxt = SapTxt & "Order: " & sap.alt3Order & vbLf & vbLf
    ElseIf sap.mode = "SYSTEM IMPROVEMENT" Then
        SapTxt = SapTxt & "Total Planning Hours: " & sap.totalhours & vbLf
        SapTxt = SapTxt & "Total Cost: " & sap.totalCost & vbLf & vbLf
        
        SapTxt = SapTxt & "Design Document: " & sap.mainDesDoc & vbLf
        SapTxt = SapTxt & "Order: " & sap.mainOrder & vbLf
        SapTxt = SapTxt & "LLTM Notification: " & sap.longLeadNotification & vbLf
        SapTxt = SapTxt & "LLTM Order: " & sap.longLeadOrder & vbLf
        SapTxt = SapTxt & "Planning Hours: " & sap.mainHours & vbLf
        SapTxt = SapTxt & "Cost: " & sap.mainCost & vbLf & vbLf
        
        For i = 1 To sap.serviceNotifications.count
            SapTxt = SapTxt & "SERVICE Notification: " & sap.serviceNotifications(i) & vbLf
            SapTxt = SapTxt & "SERVICE House Number: "
            If sap.serviceHouseNumbers.count >= i Then SapTxt = SapTxt & sap.serviceHouseNumbers(i)
            SapTxt = SapTxt & "SERVICE Design Document: "
            If sap.serviceDesDocs.count >= i Then SapTxt = SapTxt & sap.serviceDesDocs(i)
            SapTxt = SapTxt & vbLf & "Order: "
            If sap.serviceOrders.count >= i Then SapTxt = SapTxt & sap.serviceOrders(i) & vbLf
            SapTxt = SapTxt & vbLf & "LLTM Notification: "
            If sap.serviceLongLeadNotifications.count >= i Then SapTxt = SapTxt & sap.serviceLongLeadNotifications(i)
            SapTxt = SapTxt & vbLf & "LLTM Order: "
            If sap.serviceLongLeadOrders.count >= i Then SapTxt = SapTxt & sap.serviceLongLeadOrders(i)
            SapTxt = SapTxt & vbLf & "Planning Hours: "
            If sap.serviceHours.count >= i Then SapTxt = SapTxt & sap.serviceHours(i)
            SapTxt = SapTxt & vbLf & "Cost: "
            If sap.serviceHours.count >= i Then SapTxt = SapTxt & sap.serviceCosts(i)
            SapTxt = SapTxt & vbLf & vbLf
        Next i
        
        If sap.demoNotification <> "" Then
            SapTxt = SapTxt & "DEMO Notification: " & sap.demoNotification & vbLf
            SapTxt = SapTxt & "DEMO Design Document: " & sap.demoDesDoc & vbLf
            SapTxt = SapTxt & "Construction Measure: " & sap.demoConstructionMeasure & vbLf
            SapTxt = SapTxt & "Order: " & sap.demoOrder & vbLf
            SapTxt = SapTxt & "LLTM Notification: " & sap.demoLongLeadNotification & vbLf
            SapTxt = SapTxt & "LLTM Order: " & sap.demoLongLeadOrder & vbLf
            SapTxt = SapTxt & "Planning Hours: " & sap.demoHours & vbLf
            SapTxt = SapTxt & "Cost: " & sap.demoCost & vbLf & vbLf
        End If
    End If
    
    If InStr(LCase(sap.treeWork), "n/a") > 0 Or InStr(LCase(sap.treeWork), "na") > 0 Or InStr(LCase(sap.treeWork), "no") > 0 Then sap.treeWork = "No"
    If InStr(LCase(sap.treeWork), "yes") = 0 And InStr(sap.treeWork, "no") = 0 Then sap.treeWork = "Yes" & vbLf & sap.treeWork
    
    SapTxt = SapTxt & "Tree Work: " & sap.treeWork & vbLf & vbLf
    
    SapTxt = SapTxt & "391 Forms: " & vbLf
    SapTxt = SapTxt & "# of Poles: " & sap.num391Poles & vbLf & vbLf
    
    SapTxt = SapTxt & "CA/Violations NJUNS Project Number: " & sap.njunsProject & vbLf
    SapTxt = SapTxt & "NJUNS Locations: " & sap.njunsLocations & vbLf & vbLf
    
    SapTxt = SapTxt & "CE Maintenance:" & vbLf
    SapTxt = SapTxt & "# of Poles: " & sap.numMaintPoles & vbLf & vbLf
    
    SapTxt = SapTxt & "# of Denied Poles: " & sap.numDeniedPoles & vbLf & vbLf
    
    SapTxt = SapTxt & "647 Forms: " & sap.forms647 & vbLf & vbLf
    
    If sap.mode = "MAKE READY" Then
        SapTxt = SapTxt & "Comm Make Ready form included: Yes" & vbLf & vbLf
    Else
        SapTxt = SapTxt & "Comm Make Ready form included: No" & vbLf & vbLf
    End If
    
    SapTxt = SapTxt & "Permits: " & sap.permits & vbLf
    SapTxt = SapTxt & "Type of Permit: " & sap.permitType & vbLf
    SapTxt = SapTxt & "Permit Cost: " & sap.permitCost & vbLf
    SapTxt = SapTxt & "Design Locations requiring permit: " & sap.permitLocations & vbLf & vbLf
    
    SapTxt = SapTxt & "Design Locations requiring MISS DIG forms: " & sap.missdigLocations & vbLf
    SapTxt = SapTxt & "Design Locations requiring MDOT 5-day notify forms: " & sap.mdot5Day & vbLf
    SapTxt = SapTxt & "Design Locations requiring MDOT tree-permit forms: " & sap.mdotTree & vbLf & vbLf
    
    SapTxt = SapTxt & "Design Location Numbers Staked: " & sap.stakedLocations & vbLf
    SapTxt = SapTxt & "Staked by: " & sap.stakedBy & vbLf
    SapTxt = SapTxt & "Date Pole Staked: " & sap.stakedDate & vbLf & vbLf
    
    SapTxt = SapTxt & "Railroad Permit Required: " & sap.raildroadPermitRequired & vbLf
    SapTxt = SapTxt & "Railroad Permit Cost: " & sap.permitCost & vbLf & vbLf
    
    SapTxt = SapTxt & "ERC CHECKLIST#: " & sap.erc & vbLf
    SapTxt = SapTxt & "PLIA: " & sap.plia & vbLf
    SapTxt = SapTxt & "TTC: " & IIf(InStr(sap.ttc, vbLf) > 0, vbLf & "    ", "") & Replace(sap.ttc, vbLf, vbLf & "    ") & vbLf
    SapTxt = SapTxt & "OUTAGE REQUIRED: " & sap.outageRequired & vbLf
    
    If sap.mode = "MAKE READY" Then
        SapTxt = SapTxt & "LONG LEAD NOTIF: " & sap.longLeadNotification & vbLf
        SapTxt = SapTxt & "LONG LEAD ORDER: " & sap.longLeadOrder & vbLf & vbLf
    End If
    
    SapTxt = SapTxt & "TRS: " & IIf(InStr(sap.trs, vbLf) > 0, vbLf & "    ", "") & Replace(sap.trs, vbLf, vbLf & "    ") & vbLf
    SapTxt = SapTxt & "TLM: " & sap.tlm & vbLf
    If sap.systemOwner <> "" Then SapTxt = SapTxt & "SYSTEM OWNER: " & sap.systemOwner & vbLf
    SapTxt = SapTxt & "SUBSTATION: " & IIf(InStr(sap.substation, vbLf) > 0, vbLf & "    ", "") & Replace(sap.substation, vbLf, vbLf & "    ") & vbLf
    SapTxt = SapTxt & "CIRCUIT: " & IIf(InStr(sap.circuit, vbLf) > 0, vbLf & "    ", "") & Replace(sap.circuit, vbLf, vbLf & "    ") & vbLf
    SapTxt = SapTxt & "VOLTAGE: " & IIf(InStr(sap.voltage, vbLf) > 0, vbLf & "    ", "") & Replace(sap.voltage, vbLf, vbLf & "    ") & vbLf
    SapTxt = SapTxt & "TAXCODE: " & IIf(InStr(sap.taxCode, vbLf) > 0, vbLf & "    ", "") & Replace(sap.taxCode, vbLf, vbLf & "    ") & vbLf
    SapTxt = SapTxt & "HDQ: " & Replace(sap.hdq, vbLf, vbLf & "    ") & vbLf
    SapTxt = SapTxt & "COUNTY: " & sap.county & vbLf
    SapTxt = SapTxt & "TWP: " & sap.twp & vbLf
    SapTxt = SapTxt & "Functional Loc: " & sap.functionalLoc & vbLf & vbLf
    SapTxt = SapTxt & "Hot Line Tagging Locations: " & sap.hotLineTagging & vbLf & vbLf
    If sap.mode = "SYSTEM IMPROVEMENT" Then SapTxt = SapTxt & "Job Purpose: " & sap.jobPurpose & vbLf & vbLf
    
    If sap.upstreamDevices <> "" Then
        SapTxt = SapTxt & "UPSTREAM SECTIONALIZING DEVICE: " & vbLf
        If InStr(sap.upstreamDevices, "LOC") > 0 Then
            sap.upstreamDevices = Replace(sap.upstreamDevices, vbLf, vbLf & "    ")
            sap.upstreamDevices = Replace(sap.upstreamDevices, "    LOC", "LOC")
        End If
        SapTxt = SapTxt & sap.upstreamDevices & vbLf
    End If
    
    Dim fileSaveName As String
    jobFolderPath = Utilities.GetJobDirectory(sap.notification)
    If jobFolderPath <> "" And Dir(jobFolderPath & "\Design Related Materials\") <> "" Then
        fileSaveName = jobFolderPath & "\Design Related Materials\" & sap.notification & " - SAP Worksheet.txt"
    Else
        fileSaveName = GetLocalPath(ThisWorkbook.Path) & "\" & sap.notification & " - SAP Worksheet.txt"
        If InStr(fileSaveName, "sharepoint") > 0 Or fileSaveName = "" Then fileSaveName = Environ("USERPROFILE") & "\Downloads\" & sap.notification & " - SAP Worksheet.txt"
    End If
    
    Set oFile = fso.CreateTextFile(fileSaveName)
    oFile.WriteLine SapTxt
    oFile.Close
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    
    MsgBox "Finished Exporting SAP Worksheet"
End Sub

Sub fillSITreeWork(sap As sap, project As project)
    Dim pole As pole
    Dim treeWorkString As String
    For Each pole In project.poles
        If pole.location <> "" And pole.treeWork Then
            If treeWorkString <> "" Then treeWorkString = treeWorkString & vbLf
            treeWorkString = treeWorkString & "LOC " & pole.location
        End If
    Next pole
    If treeWorkString <> "" Then
        treeWorkString = treeWorkString & vbLf & "Per: Designer"
    End If
    
    If treeWorkString = "" Then
        sap.treeWork = "N/A"
    Else
        sap.treeWork = treeWorkString
    End If
End Sub

Public Sub fillSAPInfoFromPDS()
    Call LogMessage.SendLogMessage("fillSAPInfoFromPDS")
    
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    sap.applicant = project.applicant
    sap.numPoles = project.poles.count
    sap.notification = project.notification
    sap.Permit = project.Permit
    sap.county = project.county & IIf(getCountyCode(project.county) <> "", " - ", "") & getCountyCode(project.county)
    sap.twp = project.township
    
    If InStr(project.Permit, "-") > 0 Then
        digits = Left(project.Permit, InStr(project.Permit, "-") - 1)
        If IsNumeric(digits) Then
            Set dataWs = ThisWorkbook.sheets("Data")
            Set cell = dataWs.cells.Find("JUC-" & digits)
            If Not cell Is Nothing Then
                sap.coordinatorName = cell.offSet(0, 1).value
                sap.coordinatorNumber = cell.offSet(0, 2).value
                For i = 0 To 4
                    If cell.offSet(0, 3 + i).value = "" Then Exit For
                    If Not Utilities.CollectionContains(sap.coordinatorEmails, cell.offSet(0, 3 + i).value) Then
                        sap.coordinatorEmails.Add cell.offSet(0, 3 + i).value
                    End If
                Next i
            End If
        End If
    End If
    
    Dim locationCount
    Dim maintCount As Integer
    Dim deniedCount As Integer
    Dim njunsCount As Integer
    Dim treeWork As Boolean
    Dim missdigLocations As Collection: Set missdigLocations = New Collection
    Dim stakedLocations As Collection: Set stakedLocations = New Collection
    Dim outageLocations As Collection: Set outageLocations = New Collection
    Dim ttcLocations As scripting.Dictionary: Set ttcLocations = New scripting.Dictionary
    
    Dim pole As pole
    For Each pole In project.poles
        If sap.address = "" Then sap.address = pole.address
        If pole.sheet.Range("MAINT").value <> "" Or pole.sheet.Range("SUMSHEET5").value Then mainCount = maintCount + 1
        If pole.denied Then deniedCount = deniedCount + 1
        If Replace(UCase(pole.njunsTicket), "/", "") <> "NA" And pole.njunsTicket <> "" Then njunsCount = njunsCount + 1
        If pole.location <> "" Then
            locationCount = locationCount + 1
            If pole.treeWork Then treeWork = True
            If pole.ReplaceAnchor Or pole.InstallAnchor Or pole.ReplacePole Or pole.InstallPole Or pole.ReplaceRiser Or pole.RemoveAnchor Or pole.RemovePole Then missdigLocations.Add pole.location
            If pole.sheet.Range("SUMSHEET13").value Then stakedLocations.Add pole.location
            If pole.outage Then outageLocations.Add pole.location
            If pole.ttc <> "" Then
                If Not ttcLocations.exists(pole.ttc) Then Set ttcLocations(pole.ttc) = New Collection
                ttcLocations(pole.ttc).Add pole.location
            End If
        End If
    Next pole
    
    sap.numMaintPoles = maintCount
    sap.numDeniedPoles = deniedCount
    
    sap.njunsLocations = njunsCount
    If njunsCount = 0 Then sap.njunsProject = "N/A"
    
    sap.missdigLocations = compactListString(missdigLocations)
    sap.outageRequired = IIf(outageLocations.count > 0, "OUTAGE LOC: " & compactListString(outageLocations), "NO OUTAGES")
    
    sap.stakedLocations = compactListString(stakedLocations)
    If sap.stakedLocations = "N/A" Then
        sap.stakedBy = "N/A"
        sap.stakedDate = "N/A"
    Else
        sap.stakedBy = "TBD"
        sap.stakedDate = "TBD"
    End If
    
    ttcDir = "C:\Users\aabraham\OneDrive - Consumers Energy\Desktop\TTC\"
    jobDir = Utilities.GetJobDirectory(sap.notification) & "\Design Related Materials\"
    
    If Dir(ttcDir) <> "" And Dir(jobDir) <> "" Then
        fileName = Dir(jobDir & "*.*")
        Do While fileName <> ""
            If InStr(1, fileName, "TTC", vbBinaryCompare) > 0 Then
                fullPath = jobDir & fileName
                SetAttr fullPath, vbNormal
                Kill fullPath
                fileName = Dir(targetFolder & "*.*")
            Else
                fileName = Dir
            End If
        Loop
    End If
    
    Dim ttcString As String
    For Each ttc In ttcLocations
        If ttcLocations(ttc).count > 0 Then
            If Environ$("USERNAME") = "aabraham" Then
                If Dir(ttcDir) <> "" And Dir(jobDir) <> "" Then
                    sourceFile = ttcDir & "TTC " & ttc & ".pdf"
                    destFile = jobDir & sap.notification & " - TTC " & ttc & ".pdf"
                    FileCopy sourceFile, destFile
                End If
            End If
            
            If ttcString <> "" Then ttcString = ttcString & vbLf
            ttcString = ttcString & "TTC " & ttc & ": " & compactListString(ttcLocations(ttc))
        End If
    Next ttc
    If ttcString = "" Then ttcString = "N/A"
    sap.ttc = ttcString
    
    If Not treeWork Then
        sap.treeWork = "N/A"
    ElseIf sap.mode = "SYSTEM IMPROVEMENT" And sap.treeWork = "" And sap.hdq <> "" Then
        Call fillSITreeWork(sap, project)
    End If
    
    Dim docWarehouseLink As String
    Dim docWarehouseLabelCell As Range
    Dim docWarehouseCell As Range
    Dim docWarehouseTarget As Range
    
    ' Get Document Warehouse URL
    docWarehouseLink = getDocWarehouseLink(sap.notification)
    
    ' Find "Doc Warehouse Link:" on the current Fill Sheet
    Set docWarehouseLabelCell = ActiveSheet.cells.Find( _
        What:="Doc Warehouse Link:", _
        LookIn:=xlValues, _
        LookAt:=xlWhole, _
        MatchCase:=False)
    
    If Not docWarehouseLabelCell Is Nothing Then
    
        ' Cell immediately to the right of the label
        Set docWarehouseCell = docWarehouseLabelCell.offSet(0, 1)
    
        ' If the destination is merged, use the entire merged range
        If docWarehouseCell.MergeCells Then
            Set docWarehouseTarget = docWarehouseCell.MergeArea
        Else
            Set docWarehouseTarget = docWarehouseCell
        End If
    
        ' Remove existing hyperlink
        If docWarehouseTarget.Hyperlinks.count > 0 Then
            docWarehouseTarget.Hyperlinks.Delete
        End If
    
        ' Add Document Warehouse hyperlink
        If Len(docWarehouseLink) > 0 Then
            sap.docWarehouseLink = docWarehouseLink
        Else
            sap.docWarehouseLink = "Link Not Found"
        End If
    End If
    
    If locationCount = 0 Then
        sap.constructionMeasure = "N/A"
        sap.alt1DesDoc = "N/A"
        sap.alt1Order = "N/A"
        sap.alt2DesDoc = "N/A"
        sap.alt2Order = "N/A"
        sap.alt3DesDoc = "N/A"
        sap.alt3Order = "N/A"
        sap.longLeadNotification = "N/A"
        sap.longLeadOrder = "N/A"
        sap.num391Poles = 0
        sap.forms647 = "N/A"
        sap.permits = "N/A"
        sap.permitType = "N/A"
        sap.permitCost = "N/A"
        sap.permitLocations = "N/A"
        sap.mdot5Day = "N/A"
        sap.mdotTree = "N/A"
        sap.raildroadPermitRequired = "N/A"
        sap.railroadPermitCost = "N/A"
        sap.erc = "N/A"
        sap.plia = "N/A"
        sap.upstreamDevices = "N/A"
        sap.jobPurpose = "N/A"
        sap.hotLineTagging = "N/A"
    End If
    
    Call sap.fillSheet
    
    MsgBox "Finished filling in SAP sheet from PDS"
End Sub

Public Sub ImportSAPWorksheet()
    On Error Resume Next
    
    Call SendLogMessage("ImportSAPWorksheet")
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    Dim sap As sap: Set sap = New sap

    Dim filepath As String
    Dim line As String
    Dim lines As Collection
    Dim fso As Object
    Dim TSO As Object
    Set lines = New Collection
    
    filepath = Application.GetOpenFilename("SAP File (*.txt;),*.txt; ", _
                                            , "Select an SAP File")
    
    If filepath = "False" Then
        MsgBox "No file selected."
        Exit Sub
    End If
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set TSO = fso.OpenTextFile(filepath)
    Do While Not TSO.AtEndOfStream
        lines.Add TSO.ReadLine
    Loop

    sap.applicant = getLines(lines, "APPLICANT:")
    sap.numPoles = getLines(lines, "#OF POLES:")
    sap.address = getLines(lines, "ADDRESS:")
    sap.dueDate = getLines(lines, "DUE DATE:")
    sap.designerName = getLines(lines, "Designer Name:")
    sap.designerNumber = getLines(lines, "Designer Number:")
    sap.notification = getLines(lines, "Notification:")
    sap.constructionMeasure = getLines(lines, "Construction Measure:")
    sap.Permit = getLines(lines, "Permit Number:")
    
    sap.county = getLines(lines, "COUNTY:")
    sap.twp = getLines(lines, "TWP:")
    sap.longLeadNotification = getLines(lines, "LONG LEAD NOTIF:")
    sap.longLeadOrder = getLines(lines, "LONG LEAD ORDER:")
    sap.trs = getLines(lines, "TRS:")
    sap.tlm = getLines(lines, "TLM:")
    sap.systemOwner = getLines(lines, "SYSTEM OWNER:")
    sap.substation = getLines(lines, "SUBSTATION:")
    sap.circuit = getLines(lines, "CIRCUIT:")
    sap.voltage = getLines(lines, "VOLTAGE:")
    sap.taxCode = getLines(lines, "TAXCODE:")
    sap.hdq = getLines(lines, "HDQ:")
    sap.functionalLoc = getLines(lines, "Functional Loc:")
    sap.erc = getLines(lines, "ERC CHECKLIST#:")
    sap.plia = getLines(lines, "PLIA:")
    sap.ttc = getLines(lines, "TTC:")
    sap.outageRequired = getLines(lines, "OUTAGE REQUIRED:")
    sap.treeWork = Replace(getLines(lines, "Tree Work:"), "Yes" & vbLf, "")
    sap.num391Poles = Trim(Mid(getLines(lines, "391 Forms:"), InStr(getLines(lines, "391 Forms:"), "# of Poles:") + Len("# of Poles:") + 1))
    sap.njunsProject = getLines(lines, "CA/Violations NJUNS Project Number:")
    sap.njunsLocations = getLines(lines, "NJUNS Locations:")
    sap.numDeniedPoles = getLines(lines, "# of Denied Poles:")
    sap.forms647 = getLines(lines, "647 Forms:")
    sap.numMaintPoles = Trim(Mid(getLines(lines, "CE Maintenance:"), InStr(getLines(lines, "CE Maintenance:"), "# of Poles:") + Len("# of Poles:") + 1))
    sap.permits = getLines(lines, "Permits:")
    sap.permitType = getLines(lines, "Type of Permit:")
    sap.permitCost = getLines(lines, "Permit Cost:")
    sap.permitLocations = getLines(lines, "Design Locations requiring permit:")
    sap.missdigLocations = getLines(lines, "Design Locations requiring MISS DIG forms:")
    sap.stakedLocations = getLines(lines, "Design Location Numbers Staked:")
    sap.stakedBy = getLines(lines, "Staked by:")
    sap.stakedDate = getLines(lines, "Date Pole Staked:")
    sap.mdotTree = getLines(lines, "Design Locations requiring MDOT tree-permit forms:")
    sap.mdot5Day = getLines(lines, "Design Locations requiring MDOT 5-day notify forms:")
    sap.raildroadPermitRequired = getLines(lines, "Railroad Permit Required:")
    sap.railroadPermitCost = getLines(lines, "Railroad Permit Cost:")
    sap.upstreamDevices = getLines(lines, "UPSTREAM SECTIONALIZING DEVICE:")
    sap.hotLineTagging = getLines(lines, "Hot Line Tagging Locations:")
    sap.jobPurpose = getLines(lines, "Job Purpose:")
    
    nas = getLines(lines, "NAS/PHONE#:")
    nasLines = Split(nas, vbLf)
    For Each nasLine In nasLines
         If InStr(nasLine, "@") > 0 Then
            If InStr(nasLine, " ") > 0 Then
                email = Right(nasLine, InStrRev(nasLine, " "))
                nasLine = Left(nasLine, InStrRev(nasLine, " "))
            Else
                email = nasLine
                nasLine = ""
            End If
            sap.coordinatorEmails.Add email
        End If
        
        If Utilities.OnlyNumbers(CStr(nasLine)) <> "" Then
            firstpos = 0
            lastPos = 0
        
            For i = 1 To Len(nasLine)
                If Mid(nasLine, i, 1) Like "#" Then
                    If firstpos = 0 Then firstpos = i
                    lastPos = i
                End If
            Next i
            
            If lastPos > 0 And firstpos <> lastPost And sap.coordinatorNumber = "" Then
                sap.coordinatorNumber = Trim(Mid(nasLine, firstpos, lastPos - firstpos + 1))
                nasLine = Trim(Left(nasLine, firstpos - 1))
            End If
        End If
        
        If sap.coordinatorName = "" Then sap.coordinatorName = nasLine
    Next nasLine
   
    Dim startPos As Integer
    Dim endPos As Integer
    Dim altString As String
    
    altString = getLines(lines, "Alt1:")
    
    If altString <> "" Then
        sap.mode = "MAKE READY"
    
        startPos = InStr(altString, "Design Document:") + Len("Design Document:")
        endPos = InStr(altString, "Order:")
        If startPos > 0 And endPos > 0 And startPos < endPos Then
            sap.alt1DesDoc = Trim(Replace(Mid(altString, startPos, endPos - startPos), vbLf, ""))
            sap.alt1Order = Trim(Mid(altString, endPos + Len("Order:")))
        End If
        
        altString = getLines(lines, "Alt2:")
        startPos = InStr(altString, "Design Document:") + Len("Design Document:")
        endPos = InStr(altString, "Order:")
        If startPos > 0 And endPos > 0 And startPos < endPos Then
            sap.alt2DesDoc = Trim(Replace(Mid(altString, startPos, endPos - startPos), vbLf, ""))
            sap.alt2Order = Trim(Mid(altString, endPos + Len("Order:")))
        End If
        
        altString = getLines(lines, "Alt3:")
        startPos = InStr(altString, "Design Document:") + Len("Design Document:")
        endPos = InStr(altString, "Order:")
        If startPos > 0 And endPos > 0 And startPos < endPos Then
            sap.alt3DesDoc = Trim(Replace(Mid(altString, startPos, endPos - startPos), vbLf, ""))
            sap.alt3Order = Trim(Mid(altString, endPos + Len("Order:")))
        End If
    Else
        sap.mode = "SYSTEM IMPROVEMENT"
        
        sap.mainDesDoc = getLines(lines, "Design Document:")
        sap.mainOrder = getLines(lines, "Order:")
        sap.longLeadNotification = getLines(lines, "LLTM Notification:")
        sap.longLeadOrder = getLines(lines, "LLTM Order:")
        sap.mainHours = getLines(lines, "Planning Hours:")
        sap.mainCost = getLines(lines, "Cost:")
        
        Do While getLines(lines, "SERVICE Notification:", False) <> ""
            sap.serviceNotifications.Add getLines(lines, "SERVICE Notification:")
            sap.serviceHouseNumbers.Add getLines(lines, "SERVICE House Number:")
            sap.serviceDesDocs.Add getLines(lines, "SERVICE Design Document:")
            sap.serviceOrders.Add getLines(lines, "Order:")
            sap.serviceLongLeadNotifications.Add getLines(lines, "LLTM Notification:")
            sap.serviceLongLeadOrders.Add getLines(lines, "Planning Hours:")
            sap.serviceHours.Add getLines(lines, "Cost:")
            sap.serviceCosts.Add getLines(lines, "Planning Hours:")
        Loop
        
        If sap.serviceNotifications.count = 0 Then
            sap.serviceNotifications.Add "N/A"
            sap.serviceHouseNumbers.Add "N/A"
            sap.serviceDesDocs.Add "N/A"
            sap.serviceOrders.Add "N/A"
            sap.serviceLongLeadNotifications.Add "N/A"
            sap.serviceLongLeadOrders.Add "N/A"
            sap.serviceHours.Add "N/A"
            sap.serviceCosts.Add "N/A"
        End If
        
        sap.demoNotification = getLines(lines, "DEMO Notification:")
        sap.demoDesDoc = getLines(lines, "DEMO Design Document:")
        sap.demoConstructionMeasure = getLines(lines, "Construction Measure:")
        sap.demoOrder = getLines(lines, "Order:")
        sap.demoLongLeadNotification = getLines(lines, "LLTM Notification:")
        sap.demoLongLeadOrder = getLines(lines, "LLTM Order:")
        sap.demoHours = getLines(lines, "Planning Hours:")
        sap.demoCost = getLines(lines, "Cost:")
        
        If sap.demoNotification = "" Then
            sap.demoNotification = "N/A"
            sap.demoDesDoc = "N/A"
            sap.demoConstructionMeasure = "N/A"
            sap.demoOrder = "N/A"
            sap.demoLongLeadNotification = "N/A"
            sap.demoLongLeadOrder = "N/A"
            sap.demoHours = "N/A"
            sap.demoCost = "N/A"
        End If
        
    End If
    
    docWarehouseLink = getDocWarehouseLink(sap.notification)
    If Len(docWarehouseLink) > 0 Then
        sap.docWarehouseLink = docWarehouseLink
    Else
        sap.docWarehouseLink = "Link Not Found"
    End If
    
    Call sap.clearSheets
    Call sap.fillSheet
    Call sap.setMode
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
End Sub

Private Function getLines(lines As Collection, field As String, Optional deleteUsed As Boolean = True) As String
    Dim output As String
    Dim line As Variant
    Dim found As Boolean
    Dim i As Long

    found = False
    output = ""

    For i = 1 To lines.count
        If i <= lines.count Then
            line = lines(i)
        Else
            Exit For
        End If
        If found Then
            If containsField(Trim(CStr(line))) Then
                Exit For
            End If
            If Trim(CStr(line)) <> "" Then
                output = IIf(output <> "", output & vbLf, "") & CStr(line)
            End If
        End If

        If Left(CStr(line), Len(field)) = field Then
            output = Trim(Mid(CStr(line), Len(field) + 1))
            found = True
        End If

        If found And deleteUsed Then
            lines.Remove i
            i = i - 1
        End If
    Next i

    getLines = Trim(Replace(output, "    ", ""))
End Function

Private Function containsField(line As String) As Boolean
    Set Fields = New Collection
    Fields.Add "APPLICANT:"
    Fields.Add "#OF POLES:"
    Fields.Add "ADDRESS:"
    Fields.Add "PROJECT STREET:"
    Fields.Add "DUE DATE:"
    Fields.Add "NAS/PHONE#:"
    Fields.Add "Designer Name:"
    Fields.Add "Designer Number:"
    Fields.Add "Designed by:"
    Fields.Add "Notification:"
    Fields.Add "Construction Measure:"
    Fields.Add "Permit Number:"
    Fields.Add "Alt1:"
    Fields.Add "Alt2:"
    Fields.Add "Alt3:"
    Fields.Add "Tree Work:"
    Fields.Add "391 Forms:"
    Fields.Add "CA/Violations NJUNS Project Number:"
    Fields.Add "NJUNS Locations:"
    Fields.Add "CE Maintenance:"
    Fields.Add "# of Denied Poles:"
    Fields.Add "647 Forms:"
    Fields.Add "Permits:"
    Fields.Add "Type of Permit:"
    Fields.Add "Permit Cost:"
    Fields.Add "Design Locations requiring permit:"
    Fields.Add "Design Locations requiring MISS DIG forms:"
    Fields.Add "Design Locations requiring MDOT 5-day notify forms:"
    Fields.Add "Design Locations requiring MDOT tree-permit forms:"
    Fields.Add "Design Location Numbers Staked:"
    Fields.Add "Staked by:"
    Fields.Add "Date Pole Staked:"
    Fields.Add "Railroad Permit Required:"
    Fields.Add "Railroad Permit Cost:"
    Fields.Add "ERC CHECKLIST#:"
    Fields.Add "PLIA:"
    Fields.Add "TTC:"
    Fields.Add "OUTAGE REQUIRED:"
    Fields.Add "LONG LEAD NOTIF:"
    Fields.Add "LONG LEAD ORDER:"
    Fields.Add "TRS:"
    Fields.Add "TLM:"
    Fields.Add "SYSTEM OWNER:"
    Fields.Add "SUBSTATION:"
    Fields.Add "CIRCUIT:"
    Fields.Add "VOLTAGE:"
    Fields.Add "TAXCODE:"
    Fields.Add "HDQ:"
    Fields.Add "COUNTY:"
    Fields.Add "TWP:"
    Fields.Add "CAPC#:"
    Fields.Add "Functional Loc:"
    Fields.Add "UPSTEAM DEVICE:"
    Fields.Add "UPSTREAM SECTIONALIZING DEVICE:"
    Fields.Add "Comm Make Ready form included:"
    Fields.Add "Hot Line Tagging Locations:"
    
    Fields.Add "Total Planning Hours:"
    Fields.Add "Total Cost:"
    Fields.Add "Order:"
    Fields.Add "LLTM Notification:"
    Fields.Add "LLTM Order:"
    Fields.Add "Planning Hours:"
    Fields.Add "Cost:"
    Fields.Add "SERVICE Notification:"
    Fields.Add "SERVICE Design Document:"
    Fields.Add "DEMO Notification:"
    Fields.Add "DEMO Design Document:"
    Fields.Add "Job Purpose:"
    
    Dim field As Variant
    For Each field In Fields
        If Left(line, Len(CStr(field))) = CStr(field) Then
            output = True
        End If
    Next field
    containsField = output
End Function

Public Sub generateTitleBlockJson()
    Call ImportBently

    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    
    Dim json As scripting.Dictionary: Set json = New scripting.Dictionary
    Dim locations As Collection: Set locations = New Collection
    Dim staking As scripting.Dictionary: Set staking = New scripting.Dictionary
    Dim pole As pole
    For Each pole In project.poles
        If pole.location <> "" Then
            locations.Add pole.location
            If pole.staking Then staking.Add pole.location, True
        End If
    Next pole
    
    json.Add "Mode", sap.mode
    
    json.Add "DesignerName", UCase(sap.designerName)
    json.Add "DesignerNumber", UCase(sap.designerNumber)
    json.Add "CoordinaterName", UCase(sap.coordinatorName)
    json.Add "CoordinaterNumber", UCase(sap.coordinatorNumber)
    json.Add "County", Utilities.OnlyLetters(UCase(sap.county))
    json.Add "TWP", UCase(sap.twp)
    json.Add "JobPurpose", UCase(sap.jobPurpose)
    json.Add "Substation", splitValuesByLoc(sap.substation, locations)
    json.Add "Circuit", splitValuesByLoc(sap.circuit, locations)
    json.Add "UpstreamDevice", splitValuesByLoc(sap.upstreamDevices, locations)
    json.Add "Staking", staking
    
    If sap.mode = "SYSTEM IMPROVEMENT" Then
        json.Add "MainNotification", sap.notification
        json.Add "MainDesDoc", sap.mainDesDoc
        json.Add "DemoNotification", sap.demoNotification
        json.Add "DemoDesDoc", sap.demoDesDoc
        json.Add "ServiceNotifications", sap.serviceNotifications
        json.Add "ServiceDesDocs", sap.serviceDesDocs
    End If
    
    jsonText = JsonConverter.ConvertToJson(json, Whitespace:=2)
    filepath = "C:\ProgramData\Bentley\OpenUtilities Map Connect Edition\Configuration\WorkSpaces\ConsumersEnergy\Standards\vba\title_block.json"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set file = fso.CreateTextFile(filepath, True, False)
    
    file.Write jsonText
    file.Close
    
    MsgBox "Press '8' to autofill all titleblocks. If autofill goes wrong, you can press Ctrl+Z to undo the autofill."
End Sub

Private Function splitValuesByLoc(value As String, ByVal locations As Collection) As scripting.Dictionary
    Dim splitValue As String
    Dim results As scripting.Dictionary: Set results = New scripting.Dictionary
    
    lines = Split(value, vbLf)
    For Each line In lines
        If InStr(line, "LOC ") > 0 Then
            If splitValue <> "" Then
                For Each location In locations
                    results.Add location, splitValue
                Next location
            End If
            splitValue = ""
            s = Replace(line, "LOC ", "")
            Set locations = GetNumbers(s)
            fa = FirstAlphaPos(s)
            If fa > 1 Then
                splitValue = Mid(s, fa, Len(s) - fa + 1)
            End If
        Else
            If splitValue <> "" Then splitValue = splitValue & vbLf
            splitValue = splitValue & UCase(line)
        End If
    Next line
    
    If splitValue <> "" Then
        For Each location In locations
            results.Add location, splitValue
        Next location
    End If
    
    Set splitValuesByLoc = results
End Function

Private Function GetNumbers(ByVal s As String) As Collection
    Dim parts() As String
    Dim result As Collection: Set result = New Collection
    Dim p As Variant
    Dim bounds() As String
    Dim i As Long, n As Long
    
    s = Replace(s, " and ", ",")
    
    fa = FirstAlphaPos(s)
    If fa > 1 Then
        s = Left(s, fa - 1)
    End If
    
    parts = Split(s, ",")
    
    For Each p In parts
        p = Trim(p)
        
        If InStr(p, "-") > 0 Then
            bounds = Split(p, "-")
            If Utilities.OnlyNumbers(bounds(0)) <> "-1" And Utilities.OnlyNumbers(bounds(1)) <> "-1" Then
                For i = CLng(Utilities.OnlyNumbers(bounds(0))) To CLng(Utilities.OnlyNumbers(bounds(1)))
                    result.Add i
                    n = n + 1
                Next i
            End If
        Else
            result.Add CLng(p)
            n = n + 1
        End If
    Next p
    
   Set GetNumbers = result
End Function

Function FirstAlphaPos(ByVal txt As String) As Long
    Dim i As Long
    
    For i = 1 To Len(txt)
        If Mid$(txt, i, 1) Like "[A-Za-z]" Then
            FirstAlphaPos = i
            Exit Function
        End If
    Next i
    
    FirstAlphaPos = -1
End Function

Public Sub fillSAPNoPermits()
    Dim sap As sap: Set sap = New sap
    
    If sap.permits = "" Then sap.permits = "N/A"
    If sap.permitType = "" Then sap.permitType = "N/A"
    If sap.permitCost = "" Then sap.permitCost = "N/A"
    If sap.permitLocations = "" Then sap.permitLocations = "N/A"
    
    If sap.mdot5Day = "" Then sap.mdot5Day = "N/A"
    If sap.mdotTree = "" Then sap.mdotTree = "N/A"
    
    If sap.raildroadPermitRequired = "" Then sap.raildroadPermitRequired = "N/A"
    If sap.railroadPermitCost = "" Then sap.railroadPermitCost = "N/A"
    
    Call sap.fillSheet
End Sub

Public Sub fillSAPNoServiceNotif()
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    If sap.serviceNotifications.count = 0 Then
        sap.serviceNotifications.Add "N/A"
        Set sap.serviceHouseNumbers = New Collection: sap.serviceHouseNumbers.Add "N/A"
        Set sap.serviceDesDocs = New Collection: sap.serviceDesDocs.Add "N/A"
        Set sap.serviceOrders = New Collection: sap.serviceOrders.Add "N/A"
        Set sap.serviceLongLeadNotifications = New Collection: sap.serviceLongLeadNotifications.Add "N/A"
        Set sap.serviceLongLeadOrders = New Collection: sap.serviceLongLeadOrders.Add "N/A"
        Set sap.serviceCosts = New Collection: sap.serviceCosts.Add "N/A"
        Set sap.serviceHours = New Collection: sap.serviceHours.Add "N/A"
    End If
    
    Call sap.fillSheet
End Sub

Public Sub fillSAPNoDemoNotif()
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    If sap.demoNotification = "" Or sap.demoNotification = "N/A" Then
        sap.demoNotification = "N/A"
        sap.demoConstructionMeasure = "N/A"
        sap.demoDesDoc = "N/A"
        sap.demoOrder = "N/A"
        sap.demoLongLeadOrder = "N/A"
        sap.demoLongLeadNotification = "N/A"
        sap.demoCost = "N/A"
        sap.demoHours = "N/A"
    End If
    
    Call sap.fillSheet
End Sub

Public Sub fillSAPInfoFromGIS()
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    Dim token As String: token = GetToken
    If Not testToken(token) Then
        MsgBox "Invalid token, get an up to date one from GIS."
        Exit Sub
    End If
    
    Dim substationLocations As scripting.Dictionary: Set substationLocations = New scripting.Dictionary
    Dim circuitLocations As scripting.Dictionary: Set circuitLocations = New scripting.Dictionary
    Dim hdqLocations As scripting.Dictionary: Set hdqLocations = New scripting.Dictionary
    Dim systemOwnerLocations As scripting.Dictionary: Set systemOwnerLocations = New scripting.Dictionary
    Dim voltageLocations As scripting.Dictionary: Set voltageLocations = New scripting.Dictionary
    Dim upstreamDeviceLocastions As scripting.Dictionary: Set upstreamDeviceLocastions = New scripting.Dictionary
    Dim trsLocations As scripting.Dictionary: Set trsLocations = New scripting.Dictionary
    Dim taxLocations As scripting.Dictionary: Set taxLocations = New scripting.Dictionary
    Dim countyLocations As scripting.Dictionary: Set countyLocations = New scripting.Dictionary
    Dim townLocations As scripting.Dictionary: Set townLocations = New scripting.Dictionary
    Dim hotLineTaggingLocations As Collection: Set hotLineTaggingLocations = New Collection
    Dim tlm As String
    Dim transformerJson As Object
    Dim circuitJson As Object
    
    Dim pole As pole
    For Each pole In project.poles
        Dim hotLineTagging As Boolean: hotLineTagging = False
        Dim poleCol As Collection: Set poleCol = New Collection
        poleCol.Add pole
        If pole.location <> "" Then
            Set circuitJson = getElectricJson(poleCol, 123, token, , 1)
            For Each jsonFeature In circuitJson("features")
                Dim substation As String, circuit As String, hdq As String, systemOwner As String, voltage As String, feederId As String, upstreamDevice As String, deviceLocation As String
                
                If Not IsNull(jsonFeature("attributes")("SUBSTATION")) Then substation = jsonFeature("attributes")("SUBSTATION") & " - " & jsonFeature("attributes")("SUBSTATIONID")
                If Not IsNull(jsonFeature("attributes")("CIRCUIT")) Then circuit = jsonFeature("attributes")("CIRCUIT") & " - " & jsonFeature("attributes")("CIRCUITID")
                If Not IsNull(jsonFeature("attributes")("HDQ")) Then hdq = jsonFeature("attributes")("HDQ") & " - " & getHDQCode(jsonFeature("attributes")("HDQ"))
                If Not IsNull(jsonFeature("attributes")("SYSTEM_OWNER")) Then systemOwner = jsonFeature("attributes")("SYSTEM_OWNER") & ", " & jsonFeature("attributes")("OFFICE_PHONE")
                If Not IsNull(jsonFeature("attributes")("VOLTAGE")) Then voltage = jsonFeature("attributes")("VOLTAGE")
                If Not IsNull(jsonFeature("attributes")("FEEDERID")) Then feederId = jsonFeature("attributes")("FEEDERID")
                
                If substation <> "" And Not substationLocations.exists(substation) Then Set substationLocations(substation) = New Collection
                If circuit <> "" And Not circuitLocations.exists(circuit) Then Set circuitLocations(circuit) = New Collection
                If hdq <> "" And Not hdqLocations.exists(hdq) Then Set hdqLocations(hdq) = New Collection
                If systemOwner <> "" And Not systemOwnerLocations.exists(systemOwner) Then Set systemOwnerLocations(systemOwner) = New Collection
                If voltage <> "" And Not voltageLocations.exists(voltage) Then Set voltageLocations(voltage) = New Collection
                If feederId <> "" Then
                    Set ud = GetUpstreamDeviceLatLong(feederId, pole.latitude, pole.longitude)
                    If Not ud Is Nothing Then
                        Dim lcp As String: lcp = Replace(ud(1)("LCP"), " ", "")
                        If lcp = "SUB" Then hotLineTagging = True
                        If (pole.ReplacePole Or pole.InstallPole) And pole.phase > 1 And Not hotLineTagging Then
                            Set ud2 = GetUpstreamDeviceLcp(feederId, lcp)
                            If Not ud2 Is Nothing Then
                                Dim lcp2 As String: lcp2 = Replace(ud(1)("LCP"), " ", "")
                                If lcp2 = "SUB" Then hotLineTagging = True
                            End If
                        End If
                        
                        Dim rating As String: rating = Replace(ud(1)("rating"), " ", "")
                        deviceLocation = getLCPLocation(pole, lcp, feederId, token)
                        upstreamDevice = vbLf & lcp & "-" & rating & IIf(deviceLocation <> "", vbLf, "") & deviceLocation
                        Do While InStr(upstreamDevice, vbLf & " ") > 0
                            upstreamDevice = Replace(upstreamDevice, vbLf & " ", vbLf)
                        Loop
                        Do While InStr(upstreamDevice, "  ") > 0
                            upstreamDevice = Replace(upstreamDevice, "  ", " ")
                        Loop
                    End If
                End If
                
                
                If upstreamDevice <> "" And Not upstreamDeviceLocastions.exists(upstreamDevice) Then Set upstreamDeviceLocastions(upstreamDevice) = New Collection
                
                If substation <> "" Then substationLocations(substation).Add pole.location
                If circuit <> "" Then circuitLocations(circuit).Add pole.location
                If hdq <> "" Then hdqLocations(hdq).Add pole.location
                If systemOwner <> "" Then systemOwnerLocations(systemOwner).Add pole.location
                If voltage <> "" Then voltageLocations(voltage).Add pole.location
                If upstreamDevice <> "" Then upstreamDeviceLocastions(upstreamDevice).Add pole.location
            Next jsonFeature
            
            Dim sectionJson As Object: Set sectionJson = getROWJSON(poleCol, 30, token, 1)
            If Not sectionJson("features") Is Nothing Then
                For Each jsonFeature In sectionJson("features")
                    Dim trs As String
                
                    If Not IsNull(jsonFeature("attributes")("SECTIONNAME")) Then trs = jsonFeature("attributes")("SECTIONNAME")
                    If trs <> "" And Not trsLocations.exists(trs) Then Set trsLocations(trs) = New Collection
                    If trs <> "" Then trsLocations(trs).Add pole.location
                Next jsonFeature
            End If
            
            Dim taxJson As Object: Set taxJson = getROWJSON(poleCol, 35, token, 1)
            If Not taxJson("features") Is Nothing Then
                For Each jsonFeature In taxJson("features")
                    Dim taxCode As String
                
                    If Not IsNull(jsonFeature("attributes")("TAXID")) Then taxCode = jsonFeature("attributes")("TAXID")
                    If taxCode <> "" And Not taxLocations.exists(taxCode) Then Set taxLocations(taxCode) = New Collection
                    If taxCode <> "" Then taxLocations(taxCode).Add pole.location
                Next jsonFeature
            End If
            
            Dim countyJson As Object: Set countyJson = getROWJSON(poleCol, 37, token, 1)
            If Not countyJson("features") Is Nothing Then
                For Each jsonFeature In countyJson("features")
                    Dim countyName As String
                    Dim countyNumber As String
                    Dim countyCombined As String
                
                    If Not IsNull(jsonFeature("attributes")("BOUNDARYNAMECD")) Then countyName = jsonFeature("attributes")("BOUNDARYNAMECD")
                    If Not IsNull(jsonFeature("attributes")("CECOUNTYNUMBER")) Then countyNumber = jsonFeature("attributes")("CECOUNTYNUMBER")
                    If countyName <> "" And countyNumber <> "" Then countyCombined = countyName & " - " & countyNumber
                    
                    If countyCombined <> "" And Not countyLocations.exists(countyCombined) Then Set countyLocations(countyCombined) = New Collection
                    If countyCombined <> "" Then countyLocations(countyCombined).Add pole.location
                Next jsonFeature
            End If
            
            Dim townJson As Object: Set townJson = getElectricJson(poleCol, 122, token, , 1)
            If Not townJson("features") Is Nothing Then
                For Each jsonFeature In townJson("features")
                    Dim townName As String
                    
                
                    If Not IsNull(jsonFeature("attributes")("BOUNDARYTYPE")) Then
                        If jsonFeature("attributes")("BOUNDARYTYPE") = 3 Or jsonFeature("attributes")("BOUNDARYTYPE") = 4 Then
                            If Not IsNull(jsonFeature("attributes")("BOUNDARYNAMECD")) Then townName = jsonFeature("attributes")("BOUNDARYNAMECD")
                        End If
                    End If
                    
                    If townName <> "" And Not townLocations.exists(townName) Then townLocations(townName) = 0
                    If townName <> "" Then townLocations(townName) = townLocations(townName) + 1
                Next jsonFeature
            End If

        End If
        If tlm = "" And pole.transformerSizes <> 0 Then
            Set transformerJson = getElectricJson(poleCol, 27, token, , 100)
            
            Test = getClosestPole(transformerJson, pole.x, pole.y)
            If Not Test(0) Is Nothing Then tlm = Test(0)("attributes")("TLM")
        End If
        
        If hotLineTagging Then
            hotLineTaggingLocations.Add pole.location
        End If
    Next pole
    
    On Error Resume Next
    If tlm = "" Then
        Dim poleCollections As Collection: Set poleCollections = findPoleGroups(project.poles)
        Dim poleCollection As Collection
        For Each poleCollection In poleCollections

            Dim secondaryJson As Object: Set secondaryJson = getElectricJson(poleCollection, 32, token)
            Dim secondaryUGJson As Object: Set secondaryUGJson = getElectricJson(poleCollection, 33, token)
            For Each jsonFeature In secondaryUGJson("features")
                secondaryJson("features").Add jsonFeature
            Next jsonFeature
            Set transformerJson = getElectricJson(poleCollection, 27, token)
            Dim transformerConnectorJson As Object: Set transformerConnectorJson = getElectricJson(poleCollection, 30, token)
            Dim tapPointsJson As Object: Set tapPointsJson = getElectricJson(poleCollection, 13, token)
            Dim polesJson As Object: Set polesJson = getElectricJson(poleCollection, 3, token)
            Dim serviceJson As Object: Set serviceJson = getElectricJson(poleCollection, 26, token)
            Call serviceJsons.Add(serviceJson)
            Set circuitJson = getElectricJson(poleCollection, 123, token)
            For Each pole In poleCollection
                If tlm <> "" Then Exit For
                
                If pole.secondaries.count > 0 Or pole.openWires.count > 0 Or pole.transformerSizes > 0 Then
                    results = getClosestPole(polesJson, pole.x, pole.y)
                    Dim closestPole As Object: Set closestPole = results(0)
                    Dim sourceX As Double: sourceX = 0
                    Dim sourceY As Double: sourceY = 0
                    Dim x As Double, y As Double, x1 As Double, y1 As Double, x2 As Double, y2 As Double
                    x = 0: y = 0: x1 = 0: y1 = 0: x2 = 0: y2 = 0
                    If Not closestPole Is Nothing Then
                        Dim closestPoleX As Double: closestPoleX = closestPole("geometry")("x")
                        Dim closestPoleY As Double: closestPoleY = closestPole("geometry")("y")
                    
                        For Each jsonFeature In secondaryJson("features")
                            For Each Path In jsonFeature("geometry")("paths")
                                For Each Point In Path
                                    If AreTwoPointsEqual(CDbl(Point(1)), CDbl(Point(2)), closestPoleX, closestPoleY) Then
                                        sourceX = closestPole("geometry")("x")
                                        sourceY = closestPole("geometry")("y")
                                        tlm = FindTLMFromSec(jsonFeature, secondaryJson, transformerJson, True)
                                        If tlm <> "" Then Exit For
                                    End If
                                Next Point
                                If tlm <> "" Then Exit For
                            Next Path
                            If tlm <> "" Then Exit For
                        Next jsonFeature
                        
                        If tlm <> "" Then Exit For
                        
                        Dim attributes As scripting.Dictionary: Set attributes = New scripting.Dictionary
                        Set attributes("SUBTYPECD") = New Collection
                        attributes("SUBTYPECD").Add 8
                        attributes("SUBTYPECD").Add 7
                        results = getClosestPole(tapPointsJson, closestPoleX, closestPoleY, attributes, True)
                        If results(1) > 0 And results(1) < secondaryOffsetMaxDistance Then
                            Set closestSource = results(0)
                            sourceX = closestSource("geometry")("x")
                            sourceY = closestSource("geometry")("y")
                            For Each jsonFeature In secondaryJson("features")
                                For Each Path In jsonFeature("geometry")("paths")
                                    For Each Point In Path
                                        If AreTwoPointsEqual(CDbl(Point(1)), CDbl(Point(2)), sourceX, sourceY) Then
                                            tlm = FindTLMFromSec(jsonFeature, secondaryJson, transformerJson, True)
                                            If tlm <> "" Then Exit For
                                        End If
                                    Next Point
                                    If tlm <> "" Then Exit For
                                Next Path
                                If tlm <> "" Then Exit For
                            Next jsonFeature
                        End If
                        
                        If tlm <> "" Then Exit For
                        
                        If sourceX = 0 And sourceY = 0 Then
                            For Each jsonFeature In secondaryJson("features")
                                For Each Path In jsonFeature("geometry")("paths")
                                    For Each Point In Path
                                        x = Point(1)
                                        y = Point(2)
                                        distance = Sqr((closestPoleX - x) ^ 2 + (closestPoleY - y) ^ 2)
                                        If distance < secondaryOffsetMaxDistance Then
                                            tlm = FindTLMFromSec(jsonFeature, secondaryJson, transformerJson, True)
                                            If tlm <> "" Then Exit For
                                        End If
                                    Next Point
                                    If tlm <> "" Then Exit For
                                Next Path
                                If tlm <> "" Then Exit For
                            Next jsonFeature
                        End If
                        
                        If tlm <> "" Then Exit For
                        
                        If sourceX = 0 And sourceY = 0 Then
                            For Each jsonFeature In secondaryJson("features")
                                For Each Path In jsonFeature("geometry")("paths")
                                    For i = 1 To Path.count - 1
                                        Set point1 = Path(i)
                                        Set point2 = Path(i + 1)
                                        result = GetClosestPointOnLine(CDbl(point1(1)), CDbl(point1(2)), CDbl(point2(1)), CDbl(point2(2)), closestPoleX, closestPoleY)
                                        x = result(0)
                                        y = result(1)
                                        distance = Sqr((closestPoleX - x) ^ 2 + (closestPoleY - y) ^ 2)
                                        If distance < secondaryOffsetMaxDistance Then
                                            tlm = FindTLMFromSec(jsonFeature, secondaryJson, transformerJson, True)
                                            If tlm <> "" Then Exit For
                                        End If
                                    Next i
                                    If tlm <> "" Then Exit For
                                Next Path
                                If tlm <> "" Then Exit For
                            Next jsonFeature
                        End If
                        
                        If tlm <> "" Then Exit For
                        
                        If sourceX <> 0 And sourceY <> 0 Then
                            For Each jsonFeature In tapPointsJson("features")
                                If jsonFeature("attributes")("SUBTYPECD") = 9 Then
                                    x = jsonFeature("geometry")("x")
                                    y = jsonFeature("geometry")("y")
                                    distance = Sqr((sourceX - x) ^ 2 + (sourceY - y) ^ 2)
                                    If distance < secondaryOffsetMaxDistance Then
                                        For Each jsonSecondaryFeature In secondaryJson("features")
                                            For Each Path In jsonSecondaryFeature("geometry")("paths")
                                                For Each Point In Path
                                                    If Point(1) = x And Point(2) = y Then
                                                        tlm = FindTLMFromSec(jsonSecondaryFeature, secondaryJson, transformerJson, True)
                                                        If tlm <> "" Then Exit For
                                                    End If
                                                Next Point
                                                If tlm <> "" Then Exit For
                                            Next Path
                                            If tlm <> "" Then Exit For
                                        Next jsonSecondaryFeature
                                    End If
                                End If
                                If tlm <> "" Then Exit For
                            Next jsonFeature
                        End If
                        
                        If tlm <> "" Then Exit For
                        
                        For Each jsonFeature In tapPointsJson("features")
                            If jsonFeature("attributes")("SUBTYPECD") = 9 Then
                                x = jsonFeature("geometry")("x")
                                y = jsonFeature("geometry")("y")
                                distance = Sqr((closestPoleX - x) ^ 2 + (closestPoleY - y) ^ 2)
                                If distance < secondaryOffsetMaxDistance Then
                                    For Each jsonSecondaryFeature In secondaryJson("features")
                                        For Each Path In jsonSecondaryFeature("geometry")("paths")
                                            For Each Point In Path
                                                If Point(1) = x And Point(2) = y Then
                                                    tlm = FindTLMFromSec(jsonSecondaryFeature, secondaryJson, transformerJson, True)
                                                    If tlm <> "" Then Exit For
                                                End If
                                            Next Point
                                            If tlm <> "" Then Exit For
                                        Next Path
                                        If tlm <> "" Then Exit For
                                    Next jsonSecondaryFeature
                                End If
                            End If
                            If tlm <> "" Then Exit For
                        Next jsonFeature
                    End If
                End If
                If tlm <> "" Then Exit For
            Next pole
        Next poleCollection
    End If
    On Error GoTo 0
    
    sap.substation = compactLocations(substationLocations)
    sap.circuit = compactLocations(circuitLocations)
    sap.hdq = compactLocations(hdqLocations)
    sap.systemOwner = compactLocations(systemOwnerLocations)
    sap.voltage = compactLocations(voltageLocations)
    sap.upstreamDevices = Trim(compactLocations(upstreamDeviceLocastions))
    sap.trs = compactLocations(trsLocations)
    sap.taxCode = compactLocations(taxLocations)
    If townLocations.count > 0 Then
        townName = ""
        townCount = 0
        For Each Town In townLocations
            If townLocations(Town) > townCount Then
                townName = Town
                townCount = townLocations(Town)
            End If
        Next Town
    
        If townName <> "" And InStr(sap.hdq, townName) = 0 Then
            sap.twp = Trim(UCase(townName))
            If Trim(UCase(project.township)) <> sap.twp Then
                Dim sheet As Worksheet
                For Each sheet In ThisWorkbook.sheets
                    If Utilities.IsPDS(sheet) Then
                        If Utilities.RangeExists(sheet, "TWP") Then sheet.Range("TWP") = sap.twp
                    End If
                Next sheet
            End If
        End If
    End If
    If countyLocations.count > 0 Then sap.county = compactLocations(countyLocations)
    
    sap.tlm = tlm
    If sap.upstreamDevices <> "" Then sap.hotLineTagging = compactListString(hotLineTaggingLocations)
    
    If InStr(sap.county, vbLf) > 0 Then
        county = Utilities.OnlyLetters(Replace(Split(sap.county, vbLf)(0), "LOC", ""))
    Else
        county = Utilities.OnlyLetters(sap.county)
    End If
    
    
    If getCountyCode(county) <> "" And Len(tlm) >= 8 Then
        sap.functionalLoc = "CA-" & getCountyCode(county) & "-" & Left(tlm, 8) & "-01"
    ElseIf getCountyCode(county) <> "" And sap.trs <> "" Then
        sap.functionalLoc = "CA-" & getCountyCode(county) & "-" & sap.trs & "00-01"
    End If
    
    If sap.mode = "SYSTEM IMPROVEMENT" And sap.treeWork = "" And sap.hdq <> "" Then
        Call fillSITreeWork(sap, project)
    End If
    
    Call sap.fillSheet
    
    MsgBox "Finished filling in SAP sheet from GIS"
End Sub

Function GetUpstreamDeviceLatLong( _
    ByVal feederId As String, _
    ByVal latitude As String, _
    ByVal longitude As String) As Object

    On Error Resume Next

    Dim http As Object
    Dim url As String
    Dim body As String

    url = "http://eamdashboard/ProjectWorkcenter/GetUpstreamDevice"

    body = "{""InputType"":""coordinates""," & _
           """Input1"":""" & latitude & """," & _
           """Input2"":""" & longitude & """," & _
           """FeederId"":""" & feederId & """}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", url, False
    http.SetAutoLogonPolicy 0

    http.SetRequestHeader "Content-Type", "application/json"
    http.SetRequestHeader "Accept", "application/json"

    http.Send body
    
    Dim upstreamDevice As Object
    Set upstreamDevice = JsonConverter.ParseJson(http.ResponseText)

    On Error GoTo 0

    Set GetUpstreamDeviceLatLong = upstreamDevice
End Function

Function GetUpstreamDeviceLcp( _
    ByVal feederId As String, _
    ByVal lcp As String) As Object

    On Error Resume Next

    Dim http As Object
    Dim url As String
    Dim body As String

    url = "http://eamdashboard/ProjectWorkcenter/GetUpstreamDevice"

    body = "{""InputType"":""lcp & feeder""," & _
           """Input1"":""" & latitude & """," & _
           """FeederId"":""" & feederId & """}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", url, False
    http.SetAutoLogonPolicy 0

    http.SetRequestHeader "Content-Type", "application/json"
    http.SetRequestHeader "Accept", "application/json"

    http.Send body
    
    Dim upstreamDevice As Object
    Set upstreamDevice = JsonConverter.ParseJson(http.ResponseText)

    On Error GoTo 0

    Set GetUpstreamDeviceLcp = upstreamDevice
End Function

Function getLCPLocation(pole As pole, lcp As String, feederId As String, token As String) As String
    Dim locationDescription As String
    Dim poleCollection As Collection: Set poleCollection = New Collection
    poleCollection.Add pole

    Dim jsonFuses As Object: Set jsonFuses = getElectricJson(poleCollection, 60, token, radius_:=12000)
    Dim jsonReclosers As Object: Set jsonReclosers = getElectricJson(poleCollection, 70, token, radius_:=12000)
    Dim jsonSectionalizers As Object: Set jsonSectionalizers = getElectricJson(poleCollection, 71, token, radius_:=12000)
    Dim jsonSwitches As Object: Set jsonSwitches = getElectricJson(poleCollection, 65, token, radius_:=12000)
    
    If locationDescription = "" Then locationDescription = parseFeaturesForLCP(jsonFuses, lcp, feederId)
    If locationDescription = "" Then locationDescription = parseFeaturesForLCP(jsonReclosers, lcp, feederId)
    If locationDescription = "" Then locationDescription = parseFeaturesForLCP(jsonSectionalizers, lcp, feederId)
    If locationDescription = "" Then locationDescription = parseFeaturesForLCP(jsonSwitches, lcp, feederId)
    
    If locationDescription <> "" Then
        locationDescription = SplitInHalf(locationDescription)
    End If
    
    getLCPLocation = locationDescription
End Function

Function SplitInHalf(ByVal txt As String) As String

    Dim midPos As Long
    Dim leftSpace As Long
    Dim rightSpace As Long
    Dim splitPos As Long

    midPos = Len(txt) \ 2

    leftSpace = InStrRev(txt, " ", midPos)
    rightSpace = InStr(midPos + 1, txt, " ")

    If leftSpace = 0 Then
        splitPos = rightSpace
    ElseIf rightSpace = 0 Then
        splitPos = leftSpace
    ElseIf midPos - leftSpace <= rightSpace - midPos Then
        splitPos = leftSpace
    Else
        splitPos = rightSpace
    End If

    If splitPos > 0 Then
        SplitInHalf = Left$(txt, splitPos - 1) & vbCrLf & _
                      Mid$(txt, splitPos + 1)
    Else
        SplitInHalf = txt
    End If

End Function

Function parseFeaturesForLCP(jsonObjects As Object, lcp As String, feederId As String) As String
    Dim locationDescription As String
    For Each jsonFeature In jsonObjects("features")
        If lcp = jsonFeature("attributes")("LCP") And feederId = jsonFeature("attributes")("FEEDERID") Then
            locationDescription = jsonFeature("attributes")("LOCATIONDESCRIPTION")
            Exit For
        End If
    Next jsonFeature
    
    parseFeaturesForLCP = locationDescription
End Function

Public Sub clearSAPSheet()
    vbanswer = MsgBox("Are you sure you want to clear the sap worksheet?", vbYesNoCancel)
    
    If vbanswer <> vbYes Then Exit Sub
    
    Dim sap As sap: Set sap = New sap
    Call sap.clearSheets
End Sub

Public Sub ExportDesDoc()
    Call SendLogMessage("ExportDesDoc")

    Dim sap_ws As Worksheet
    Dim cell As Range
    Dim notification As String
    Dim hdq As String
    Dim constructionMeasure As String
    Dim functionalLocation As String
    Dim Permit As String
    
    Dim planningPlant As scripting.Dictionary
    Set planningPlant = New scripting.Dictionary
    planningPlant.Add "0011", "Alma - 0011"
    planningPlant.Add "0012", "Clare - 0012"
    planningPlant.Add "0013", "Greenville - 0013"
    planningPlant.Add "0015", "Gladwin - 0015"
    planningPlant.Add "0017", "Big Rapids - 0017"
    planningPlant.Add "0021", "Battle Creek - 0021"
    planningPlant.Add "0022", "Bronson - 0022"
    planningPlant.Add "0023", "Coldwater - 0023"
    planningPlant.Add "0024", "Marshall - 0024"
    planningPlant.Add "0025", "Hastings - 0025"
    planningPlant.Add "0031", "Bay City - 0031"
    planningPlant.Add "0032", "Midland - 0032"
    planningPlant.Add "0033", "Rose City - 0033"
    planningPlant.Add "0034", "Tawas - 0034"
    planningPlant.Add "0035", "Standish - 0035"
    planningPlant.Add "0038", "West Branch - 0038"
    planningPlant.Add "0044", "Groveland - 0044"
    planningPlant.Add "0051", "Flint - 0051"
    planningPlant.Add "0052", "Owosso - 0052"
    planningPlant.Add "0061", "Grand Rapids - 0061"
    planningPlant.Add "0062", "Zeeland - 0062"
    planningPlant.Add "0063", "East Kent - 0063"
    planningPlant.Add "0064", "North Kent - 0064"
    planningPlant.Add "0066", "Hamilton - 0066"
    planningPlant.Add "0081", "Jackson - 0081"
    planningPlant.Add "0082", "Adrian - 0082"
    planningPlant.Add "0083", "South Monroe - 0083"
    planningPlant.Add "0084", "Jonesville - 0084"
    planningPlant.Add "0091", "Kalamazoo - 0091"
    planningPlant.Add "0094", "Allegan - 0094"
    planningPlant.Add "0101", "Lansing - 0101"
    planningPlant.Add "0105", "Howell - 0105"
    planningPlant.Add "0121", "Muskegon - 0121"
    planningPlant.Add "0122", "Ludington - 0122"
    planningPlant.Add "0124", "Fremont - 0124"
    planningPlant.Add "0151", "Saginaw - 0151"
    planningPlant.Add "0152", "Bad Axe - 0152"
    planningPlant.Add "0161", "Traverse City - 0161"
    planningPlant.Add "0163", "Manistee - 0163"
    planningPlant.Add "0164", "Cadillac - 0164"
    planningPlant.Add "0165", "Boyne City - 0165"
    planningPlant.Add "0166", "Prudenville - 0166"
    planningPlant.Add "0167", "Benzonia - 0167"
    planningPlant.Add "0171", "Macomb - 0171"
    planningPlant.Add "0181", "Royal Oak - 0181"
    planningPlant.Add "0191", "Livonia - 0191"
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    Dim jobType As String
    If sap.mode = "SYSTEM IMPROVEMENT" Then
        Unload SIDesDoc_FOrm
        SIDesDoc_FOrm.Show
        jobType = SIDesDoc_FOrm.jobType
    Else
        jobType = "Make Ready"
    End If
    
    If jobType = "" Or jobType = "Other" Then
        MsgBox "Need to select a job type, not all jop types have been accounted for"
        Exit Sub
    End If
    
    Dim temp As String: temp = sap.hdq
    Dim i As Integer
    For i = 1 To Len(temp)
        Dim currentchar As String
        currentchar = Mid(temp, i, 1)
        If IsNumeric(currentchar) Then
            hdq = hdq & currentchar
        End If
    Next i
    If Len(hdq) < 4 Then hdq = Right("0000" & hdq, 4)
    
    constructionMeasure = sap.constructionMeasure

    
    hdq = IIf(planningPlant.exists(hdq), planningPlant(hdq), "")
    
    Dim output As String
    output = "if (!document.getElementById('Notification')) {" & vbLf
    output = output & vbTab & "alert('Press the create new DD button. You won\'t have to recopy the code.')" & vbLf
    output = output & "} else if (document.getElementById('NewDDLocCount').value == '') {" & vbLf
    output = output & vbTab & " alert('Press enter the number of locations first. You won\'t have to recopy the code.')" & vbLf
    
    If sap.mode = "SYSTEM IMPROVEMENT" Then
        If jobType = "Pole Replacement" Then
            output = output & "} else if (document.getElementById('OrderType').value != 'ESIC - Electric System Improvement (Capital)') {" & vbLf
            output = output & vbTab & " alert('Press enter the The Order Type to ESIC first. You won\'t have to recopy the code.')" & vbLf
            output = output & "} else {" & vbLf
            output = output & vbTab & "PlannerGrpDD.value = 'LVD - Elect Dist Design'" & vbLf
            output = output & vbTab & "MainWrkCntrDD.value = 'EDLOHLNS - Electric Distribution OH Line '" & vbLf
            output = output & vbTab & "PriorityDD.value = 'Pole Replacements - D'" & vbLf
            output = output & vbTab & "MATDD.value = 'OHL - Overhead Lines'" & vbLf
        End If
        
        If jobType = "Demo" Then
            output = output & "} else if (document.getElementById('OrderType').value != 'ERET - Electric Retirement (Capital)') {" & vbLf
            output = output & vbTab & " alert('Press enter the The Order Type to ERET first. You won\'t have to recopy the code.')" & vbLf
            output = output & "} else {" & vbLf
            output = output & vbTab & "PlannerGrpDD.value = 'LVD - Elect Dist Design'" & vbLf
            output = output & vbTab & "MainWrkCntrDD.value = 'EDLOHLNS - Electric Distribution OH Line '" & vbLf
            output = output & vbTab & "PriorityDD.value = 'Planned - C'" & vbLf
            output = output & vbTab & "MATDD.value = 'OHL - Overhead Lines'" & vbLf
            output = output & vbTab & "NewDDDescription.value = " & Chr(39) & sap.Permit & " - DEMO" & Chr(39) & vbLf
        Else
            output = output & vbTab & "NewDDDescription.value = " & Chr(39) & sap.Permit & Chr(39) & vbLf
        End If
        
        output = output & vbTab & "for (let i = 1; i < NewLocationsDiv.childNodes.length; i++) {" & vbLf
        output = output & vbTab & vbTab & "let child = NewLocationsDiv.childNodes[i];" & vbLf
        output = output & vbTab & vbTab & "child.value = 'LOC ' + i" & vbLf
    ElseIf sap.mode = "MAKE READY" Then
        output = output & "} else if (document.getElementById('OrderType').value != 'DSGN - Engineering Design') {" & vbLf
        output = output & vbTab & " alert('Press enter the The Order Type to DSGN first. You won\'t have to recopy the code.')" & vbLf
        output = output & "} else {" & vbLf
        output = output & vbTab & "PlannerGrpDD.value = 'MKR - Make Ready'" & vbLf
        output = output & vbTab & "MainWrkCntrDD.value = 'ENGLINES - G &/or E Basic Main Design or Line '" & vbLf
        output = output & vbTab & "PriorityDD.value = 'Elec Dist Make Ready - B'" & vbLf
        output = output & vbTab & "MATDD.value = 'EST - Estimate Only Capital  '" & vbLf
        output = output & vbTab & "NewDDDescription.value = " & Chr(39) & sap.Permit & ": Alternative 1'" & vbLf
        output = output & vbTab & "for (let i = 1; i < NewLocationsDiv.childNodes.length; i++) {" & vbLf
        output = output & vbTab & vbTab & "let child = NewLocationsDiv.childNodes[i];" & vbLf
        output = output & vbTab & vbTab & "child.value = 'L' + i.toString().padStart(3, '0') + ' ALT1'" & vbLf
    End If
    
    If sap.mode = "MAKE READY" Or jobType <> "Demo" Then
        output = output & vbTab & "document.getElementById('Notification').value = " & Chr(39) & sap.notification & Chr(39) & vbLf
        output = output & vbTab & "NewDDCM.value = " & Chr(39) & sap.constructionMeasure & Chr(39) & vbLf
    Else
        output = output & vbTab & "document.getElementById('Notification').value = " & Chr(39) & sap.demoNotification & Chr(39) & vbLf
        output = output & vbTab & "NewDDCM.value = " & Chr(39) & sap.demoConstructionMeasure & Chr(39) & vbLf
    End If
    output = output & vbTab & "document.getElementById('PlanningPlant').value = " & Chr(39) & hdq & Chr(39) & vbLf
    output = output & vbTab & "NewDDFuncLoc.value = " & Chr(39) & sap.functionalLoc & Chr(39) & vbLf
    output = output & vbTab & "}" & vbLf
    output = output & "}" & vbLf
    
    'output = output & vbTab & "OrderType.value = 'DSGN - Engineering Design'" & vbLf

    Dim DataObj As DataObject
    Set DataObj = New DataObject
    DataObj.SetText output
    DataObj.PutInClipboard
    
    MsgBox "Copied code, now go to EAM Create Design Doc and press f12 for console and paste it in."
End Sub

Public Sub clipboardCMDescription()
    Call SendLogMessage("clipboardCMDescription")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    Dim DataObj As DataObject
    Set DataObj = New DataObject
    
    DataObj.SetText sap.Permit & " Notification " & sap.notification
    DataObj.PutInClipboard
End Sub

Public Sub clipboardJobPurpose()
    Call SendLogMessage("clipboardJobPurpose")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    Dim DataObj As DataObject
    Set DataObj = New DataObject
    
    DataObj.SetText "MAKE READY FOR " & UCase(sap.applicant) & vbLf & sap.notification & vbLf & sap.Permit
    DataObj.PutInClipboard
End Sub

Public Function compactLocations(dict As scripting.Dictionary) As String
    Dim result As String
    
    If dict.count > 1 Then
        For Each key In dict
            If dict(key).count > 0 Then
                If result <> "" Then result = result & vbLf
                result = result & "LOC " & compactListString(dict(key)) & " " & key
            End If
        Next key
    ElseIf dict.count = 0 Then
        result = ""
    Else
        result = dict.keys()(0)
    End If
    
    compactLocations = result
End Function

Public Function getCountyCode(ByVal county As String) As String
    Dim counties As scripting.Dictionary: Set counties = New scripting.Dictionary
    counties.Add "Alcona", 1
    counties.Add "Allegan", 2
    counties.Add "Alpena", 4
    counties.Add "Antrim", 5
    counties.Add "Arenac", 6
    counties.Add "Barry", 8
    counties.Add "Bay", 9
    counties.Add "Benzie", 10
    counties.Add "Berrien", 11
    counties.Add "Branch", 12
    counties.Add "Calhoun", 13
    counties.Add "Cass", 14
    counties.Add "Charlevoix", 15
    counties.Add "Cheboygan", 16
    counties.Add "Clare", 18
    counties.Add "Clinton", 19
    counties.Add "Crawford", 20
    counties.Add "Eaton", 23
    counties.Add "Emmet", 24
    counties.Add "Genesee", 25
    counties.Add "Gladwin", 26
    counties.Add "Grand Traverse", 28
    counties.Add "Gratiot", 29
    counties.Add "Hillsdale", 30
    counties.Add "Huron", 32
    counties.Add "Ingham", 33
    counties.Add "Ionia", 34
    counties.Add "Iosco", 35
    counties.Add "Isabelle", 37
    counties.Add "Jackson", 38
    counties.Add "Kalamazoo", 39
    counties.Add "Kalkaska", 40
    counties.Add "Kent", 41
    counties.Add "Lake", 43
    counties.Add "Leelanau", 45
    counties.Add "Lenawee", 46
    counties.Add "Livingston", 47
    counties.Add "Macomb", 50
    counties.Add "Manistee", 51
    counties.Add "Mason", 53
    counties.Add "Mecosta", 54
    counties.Add "Midland", 56
    counties.Add "Missuakee", 57
    counties.Add "Monroe", 58
    counties.Add "Montcalm", 59
    counties.Add "Montmorency", 60
    counties.Add "Muskegon", 61
    counties.Add "Newaygo", 62
    counties.Add "Oakland", 63
    counties.Add "Oceana", 64
    counties.Add "Ogemaw", 65
    counties.Add "Osceola", 67
    counties.Add "Oscoda", 68
    counties.Add "Ostego", 69
    counties.Add "Ottawa", 70
    counties.Add "Presque Isle", 71
    counties.Add "Roscommon", 72
    counties.Add "Saginaw", 73
    counties.Add "St. Clair", 74
    counties.Add "St. Joseph", 75
    counties.Add "Sanilac", 76
    counties.Add "Shiawassee", 78
    counties.Add "Tuscola", 79
    counties.Add "Van Buren", 80
    counties.Add "Washtenaw", 81
    counties.Add "Wayne", 82
    counties.Add "Wexford", 83
    
    county = WorksheetFunction.Proper(county)
    If counties.exists(county) Then
        getCountyCode = counties(county)
    Else
        getCountyCode = ""
    End If
End Function

Public Function getHDQCode(ByVal hdq As String) As String
    Dim headquarters As scripting.Dictionary: Set headquarters = New scripting.Dictionary
    headquarters.Add "ADR", 82
    headquarters.Add "ALM", 11
    headquarters.Add "BCK", 21
    headquarters.Add "BCY", 31
    headquarters.Add "BIG", 17
    headquarters.Add "BNC", 165
    headquarters.Add "CAD", 164
    headquarters.Add "CLR", 12
    headquarters.Add "CLD", 23
    headquarters.Add "FLT", 51
    headquarters.Add "FRE", 124
    headquarters.Add "GRA", 61
    headquarters.Add "GRE", 63
    headquarters.Add "GRN", 64
    headquarters.Add "GRW", 61
    headquarters.Add "GVL", 13
    headquarters.Add "HAM", 66
    headquarters.Add "HST", 25
    headquarters.Add "HNR", 167
    headquarters.Add "HWL", 105
    headquarters.Add "JAC", 81
    headquarters.Add "KAL", 91
    headquarters.Add "LAN", 101
    headquarters.Add "LAP", 42
    headquarters.Add "LUD", 122
    headquarters.Add "MAC", 171
    headquarters.Add "MDL", 32
    headquarters.Add "MUS", 121
    headquarters.Add "OWS", 52
    headquarters.Add "PON", 41
    headquarters.Add "ROK", 181
    headquarters.Add "SAG", 151
    headquarters.Add "SMN", 83
    headquarters.Add "TWS", 34
    headquarters.Add "TRA", 161
    headquarters.Add "WBR", 38
    headquarters.Add "WES", 191
    headquarters.Add "ADRIAN", 82
    headquarters.Add "ALMA", 11
    headquarters.Add "BATTLE CREEK", 21
    headquarters.Add "BAY CITY", 31
    headquarters.Add "BIG RAPIDS", 17
    headquarters.Add "BOYNE CITY", 165
    headquarters.Add "CADILLAC", 164
    headquarters.Add "CLARE", 12
    headquarters.Add "COLDWATER", 23
    headquarters.Add "FLINT", 51
    headquarters.Add "FREEMONT", 124
    headquarters.Add "GRAND RAPIDS", 61
    headquarters.Add "GRAND RAPIDS E", 63
    headquarters.Add "GRAND RAPIDS N", 64
    headquarters.Add "GRAND RAPIDS W", 61
    headquarters.Add "GREENVILLE", 13
    headquarters.Add "HAMILTON", 66
    headquarters.Add "HASTINGS", 25
    headquarters.Add "HONOR", 167
    headquarters.Add "BENZONIA", 167
    headquarters.Add "HOWELL", 105
    headquarters.Add "JACKSON", 81
    headquarters.Add "KALAMAZOO", 91
    headquarters.Add "LANSING", 101
    headquarters.Add "LAPEER", 42
    headquarters.Add "LUDINGTON", 122
    headquarters.Add "MACOMB", 171
    headquarters.Add "MIDLAND", 32
    headquarters.Add "MUSKEGON", 121
    headquarters.Add "OWOSSO", 52
    headquarters.Add "PONTIAC", 41
    headquarters.Add "ROYAL OAK", 181
    headquarters.Add "SAGINAW", 151
    headquarters.Add "SOUTH MONROE", 83
    headquarters.Add "TAWAS", 34
    headquarters.Add "TRAVERSE CITY", 161
    headquarters.Add "WEST BRANCH", 38
    headquarters.Add "WEST WAYNE", 191

    If headquarters.exists(hdq) Then
        getHDQCode = headquarters(hdq)
    Else
        getHDQCode = ""
    End If
End Function




