Attribute VB_Name = "SAPEmails"
Dim outlookApp As Object
Dim outlookMail As Object
Dim signiture As String

Public Sub EmailFielderRequest()
    Dim project As project: Set project = New project
    Dim sap As sap: Set sap = New sap
    Call project.extractFromSheets
    Call sap.extractFromSheet
    
    On Error Resume Next
    
    Call SendLogMessage("EmailFielderRequest")
    
    Dim locationWork As scripting.Dictionary: Set locationWork = New scripting.Dictionary
    
    Dim stakeNumber As Long: stakeNumber = 0
    Dim pole As pole
    For Each pole In project.poles
        If pole.location <> "" Then
            If pole.staking Then
                stakeNumber = stakeNumber + 1
                If Not locationWork.exists(pole.location) Then locationWork(pole.location) = ""
                locationWork(pole.location) = locationWork(pole.location) & "Location " & IIf(pole.location = "", "[LOCATION]", pole.location) & " - M1P" & pole.poleNumber & " ([X] Anchor(s)) CEID#" & IIf(pole.existingCEID = "", "[CEID]", pole.existingCEID) & " - " & IIf(pole.address = "", "[XHOUSE#, XX RD, TOWN, MI ZIP]", pole.address) & "<br>"
                locationWork(pole.location) = locationWork(pole.location) & "[Extend existing CE anchor SSW from 12' to 17']<br>"
                locationWork(pole.location) = locationWork(pole.location) & "[Install new anchor NNW at 10']"
            End If
        End If
    Next pole
    
    Dim tree_ws As Worksheet
    Set tree_ws = ThisWorkbook.sheets("Tree ROW")
    
    tagbody = ""
    Dim tagNumber As Long
    tagNumber = 0
    Dim cell As Range
    Dim treeLocations As scripting.Dictionary
    Set treeLocations = New scripting.Dictionary
    For Each cell In tree_ws.Range("L6:L" & 100)
        If LCase(Trim(cell.value)) <> "yes" And LCase(Trim(cell.value)) <> "y" And cell.offSet(0, -10).value <> "" And cell.offSet(0, 7).value = True Then
            Set pole = Nothing
            poleNumber = cell.offSet(0, -10)
            Set pole = project.findPole(CStr(poleNumber))
            If Not pole Is Nothing Then
                tagNumber = tagNumber + 1
                If Not treeLocations.exists(pole.location) Then treeLocations.Add pole.location, Nothing
                If Not locationWork.exists(pole.location) Then
                    locationWork(pole.location) = ""
                    locationWork(pole.location) = locationWork(pole.location) & "Location " & cell.offSet(0, -8).value & " - M1P" & cell.offSet(0, -10).value & " " & IIf(pole.ReplacePole, "Pole Replace", "(Pole Replace)") & " CEID#" & cell.offSet(0, -9).text & " - " & IIf(pole.address = "", "[ADDRESS]", pole.address)
                End If
                locationWork(pole.location) = locationWork(pole.location) & "<br>Customer contacted needed for tree trimming at " & WorksheetFunction.Proper(cell.offSet(0, 1).value)
            End If
        End If
    Next cell
    
    MsgBox "Please remember to attach supporting documents like pictures/prints to help the fielder." & vbLf & "The email generated is just a template and needs to be edited before sending, take care of anything surrounded by ( ) and [ ]" & vbLf & "( ) mean something might be correct and anything in [ ] is definitely wrong and just there to be easily edited"
    
    Call initEmail
    recipient = "aramseyer@trccompanies.com; Zach.williams@cmsenergy.com; TRC_CE_mailbox@trccompanies.com;"
    ccRecipient = "TRC@cmsenergy.com;"
    
    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail
    
    If stakeNumber > 0 And tagNumber > 0 Then
        Subject = project.notification & " - Staking/Customer Contact Request - " & project.township
    End If
    If stakeNumber > 0 Then
        If Subject = "" Then Subject = project.notification & " - Staking Request - " & project.township
        stakingBody = "I need (" & stakeNumber & ") guy" & IIf(stakeNumber > 1, "s", "") & " staked for " & stakeNumber & " location" & IIf(stakeNumber > 1, "s", "") & " on this job. See Attached Design print for details.<br>"
        stakingBody = stakingBody & "Write Notification # and ""Proposed Anchor"" on stakes<br>"
        stakingBody = stakingBody & "Take 2 Pictures of each stake.<br><br>"
        body = body & stakingBody
    End If
    If tagNumber > 0 Then
        If Subject = "" Then Subject = project.notification & " - Customer Contact for Tree Work - " & project.township
        tagbody = "I need " & tagNumber & " customer" & IIf(tagNumber <> 1, "s", "") & " contacted for tree work for " & treeLocations.count & " location" & IIf(treeLocations.count <> 1, "s", "") & " on this job. See attached design print for details.<br><br>"
        body = body & tagbody
    End If
    
    Dim keysArray As Variant
    keysArray = locationWork.keys
    For i = LBound(keysArray) To UBound(keysArray) - 1
        For j = i + 1 To UBound(keysArray)
            If StrComp(CStr(keysArray(i)), CStr(keysArray(j)), vbTextCompare) > 0 Then
                temp = keysArray(i)
                keysArray(i) = keysArray(j)
                keysArray(j) = temp
            End If
        Next j
    Next i
    For Each sortedKey In keysArray
        body = body & locationWork(sortedKey) & "<br><br>"
    Next sortedKey
    
    If stakeNumber > 0 Or tagNumber > 0 Then
        body = body & "Customer contact always required if possible, or leave door tag with my name & number<br>"
        body = body & IIf(sap.designerName = "", "[NAME]", sap.designerName) & " - " & IIf(sap.designerNumber = "", "[NUMBER]", sap.designerNumber) & "<br><br>"
    End If
    
    body = body & signiture
    
    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
End Sub

Public Sub EmailForesty()
    On Error Resume Next

    Call SendLogMessage("EmailForesty")

    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet

    recipient = "zach.williams@cmsenergy.com;" & "[FORESTER]"
    ccRecipient = "TRC@cmsenergy.com;"
    
    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail
    
    forcDesc = CopyFORCDescription("<br>")
    
    Call initEmail
    
    Subject = "FORESTRY ESTIMATE - " & sap.notification & " " & Format(Date, "mm/dd/yyyy")
    body = "I am designing a Make Ready job in the " & sap.twp & " MI area that requires a forestry estimate. <br><br>" _
        & "Please see Doc warehouse or KDrive for Forestry Print and Tree Work ROW Control Forms.<br>" _
        & forcDesc & "<br>" _
        & signiture

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
    MsgBox "Put a comment in smartsheets for when the forestry was submitted."
End Sub

Public Sub EmailDesignReview()
    Call SendLogMessage("EmailDesignReview")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    Dim data_ws As Worksheet: Set data_ws = ThisWorkbook.sheets("DATA")
    Dim emailCell As Range
    Set emailCell = data_ws.cells.Find("Design Review Email")
    If Not emailCell Is Nothing Then
        If emailCell.offSet(1, 0).value <> "" Then
            recipient = emailCell.offSet(1, 0).value
        End If
        If emailCell.offSet(2, 0).value <> "" Then
            ccRecipient = emailCell.offSet(2, 0).value & " " & additionalCC & ";"
        End If
    End If
    
    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail
    
    Call initEmail
    
    Subject = sap.notification & " - Design Review"
    body = "Important Notes:<br><br>" _
        & "I have finished design on this this " & sap.numPoles & " pole " & Application.WorksheetFunction.Proper(sap.mode) & " job.<br>" _
        & signiture

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
    MsgBox "Update smart sheets for parker review and number of locations."
End Sub

Public Sub EmailSIInternalReview()
    Call SendLogMessage("EmailSIInternalReview")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    
    Dim locationCount As Integer
    For Each pole In project.poles
        If pole.location <> "" Then locationCount = locationCount + 1
    Next pole
    
    If sap.notification = "" Then MsgBox "Missing Notification Number": Exit Sub
    If sap.mainCost = "" Then MsgBox "Missing Main Notification Cost": Exit Sub
    If sap.constructionMeasure = "" Then MsgBox "Missing Construction Measure Number. Put N/A if there isn't one": Exit Sub
    If sap.Permit = "" Then MsgBox "Missing Permit": Exit Sub
    If sap.designerName = "" Then MsgBox "Missing Designer Name": Exit Sub
    If sap.dueDate = "" Then MsgBox "Missing Due Date": Exit Sub
    If sap.numPoles = "" Then MsgBox "Missing Number of Poles": Exit Sub
    If sap.mainDesDoc = "" Then MsgBox "Missing Main Design Doc Number. Put N/A if there isn't one": Exit Sub
    If sap.treeWork = "" Then MsgBox "Missing Tree Work. Put N/A if there isn't one": Exit Sub
    If sap.stakedLocations = "" Then MsgBox "Missing Staking Locations. Put N/A are there aren't any": Exit Sub
    If sap.stakedBy = "" Then MsgBox "Missing Staked By. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.stakedDate = "" Then MsgBox "Missing Staked Date. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.docWarehouseLink = "" Or sap.docWarehouseLink = "Link Not Found" Then MsgBox "Missing Doc Warehouse Link.": Exit Sub
    If sap.num391Poles = "" Then MsgBox "Missing Number of 391 Forms": Exit Sub
    
    Dim data_ws As Worksheet: Set data_ws = ThisWorkbook.sheets("DATA")
    Dim emailCell As Range
    Set emailCell = data_ws.cells.Find("SI Internal Review Email")
    If Not emailCell Is Nothing Then
        If emailCell.offSet(1, 0).value <> "" Then
            recipient = emailCell.offSet(1, 0).value
        End If
        If emailCell.offSet(2, 0).value <> "" Then
            ccRecipient = emailCell.offSet(2, 0).value & " " & additionalCC & ";"
        End If
    End If

    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail

    If InStr(LCase(sap.treeWork), "n/a") > 0 Or InStr(LCase(sap.treeWork), "na") > 0 Or InStr(LCase(sap.treeWork), "no") > 0 Then
        sap.treeWork = "No"
    ElseIf InStr(LCase(sap.treeWork), "yes") = 0 And InStr(sap.treeWork, "no") = 0 Then
        sap.treeWork = "Yes" & vbLf & sap.treeWork
    End If
    
    Call initEmail
    
    Subject = sap.notification & " - " & sap.Permit & " - System Improvement - Internal Review"
    body = "Important Design Notes:<br><br>" _
        & "SAP Description:<br>" _
        & "Designed by: " & sap.designerName & Chr(32) & sap.designerNumber & "<br>" _
        & "Due Date: " & sap.dueDate & "<br>" _
        & "# of CE Locations: " & locationCount & "<br>" _
        & "Total Planning Hours: " & sap.totalhours & "<br>" _
        & "Total Cost: " & sap.totalCost & "<br><br>" _
        & "<u>Main Notification</u><br>" _
        & "Notification: " & sap.notification & "<br>" _
        & "Design Document: " & sap.mainDesDoc & "<br>" _
        & "Planning Hours: " & sap.mainHours & "<br>" _
        & "Cost: " & sap.mainCost & "<br><br>" _
        & "LLTM Notification: " & sap.longLeadNotification & "<br>" _
        & "LLTM Order: " & sap.longLeadOrder & "<br><br>"
        
        For i = 1 To sap.serviceNotifications.count
            body = body & "<u>OH Service Notification</u><br>"
            body = body & "Notification: " & sap.serviceNotifications(i) & "<br>"
            body = body & "Design Document: "
            If sap.serviceDesDocs.count >= i Then body = body & sap.serviceDesDocs(i)
            body = body & "<br>Planning Hours: "
            If sap.serviceHours.count >= i Then body = body & sap.serviceHours(i)
            body = body & "<br>Cost: "
            If sap.serviceCosts.count >= i Then body = body & sap.serviceCosts(i)
            body = body & "<br><br>"
        Next i
        
        If sap.demoNotification <> "" Then
            body = body & "<u>Demo Notification</u><br>" _
                & "Notification: " & sap.demoNotification & "<br>" _
                & "Design Document: " & sap.demoDesDoc & "<br>" _
                & "Planning Hours: " & sap.demoHours & "<br>" _
                & "Cost: " & sap.demoCost & "<br><br>"
        End If
        
        body = body & "Tree - Trimming: " & Replace(sap.treeWork, vbLf, "<br>") & "<br><br>" _
            & "# 391 Forms: " & sap.num391Poles & "<br><br>" _
            & "CA/Violations NJUNS Project Number: " & sap.njunsProject & "<br>" _
            & "# of Locations: " & sap.njunsLocations & "<br><br>" _
            & "Design Location Numbers Staked: " & sap.stakedLocations & "<br>" _
            & "Staked by: " & sap.stakedBy & "<br>" _
            & "Date Pole Staked: " & sap.stakedDate & "<br><br>" _
            & "Doc Warehouse" & "<br>" _
            & "<a href=""" & sap.docWarehouseLink & """>" & sap.notification & " - Doc Warehouse Link" & "</a>" _
            & signiture _

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
    MsgBox "Update smart sheets to internal review."
End Sub

Public Sub EmailSICEReview()
    Call SendLogMessage("EmailSICEReview")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    
    Dim locationCount As Integer
    For Each pole In project.poles
        If pole.location <> "" Then locationCount = locationCount + 1
    Next pole
    
    If sap.notification = "" Then MsgBox "Missing Notification Number": Exit Sub
    If sap.mainCost = "" Then MsgBox "Missing Main Notification Cost": Exit Sub
    If sap.constructionMeasure = "" Then MsgBox "Missing Construction Measure Number. Put N/A if there isn't one": Exit Sub
    If sap.Permit = "" Then MsgBox "Missing Permit": Exit Sub
    If sap.designerName = "" Then MsgBox "Missing Designer Name": Exit Sub
    If sap.dueDate = "" Then MsgBox "Missing Due Date": Exit Sub
    If sap.numPoles = "" Then MsgBox "Missing Number of Poles": Exit Sub
    If sap.mainDesDoc = "" Then MsgBox "Missing Main Design Doc Number. Put N/A if there isn't one": Exit Sub
    If sap.treeWork = "" Then MsgBox "Missing Tree Work. Put N/A if there isn't one": Exit Sub
    If sap.stakedLocations = "" Then MsgBox "Missing Staking Locations. Put N/A are there aren't any": Exit Sub
    If sap.stakedBy = "" Then MsgBox "Missing Staked By. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.stakedDate = "" Then MsgBox "Missing Staked Date. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.docWarehouseLink = "" Or sap.docWarehouseLink = "Link Not Found" Then MsgBox "Missing Doc Warehouse Link.": Exit Sub
    If sap.num391Poles = "" Then MsgBox "Missing Number of 391 Forms": Exit Sub
    
    Dim data_ws As Worksheet: Set data_ws = ThisWorkbook.sheets("DATA")
    Dim emailCell As Range
    Set emailCell = data_ws.cells.Find("SI CE Review Email")
    If Not emailCell Is Nothing Then
        If emailCell.offSet(1, 0).value <> "" Then
            recipient = emailCell.offSet(1, 0).value
        End If
        If emailCell.offSet(2, 0).value <> "" Then
            ccRecipient = emailCell.offSet(2, 0).value & " " & additionalCC & ";"
        End If
    End If

    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail

    If InStr(LCase(sap.treeWork), "n/a") > 0 Or InStr(LCase(sap.treeWork), "na") > 0 Or InStr(LCase(sap.treeWork), "no") > 0 Then
        sap.treeWork = "No"
    ElseIf InStr(LCase(sap.treeWork), "yes") = 0 And InStr(sap.treeWork, "no") = 0 Then
        sap.treeWork = "Yes" & vbLf & sap.treeWork
    End If
    
    Call initEmail
    
    Subject = sap.notification & " - " & sap.Permit & " - System Improvement - Ready for Review"
    body = "Important Design Notes:<br><br>" _
        & "SAP Description:<br>" _
        & "Designed by: " & sap.designerName & Chr(32) & sap.designerNumber & "<br>" _
        & "Due Date: " & sap.dueDate & "<br>" _
        & "# of CE Locations: " & locationCount & "<br>" _
        & "Total Planning Hours: " & sap.totalhours & "<br>" _
        & "Total Cost: " & sap.totalCost & "<br><br>" _
        & "<u>Main Notification</u><br>" _
        & "Notification: " & sap.notification & "<br>" _
        & "Design Document: " & sap.mainDesDoc & "<br>" _
        & "Planning Hours: " & sap.mainHours & "<br>" _
        & "Cost: " & sap.mainCost & "<br><br>" _
        & "LLTM Notification: " & sap.longLeadNotification & "<br>" _
        & "LLTM Order: " & sap.longLeadOrder & "<br><br>"
        
        For i = 1 To sap.serviceNotifications.count
            body = body & "<u>OH Service Notification</u><br>"
            body = body & "Notification: " & sap.serviceNotifications(i) & "<br>"
            body = body & "Design Document: "
            If sap.serviceDesDocs.count >= i Then body = body & sap.serviceDesDocs(i)
            body = body & "<br>Planning Hours: "
            If sap.serviceHours.count >= i Then body = body & sap.serviceHours(i)
            body = body & "<br>Cost: "
            If sap.serviceCosts.count >= i Then body = body & sap.serviceCosts(i)
            body = body & "<br><br>"
        Next i
        
        If sap.demoNotification <> "" Then
            body = body & "<u>Demo Notification</u><br>" _
                & "Notification: " & sap.demoNotification & "<br>" _
                & "Design Document: " & sap.demoDesDoc & "<br>" _
                & "Planning Hours: " & sap.demoHours & "<br>" _
                & "Cost: " & sap.demoCost & "<br><br>"
        End If
        
        body = body & "Tree - Trimming: " & Replace(sap.treeWork, vbLf, "<br>") & "<br><br>" _
            & "# 391 Forms: " & sap.num391Poles & "<br><br>" _
            & "CA/Violations NJUNS Project Number: " & sap.njunsProject & "<br>" _
            & "# of Locations: " & sap.njunsLocations & "<br><br>" _
            & "Design Location Numbers Staked: " & sap.stakedLocations & "<br>" _
            & "Staked by: " & sap.stakedBy & "<br>" _
            & "Date Pole Staked: " & sap.stakedDate & "<br><br>" _
            & "Doc Warehouse" & "<br>" _
            & "<a href=""" & sap.docWarehouseLink & """>" & sap.notification & " - Doc Warehouse Link" & "</a>" _
            & signiture _

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
    MsgBox "Update smart sheets to CE review."
End Sub

Public Sub EmailSIDesignComplete()
    Call SendLogMessage("EmailSIDesignComplete")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    
    Dim locationCount As Integer
    For Each pole In project.poles
        If pole.location <> "" Then locationCount = locationCount + 1
    Next pole
    
    If sap.notification = "" Then MsgBox "Missing Notification Number": Exit Sub
    If sap.mainCost = "" Then MsgBox "Missing Main Notification Cost": Exit Sub
    If sap.constructionMeasure = "" Then MsgBox "Missing Construction Measure Number. Put N/A if there isn't one": Exit Sub
    If sap.Permit = "" Then MsgBox "Missing Permit": Exit Sub
    If sap.designerName = "" Then MsgBox "Missing Designer Name": Exit Sub
    If sap.dueDate = "" Then MsgBox "Missing Due Date": Exit Sub
    If sap.numPoles = "" Then MsgBox "Missing Number of Poles": Exit Sub
    If sap.mainDesDoc = "" Then MsgBox "Missing Main Design Doc Number. Put N/A if there isn't one": Exit Sub
    If sap.treeWork = "" Then MsgBox "Missing Tree Work. Put N/A if there isn't one": Exit Sub
    If sap.stakedLocations = "" Then MsgBox "Missing Staking Locations. Put N/A are there aren't any": Exit Sub
    If sap.stakedBy = "" Then MsgBox "Missing Staked By. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.stakedDate = "" Then MsgBox "Missing Staked Date. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.docWarehouseLink = "" Or sap.docWarehouseLink = "Link Not Found" Then MsgBox "Missing Doc Warehouse Link.": Exit Sub
    If sap.num391Poles = "" Then MsgBox "Missing Number of 391 Forms": Exit Sub
    
    Dim data_ws As Worksheet: Set data_ws = ThisWorkbook.sheets("DATA")
    Dim emailCell As Range
    Set emailCell = data_ws.cells.Find("SI Design Complete Email")
    If Not emailCell Is Nothing Then
        If emailCell.offSet(1, 0).value <> "" Then
            recipient = emailCell.offSet(1, 0).value
        End If
        If emailCell.offSet(2, 0).value <> "" Then
            ccRecipient = emailCell.offSet(2, 0).value & " " & additionalCC & ";"
        End If
    End If

    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail

    If InStr(LCase(sap.treeWork), "n/a") > 0 Or InStr(LCase(sap.treeWork), "na") > 0 Or InStr(LCase(sap.treeWork), "no") > 0 Then
        sap.treeWork = "No"
    ElseIf InStr(LCase(sap.treeWork), "yes") = 0 And InStr(sap.treeWork, "no") = 0 Then
        sap.treeWork = "Yes" & vbLf & sap.treeWork
    End If
    
    Call initEmail
    
    Subject = sap.notification & " - " & sap.Permit & " - Design Completed - " & Format(Date, "mm/dd/yyyy")
    body = "The " & sap.Permit & " System Improvement job has been completed.<br><br>" _
        & "SAP Description:<br>" _
        & "Designed by: " & sap.designerName & Chr(32) & sap.designerNumber & "<br>" _
        & "Due Date: " & sap.dueDate & "<br>" _
        & "# of CE Locations: " & locationCount & "<br>" _
        & "Total Planning Hours: " & sap.totalhours & "<br>" _
        & "Total Cost: " & sap.totalCost & "<br><br>" _
        & "<u>Main Notification</u><br>" _
        & "Notification: " & sap.notification & "<br>" _
        & "Design Document: " & sap.mainDesDoc & "<br>" _
        & "Planning Hours: " & sap.mainHours & "<br>" _
        & "Cost: " & sap.mainCost & "<br><br>" _
        & "LLTM Notification: " & sap.longLeadNotification & "<br>" _
        & "LLTM Order: " & sap.longLeadOrder & "<br><br>"
        
        For i = 1 To sap.serviceNotifications.count
            body = body & "<u>OH Service Notification</u><br>"
            body = body & "Notification: " & sap.serviceNotifications(i) & "<br>"
            body = body & "Design Document: "
            If sap.serviceDesDocs.count >= i Then body = body & sap.serviceDesDocs(i)
            body = body & "<br>Planning Hours: "
            If sap.serviceHours.count >= i Then body = body & sap.serviceHours(i)
            body = body & "<br>Cost: "
            If sap.serviceCosts.count >= i Then body = body & sap.serviceCosts(i)
            body = body & "<br><br>"
        Next i
        
        If sap.demoNotification <> "" Then
            body = body & "<u>Demo Notification</u><br>" _
                & "Notification: " & sap.demoNotification & "<br>" _
                & "Design Document: " & sap.demoDesDoc & "<br>" _
                & "Planning Hours: " & sap.demoHours & "<br>" _
                & "Cost: " & sap.demoCost & "<br><br>"
        End If
        
        body = body & "Tree - Trimming: " & Replace(sap.treeWork, vbLf, "<br>") & "<br><br>" _
            & "# 391 Forms: " & sap.num391Poles & "<br><br>" _
            & "CA/Violations NJUNS Project Number: " & sap.njunsProject & "<br>" _
            & "# of Locations: " & sap.njunsLocations & "<br><br>" _
            & "Design Location Numbers Staked: " & sap.stakedLocations & "<br>" _
            & "Staked by: " & sap.stakedBy & "<br>" _
            & "Date Pole Staked: " & sap.stakedDate & "<br><br>" _
            & "Doc Warehouse" & "<br>" _
            & "<a href=""" & sap.docWarehouseLink & """>" & sap.notification & " - Doc Warehouse Link" & "</a>" _
            & signiture _

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
    MsgBox "Update smart sheets to submitted."
End Sub

Public Sub EmailMKRInternalReview()
    Call SendLogMessage("EmailMKRInternalReview")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    If sap.notification = "" Then MsgBox "Missing Notification Number": Exit Sub
    If sap.constructionMeasure = "" Then MsgBox "Missing Construction Measure Number. Put N/A if there isn't one": Exit Sub
    If sap.Permit = "" Then MsgBox "Missing Permit": Exit Sub
    If sap.designerName = "" Then MsgBox "Missing Designer Name": Exit Sub
    If sap.dueDate = "" Then MsgBox "Missing Due Date": Exit Sub
    If sap.numPoles = "" Then MsgBox "Missing Number of Poles": Exit Sub
    If sap.applicant = "" Then MsgBox "Missing Applicant": Exit Sub
    If sap.alt1DesDoc = "" Then MsgBox "Missing Design Doc Alt1 Number. Put N/A if there isn't one": Exit Sub
    If sap.treeWork = "" Then MsgBox "Missing Tree Work. Put N/A if there isn't one": Exit Sub
    If sap.numDeniedPoles = "" Then MsgBox "Missing Number of Denied Poles": Exit Sub
    If sap.stakedLocations = "" Then MsgBox "Missing Staking Locations. Put N/A are there aren't any": Exit Sub
    If sap.stakedBy = "" Then MsgBox "Missing Staked By. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.stakedDate = "" Then MsgBox "Missing Staked Date. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.num391Poles = "" Then MsgBox "Missing Number of 391 Forms": Exit Sub
    
    Dim data_ws As Worksheet: Set data_ws = ThisWorkbook.sheets("DATA")
    Dim emailCell As Range
    Set emailCell = data_ws.cells.Find("MKR Internal Review Email")
    If Not emailCell Is Nothing Then
        If emailCell.offSet(1, 0).value <> "" Then
            recipient = emailCell.offSet(1, 0).value
        End If
        If emailCell.offSet(2, 0).value <> "" Then
            ccRecipient = emailCell.offSet(2, 0).value & " " & additionalCC & ";"
        End If
    End If

    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail

    If InStr(LCase(sap.treeWork), "n/a") > 0 Or InStr(LCase(sap.treeWork), "na") > 0 Or InStr(LCase(sap.treeWork), "no") > 0 Then sap.treeWork = "No"
    If InStr(LCase(sap.treeWork), "yes") = 0 And InStr(sap.treeWork, "no") = 0 Then sap.treeWork = "Yes" & "<br>" & sap.treeWork
    
    Call initEmail
    
    Subject = sap.notification & " - " & sap.constructionMeasure & " - " & sap.Permit & " - Internal Review " & Format(Date, "mm/dd/yyyy")
    body = "Important Design Notes:<br><br>" _
        & "Designed by: " & sap.designerName & Chr(32) & sap.designerNumber & "<br><br>" _
        & "Due Date: " & sap.dueDate & "<br>" _
        & "# Poles: " & sap.numPoles & "<br>" _
        & "Applicant: " & sap.applicant & "<br>" _
        & "Notification: " & sap.notification & "<br>" _
        & "Permit: " & sap.Permit & "<br><br>" _
        & "Alt1 Design Document: " & sap.alt1DesDoc & "<br><br>" _
        & "Alt2 Design Document: " & sap.alt2DesDoc & "<br><br>" _
        & "Alt3 Design Document: " & sap.alt3DesDoc & "<br><br>" _
        & "Tree - Trimming: " & Replace(sap.treeWork, vbLf, "<br>") & "<br><br>" _
        & "# 391 Forms: " & sap.num391Poles & "<br><br>" _
        & "# of Denied Poles: " & sap.numDeniedPoles & "<br><br>" _
        & "Design Location Numbers Staked: " & sap.stakedLocations & "<br>" _
        & "Staked by: " & sap.stakedBy & "<br>" _
        & "Date Pole Staked: " & sap.stakedDate & "<br><br>" _
        & "Any questions please feel free to call or e-mail the designer." & "<br>" _
        & signiture _

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
    MsgBox "Update smart sheets to internal review."
End Sub

Public Sub EmailMKRCEReview()
    Call SendLogMessage("EmailMKRCEReview")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    If sap.notification = "" Then MsgBox "Missing Notification Number": Exit Sub
    If sap.constructionMeasure = "" Then MsgBox "Missing Construction Measure Number. Put N/A if there isn't one": Exit Sub
    If sap.Permit = "" Then MsgBox "Missing Permit": Exit Sub
    If sap.designerName = "" Then MsgBox "Missing Designer Name": Exit Sub
    If sap.dueDate = "" Then MsgBox "Missing Due Date": Exit Sub
    If sap.numPoles = "" Then MsgBox "Missing Number of Poles": Exit Sub
    If sap.applicant = "" Then MsgBox "Missing Applicant": Exit Sub
    If sap.alt1DesDoc = "" Then MsgBox "Missing Design Doc Alt1 Number. Put N/A if there isn't one": Exit Sub
    If sap.alt2DesDoc = "" Then MsgBox "Missing Design Doc Alt2 Number. Put N/A if there isn't one": Exit Sub
    If sap.alt3DesDoc = "" Then MsgBox "Missing Design Doc Alt3 Number. Put N/A if there isn't one": Exit Sub
    If sap.longLeadNotification = "" Then MsgBox "Missing Long Notification Number. Generate from EAM": Exit Sub
    If sap.longLeadOrder = "" Then MsgBox "Missing Long Order Number. Generate from EAM": Exit Sub
    If sap.treeWork = "" Then MsgBox "Missing Tree Work. Put N/A if there isn't one": Exit Sub
    If sap.numDeniedPoles = "" Then MsgBox "Missing Number of Denied Poles": Exit Sub
    If sap.stakedLocations = "" Then MsgBox "Missing Staking Locations. Put N/A if there aren't any": Exit Sub
    If sap.stakedBy = "" Then MsgBox "Missing Staked By. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.stakedDate = "" Then MsgBox "Missing Staked Date. Put TBD if it hasn't been staked yet, or N/A if there isn't any": Exit Sub
    If sap.num391Poles = "" Then MsgBox "Missing Number of 391 Forms": Exit Sub
    
    Dim data_ws As Worksheet
    Set data_ws = ThisWorkbook.sheets("DATA")
    Dim emailCell As Range
    Set emailCell = data_ws.cells.Find("MKR CE Review Email")
    If Not emailCell Is Nothing Then
        If emailCell.offSet(1, 0).value <> "" Then
            recipient = emailCell.offSet(1, 0).value
        End If
        If emailCell.offSet(2, 0).value <> "" Then
            ccRecipient = emailCell.offSet(2, 0).value & " " & additionalCC & ";"
        End If
    End If
    
    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail
    
    If InStr(LCase(sap.treeWork), "n/a") > 0 Or InStr(LCase(sap.treeWork), "na") > 0 Or InStr(LCase(sap.treeWork), "no") > 0 Then sap.treeWork = "No"
    If InStr(LCase(sap.treeWork), "yes") = 0 And InStr(sap.treeWork, "no") = 0 Then sap.treeWork = "Yes" & "<br>" & sap.treeWork
    
    Call initEmail
    
    Subject = notification & " - " & sap.constructionMeasure & " - " & sap.Permit & " - MKR - Ready For Review"
    body = "Important Design Notes:" & "<br><br>" _
        & "Designed by: " & sap.designerName & Chr(32) & designerNumber & "<br><br>" _
        & "Due Date: " & sap.dueDate & "<br>" _
        & "# Poles: " & sap.numPoles & "<br>" _
        & "Applicant: " & sap.applicant & "<br>" _
        & "Notification: " & sap.notification & "<br>" _
        & "Permit: " & sap.Permit & "<br><br>" _
        & "Alt1 Design Document: " & sap.alt1DesDoc & "<br><br>" _
        & "Alt2 Design Document: " & sap.alt2DesDoc & "<br><br>" _
        & "Alt3 Design Document: " & sap.alt3DesDoc & "<br><br>" _
        & "Long Lead Time Material" & "<br>" _
        & "Notification: " & sap.longLeadNotification & "<br>" _
        & "Order: " & sap.longLeadOrder & "<br><br>" _
        & "Tree - Trimming: " & Replace(sap.treeWork, vbLf, "<br>") & "<br><br>" _
        & "# 391 Forms: " & sap.num391Poles & "<br><br>" _
        & "# of Denied Poles: " & sap.numDeniedPoles & "<br><br>" _
        & "Design Location Numbers Staked: " & sap.stakedLocations & "<br>" _
        & "Staked by: " & sap.stakedBy & "<br>" _
        & "Date Pole Staked: " & sap.stakedDate & "<br><br>" _
        & "Any questions please feel free to call or e-mail the designer." & "<br>" _
        & signiture

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
    MsgBox "Update smart sheets to CE review."
End Sub

Public Sub EmailMKRDesignComplete()
    Call SendLogMessage("EmailMKRDesignComplete")
    
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    
    If sap.notification = "" Then MsgBox "Missing Notification Number": Exit Sub
    If sap.constructionMeasure = "" Then MsgBox "Missing Construction Measure Number. Put N/A if there isn't one": Exit Sub
    If sap.Permit = "" Then MsgBox "Missing Permit": Exit Sub
    If sap.designerName = "" Then MsgBox "Missing Designer Name": Exit Sub
    If sap.dueDate = "" Then MsgBox "Missing Due Date": Exit Sub
    If sap.numPoles = "" Then MsgBox "Missing Number of Poles": Exit Sub
    If sap.applicant = "" Then MsgBox "Missing Applicant": Exit Sub
    If sap.alt1DesDoc = "" Then MsgBox "Missing Design Doc Alt1 Number. Put N/A if there isn't one": Exit Sub
    If sap.alt1Order = "" Then MsgBox "Missing Design Order Alt1 Number. Put N/A if there isn't one": Exit Sub
    If sap.alt2DesDoc = "" Then MsgBox "Missing Design Doc Alt2 Number. Put N/A if there isn't one": Exit Sub
    If sap.alt2Order = "" Then MsgBox "Missing Design Order Alt2 Number. Put N/A if there isn't one": Exit Sub
    If sap.alt3DesDoc = "" Then MsgBox "Missing Design Doc Alt3 Number. Put N/A if there isn't one": Exit Sub
    If sap.alt3Order = "" Then MsgBox "Missing Design Order Alt3 Number. Put N/A if there isn't one": Exit Sub
    'If sap.longLeadNotification = "" Then MsgBox "Missing Long Notification Number. Generate from EAM. Put N/A if there isn't isn't one": Exit Sub
    'If sap.longLeadOrder = "" Then MsgBox "Missing Long Order Number. Generate from EAM. Put N/A if there isn't one": Exit Sub
    If sap.treeWork = "" Then MsgBox "Missing Tree Work": Exit Sub
    If sap.numDeniedPoles = "" Then MsgBox "Missing Number of Denied Poles": Exit Sub
    If sap.stakedLocations = "" Then MsgBox "Missing Staking Locations. Put N/A if there aren't any": Exit Sub
    If sap.stakedBy = "" Then MsgBox "Missing Staked By. Put N/A if there isn't any": Exit Sub
    If sap.stakedDate = "" Then MsgBox "Missing Staked Date. Put N/A if there isn't any": Exit Sub
    If sap.njunsProject = "" Then MsgBox "Missing NJUNS Project Number. Put N/A if there isn't one": Exit Sub
    If sap.njunsLocations = "" Then MsgBox "Missing NJUNS Locations. Put N/A if there aren't any": Exit Sub
    If sap.num391Poles = "" Then MsgBox "Missing Number of 391 Forms": Exit Sub
    If sap.missdigLocations = "" Then MsgBox "Missing Miss Digs Locations. Put N/A if there aren't any": Exit Sub
    If sap.raildroadPermitRequired = "" Then MsgBox "Missing Railroad Permit Required. Put N/A if there isn't any": Exit Sub
    If sap.railroadPermitCost = "" Then MsgBox "Missing Railroad Permit Cost. Put N/A if there isn't any": Exit Sub
    If sap.permits = "" Then MsgBox "Missing Permits. Put N/A if there aren't any": Exit Sub
    If sap.permitType = "" Then MsgBox "Missing Permit Types. Put N/A if there aren't any": Exit Sub
    If sap.permitCost = "" Then MsgBox "Missing Permit Cost. Put N/A if there isn't any": Exit Sub
    If sap.permitLocations = "" Then MsgBox "Missing Permit Locations. Put N/A if there aren't any": Exit Sub
    If sap.mdot5Day = "" Then MsgBox "Missing MDOT 5-day Permit Locations. Put N/A if there aren't any": Exit Sub
    If sap.mdotTree = "" Then MsgBox "Missing MDOT Tree Permit Locations. Put N/A if there aren't any": Exit Sub
    
    Dim data_ws As Worksheet
    Set data_ws = ThisWorkbook.sheets("DATA")
    Dim emailCell As Range
    Set emailCell = data_ws.cells.Find("MKR Design Complete Email")
    If Not emailCell Is Nothing Then
        If emailCell.offSet(1, 0).value <> "" Then
            recipient = emailCell.offSet(1, 0).value & " " & jucEmail & ";"
        End If
        If emailCell.offSet(2, 0).value <> "" Then
            ccRecipient = emailCell.offSet(2, 0).value & " " & additionalCC & ";"
        End If
    End If

    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail

    recipient = recipient & Utilities.JoinCollection(sap.coordinatorEmails, ";")
    
    If InStr(LCase(sap.treeWork), "n/a") > 0 Or InStr(LCase(sap.treeWork), "na") > 0 Or InStr(LCase(sap.treeWork), "no") > 0 Then sap.treeWork = "No"
    If InStr(LCase(sap.treeWork), "yes") = 0 And InStr(sap.treeWork, "no") = 0 Then sap.treeWork = "Yes" & "<br>" & sap.treeWork
    
    Dim ceWork As String: ceWork = "is not "
    Dim pole As pole
    Dim streetName As String
    Dim streetNames As scripting.Dictionary: Set streetNames = New scripting.Dictionary
    For Each pole In project.poles
        If pole.location <> "" Then ceWork = "is "
        If InStr(pole.address, " ") > 0 And InStr(pole.address, ",") > 0 Then
            streetName = Mid(pole.address, InStr(pole.address, " "), InStr(pole.address, ",") - InStr(pole.address, " "))
            If Not streetNames.exists(streetName) Then streetNames(streetName) = 0
            streetNames(streetName) = streetNames(streetName) + 1
        End If
    Next pole
    Dim max As Integer: max = -1
    streetName = ""
    For Each street In streetNames
        If streetNames(street) > max Then
            streetName = street
            max = streetNames(street)
        End If
    Next street
    
    Call initEmail
    
    Subject = sap.notification & " - " & sap.constructionMeasure & " - " & sap.Permit & " - Design Completed " & Format(Date, "mm/dd/yyyy")
    body = "The design for the " & sap.numPoles & " pole " & sap.applicant & " job along " & streetName & " has been completed. There is " & ceWork & "CE work required.<br><br>" _
        & "<b>Job Information:</b><br>" _
        & "Designed by: " & sap.designerName & Chr(32) & designerNumber & "<br>" _
        & "Notification: " & sap.notification & "<br>" _
        & "Construction Measure #: " & sap.constructionMeasure & "<br>" _
        & "Permit: " & sap.Permit & "<br><br>" _
        & "<b>Alt1</b><br>" _
        & "Design: " & sap.alt1DesDoc & "<br>" _
        & "Order: " & sap.alt1Order & "<br>" _
        & "<b>Alt2</b><br>" _
        & "Design: " & sap.alt2DesDoc & "<br>" _
        & "Order: " & sap.alt2Order & "<br>" _
        & "<b>Alt3</b><br>" _
        & "Design: " & sap.alt3DesDoc & "<br>" _
        & "Order: " & sap.alt3Order & "<br><br>" _
        & "<b>Tree work: </b>" & Replace(sap.treeWork, vbLf, "<br>") & "<br><br>" _
        & "<b>391 Forms:</b><br>" _
        & "# of Poles: " & sap.num391Poles & "<br><br>" _
        & "<b>CA/Violations NJUNS Project Number:</b> " & sap.njunsProject & "<br>" _
        & "# of Locations: " & sap.njunsLocations & "<br><br>" _
        & "<b>CE Maintenance:</b><br>" _
        & "# of Poles: " & sap.numMaintPoles & "<br><br>" _
        & "# of Denied Poles: " & sap.numDeniedPoles & "<br><br>"
        
    body = body & "<b>647 Forms: </b>" & form647 & "<br><br>" _
        & "<b>Comm Make Ready Form included:</b> Yes<br><br>" _
        & "<b>Locations where outages will be required: </b>" & sap.outageRequired & "<br><br>" _
        & "<b>Permits: " & sap.permits & "</b><br>" _
        & "<b>Type of Permit: " & sap.permitType & "</b><br>" _
        & "<b>Permit Cost: " & sap.permitCost & "</b><br>" _
        & "Design Locations requiring permit: " & sap.permitLocations & "<br>" _
        & "Design Locations requiring MISS DIG forms: " & sap.missdigLocations & "<br>" _
        & "Design Locations requiring MDOT 5-day notify forms: " & sap.mdot5Day & "<br>" _
        & "Design Locations requiring MDOT tree-permit forms: " & sap.mdotTree & "<br><br>" _
        & "Design Location Numbers Staked: " & sap.stakedLocations & "<br>" _
        & "<b>Staked by:</b> " & sap.stakedBy & "<br>" _
        & "Date Pole Staked: " & sap.stakedDate & "<br><br>" _
        & "<b>Railroad Permit Required:</b> " & sap.raildroadPermitRequired & "<br>" _
        & "<b>Railroad Permit Cost:</b> " & sap.railroadPermitCost & "<br><br>" _
        & "Any questions please feel free to call or e-mail the designer.<br>" _
        & signiture

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
    
    MsgBox "Update smart sheets to submitted."
End Sub

Public Sub EmailNewNotification()
    Dim sap As sap: Set sap = New sap
    Call sap.extractFromSheet
    
    Dim ohs As Boolean
    Dim demo As Boolean

    ohs = sap.serviceNotifications.count > 0
    demo = sap.demoNotification <> ""
    
    If Not ohs And Not demo Then Exit Sub
    
    Call initEmail
    
    recipient = "jason.haas@cmsenergy.com;"
    ccRecipient = "TRC@cmsenergy.com;van.huynh@cmsenergy.com;"
    
    For Each leadEmail In sap.leadEmails
        If InStr(1, recipient, leadEmail, vbTextCompare) = 0 And InStr(1, ccRecipient, leadEmail, vbTextCompare) = 0 Then
            ccRecipient = ccRecipient & leadEmail
        End If
    Next leadEmail
    
    Subject = IIf(demo, "Demo", "") & IIf(demo And ohs, "/", "") & IIf(ohs, "OHS", "") & " Notification for " & sap.notification
    
    yellowHighlight = "<span style='background-color: #FFFF00; padding: 2px 4px; display: inline-block;'>"
    
    body = "Hello,<br><br>"
    body = body & "I created a" & IIf(ohs, "n OHS ", "") & IIf(ohs And demo, "and a", "") & IIf(demo, " DEMO ", "") & " notification<br><br>"
    body = body & "The new notification is highlighted below, with the original above it.<br><br>"
    body = body & sap.notification & " " & sap.Permit & "<br>"
    If ohs Then
        For i = 1 To sap.serviceNotifications.count
            body = body & yellowHighlight & sap.serviceNotifications(i) & " " & sap.Permit & " - OHS "
            If sap.serviceHouseNumbers.count >= i Then
                body = body & sap.serviceHouseNumbers(i)
            Else
                body = body & "[HOUSE NUMBER]"
            End If
            body = body & "</span><br>"
        Next i
    End If
    If demo Then body = body & yellowHighlight & sap.demoNotification & " " & sap.Permit & " - DEMO</span><br>"
    body = body & "<br>This is ready for your review.<br>"
    body = body & signiture

    outlookMail.To = recipient
    outlookMail.cc = ccRecipient
    outlookMail.Subject = Subject
    outlookMail.htmlbody = body
End Sub

Private Sub initEmail()
    Set outlookApp = CreateObject("outlook.Application")
    Set outlookMail = outlookApp.createItem(0)
    
    outlookMail.Display
    signiture = outlookMail.htmlbody
End Sub




