Attribute VB_Name = "RemedyGen"
Sub RemedyGenerator()
    On Error Resume Next
    
    Call LogMessage.SendLogMessage("RemedyGenerator")
    
    Dim modificationCells As Collection
    Dim otherModificationCells As scripting.Dictionary
    
    Dim wires As Collection: Set wires = New Collection
    Dim Sheet As Worksheet: Set Sheet = ThisWorkbook.ActiveSheet
    Dim spans As Integer: spans = 0
    Dim weps As scripting.Dictionary: Set weps = New scripting.Dictionary
    Dim i, j As Integer
    Dim midspans As scripting.Dictionary
    Dim overlash As Boolean
    
    If Sheet.name = "4 Spans" Or Sheet.name = "8 Spans" Or Sheet.name = "12 Spans" Or Sheet.cells(2, 2).value <> "Notification:" Then
        MsgBox "You need to have a pole detail sheet active to run this script."
        Exit Sub
    End If
    
    Dim comms As Collection: Set comms = New Collection
    comms.Add "COMM1"
    comms.Add "COMM2"
    comms.Add "COMM3"
    comms.Add "COMM4"
    comms.Add "COMM5"
    comms.Add "COMM6"
    comms.Add "COMM7"
    comms.Add "COMM8"
    
    Set regex = CreateObject("VBScript.RegExp")
    With regex
        .Pattern = "^(.*?)(?=\()"
        .IgnoreCase = True
        .Global = False
    End With
    
    Dim found As Boolean
    For i = 1 To 12
        found = False
        For Each name In Sheet.names
            If name.name = "'" & Sheet.name & "'" & "!" & "TOPOLE" & i Then
                found = True
                spans = i
                Exit For
            End If
        Next name
        If Not found Then Exit For
    Next i
    
    Dim applicant As wire: Set applicant = Nothing
    Set adjacentHeights = New scripting.Dictionary
    Set midspans = New scripting.Dictionary
    Set applicant = New wire
    applicant.owner = Trim(UCase(Sheet.Range("APPLICANT")))
    applicant.height = Utilities.convertToInches(Sheet.Range("PROPOSEDHEIGHT"))
    If Utilities.convertToInches(Sheet.Range("CMRF1")) > 0 Then
        applicant.modification = Utilities.convertToInches(Sheet.Range("CMRF1"))
    Else
        applicant.modification = applicant.height
    End If
    For i = 1 To spans
        If Trim(Replace(Sheet.Range("TOPOLE" & i).offSet(1, 0).text, "-", "")) <> "" Then
            Dim midspan As Integer: midspan = Utilities.convertToInches(Sheet.Range("TOPOLE" & i).offSet(1, 0).text)
            midspans.Add i, midspan
            If Not weps.exists(i) Then weps.Add i, Sheet.Range("TOPOLE" & i).text
            If regex.Test(weps(i)) Then
                Set matches = regex.Execute(weps(i))
                Dim otherSheetName As String: otherSheetName = matches(0)
                If SheetExists(otherSheetName) Then
                    Dim otherSheet As Worksheet: Set otherSheet = Utilities.GetPDS(otherSheetName)
                    Dim adjacentHeight As Integer: adjacentHeight = Utilities.convertToInches(otherSheet.Range("PROPOSEDHEIGHT"))
                    Dim adjacentModification As Integer: adjacentModification = Utilities.convertToInches(otherSheet.Range("CMRF1"))
                    If InStr(adjacentHeight, "OL") = 0 And adjacentHeight <> adjacentModification And adjacentHeight > 0 And adjacentModification > 0 Then
                        adjacentHeights.Add i, New Collection
                        adjacentHeights(i).Add adjacentHeight
                        adjacentHeights(i).Add adjacentModification
                    ElseIf InStr(adjacentHeight, "OL") > 0 And adjacentModification > 0 Then
                        adjacentHeights.Add i, New Collection
                        adjacentHeights(i).Add adjacentHeight
                        adjacentHeights(i).Add adjacentModification
                    End If
                End If
            End If
        End If
    Next i
    
    Set applicant.midspans = midspans
    Set applicant.adjacentHeights = adjacentHeights
    
    overlash = False
    Set modificationCells = New Collection
    Set otherModificationCells = New scripting.Dictionary
    For i = 0 To 50
        If Sheet.Range("CMOWNER").offSet(i, 0).Interior.color = 16777215 Then Exit For
        If Sheet.Range("CMOWNER").offSet(i, 0) = "" Then Exit For
        If Sheet.Range("CMOWNER").offSet(i, 0).text = "Clearance Requirment" Then Exit For
        addComm = True
        Dim owner As String: owner = Trim(UCase(Replace(Replace(Sheet.Range("CMOWNER").offSet(i, 0).text, " MSG", ""), " SVC", "")))
        Dim height As Integer: height = Utilities.convertToInches(Sheet.Range("CMHEIGHT").offSet(i, 0).text)
        
        If InStr(Sheet.Range("CMOWNER").offSet(i, 0).text, "SVC") > 0 Then
            For j = 0 To 50
                If Sheet.Range("CMOWNER").offSet(j, 0).Interior.color = 16777215 Then Exit For
                If Sheet.Range("CMOWNER").offSet(j, 0) = "" Then Exit For
                If Sheet.Range("CMOWNER").offSet(j, 0).text = "Clearance Requirment" Then Exit For
                If Replace(Trim(Sheet.Range("CMOWNER").offSet(j, 0).text), " MSG", "") = owner Then
                    addComm = False
                    Exit For
                End If
            Next j
        End If
        If addComm Then
            Set midspans = New scripting.Dictionary
            Set adjacentHeights = New scripting.Dictionary
            For j = 1 To spans
                midspan = Utilities.convertToInches(Sheet.Range("CMMIDSPAN" & j).offSet(i, 0).text)
                If midspan > 0 Then
                    midspans.Add j, midspan
                    If Not weps.exists(j) Then weps.Add j, Sheet.Range("TOPOLE" & j).value
                    If regex.Test(weps(j)) Then
                        Set matches = regex.Execute(weps(j))
                        otherSheetName = matches(0)
                        If SheetExists(otherSheetName) Then
                            Set otherSheet = Utilities.GetPDS(otherSheetName)
                            If Not otherModificationCells.exists(otherSheet.name) Then otherModificationCells.Add otherSheet.name, New Collection
                            adjacentHeight = getHeight(otherSheet, owner, midspan, Sheet.Range("POLENUM").text)
                            Set modcell = findModCell(otherSheet, adjacentHeight, owner, False, otherModificationCells(otherSheet.name))
                            If Not modcell Is Nothing Then
                                adjacentModification = Utilities.convertToInches(modcell.value)
                                If adjacentModification < 1 Then adjacentModification = adjacentHeight
                                
                                If adjacentModification > 0 Then
                                    adjacentHeights.Add j, New Collection
                                    adjacentHeights(j).Add adjacentHeight
                                    adjacentHeights(j).Add adjacentModification
                                End If
                            End If
                        End If
                    End If
                End If
            Next j
            
            If owner = applicant.owner Then
                If overlash Then MsgBox "Warning, Remedy generator won't work correctly on an overlash job where the applicant is attached at 2 different heights"
                overlash = True
                applicant.height = height
                If Utilities.convertToInches(Sheet.Range("CMRF1")) > 0 Then
                    applicant.modification = Utilities.convertToInches(Sheet.Range("CMRF1"))
                Else
                    applicant.modification = Utilities.convertToInches(findModCell(Sheet, height, owner).text)
                    If applicant.modification < 1 Then applicant.modification = height
                End If
                
                For Each key In midspans.keys
                    If adjacentHeights.exists(key) Then
                        Set applicant.adjacentHeights.item(key) = adjacentHeights.item(key)
                        adjacentHeights.Remove key
                    End If
                    If applicant.midspans.exists(key) Then
                        If applicant.midspans(key) > midspans.item(key) Then applicant.midspans.item(key) = midspans.item(key)
                    Else
                        applicant.midspans.Add key, midspans.item(key)
                        If Not adjacentHeights.exists(key) Then
                            If regex.Test(weps(key)) Then
                                Set matches = regex.Execute(weps(key))
                                otherSheetName = matches(0)
                                If SheetExists(otherSheetName) Then
                                    Set otherSheet = Utilities.GetPDS(otherSheetName)
                                    midspan = key
                                    adjacentHeight = getHeight(otherSheet, owner, midspan, Sheet.Range("POLENUM").text)
                                    adjacentModification = otherSheet.Range("CMRF1")
                                    If Len(adjacentModification) > 0 Then
                                        If Not IsNumeric(Left(adjacentModification, 1)) Then adjacentModification = adjacentHeight
                                    Else
                                        adjacentModification = adjacentHeight
                                    End If
                                    If adjacentHeight <> adjacentModification And Utilities.convertToInches(adjacentModification) > 0 Then
                                        applicant.adjacentHeights.Add key, New Collection
                                        applicant.adjacentHeights(key).Add Utilities.convertToInches(adjacentHeight)
                                        applicant.adjacentHeights(key).Add Utilities.convertToInches(adjacentModification)
                                    End If
                                End If
                            End If
                        End If
                    End If
                    
                    midspans.Remove key
                Next key
            End If
            
            
            If midspans.count > 0 Then
                Dim wire As wire: Set wire = New wire
                
                overlash = False
                If wire.owner = applicant.owner Then overlash = True
                
                wire.owner = owner
                wire.height = height
                Dim modification As String
                Set modcell = findModCell(Sheet, wire.height, wire.owner, False, modificationCells)
                If Not modcell Is Nothing Then wire.modification = Utilities.convertToInches(modcell.value)
                If wire.modification < 1 Then wire.modification = wire.height
                
                duplicate = False
                For Each otherWire In wires
                    If wire.owner = otherWire.owner And wire.height = otherWire.height Then
                        duplicate = True
                        For Each key In otherWire.midspans
                            If midspans.exists(key) Then duplicate = False
                        Next key
                        If duplicate Then
                            For Each key In midspans
                                otherWire.midspans.Add key, midspans(key)
                            Next key
                            For Each key In adjacentHeights
                                otherWire.adjacentHeights.Add key, adjacentHeights(key)
                            Next key
                            Exit For
                        End If
                    End If
                Next otherWire
                
                If Not duplicate Then
                    Set wire.midspans = midspans
                    Set wire.adjacentHeights = adjacentHeights
                    wires.Add wire
                End If
            End If
        End If
    Next i
      
    Dim powers As Collection: Set powers = New Collection
    Dim OGPowers As Collection: Set OGPowers = New Collection
    
    If Sheet.Range("LWSTPWR") = "" Then
        powers.Add "N/A"
        OGPowers.Add "N/A"
    Else
        parts = Split(Sheet.Range("LWSTPWR"), vbLf)
        OGPowers.Add Utilities.convertToInches(CStr(parts(0)))
        If UBound(parts) > 0 Then
            If Utilities.convertToInches(CStr(parts(1))) > 0 Then
                powers.Add Utilities.convertToInches(parts(1))
            Else
                powers.Add Utilities.convertToInches(parts(0))
            End If
        Else
            powers.Add Utilities.convertToInches(parts(0))
        End If
    End If
    
    If Sheet.Range("STLTBRKT") = "" Then
        powers.Add "N/A"
        OGPowers.Add "N/A"
    Else
        parts = Split(Sheet.Range("STLTBRKT"), vbLf)
        OGPowers.Add Utilities.convertToInches(parts(0))
        If UBound(parts) > 0 Then
            If Utilities.convertToInches(parts(1)) > 0 Then
                powers.Add Utilities.convertToInches(parts(1))
            Else
                powers.Add Utilities.convertToInches(parts(0))
            End If
        Else
            powers.Add Utilities.convertToInches(parts(0))
        End If
    End If
    
    If Sheet.Range("STLTDL") = "" Then
        powers.Add "N/A"
        OGPowers.Add "N/A"
    Else
        parts = Split(Sheet.Range("STLTDL"), vbLf)
        OGPowers.Add Utilities.convertToInches(parts(0))
        If UBound(parts) > 0 Then
            If Utilities.convertToInches(parts(1)) > 0 Then
                powers.Add Utilities.convertToInches(parts(1))
                Else
                powers.Add Utilities.convertToInches(parts(0))
            End If
        Else
            powers.Add Utilities.convertToInches(parts(0))
        End If
    End If
    
    Dim clearanceMidspans As scripting.Dictionary: Set clearanceMidspans = New scripting.Dictionary
    Dim OGClearanceMidspans As scripting.Dictionary: Set OGClearanceMidspans = New scripting.Dictionary
    
    For Each wep In weps
        If Sheet.Range("CMMIDSPAN" & wep).offSet(-2, 0).text <> "" Then
            parts = Split(Sheet.Range("CMMIDSPAN" & wep).offSet(-2, 0).text, vbLf)
            OGClearanceMidspans.Add wep, Utilities.convertToInches(parts(0)) + 30
            If UBound(parts) > 0 Then
                If Utilities.convertToInches(parts(1)) > 0 Then
                    clearanceMidspans.Add wep, Utilities.convertToInches(parts(1)) + 30
                Else
                    clearanceMidspans.Add wep, Utilities.convertToInches(parts(0)) + 30
                End If
            Else
                clearanceMidspans.Add wep, Utilities.convertToInches(parts(0)) + 30
            End If
        Else
            OGClearanceMidspans.Add wep, -1
            clearanceMidspans.Add wep, -1
        End If
    Next wep
    
    Dim IgnoreBolt As Boolean
    If InStr(Sheet.Range("NJUNSTICKET"), "PT") > 0 Or Sheet.Range("REPLACEPOLE").value = True Then IgnoreBolt = True
    
    Dim Bonded As Boolean
    If Sheet.Range("BONDED") = "Yes" Then
        Bonded = True
    Else
        If InStr(Sheet.Range("ALTONE"), "BOND") > 0 Then Bonded = True
    End If
    
    Unload RemedyGenerator_Form
    Call RemedyGenerator_Form.Initialize(Sheet, powers, OGPowers, clearanceMidspans, OGClearanceMidspans, weps, applicant, wires, IgnoreBolt, Bonded, overlash)
    RemedyGenerator_Form.Show vbModeless
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub

Private Function getMod(Sheet As Worksheet, height As Integer, owner As String, comms As Collection) As Integer
    If height > 0 Then
        For Each commCellName In comms
            If InStr(Sheet.Range(commCellName).text, "COMM #") > 0 Then Exit For
            If InStr(1, Sheet.Range(commCellName).text, owner, vbTextCompare) > 0 Then
                Set startingPoint = Sheet.Range(commCellName).offSet(1, 0)
                For i = 1 To 100 Step 2
                    If startingPoint.offSet(i, 0).text = "" Then Exit For
                    If Utilities.convertToInches(startingPoint.offSet(i, 0).text) = height And Utilities.convertToInches(startingPoint.offSet(i, 1).text) > 0 Then
                        getMod = Utilities.convertToInches(startingPoint.offSet(i, 0).offSet(0, 1).text)
                        Exit Function
                    End If
                Next i
            End If
        Next commCellName
    End If
    
    getMod = height
End Function

Private Function getHeight(Sheet As Worksheet, owner As String, midspan As Integer, poleNumber As String) As Integer
    Set regex = CreateObject("VBScript.RegExp")
    With regex
        .Pattern = "^(.*?)(?=\()"
        .IgnoreCase = True
        .Global = False
    End With
    
    Dim Span As Integer: Span = 0
    For i = 1 To 12
        If Utilities.RangeExists(Sheet, "TOPOLE" & i) Then
            If regex.Test(Sheet.Range("TOPOLE" & i)) Then
                Set matches = regex.Execute(Sheet.Range("TOPOLE" & i))
                If matches(0) = poleNumber Then
                    Span = i
                    Exit For
                End If
            End If
        End If
        If Span <> 0 Then Exit For
    Next i
    
    If Span <> 0 Then
        For i = 0 To 100
            If Sheet.Range("CMMIDSPAN" & Span).offSet(i + 1, 0).Interior.color <> 16312794 Then Exit For
            If Utilities.convertToInches(Sheet.Range("CMMIDSPAN" & Span).offSet(i, 0).text) = midspan And InStr(Sheet.Range("CMOWNER").offSet(i, 0).text, owner) > 0 Then
                getHeight = Utilities.convertToInches(Sheet.Range("CMHEIGHT").offSet(i, 0).text)
                Exit Function
            End If
        Next i
    End If
    
    getHeight = -1
End Function

Public Sub calculateProposedMidspans(Optional poleSheet As Worksheet)

    On Error Resume Next
    
    Dim Sheet As Worksheet, Sheet2 As Worksheet

    If poleSheet Is Nothing Then
        Call LogMessage.SendLogMessage("calculateProposedMidspans")
    
        Set Sheet = ThisWorkbook.ActiveSheet()
        If Sheet.name = "4 Spans" Or Sheet.name = "8 Spans" Or Sheet.name = "12 Spans" Or Sheet.cells(2, 2).value <> "Notification:" Then
            MsgBox "You need to have a pole detail sheet active to run this script."
            Exit Sub
        End If
    Else
        Set Sheet = poleSheet
    End If
    
    PROPOSEDHEIGHT = Sheet.Range("PROPOSEDHEIGHT").value
    finalHeight = Sheet.Range("CMRF1").value
    
    If Utilities.convertToInches(PROPOSEDHEIGHT) < 1 Then
        If poleSheet Is Nothing Then
            MsgBox "Please put a Proposed Height first"
        End If
        Exit Sub
    End If

    If Utilities.convertToInches(finalHeight) < 1 Then
        If poleSheet Is Nothing Then
            MsgBox "Please put a New Attacher Height first"
        End If
        Exit Sub
    End If
    
    difference = Utilities.convertToInches(finalHeight) - Utilities.convertToInches(PROPOSEDHEIGHT)
    midspanChange = difference / 2
    
    updatedMidspans = ""
    polesChanged = ""
    
    For i = 1 To 12
        midspanChange2 = 0
        updatedMidspan = ""
        midspan = ""
        direction = ""
        Set toPoleCell = Nothing
        If Utilities.RangeExists(Sheet, "TOPOLE" & i) Then Set toPoleCell = Sheet.Range("TOPOLE" & i)
        If toPoleCell Is Nothing Then Exit For
        midspan = toPoleCell.offSet(1, 0).value
        If Utilities.convertToInches(midspan) > 0 Then
            parenth = InStr(toPoleCell.value, "(")
            If parenth > 0 Then
                pole = Left(toPoleCell.value, parenth - 1)
                If Utilities.SheetExists(pole) Then
                    For Each oSheet In ThisWorkbook.sheets
                        If ThisWorkbook.RemoveParentheses(oSheet.name) = pole Then
                            Set Sheet2 = oSheet
                            Exit For
                        End If
                    Next oSheet
                    
                    direction = " @P" & pole
                    
                    If Utilities.convertToInches(Sheet2.Range("CMRF1").value) > 0 Then
                        proposedHeight2 = Sheet2.Range("PROPOSEDHEIGHT").value
                        finalHeight2 = Sheet2.Range("CMRF1").value
                        difference2 = Utilities.convertToInches(finalHeight2) - Utilities.convertToInches(proposedHeight2)
                        midspanChange2 = difference2 / 2
                        
                        If InStr(Sheet2.Range("CMRF2").value, " @P" & Sheet.Range("POLENUM")) > 0 Then
                            If poleSheet Is Nothing Then
                                answer = MsgBox("Do you want to update the value of midspans on pole " & pole, vbYesNoCancel + vbQuestion, "Confirmation")
                            Else
                                answer = vbNo
                            End If
                            
                            If answer = vbYes Then
                                Dim lines() As String
                                lines = Split(Sheet2.Range("CMRF2").value, vbLf)
                                For j = LBound(lines) To UBound(lines)
                                    If InStr(lines(j), " @P" & Sheet.Range("POLENUM")) > 0 Then
                                        lines(j) = Utilities.inchesToFeetInches(Utilities.convertToInches(midspan) + Int(midspanChange + midspanChange2)) & " @P" & Sheet.Range("POLENUM")
                                    End If
                                Next j
                                Sheet2.Range("CMRF2").value = Join(lines, vbLf)
                                If polesChanged <> "" Then polesChanged = polesChanged & ", "
                                polesChanged = polesChanged & pole
                            End If
                            midspan = ""
                        End If
                    End If
                Else
                    direction = " " & pole
                End If
                If midspan <> "" Then
                    updatedMidspan = Utilities.inchesToFeetInches(Utilities.convertToInches(midspan) + Int(midspanChange + midspanChange2))
                    If updatedMidspans <> "" Then updatedMidspans = updatedMidspans & vbLf
                    updatedMidspans = updatedMidspans & updatedMidspan & direction
                End If
            End If

        End If
    Next i
    
    If updatedMidspans <> "" And polesChanged <> "" Then
        Sheet.Range("CMRF2").value = updatedMidspans
        If poleSheet Is Nothing Then
            MsgBox "Updated the midspans on this pole" & vbLf & "Poles: " & polesChanged & " have also had their midspans updated on a different page"
        End If
    ElseIf updatedMidspans <> "" Then
        Sheet.Range("CMRF2").value = updatedMidspans
        If poleSheet Is Nothing Then
            MsgBox "Updated the midspans on this pole"
        End If
    ElseIf polesChanged <> "" Then
        If poleSheet Is Nothing Then
            MsgBox "Poles: " & polesChanged & " have had their midspans updated on a different page"
        End If
    End If
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub

Public Function findModCell(Sheet As Worksheet, height As Integer, owner As String, Optional findEmpty As Boolean, Optional modificationCells As Collection) As Range
    
    On Error Resume Next
    Dim commCellName As String
    Dim cell As Range
    
    If height > 0 Then
        For i = 1 To 8
            commCellName = "COMM" & i
            If InStr(Sheet.Range(commCellName).text, "COMM #") > 0 Then Exit For
            If InStr(1, Sheet.Range(commCellName).text, owner, vbTextCompare) > 0 Then
                Set startingPoint = Sheet.Range(commCellName).offSet(1, 0)
                For j = 1 To 100 Step 2
                    If startingPoint.offSet(j, 0).text = "" Then Exit For
                    If Utilities.convertToInches(startingPoint.offSet(j, 0)) = height Then
                        If (findEmpty And startingPoint.offSet(j, 0).offSet(0, 1) = "") Or Not findEmpty Then
                            Unique = True
                            If Not modificationCells Is Nothing Then
                                For Each cell In modificationCells
                                    If cell.address = startingPoint.offSet(j, 0).offSet(0, 1).address Then
                                        Unique = False
                                        Exit For
                                    End If
                                Next cell
                            End If
                            If Unique Then
                                Set findModCell = startingPoint.offSet(j, 0).offSet(0, 1)
                                If Not modificationCells Is Nothing Then modificationCells.Add startingPoint.offSet(j, 0).offSet(0, 1)
                                Exit Function
                            End If
                        End If
                    End If
                Next j
            End If
        Next i
    End If
    
    Set findModCell = Nothing
End Function

Public Sub clearModCells(Sheet As Worksheet)
    For i = 1 To 8
        commCellName = "COMM" & i
        If InStr(Sheet.Range(commCellName).text, "COMM #") > 0 Then Exit For
        Set startingPoint = Sheet.Range(commCellName).offSet(1, 0)
        For j = 1 To 100 Step 2
            If startingPoint.offSet(j, 0).text = "" Then Exit For
            startingPoint.offSet(j, 0).offSet(0, 1) = ""
        Next j
    Next i
End Sub
