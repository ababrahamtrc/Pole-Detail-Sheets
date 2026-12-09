Attribute VB_Name = "FixPDS"
Public Sub fixAttachmentHeights()
    On Error Resume Next
    
    Call LogMessage.SendLogMessage("fixAttachmentHeights")
    
    Dim Sheet As Worksheet: Set Sheet = ThisWorkbook.ActiveSheet()
    If Not Utilities.IsPDS(Sheet) Then
        MsgBox "You need to have a pole detail sheet active to run this script."
        Exit Sub
    End If
    
    Dim spans As Integer: spans = 0
    
    answer = MsgBox("Do you want to automatically sort the attachments in the Utility and Communications sections?" & pole, vbYesNoCancel + vbQuestion, "Confirmation")
    If answer <> vbYes Then Exit Sub
    
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    For i = 1 To 12
        For Each name In Sheet.names
            If name.name = "'" & Sheet.name & "'" & "!" & "TOPOLE" & i Then spans = spans + 1
        Next name
    Next i
    
    Dim comp As Component
    Dim utilityComponentsDict As scripting.Dictionary: Set utilityComponentsDict = New scripting.Dictionary
    Dim utilityComponents As Collection: Set utilityComponents = New Collection
    Dim commComponentsDict As scripting.Dictionary: Set commComponentsDict = New scripting.Dictionary
    Dim commComponents As Collection: Set commComponents = New Collection
    Dim midspans As scripting.Dictionary
    
    For i = 1 To 100
        If Sheet.Range("UTTYPE").offSet(i - 1, 0).Interior.color <> 16312794 Then Exit For
        If Trim(Sheet.Range("UTHEIGHT").offSet(i - 1, 0).value) <> "" Then
            Set comp = New Component
            comp.height = Utilities.convertToInches(ThisWorkbook.RemoveParentheses(Sheet.Range("UTHEIGHT").offSet(i - 1, 0).text))
            comp.bottomHeight = Utilities.convertToInches(ThisWorkbook.InsideParentheses(Sheet.Range("UTHEIGHT").offSet(i - 1, 0).text))
            comp.componentType = Sheet.Range("UTTYPE").offSet(i - 1, 0).text
            comp.size = Sheet.Range("UTSIZE").offSet(i - 1, 0).text
            key = comp.height & comp.componentType & comp.size
            For j = 1 To spans
                midspan = Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).text
                If midspan = "" Then midspan = "-"
                comp.midspans.Add j, midspan
            Next j
            Do
                sharingSpan = False
                If utilityComponentsDict.exists(key) Then
                    For Each midspanSlot In comp.midspans
                        If Replace(comp.midspans(midspanSlot), "-", "") <> "" And Replace(utilityComponentsDict(key).midspans(midspanSlot), "-", "") <> "" Then
                            sharingSpan = True
                            Exit For
                        End If
                    Next midspanSlot
                    If sharingSpan Then
                        key = key & 1
                    Else
                        For Each midspanSlot In comp.midspans
                            If Replace(comp.midspans(midspanSlot), "-", "") <> "" And Replace(utilityComponentsDict(key).midspans(midspanSlot), "-", "") = "" Then
                                utilityComponentsDict(key).midspans(midspanSlot) = comp.midspans(midspanSlot)
                            End If
                        Next midspanSlot
                        Exit Do
                    End If
                End If
            Loop While utilityComponentsDict.exists(key)
            If Not utilityComponentsDict.exists(key) Then utilityComponentsDict.Add key, comp
        End If
    Next i
    
    For i = 1 To 100
        If Sheet.Range("CMOWNER").offSet(i - 1, 0).Interior.color <> 16312794 Then Exit For
        If Trim(Sheet.Range("CMHEIGHT").offSet(i - 1, 0).value) <> "" Then
            Set comp = New Component
            comp.height = Utilities.convertToInches(ThisWorkbook.RemoveParentheses(Sheet.Range("CMHEIGHT").offSet(i - 1, 0).text))
            comp.bottomHeight = Utilities.convertToInches(ThisWorkbook.InsideParentheses(Sheet.Range("CMHEIGHT").offSet(i - 1, 0).text))
            comp.owner = Sheet.Range("CMOWNER").offSet(i - 1, 0).text
            comp.size = Sheet.Range("CMSIZE").offSet(i - 1, 0).text
            key = comp.height & comp.owner & comp.size
            For j = 1 To spans
                midspan = Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).text
                If midspan = "" Then midspan = "-"
                comp.midspans.Add j, midspan
            Next j
            Do
                sharingSpan = False
                If commComponentsDict.exists(key) Then
                    For Each midspanSlot In comp.midspans
                        If Replace(comp.midspans(midspanSlot), "-", "") <> "" And Replace(commComponentsDict(key).midspans(midspanSlot), "-", "") <> "" Then
                            sharingSpan = True
                            Exit For
                        End If
                    Next midspanSlot
                    If sharingSpan Then
                        key = key & 1
                    Else
                        For Each midspanSlot In comp.midspans
                            If Replace(comp.midspans(midspanSlot), "-", "") <> "" And Replace(commComponentsDict(key).midspans(midspanSlot), "-", "") = "" Then
                                commComponentsDict(key).midspans(midspanSlot) = comp.midspans(midspanSlot)
                            End If
                        Next midspanSlot
                        Exit Do
                    End If
                End If
            Loop While commComponentsDict.exists(key)
            If Not commComponentsDict.exists(key) Then commComponentsDict.Add key, comp
        End If
    Next i
   
    Set utilityComponents = Utilities.sortComponents(utilityComponentsDict)
    Set commComponents = Utilities.sortComponents(commComponentsDict)
   
    For i = 1 To 100
        If Sheet.Range("UTTYPE").offSet(i - 1, 0).Interior.color <> 16312794 Then Exit For
        If i <= utilityComponents.count Then
            Set comp = utilityComponents(i)
            displayHeight = Utilities.inchesToFeetInches(comp.height)
            If comp.bottomHeight > 0 Then displayHeight = displayHeight & "(" & Utilities.inchesToFeetInches(comp.bottomHeight) & ")"
            
            If Sheet.Range("UTHEIGHT").offSet(i - 1, 0).text <> displayHeight Then Sheet.Range("UTHEIGHT").offSet(i - 1, 0) = displayHeight
            If Sheet.Range("UTTYPE").offSet(i - 1, 0).text <> comp.componentType Then Sheet.Range("UTTYPE").offSet(i - 1, 0) = comp.componentType
            If Sheet.Range("UTSIZE").offSet(i - 1, 0).text <> comp.size Then Sheet.Range("UTSIZE").offSet(i - 1, 0) = comp.size
            For j = 1 To comp.midspans.count
                If Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).text <> comp.midspans(j) Then Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0) = comp.midspans(j)
                If comp.midspans(j) <> "-" Then
                    If Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment <> xlLeft Then Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment = xlLeft
                Else
                    If Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment <> xlCenter Then Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment = xlCenter
                End If
            Next j
        Else
            If Sheet.Range("UTHEIGHT").offSet(i - 1, 0).text <> "" Then Sheet.Range("UTHEIGHT").offSet(i - 1, 0) = ""
            If Sheet.Range("UTTYPE").offSet(i - 1, 0).text <> "" Then Sheet.Range("UTTYPE").offSet(i - 1, 0) = ""
            If Sheet.Range("UTSIZE").offSet(i - 1, 0).text <> "" Then Sheet.Range("UTSIZE").offSet(i - 1, 0) = ""
            For j = 1 To comp.midspans.count
                If Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).text <> "" Then Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0) = ""
                If Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment <> xlCenter Then Sheet.Range("UTMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment = xlCenter
            Next j
        End If
    Next i
    
    For i = 1 To 100
        If Sheet.Range("CMOWNER").offSet(i - 1, 0).Interior.color <> 16312794 Then Exit For
        If Sheet.Range("CMOWNER").offSet(i - 1, -1).value <> CStr(i) Then Sheet.Range("CMOWNER").offSet(i - 1, -1).value = i
        If i <= commComponents.count Then
            Set comp = commComponents(i)
            displayHeight = Utilities.inchesToFeetInches(comp.height)
            If comp.bottomHeight > 0 Then displayHeight = displayHeight & "(" & Utilities.inchesToFeetInches(comp.bottomHeight) & ")"
            
            If Sheet.Range("CMHEIGHT").offSet(i - 1, 0).value <> displayHeight Then Sheet.Range("CMHEIGHT").offSet(i - 1, 0).value = displayHeight
            If Sheet.Range("CMOWNER").offSet(i - 1, 0).value <> comp.owner Then Sheet.Range("CMOWNER").offSet(i - 1, 0).value = comp.owner
            If Sheet.Range("CMSIZE").offSet(i - 1, 0).value <> comp.size Then Sheet.Range("CMSIZE").offSet(i - 1, 0) = comp.size
            For j = 1 To comp.midspans.count
                If Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).text <> comp.midspans(j) Then Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0) = comp.midspans(j)
                If comp.midspans(j) <> "-" Then
                    If Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment <> xlLeft Then Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment = xlLeft
                Else
                    If Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment <> xlCenter Then Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment = xlCenter
                End If
            Next j
        Else
            If Sheet.Range("CMHEIGHT").offSet(i - 1, 0).text <> "" Then Sheet.Range("CMHEIGHT").offSet(i - 1, 0) = ""
            If Sheet.Range("CMOWNER").offSet(i - 1, 0).text <> "" Then Sheet.Range("CMOWNER").offSet(i - 1, 0) = ""
            If Sheet.Range("CMSIZE").offSet(i - 1, 0).text <> "" Then Sheet.Range("CMSIZE").offSet(i - 1, 0) = ""
            For j = 1 To comp.midspans.count
                If Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).text <> "" Then Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0) = ""
                If Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment <> xlCenter Then Sheet.Range("CMMIDSPAN" & j).offSet(i - 1, 0).HorizontalAlignment = xlCenter
            Next j
        End If
    Next i
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "Finished sorting attachments"
    
End Sub

Public Sub fixCommMakeReadyForm()
    On Error Resume Next

    Call LogMessage.SendLogMessage("fixCommMakeReadyForm")
    
    Dim Sheet As Worksheet: Set Sheet = ThisWorkbook.ActiveSheet()
    If Not Utilities.IsPDS(Sheet) Then
        MsgBox "You need to have a pole detail sheet active to run this script."
        Exit Sub
    End If
    
    Dim protected As Boolean: protected = Sheet.ProtectContents
    If protected Then Sheet.Unprotect
    
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    Dim pole As pole: Set pole = New pole
    Call pole.extractFromSheet(Sheet)
    Call pole.clearCMRF(Sheet)
    Call pole.fillCMRF(Sheet)
    
    If protected Then Sheet.Protect _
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
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox "Finished regenerating CMRF"
    
End Sub
