Attribute VB_Name = "Photos"
Public Sub photoNameValidate()
    On Error Resume Next
    
    Call LogMessage.SendLogMessage("photoNameValidate")
    
    Dim pole As pole
    Dim Path As String
    Dim fileName As String
    Dim sheet As Worksheet
    
    Set fileDiag = Application.FileDialog(msoFileDialogFolderPicker)
    With fileDiag
        .AllowMultiSelect = False
        .Title = "Select the Photos folder"
        .InitialFileName = GetLocalPath(ThisWorkbook.Path) & Application.PathSeparator
        If .Show = -1 Then Path = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1) & Application.PathSeparator Else Exit Sub
    End With
    
    Path = GetLocalPath(Path)
    
    ThisWorkbook.sheets("Control").Range("PHOTODIR").value = Path
    Shell "powershell -command ""Get-ChildItem '" & Path & "' | Unblock-File""", vbHide
    
    Dim matches As Object
    Dim regex As Object
    Set regex = CreateObject("VBScript.RegExp")
    
    Dim photoCounter As String
    Dim newName As String
    Dim deleteCounter As Integer
    Dim photoCounts As scripting.Dictionary: Set photoCounts = New scripting.Dictionary
    
    regex.Pattern = "M1P([^-]*)-([^_]+)_([^_]+)_([^.]*)\.(jpg|png)"
    regex.Global = True
    regex.IgnoreCase = True
    
    Dim regexSI As Object
    Set regexSI = CreateObject("VBScript.RegExp")
    regexSI.Pattern = "LOC (.*) PIC (\d*).(jpg|png)"
    regexSI.Global = True
    regexSI.IgnoreCase = True
    
    Dim cleanedName As String
    
    Dim project As New project
    Call project.extractFromSheets
    
    Dim regex2 As Object
    Set regex2 = CreateObject("VBScript.RegExp")
    
    Dim regEx3 As Object
    Set regEx3 = CreateObject("VBScript.RegExp")
    
    Dim regEx4 As Object
    Set regEx4 = CreateObject("VBScript.RegExp")
    
    Dim regEx5 As Object
    Set regEx5 = CreateObject("VBScript.RegExp")
    
    Dim regEx6 As Object
    Set regEx6 = CreateObject("VBScript.RegExp")
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    Dim originalNames As Collection: Set originalNames = New Collection
    fileName = Dir(Path & "*")
    Do While fileName <> ""
        originalNames.Add fileName
        fileName = Dir()
    Loop
    
    For Each pole In project.poles
        fileName = Dir(Path & "*")
        photoCounter = 1
        Do While fileName <> ""
              
            If InStr(fileName, "jpg") > 0 Then
                fileExtension = "jpg"
            ElseIf InStr(fileName, "png") > 0 Then
                fileExtension = "png"
            End If
            
            regex2.Pattern = "_" & "0*" & pole.poleNumber & "_\d+"
            regex2.IgnoreCase = True
            regEx3.Pattern = "[_-]\(0*" & pole.poleNumber & "\)[_-]"
            regEx3.IgnoreCase = True
            regEx4.Pattern = "[_-]\(.*\)\(0*" & pole.poleNumber & "\)[_-]"
            regEx4.IgnoreCase = True
            regEx5.Pattern = "Location\s*" & pole.location & "-"
            regEx5.IgnoreCase = True
            
            If InStr(fileName, "_Misc_") > 0 Or InStr(fileName, "_(No Tag)") > 0 Or InStr(fileName, "Midspan_Height") > 0 Then
                newName = "DELETE" & "." & fileExtension
            
                Do While fso.FileExists(Path & newName)
                    deleteCounter = deleteCounter + 1
                    newName = "DELETE" & deleteCounter & "." & fileExtension
                Loop
                Name Path & fileName As Path & newName
            ElseIf regex2.Test(fileName) Then
                If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
                    newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                Else
                    newName = "M1P" & pole.poleNumber & "-" & photoCounter & "_" & pole.existingCEID & "_" & project.Permit & "." & fileExtension
                End If
                
                Do While fso.FileExists(Path & correctFileName(newName))
                    photoCounter = photoCounter + 1
                    If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
                        newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                    Else
                        newName = "M1P" & pole.poleNumber & "-" & photoCounter & "_" & pole.existingCEID & "_" & project.Permit & "." & fileExtension
                    End If
                Loop
                
                Name Path & fileName As Path & correctFileName(newName)
                photoCounter = photoCounter + 1
            ElseIf regEx3.Test(fileName) Then
                If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
                    newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                Else
                    newName = "M1P" & pole.poleNumber & "-" & photoCounter & "_" & pole.existingCEID & "_" & project.Permit & "." & fileExtension
                End If
                            
                Do While fso.FileExists(Path & correctFileName(newName))
                    photoCounter = photoCounter + 1
                    If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
                        newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                    Else
                        newName = "M1P" & pole.poleNumber & "-" & photoCounter & "_" & pole.existingCEID & "_" & project.Permit & "." & fileExtension
                    End If
                Loop
                
                Name Path & fileName As Path & correctFileName(newName)
                photoCounter = photoCounter + 1
            ElseIf regEx4.Test(fileName) Then
                If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
                    newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                Else
                    newName = "M1P" & pole.poleNumber & "-" & photoCounter & "_" & pole.existingCEID & "_" & project.Permit & "." & fileExtension
                End If
                
                Do While fso.FileExists(Path & correctFileName(newName))
                    photoCounter = photoCounter + 1
                    If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
                        newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                    Else
                        newName = "M1P" & pole.poleNumber & "-" & photoCounter & "_" & pole.existingCEID & "_" & project.Permit & "." & fileExtension
                    End If
                Loop
                
                Name Path & fileName As Path & correctFileName(newName)
                photoCounter = photoCounter + 1
            ElseIf regEx5.Test(fileName) Then
                If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
                    newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                Else
                    newName = "M1P" & pole.poleNumber & "-" & photoCounter & "_" & pole.existingCEID & "_" & project.Permit & "." & fileExtension
                End If
                
                Do While fso.FileExists(Path & correctFileName(newName))
                    photoCounter = photoCounter + 1
                    If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
                        newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                    Else
                        newName = "M1P" & pole.poleNumber & "-" & photoCounter & "_" & pole.existingCEID & "_" & project.Permit & "." & fileExtension
                    End If
                Loop
                
                Name Path & fileName As Path & correctFileName(newName)
                photoCounter = photoCounter + 1
            End If
        
            fileName = Dir()
        Loop
    Next pole
    
    If project.mode = "MAKE READY" Then
        fileName = Dir(Path & "*")
        Do While fileName <> ""
            cleanedName = fileName
            If InStr(cleanedName, project.Permit) > 0 Then cleanedName = Replace(cleanedName, project.Permit, "")
            If Len(cleanedName) - Len(Replace(cleanedName, "_", "")) > 2 Then
                firstpos = InStr(1, cleanedName, "_")
                lastPos = InStrRev(cleanedName, "_")
                middle = Replace(Mid$(cleanedName, firstpos + 1, lastPos - firstpos - 1), "_", "")
                cleanedName = Left$(cleanedName, firstpos) & middle & Mid$(cleanedName, lastPos)
            End If
            If regex.Test(cleanedName) Then
                Set matches = regex.Execute(cleanedName)
                Dim poleNumber As String
                poleNumber = matches(0).SubMatches(0)
                existingPhotoCounter = matches(0).SubMatches(1)
                ceid = matches(0).SubMatches(2)
                Permit = matches(0).SubMatches(3)
                fileExtension = matches(0).SubMatches(4)
                
                If Utilities.SheetExists(poleNumber) Then
                    Dim pds As Worksheet
                    For Each sheet In ThisWorkbook.sheets
                        If ThisWorkbook.RemoveParentheses(sheet.name) = poleNumber Then
                            Set pds = sheet
                            Exit For
                        End If
                    Next sheet
                    If pds Is Nothing Then Exit Sub
                    
                    If ceid = pds.Range("CEID") Then
                        If Not photoCounts.exists(poleNumber) Then photoCounts.Add poleNumber, 0
                        photoCounts(poleNumber) = photoCounts(poleNumber) + 1
                        
                        photoCounter = 1
                        newName = "M1P" & poleNumber & "-" & photoCounter & "_" & pds.Range("CEID") & "_" & project.Permit & "." & fileExtension
                           
                        Do While fso.FileExists(Path & correctFileName(newName))
                            photoCounter = photoCounter + 1
                            newName = "M1P" & poleNumber & "-" & photoCounter & "_" & pds.Range("CEID") & "_" & project.Permit & "." & fileExtension
                        Loop
                        
                        If CInt(existingPhotoCounter) > CInt(photoCounter) Then Name Path & fileName As Path & correctFileName(newName)
                    End If
                ElseIf IsNumeric(ceid) Then
                    For Each sheet In ThisWorkbook.sheets
                        If sheet.name <> "4 Spans" And sheet.name <> "8 Spans" And sheet.name <> "12 Spans" Then
                            If sheet.cells(2, 2).value = "Notification:" Then
                                If ceid = sheet.Range("CEID") Then
                                    If Not photoCounts.exists(sheet.Range("POLENUM")) Then photoCounts.Add sheet.Range("POLENUM"), 0
                                    photoCounts(sheet.Range("POLENUM")) = photoCounts(sheet.Range("POLENUM")) + 1
                                
                                    photoCounter = 1
                                    newName = "M1P" & sheet.Range("POLENUM") & "-" & photoCounter & "_" & sheet.Range("CEID") & "_" & project.Permit & "." & fileExtension
                                       
                                    Do While fso.FileExists(Path & correctFileName(newName))
                                        photoCounter = photoCounter + 1
                                        newName = "M1P" & sheet.Range("POLENUM") & "-" & photoCounter & "_" & sheet.Range("CEID") & "_" & project.Permit & "." & fileExtension
                                    Loop
                                        
                                    If CInt(existingPhotoCounter) > CInt(photoCounter) Then Name Path & fileName As Path & correctFileName(newName)
                                End If
                            End If
                        End If
                    Next sheet
                End If
            ElseIf regexSI.Test(cleanedName) Then
                Set matches = regexSI.Execute(cleanedName)
                poleLocation = matches(0).SubMatches(0)
                existingPhotoCounter = matches(0).SubMatches(1)
    
                For Each sheet In ThisWorkbook.sheets
                    If sheet.name <> "4 Spans" And sheet.name <> "8 Spans" And sheet.name <> "12 Spans" Then
                        If sheet.cells(2, 2).value = "Notification:" Then
                            If CStr(sheet.Range("DL")) = poleLocation Then
                                Set pds = sheet
                                Exit For
                            End If
                        End If
                    End If
                Next sheet
                If pds Is Nothing Then Exit Sub
    
                If CStr(pds.Range("DL")) = poleLocation Then
                    photoCounter = 1
                    newName = "M1P" & poleNumber & "-" & photoCounter & "_" & pds.Range("CEID") & "_" & project.Permit & "." & fileExtension
                    Do While fso.FileExists(Path & correctFileName(newName))
                        photoCounter = photoCounter + 1
                        newName = "M1P" & poleNumber & "-" & photoCounter & "_" & pds.Range("CEID") & "_" & project.Permit & "." & fileExtension
                    Loop
    
                    Name Path & fileName As Path & correctFileName(newName)
                End If
            End If
            fileName = Dir()
        Loop
    End If
    
    If project.mode = "SYSTEM IMPROVEMENT" Then
        For Each pole In project.poles
            If pole.location <> "" Then

                fileName = Dir(Path & "*")
                Do While fileName <> ""
                    cleanedName = fileName
                    If InStr(cleanedName, project.Permit) > 0 Then cleanedName = Replace(cleanedName, project.Permit, "")
                    If Len(cleanedName) - Len(Replace(cleanedName, "_", "")) > 2 Then
                        firstpos = InStr(1, cleanedName, "_")
                        lastPos = InStrRev(cleanedName, "_")
                        middle = Replace(Mid$(cleanedName, firstpos + 1, lastPos - firstpos - 1), "_", "")
                        cleanedName = Left$(cleanedName, firstpos) & middle & Mid$(cleanedName, lastPos)
                    End If
                    If regex.Test(cleanedName) Then
                        Set matches = regex.Execute(fileName)
                        poleNumber = matches(0).SubMatches(0)
                        existingPhotoCounter = matches(0).SubMatches(1)
                        ceid = matches(0).SubMatches(2)
                        Permit = matches(0).SubMatches(3)
                        fileExtension = matches(0).SubMatches(4)
        
                        If pole.poleNumber = poleNumber Or pole.existingCEID = ceid Then
                            If Not photoCounts.exists(pole.poleNumber) Then photoCounts.Add pole.poleNumber, 0
                            photoCounts(pole.poleNumber) = photoCounts(pole.poleNumber) + 1
                        
                            photoCounter = 1
                            newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                            Do While fso.FileExists(Path & correctFileName(newName))
                                photoCounter = photoCounter + 1
                                newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                            Loop
            
                            Name Path & fileName As Path & correctFileName(newName)
                        End If
                    ElseIf regexSI.Test(cleanedName) Then
                        Set matches = regexSI.Execute(cleanedName)
                        poleLocation = matches(0).SubMatches(0)
                        existingPhotoCounter = matches(0).SubMatches(1)
        
                        If pole.location = poleLocation Then
                            If Not photoCounts.exists(pole.poleNumber) Then photoCounts.Add pole.poleNumber, 0
                            photoCounts(pole.poleNumber) = photoCounts(pole.poleNumber) + 1
                        
                            photoCounter = 1
                            newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                            Do While fso.FileExists(Path & correctFileName(newName))
                                photoCounter = photoCounter + 1
                                newName = "LOC " & pole.location & " PIC " & photoCounter & "." & fileExtension
                            Loop
            
                            If CInt(existingPhotoCounter) > CInt(photoCounter) Then Name Path & fileName As Path & correctFileName(newName)
                        End If
                    End If
                    fileName = Dir()
                Loop
            End If
        Next pole
    End If
    
    For Each poleNum In photoCounts
        For Each sheet In ThisWorkbook.sheets
            If sheet.name <> "4 Spans" And sheet.name <> "8 Spans" And sheet.name <> "12 Spans" Then
                If sheet.cells(2, 2).value = "Notification:" Then
                    If poleNum = sheet.Range("POLENUM") Then
                        sheet.Range("PICTURES").value = "1-" & photoCounts(poleNum)
                    End If
                End If
            End If
        Next sheet
    Next poleNum
    
    Dim renameCount As Integer
    For Each name In originalNames
        If Not fso.FileExists(Path & name) Then renameCount = renameCount + 1
    Next name
    
    MsgBox renameCount & " Photos renamed"
    
End Sub
    
Public Sub OpenPolePhoto(Optional getDir As Boolean = True)
    Dim sheet As Worksheet: Set sheet = ThisWorkbook.ActiveSheet()
    If Not Utilities.IsPDS(sheet) Then
        Exit Sub
    End If

    Dim pole As pole: Set pole = New pole
    Call pole.extractFromSheet(sheet)

    Path = ThisWorkbook.sheets("Control").Range("PHOTODIR")
    
    If getDir Then
        If Path = "" Then
            Set fileDiag = Application.FileDialog(msoFileDialogFolderPicker)
            With fileDiag
                .AllowMultiSelect = False
                .Title = "Select the Photos folder"
                .InitialFileName = GetLocalPath(ThisWorkbook.Path) & Application.PathSeparator
                If .Show = -1 Then Path = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1) & Application.PathSeparator Else Exit Sub
            End With
            ThisWorkbook.sheets("Control").Range("PHOTODIR").value = Path
        ElseIf Dir(Path) = "" Then
            Set fileDiag = Application.FileDialog(msoFileDialogFolderPicker)
            With fileDiag
                .AllowMultiSelect = False
                .Title = "Select the Photos folder"
                .InitialFileName = GetLocalPath(ThisWorkbook.Path) & Application.PathSeparator
                If .Show = -1 Then Path = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1) & Application.PathSeparator Else Exit Sub
            End With
            ThisWorkbook.sheets("Control").Range("PHOTODIR").value = Path
        End If
    End If
    
    Dim project As project: Set project = New project
    
    If project.mode = "SYSTEM IMPROVEMENT" And pole.location <> "" Then
        photoName = "LOC " & pole.location & " PIC 1.jpg"
    Else
        photoName = "M1P" & pole.poleNumber & "-1_" & pole.existingCEID & "_" & Utilities.correctFileName(pole.Permit) & ".jpg"
    End If
    filepath = Path & photoName
    
    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    
    If Dir(filepath) <> "" Then
        wsh.Run "cmd /c start """" """ & filepath & """", vbHide
    End If
End Sub

Sub PhotoRenamer()
    Call LogMessage.SendLogMessage("PhotoRenamer")
    Call PhotoRenamer_Form.Initialize
    PhotoRenamer_Form.Show vbModeless
End Sub

