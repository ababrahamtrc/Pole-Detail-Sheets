Attribute VB_Name = "ImportApp"
Sub ImportApplication()
    Call LogMessage.SendLogMessage("ImportApplication")

    Set fileDiag = Application.FileDialog(msoFileDialogFilePicker)
    With fileDiag
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add description:="Excel Files", Extensions:="*.xls,*.xlsx,*.csv"
        .Title = "Select the File ... "
        .InitialFileName = GetLocalPath(ThisWorkbook.Path) & Application.PathSeparator
        If .Show = -1 Then Path = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1) Else Exit Sub
    End With
    
    On Error Resume Next
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    ProgressBar_Form.Show vbModeless
    
    ProgressBar_Form.Label1.caption = "Importing Application... Please wait..."
    ProgressBar_Form.Repaint
    
    Dim applicationWb As Workbook
    Set applicationWb = Workbooks.Open(Path, False)
    If applicationWb Is Nothing Then
        ProgressBar_Form.Hide
        MsgBox "Either close or enable editing on the application"
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.DisplayAlerts = True
        Exit Sub
    End If
    Dim applicationWs As Worksheet: Set applicationWs = applicationWb.sheets(1)
    
    Dim i As Integer
    Dim applicationWsLastRow As Integer: applicationWsLastRow = applicationWs.cells(applicationWs.Rows.count, "A").End(xlUp).row
    Dim applicationWsLastCol As Integer: applicationWsLastCol = applicationWs.cells(1, applicationWs.Columns.count).End(xlToLeft).Column
    Dim applicationWsHeaders As scripting.Dictionary: Set applicationWsHeaders = New scripting.Dictionary
    For i = 1 To applicationWsLastCol
        header = Trim(applicationWs.cells(1, i).value)
        If header <> "" Then
            applicationWsHeaders(header) = i
        End If
    Next i
    
    Dim Sheet As Worksheet
    Dim sheetName As String
    Dim cell As Variant
    
    Call clearApp
    
    For i = 2 To applicationWsLastRow
        sheetName = CStr(applicationWs.cells(i, applicationWsHeaders("POLE NUMBER")))
        toPoleSheetName = CStr(applicationWs.cells(i, applicationWsHeaders("TO POLE")))
        Dim added As Boolean
        If SheetExists(sheetName) Then
            Set Sheet = Utilities.GetPDS(sheetName)
        
            If applicationWsHeaders.exists("PROPOSED ATT. HEIGHT") Then
                Sheet.Range("PROPOSEDHEIGHT").value = CleanFeetInches(applicationWs.cells(i, applicationWsHeaders("PROPOSED ATT. HEIGHT")))
            End If
            If (applicationWsHeaders.exists("OL ATT. HEIGHT")) Then
                If UCase(applicationWs.cells(i, applicationWsHeaders("OL ATT. HEIGHT")).value) <> "NA" And UCase(applicationWs.cells(i, applicationWsHeaders("OL ATT. HEIGHT")).value) <> "N/A" And Trim(applicationWs.cells(i, applicationWsHeaders("OL ATT. HEIGHT")).value) <> "" Then
                    Sheet.Range("PROPOSEDHEIGHT").value = Sheet.Range("PROPOSEDHEIGHT").value & " OL"
                End If
            End If
            If (applicationWsHeaders.exists("GUY SIZE")) Then
                If (UCase(applicationWs.cells(i, applicationWsHeaders("GUY SIZE"))) <> "NA" And UCase(applicationWs.cells(i, applicationWsHeaders("GUY SIZE"))) <> "N/A") Then
                    Sheet.Range("NEWAPPSIZE").value = applicationWs.cells(i, applicationWsHeaders("GUY SIZE"))
                End If
            End If
            If (applicationWsHeaders.exists("GUY LEAD")) Then
                If (UCase(applicationWs.cells(i, applicationWsHeaders("GUY LEAD"))) <> "NA" And UCase(applicationWs.cells(i, applicationWsHeaders("GUY LEAD"))) <> "N/A") Then
                    Sheet.Range("NEWAPPLEAD").value = applicationWs.cells(i, applicationWsHeaders("GUY LEAD"))
                End If
            End If
            If (applicationWsHeaders.exists("GUY DIRECTION")) Then
                If (UCase(applicationWs.cells(i, applicationWsHeaders("GUY DIRECTION"))) <> "NA" And UCase(applicationWs.cells(i, applicationWsHeaders("GUY DIRECTION"))) <> "N/A") Then
                    Sheet.Range("NEWAPPDIR").value = applicationWs.cells(i, applicationWsHeaders("GUY DIRECTION"))
                End If
            End If
            
            If applicationWsHeaders.exists("EXISTING DIAMETER") Then
                Sheet.Range("EXISTINGDIAMETER").value = applicationWs.cells(i, applicationWsHeaders("EXISTING DIAMETER"))
            End If
            If applicationWsHeaders.exists("DIAMETER") Then
                Sheet.Range("PROPOSEDDIAMETER").value = applicationWs.cells(i, applicationWsHeaders("DIAMETER"))
            End If
            
            If applicationWsHeaders.exists("ADDITIONAL SPANS") Then
                If applicationWs.cells(i, applicationWsHeaders("ADDITIONAL SPANS")).value <> "" Then
                    If InStr(Sheet.Range("NOTES").value, "ADDITIONAL SPANS: " & applicationWs.cells(i, applicationWsHeaders("ADDITIONAL SPANS"))) = 0 Then
                        If Sheet.Range("NOTES").value <> "" Then
                            Sheet.Range("NOTES").value = Sheet.Range("NOTES").value & vbLf
                        End If
                        Sheet.Range("NOTES").value = Sheet.Range("NOTES").value & "ADDITIONAL SPANS: " & applicationWs.cells(i, applicationWsHeaders("ADDITIONAL SPANS"))
                    End If
                End If
            End If
            
            If applicationWsHeaders.exists("COMMENTS") Then
                If applicationWs.cells(i, applicationWsHeaders("COMMENTS")).value <> "" Then
                    If InStr(Sheet.Range("NOTES").value, applicationWs.cells(i, applicationWsHeaders("COMMENTS"))) = 0 Then
                        If Sheet.Range("NOTES").value <> "" Then
                            Sheet.Range("NOTES").value = Sheet.Range("NOTES").value & vbLf
                        End If
                        Sheet.Range("NOTES").value = Sheet.Range("NOTES").value & "APPLICANT COMMENTS: " & applicationWs.cells(i, applicationWsHeaders("COMMENTS"))
                    End If
                End If
            End If
            
            For j = 2 To applicationWsLastRow
                If sheetName = CStr(applicationWs.cells(j, applicationWsHeaders("TO POLE"))) Then
                    fromPoleSheetName = CStr(applicationWs.cells(j, applicationWsHeaders("POLE NUMBER")))
                    For k = 1 To 12
                        If Utilities.RangeExists(Sheet, "TOPOLE" & k) Then
                            fromPoleNumber = ThisWorkbook.RemoveParentheses(Sheet.Range("TOPOLE" & k).value)
                            If CStr(fromPoleNumber) = CStr(fromPoleSheetName) Then
                                Sheet.Range("TOPOLE" & k).offSet(1, 0).value = CleanFeetInches(applicationWs.cells(j, applicationWsHeaders("MIDSPAN")))
                                Sheet.Range("TOPOLE" & k).offSet(2, 0).value = applicationWs.cells(j, applicationWsHeaders("TENSION"))
                                Exit For
                            End If
                        Else
                            Exit For
                        End If
                    Next k
                End If
            Next j
            
            added = False
            For j = 1 To 12
                If Utilities.RangeExists(Sheet, "TOPOLE" & j) Then
                    toPoleNumber = ThisWorkbook.RemoveParentheses(Sheet.Range("TOPOLE" & j).value)
                    If CStr(toPoleNumber) = CStr(toPoleSheetName) Then
                        Sheet.Range("TOPOLE" & j).offSet(1, 0).value = CleanFeetInches(applicationWs.cells(i, applicationWsHeaders("MIDSPAN")))
                        Sheet.Range("TOPOLE" & j).offSet(2, 0).value = applicationWs.cells(i, applicationWsHeaders("TENSION"))
                        added = True
                        Exit For
                    End If
                Else
                    Exit For
                End If
            Next j
            
            If Not added Then
                For j = 1 To 12
                    If Utilities.RangeExists(Sheet, "TOPOLE" & j) Then
                        toPoleNumber = ThisWorkbook.RemoveParentheses(Sheet.Range("TOPOLE" & j).value)
                        If Sheet.Range("TOPOLE" & j).offSet(1, 0).value = "" Then
                            If Not Utilities.SheetExists(CStr(toPoleNumber)) Or Not Utilities.RangeExists(Sheet, "TOPOLE" & j + 1) Then
                                Sheet.Range("TOPOLE" & j).offSet(1, 0).value = CleanFeetInches(applicationWs.cells(i, applicationWsHeaders("MIDSPAN"))) & " (GUESS)"
                                Sheet.Range("TOPOLE" & j).offSet(2, 0).value = applicationWs.cells(i, applicationWsHeaders("TENSION"))
                                Exit For
                            End If
                        End If
                    Else
                        Exit For
                    End If
                Next j
            End If
        End If
    Next i
    
    applicationWb.Close savechanges:=False
    
    ProgressBar_Form.Hide
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
End Sub

Private Sub clearApp()
    Dim Sheet As Worksheet
    For Each Sheet In ThisWorkbook.sheets
        If Utilities.IsPDS(Sheet) Then
            For i = 1 To 12
                If Utilities.RangeExists(Sheet, "TOPOLE" & i) Then
                    Sheet.Range("TOPOLE" & i).offSet(1, 0).value = ""
                    Sheet.Range("TOPOLE" & i).offSet(2, 0).value = ""
                Else
                    Exit For
                End If
            Next i
            Sheet.Range("NEWAPPSIZE").value = ""
            Sheet.Range("NEWAPPSIZE").offSet(1, 0).value = ""
            Sheet.Range("NEWAPPLEAD").value = ""
            Sheet.Range("NEWAPPLEAD").offSet(1, 0).value = ""
            Sheet.Range("NEWAPPDIR").value = ""
            Sheet.Range("NEWAPPDIR").offSet(1, 0).value = ""
            Sheet.Range("PROPOSEDHEIGHT").value = ""
            Sheet.Range("PROPOSEDDIAMETER").value = ""
            Sheet.Range("EXISTINGDIAMETER").value = ""
        End If
    Next Sheet
End Sub

Private Function CleanFeetInches(inputStr As String) As String
    Dim regex As Object
    Set regex = CreateObject("VBScript.RegExp")
    With regex
        .Global = True
        .IgnoreCase = True
        ' Match optional space + foot symbol + optional space + optional dash + optional space + inch digits + optional inch symbol
        .Pattern = "(\d+)\s*['’`]\s*[-]?\s*(\d+)\s*(?:[""”]|''){0,1}"
    End With
    If regex.Test(inputStr) Then
        CleanFeetInches = regex.Replace(inputStr, "$1'$2""")
    Else
        CleanFeetInches = inputStr
    End If
End Function
