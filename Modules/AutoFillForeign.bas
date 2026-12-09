Attribute VB_Name = "AutoFillForeign"
Public Sub FillForeignPole()

    On Error Resume Next
    
    Call LogMessage.SendLogMessage("FillForeignPole")
    
    Dim Sheet As Worksheet

    Set Sheet = ThisWorkbook.ActiveSheet()
    If Sheet.name = "4 Spans" Or Sheet.name = "8 Spans" Or Sheet.name = "12 Spans" Or Sheet.cells(2, 2).value <> "Notification:" Then
        MsgBox "You need to have a pole detail sheet active to run this script."
        Exit Sub
    End If
    
    OTHERPOLEOWNER = Trim(Sheet.Range("OTHERPOLEOWNER").text)
    If OTHERPOLEOWNER = "" Then
        MsgBox "Please put a foreign pole owner near the top of the sheet (next to the Other checkbox near the CE Pole checkbox)"
        Exit Sub
    End If
    
    answer = MsgBox("Do you want to overwrite the values on this sheet with value for a foreign pole? (This cannot be undone)", vbYesNoCancel + vbQuestion, "Confirmation")
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    If answer = vbYes Then
        Sheet.Range("ASIS").value = "FOREIGN"
        Sheet.Range("NEWAPP").value = "FOREIGN"
        Sheet.Range("SUMSHEET9").value = "TRUE"
        Sheet.Range("SUMSHEET12").value = "N/A"
        Sheet.Range("SUMSHEET14").value = "APPLY TO " & OTHERPOLEOWNER
        Sheet.Range("CMRF1").value = "APPLY TO " & OTHERPOLEOWNER
        Sheet.Range("CMRF2").value = "APPLY TO " & OTHERPOLEOWNER
        Sheet.Range("CMRF3").value = "APPLY TO " & OTHERPOLEOWNER
        If Utilities.isCEID(Sheet.Range("CEID")) Then
            If InStr(Sheet.Range("NOTES"), "Old GIS CEID: " & Sheet.Range("CEID").value) = 0 Then
                If Sheet.Range("NOTES") <> "" Then Sheet.Range("NOTES") = vbLf & Sheet.Range("NOTES")
                Sheet.Range("NOTES") = "Old GIS CEID: " & Sheet.Range("CEID").value
            End If
        End If
        Sheet.Range("CEID") = "FOREIGN"
        If Trim(Sheet.Range("CEID").value) <> "FOREIGN" Then MsgBox "Warning, CEID should be FOREIGN on foreign poles"
    End If
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub



