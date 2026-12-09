Attribute VB_Name = "CrewNotes"
Public Sub CrewNotesGenerator()
    On Error Resume Next

    Call LogMessage.SendLogMessage("crewNotesGenerator")

    Dim Sheet As Worksheet: Set Sheet = ThisWorkbook.ActiveSheet()
    If Sheet.name = "4 Spans" Or Sheet.name = "8 Spans" Or Sheet.name = "12 Spans" Or Sheet.cells(2, 2).value <> "Notification:" Then
        MsgBox "You need to have a pole detail sheet active to run this script."
        Exit Sub
    End If
    
    Unload CrewNotesGenerator_Form
    Call CrewNotesGenerator_Form.Initialize(Sheet)
    CrewNotesGenerator_Form.Show vbModeless
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub
