Attribute VB_Name = "Figures"
Public Sub getFigures()
    Dim Sheet As Worksheet: Set Sheet = ThisWorkbook.ActiveSheet()
    If Sheet.name = "4 Spans" Or Sheet.name = "8 Spans" Or Sheet.name = "12 Spans" Or Sheet.cells(2, 2).value <> "Notification:" Then
        MsgBox "You need to have a pole detail sheet active to run this script."
        Exit Sub
    End If
    
    Call getSheetFigures(Sheet)
End Sub

Public Sub clearFigures()
    Dim Sheet As Worksheet: Set Sheet = ThisWorkbook.ActiveSheet()
    If Sheet.name = "4 Spans" Or Sheet.name = "8 Spans" Or Sheet.name = "12 Spans" Or Sheet.cells(2, 2).value <> "Notification:" Then
        MsgBox "You need to have a pole detail sheet active to run this script."
        Exit Sub
    End If
    
    Call clearSheetFigures(Sheet)
End Sub

Public Sub getSheetFigures(Sheet As Worksheet)
    Application.ScreenUpdating = False
    
    Dim cell As Range
    Dim edemPath As String
    Dim line As String
    Dim linkCount As Integer: linkCount = 0
    Dim maxLinkCount As Integer: maxLinkCount = 10
    Dim match As Object
    Dim lines() As String
    Dim i As Integer
    Dim col As Integer
    col = Sheet.Range("DL").Column + 43
    
    edemPath = "C:\Distrib\CE Standard Work\doc\edem\EDEM_"
    edmPath = "C:\Distrib\CE Standard Work\doc\edm\EDM_"
    
    On Error Resume Next
    Sheet.Unprotect
    
    altOneString = Sheet.Range("ALTONE").text
    lines = Split(altOneString, Chr(10))
    For i = LBound(lines) To UBound(lines)
        line = Replace(lines(i), " ", "")
        If InStr(line, "FIGURE") > 0 Then
            Dim regex As Object: Set regex = CreateObject("VBScript.RegExp")
                
            regex.Pattern = "FIGURE(\d+-\d+)"
            regex.IgnoreCase = True
            regex.Global = False
            
            If regex.Test(line) Then
                Set match = regex.Execute(line)(0)
                
                Set cell = Sheet.cells(linkCount + 2, col)
                If Not cell.Locked Then cell.Locked = False
                
                cell.value = "FIGURE " & match.SubMatches(0)
                cell.EntireColumn.AutoFit
                cell.Hyperlinks.Add _
                    anchor:=cell, _
                    address:=IIf(match.SubMatches(0) = "22-405", edmPath, edemPath) & match.SubMatches(0) & ".html", _
                    TextToDisplay:=cell.value
                
                linkCount = linkCount + 1
            End If
        End If
    Next i
    For i = linkCount To maxLinkCount
        Set cell = Sheet.cells(i + 2, col)
        cell.Locked = False
        If cell.value <> "" Then cell.value = ""
    Next i
    
    Sheet.Protect _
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
    
    Application.ScreenUpdating = True

End Sub

Public Sub clearSheetFigures(Sheet As Worksheet)
    Dim i As Integer
    Sheet.Unprotect
    
    For i = 0 To 10
        Set cell = Sheet.cells(i + 2, 83)
        If cell.value <> "" Then cell.value = ""
    Next i
End Sub


