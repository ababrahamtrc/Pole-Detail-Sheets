VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal target As Range)
    Dim priorEvents As Boolean, message As String
    Dim ws As Worksheet
    If modTreeROWSync.TROW_IsBusy Then Exit Sub
    If Not TypeOf Sh Is Worksheet Then Exit Sub
    Set ws = Sh
    priorEvents = Application.EnableEvents
    On Error Resume Next
    Application.EnableEvents = False

    If ws.name <> "4 Spans" And ws.name <> "8 Spans" And ws.name <> "12 Spans" Then
        If CStr(ws.cells(2, 2).value2) = "Notification:" Then
            If Workbook_Hits(ws, target, "POLENUM", "DL", "SUMSHEET9", "SUMSHEET8", _
                "SUMSHEET4", "SUMSHEET1", "SUMSHEET7", "NJUNS") Then
                decideTabColor ws
            End If
            If Workbook_Hits(ws, target, "SUMSHEET3", "SUMSHEET6") Then
                If ws.Range("SUMSHEET3").value Then
                    If ws.Range("SUMSHEET6").value Then
                        ws.Range("SUMSHEET11").value = "1,2,3"
                    Else
                        ws.Range("SUMSHEET11").value = "1,2"
                    End If
                ElseIf ws.Range("SUMSHEET6").value Then
                    ws.Range("SUMSHEET11").value = "1,3"
                Else
                    ws.Range("SUMSHEET11").value = ""
                End If
            End If
        End If
    End If

    If ws.name = "Control" Then
        If Workbook_Hits(ws, target, "MODE") Then
            If ws.Range("MODE").value = "MAKE READY" Then
                ThisWorkbook.Worksheets("MKR SAP").visible = xlSheetVisible
                ThisWorkbook.Worksheets("SI SAP").visible = xlSheetHidden
            ElseIf ws.Range("MODE").value = "SYSTEM IMPROVEMENT" Then
                ThisWorkbook.Worksheets("MKR SAP").visible = xlSheetHidden
                ThisWorkbook.Worksheets("SI SAP").visible = xlSheetVisible
            End If
        End If
    End If

    Application.EnableEvents = priorEvents
    modTreeROWSync.TROW_SheetChanged Sh, target
    Exit Sub
Failed:
    message = Err.description
    Application.EnableEvents = priorEvents
    MsgBox "An existing workbook update failed: " & message & vbCrLf & _
        "Check the changed cells before continuing. Tree ROW sync has not run for this edit.", _
        vbExclamation, "Workbook update"
End Sub

Private Function Workbook_Hits(ByVal ws As Worksheet, ByVal target As Range, _
                               ParamArray names() As Variant) As Boolean
    Dim item As Variant, watched As Range
    For Each item In names
        Set watched = ws.Range(CStr(item))
        If watched.cells.CountLarge = 1 Then Set watched = watched.MergeArea
        If Not Intersect(target, watched) Is Nothing Then
            Workbook_Hits = True
            Exit Function
        End If
    Next item
End Function

Private Sub Workbook_Open()
    Call UpdatePoleDetailSheets.CheckVersion(True)
    Call fixWorkbook
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Call fixModuleNames
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If Sh.name = "Tree ROW" Then
        Call modTreeROWSync.OnSheetActivate
    End If
End Sub

Public Sub decideTabColor(Sh As Worksheet)
    On Error Resume Next
    
    If Trim(Sh.Range("DL")) <> "" Then
        If Sh.name <> Trim(Sh.Range("POLENUM")) & "(" & Trim(fixSpecialCharacters(Sh.Range("DL"))) & ")" Then Sh.name = Trim(Sh.Range("POLENUM")) & "(" & Trim(fixSpecialCharacters(Sh.Range("DL"))) & ")"
    Else
        If Sh.name <> Trim(Sh.Range("POLENUM")) Then Sh.name = Trim(Sh.Range("POLENUM"))
    End If

    If Trim(Sh.Range("DL")) <> "" And (Sh.Range("SUMSHEET4") = True Or Sh.Range("NJUNS") <> "") And Sh.Range("NJUNS") <> "COMM MAKE READY WORK" And ThisWorkbook.sheets("Control").Range("COLOR1").offSet(0, 1).Interior.ColorIndex <> xlNone Then
        If Sh.Tab.color <> ThisWorkbook.sheets("Control").Range("COLOR1").offSet(0, 1).Interior.color Then Sh.Tab.color = ThisWorkbook.sheets("Control").Range("COLOR1").offSet(0, 1).Interior.color
    ElseIf Trim(Sh.Range("DL")) <> "" And ThisWorkbook.sheets("Control").Range("COLOR2").offSet(0, 1).Interior.ColorIndex <> xlNone Then
        If Sh.Tab.color <> ThisWorkbook.sheets("Control").Range("COLOR2").offSet(0, 1).Interior.color Then Sh.Tab.color = ThisWorkbook.sheets("Control").Range("COLOR2").offSet(0, 1).Interior.color
    ElseIf Sh.Range("SUMSHEET9") = True And ThisWorkbook.sheets("Control").Range("COLOR3").offSet(0, 1).Interior.ColorIndex <> xlNone Then
        If Sh.Tab.color <> ThisWorkbook.sheets("Control").Range("COLOR3").offSet(0, 1).Interior.color Then Sh.Tab.color = ThisWorkbook.sheets("Control").Range("COLOR3").offSet(0, 1).Interior.color
    ElseIf Sh.Range("SUMSHEET8") = True And Sh.Range("SUMSHEET4") = True And ThisWorkbook.sheets("Control").Range("COLOR4").offSet(0, 1).Interior.ColorIndex <> xlNone Then
        If Sh.Tab.color <> ThisWorkbook.sheets("Control").Range("COLOR4").offSet(0, 1).Interior.color Then Sh.Tab.color = ThisWorkbook.sheets("Control").Range("COLOR4").offSet(0, 1).Interior.color
    ElseIf Sh.Range("SUMSHEET8") = True And ThisWorkbook.sheets("Control").Range("COLOR5").offSet(0, 1).Interior.ColorIndex <> xlNone Then
        If Sh.Tab.color <> ThisWorkbook.sheets("Control").Range("COLOR5").offSet(0, 1).Interior.color Then Sh.Tab.color = ThisWorkbook.sheets("Control").Range("COLOR5").offSet(0, 1).Interior.color
    ElseIf Sh.Range("SUMSHEET4") = True And ThisWorkbook.sheets("Control").Range("COLOR6").offSet(0, 1).Interior.ColorIndex <> xlNone Then
        If Sh.Tab.color <> ThisWorkbook.sheets("Control").Range("COLOR6").offSet(0, 1).Interior.color Then Sh.Tab.color = ThisWorkbook.sheets("Control").Range("COLOR6").offSet(0, 1).Interior.color
    ElseIf (Sh.Range("SUMSHEET1") = True Or Sh.Range("SUMSHEET7") = True) And ThisWorkbook.sheets("Control").Range("COLOR7").offSet(0, 1).Interior.ColorIndex <> xlNone Then
        If Sh.Tab.color <> ThisWorkbook.sheets("Control").Range("COLOR7").offSet(0, 1).Interior.color Then Sh.Tab.color = ThisWorkbook.sheets("Control").Range("COLOR7").offSet(0, 1).Interior.color
    ElseIf InStr(Sh.Range("DET").offSet(0, 1), "Hammer Test") > 0 Then
        If Sh.Tab.color <> ThisWorkbook.sheets("Control").Range("COLOR8").offSet(0, 1).Interior.color Then Sh.Tab.color = ThisWorkbook.sheets("Control").Range("COLOR8").offSet(0, 1).Interior.color
    Else
        If Sh.Tab.color <> False Then Sh.Tab.color = False
    End If
    
End Sub

Public Sub fixWorkbook()
    Call fixModuleNames
    Call fixUpdateModule
End Sub

Public Sub fixUpdateModule()
    On Error GoTo ErrorHandler
    
    Dim originalCode As Object
    Dim updatedCode As Object
    Dim originalText As String
    Dim updatedText As String

    If Environ$("USERNAME") = "aabraham" Then
        Set originalCode = ThisWorkbook.VBProject.VBComponents("UpdatePoleDetailSheetsFixed").CodeModule
        Set updatedCode = ThisWorkbook.VBProject.VBComponents("UpdatePoleDetailSheets").CodeModule
    Else
        Set originalCode = ThisWorkbook.VBProject.VBComponents("UpdatePoleDetailSheets").CodeModule
        Set updatedCode = ThisWorkbook.VBProject.VBComponents("UpdatePoleDetailSheetsFixed").CodeModule
    End If

    If originalCode.CountOfLines > 0 Then
        originalText = originalCode.lines(1, originalCode.CountOfLines)
    End If

    If updatedCode.CountOfLines > 0 Then
        updatedText = updatedCode.lines(1, updatedCode.CountOfLines)
    End If

    If Environ$("USERNAME") = "aabraham" Then
        updatedText = Replace(updatedText, "Private Sub ", "Private Sub Fixed")
        updatedText = Replace(updatedText, "Public Sub ", "Public Sub Fixed")
        updatedText = Replace(updatedText, "Private Function ", "Private Function Fixed")
        updatedText = Replace(updatedText, "Public Function ", "Public Function Fixed")
    Else
        updatedText = Replace(updatedText, "Private Sub Fixed", "Private Sub ")
        updatedText = Replace(updatedText, "Public Sub Fixed", "Public Sub ")
        updatedText = Replace(updatedText, "Private Function Fixed", "Private Function ")
        updatedText = Replace(updatedText, "Public Function Fixed", "Public Function ")
    End If
    
    If Replace(Replace(originalText, vbCr, ""), vbLf, "") <> Replace(Replace(updatedText, vbCr, ""), vbLf, "") Then
        If originalCode.CountOfLines > 0 Then
            originalCode.DeleteLines 1, originalCode.CountOfLines
        End If

        If Len(updatedText) > 0 Then
            originalCode.InsertLines 1, updatedText
        End If
    End If

    On Error GoTo 0
ErrorHandler:
    Exit Sub
End Sub

Public Sub fixModuleNames()
    Dim comp As Object
    Dim existing As Object
    Dim oldName As String
    Dim newName As String
    Dim i As Long

    On Error Resume Next

    With ThisWorkbook.VBProject.VBComponents
        For i = .count To 1 Step -1
            Set comp = .item(i)
            oldName = comp.name

            If Right$(oldName, 1) = "1" Then
                newName = Left$(oldName, Len(oldName) - 1)

                Set existing = Nothing
                Set existing = .item(newName)

                If Not existing Is Nothing Then
                    If comp.Type <> 100 Then .Remove comp
                Else
                    comp.name = newName
                End If
            End If
        Next i
    End With

    On Error GoTo 0
End Sub

Public Function RemoveParentheses(ByVal inputStr As String) As String
    Dim regex As Object
    Set regex = CreateObject("VBScript.RegExp")
    
    regex.Pattern = "\([^)]*\)"
    regex.Global = True
    regex.IgnoreCase = True
 
    RemoveParentheses = regex.Replace(inputStr, "")
End Function

Function InsideParentheses(ByVal inputStr As String) As String
    Dim openParenPos As Integer
    Dim closeParenPos As Integer
    Dim valueLength As Integer
    
    openParenPos = InStr(inputStr, "(")
    closeParenPos = InStr(inputStr, ")")
    
    If openParenPos > 0 And closeParenPos > 0 And closeParenPos > openParenPos Then
        valueLength = closeParenPos - openParenPos - 1
        InsideParentheses = Mid(inputStr, openParenPos + 1, valueLength)
    Else
        InsideParentheses = ""
    End If
End Function

Public Function fixSpecialCharacters(ByVal inputStr As String) As String
    inputStr = Replace(inputStr, "*", "#")
    inputStr = Replace(inputStr, ":", "#")
    inputStr = Replace(inputStr, "/", "#")
    inputStr = Replace(inputStr, "\", "#")
    inputStr = Replace(inputStr, "?", "#")
    inputStr = Replace(inputStr, "[", "#")
    inputStr = Replace(inputStr, "]", "#")

    fixSpecialCharacters = inputStr
End Function


