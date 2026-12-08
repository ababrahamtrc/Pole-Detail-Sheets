Attribute VB_Name = "modTreeROWSync"
Option Explicit

' Tree ROW two-way synchronization for this workbook's merged-row layouts.
' Install the matching ThisWorkbook code too; run TROW_Setup once, on a copy.
' No VBProject access, extra library reference, or Windows API is required.
Private Const FORM_SHEET As String = "Tree ROW"
Private Const STORE_SHEET As String = "_TROW_Sync"
Private Const version As String = "Tree ROW sync 1.0"
Private Const SHEET_PASSWORD As String = "" ' Uploaded workbook has no sheet password.
Private Const FIRST_FORM_ROW As Long = 6
Private Const MIN_FORM_LINES As Long = 14
Private Const KEY_COLUMN As Long = 20 ' T; hidden, outside the printed form.
Private Const LINE_PREFIX As String = "_TRW_Line_"
Private mBusy As Boolean

Private Type LayoutInfo
    FieldCol(1 To 14) As Long
    FirstRow As Long
    lastRow As Long
    BlockHeight As Long
End Type

Private Type ApplicationState
    Events As Boolean
    Screen As Boolean
End Type

Private Type ProtectionState
    WasProtected As Boolean
    Drawings As Boolean
    Contents As Boolean
    Scenarios As Boolean
    FormatCells As Boolean
    FormatColumns As Boolean
    FormatRows As Boolean
    InsertColumns As Boolean
    InsertRows As Boolean
    InsertLinks As Boolean
    DeleteColumns As Boolean
    DeleteRows As Boolean
    Sorting As Boolean
    Filtering As Boolean
    Pivots As Boolean
End Type

Public Property Get TROW_IsBusy() As Boolean
    TROW_IsBusy = mBusy
End Property

Public Function TROW_IsInstalled() As Boolean
    Dim ws As Worksheet
    Set ws = SheetByName(STORE_SHEET)
    If ws Is Nothing Then Exit Function
    TROW_IsInstalled = (CStr(ws.Range("B1").value2) = version)
End Function

Private Function SheetByName(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.name, sheetName, vbTextCompare) = 0 Then
            Set SheetByName = ws
            Exit Function
        End If
    Next ws
End Function

Private Function SheetByCode(ByVal code As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.CodeName, code, vbTextCompare) = 0 Then
            Set SheetByCode = ws
            Exit Function
        End If
    Next ws
End Function

Private Function IsTemplate(ByVal ws As Worksheet) As Boolean
    Select Case LCase$(ws.name)
        Case "4 spans", "8 spans", "12 spans": IsTemplate = True
    End Select
End Function

Private Function IsPole(ByVal ws As Worksheet) As Boolean
    If IsTemplate(ws) Then Exit Function
    If IsError(ws.cells(2, 2).value2) Then Exit Function
    If CStr(ws.cells(2, 2).value2) <> "Notification:" Then Exit Function
    IsPole = Not LocalRange(ws, "POLENUM") Is Nothing
End Function

Private Function ShortName(ByVal fullName As String) As String
    ShortName = Mid$(fullName, InStrRev(fullName, "!") + 1)
End Function

Private Function LocalName(ByVal ws As Worksheet, ByVal nameText As String) As name
    Dim nm As name
    For Each nm In ws.names
        If StrComp(ShortName(nm.name), nameText, vbTextCompare) = 0 Then
            Set LocalName = nm
            Exit Function
        End If
    Next nm
End Function

Private Function NameTarget(ByVal nm As name) As Range
    ' A deleted line legitimately leaves a #REF! name; treat that as absent.
    On Error GoTo Missing
    If nm Is Nothing Then Exit Function
    Set NameTarget = nm.RefersToRange
    Exit Function
Missing:
    Set NameTarget = Nothing
End Function

Private Function LocalRange(ByVal ws As Worksheet, ByVal nameText As String) As Range
    Dim nm As name, r As Range
    Set nm = LocalName(ws, nameText)
    Set r = NameTarget(nm)
    If r Is Nothing Then Exit Function
    If Not (r.Parent Is ws) Then Exit Function
    Set LocalRange = r
End Function

Private Function RequiredRange(ByVal ws As Worksheet, ByVal nameText As String) As Range
    Dim r As Range
    Set r = LocalRange(ws, nameText)
    If r Is Nothing Then Fail "Missing worksheet-local name " & nameText & " on " & ws.name & "."
    Set RequiredRange = r.cells(1, 1)
End Function

Private Function QuoteSheet(ByVal ws As Worksheet) As String
    QuoteSheet = "'" & Replace(ws.name, "'", "''") & "'"
End Function

Private Sub PutLocalName(ByVal ws As Worksheet, ByVal nameText As String, _
                         ByVal target As Range, ByVal makeVisible As Boolean)
    Dim nm As name
    Set nm = LocalName(ws, nameText)
    If Not nm Is Nothing Then nm.Delete
    ws.names.Add name:=QuoteSheet(ws) & "!" & nameText, _
                 RefersTo:="=" & QuoteSheet(ws) & "!" & target.address, visible:=makeVisible
End Sub

Private Function FormColumn(ByVal field As Long) As Long
    ' Fields 1..14 map to E:M,O:S; N is merged into Customer Address.
    FormColumn = field + 4
    If field >= 10 Then FormColumn = FormColumn + 1
End Function

Private Function Canonical(ByVal value As Variant) As String
    Dim s As String
    If IsError(value) Then Fail "A field header contains an Excel error."
    s = LCase$(Trim$(CStr(value)))
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, " ", "")
    Canonical = s
End Function

Private Sub GetLayout(ByVal ws As Worksheet, ByRef layout As LayoutInfo)
    Dim top As Range, bottom As Range, r As Range, form As Worksheet
    Dim c As Long, n As Long, rowNo As Long, f As Long, lastCol As Long
    Set top = RequiredRange(ws, "TROWTOP")
    Set bottom = RequiredRange(ws, "TROWEND")
    Set form = SheetByName(FORM_SHEET)
    If form Is Nothing Then Fail "The Tree ROW worksheet is missing."
    lastCol = ws.cells(top.row, ws.Columns.count).End(xlToLeft).Column
    For c = 1 To lastCol
        If Len(CStr(ws.cells(top.row, c).value2)) > 0 Then
            n = n + 1
            If n > 14 Then Fail "Unexpected tree-work header on " & ws.name & "."
            layout.FieldCol(n) = c
            If Canonical(ws.cells(top.row, c).value2) <> _
               Canonical(form.cells(5, FormColumn(n)).value2) Then
                Fail "Tree-work field " & CStr(n) & " does not match on " & ws.name & "."
            End If
        End If
    Next c
    If n <> 14 Then Fail "Expected 14 tree-work fields on " & ws.name & "."
    Set r = ws.cells(top.row, layout.FieldCol(1)).MergeArea
    layout.FirstRow = r.row + r.Rows.count
    layout.lastRow = bottom.MergeArea.row
    layout.BlockHeight = bottom.MergeArea.Rows.count
    If layout.BlockHeight <> 2 Then Fail "Expected two-row tree-work lines on " & ws.name & "."
    If layout.lastRow < layout.FirstRow Then Fail "Invalid tree-work boundaries on " & ws.name & "."
    If (layout.lastRow - layout.FirstRow) Mod layout.BlockHeight <> 0 Then
        Fail "A partial tree-work line was found on " & ws.name & ". Restore complete two-row lines."
    End If
    For rowNo = layout.FirstRow To layout.lastRow Step layout.BlockHeight
        For f = 1 To 14
            Set r = ws.cells(rowNo, layout.FieldCol(f)).MergeArea
            If r.row <> rowNo Or r.Rows.count <> layout.BlockHeight Then
                Fail "Broken merged tree-work line at " & ws.name & "!" & r.address & "."
            End If
        Next f
    Next rowNo
End Sub

Private Function HasValue(ByVal value As Variant) As Boolean
    If IsError(value) Then Fail "A tree-work field contains an Excel error. Correct it before syncing."
    Select Case VarType(value)
        Case vbEmpty, vbNull: HasValue = False
        Case vbBoolean: HasValue = CBool(value) ' Default False is not a populated line.
        Case vbString: HasValue = (Len(Trim$(CStr(value))) > 0)
        Case Else: HasValue = True ' A numeric zero is a real entry.
    End Select
End Function

Private Function BlockHasData(ByVal ws As Worksheet, ByRef layout As LayoutInfo, _
                              ByVal rowNo As Long) As Boolean
    Dim f As Long
    For f = 1 To 14
        If ws.cells(rowNo, layout.FieldCol(f)).HasFormula Then BlockHasData = True
        If HasValue(ws.cells(rowNo, layout.FieldCol(f)).value2) Then BlockHasData = True
    Next f
End Function

Private Sub UnprotectForSync(ByVal ws As Worksheet, ByRef state As ProtectionState)
    If ws Is Nothing Then Fail "UnprotectForSync received no worksheet."
    state.WasProtected = ws.ProtectContents Or ws.ProtectDrawingObjects Or ws.ProtectScenarios
    If Not state.WasProtected Then Exit Sub
    state.Drawings = ws.ProtectDrawingObjects
    state.Contents = ws.ProtectContents
    state.Scenarios = ws.ProtectScenarios
    state.FormatCells = ws.Protection.AllowFormattingCells
    state.FormatColumns = ws.Protection.AllowFormattingColumns
    state.FormatRows = ws.Protection.AllowFormattingRows
    state.InsertColumns = ws.Protection.AllowInsertingColumns
    state.InsertRows = ws.Protection.AllowInsertingRows
    state.InsertLinks = ws.Protection.AllowInsertingHyperlinks
    state.DeleteColumns = ws.Protection.AllowDeletingColumns
    state.DeleteRows = ws.Protection.AllowDeletingRows
    state.Sorting = ws.Protection.AllowSorting
    state.Filtering = ws.Protection.AllowFiltering
    state.Pivots = ws.Protection.AllowUsingPivotTables
    ws.Unprotect Password:=SHEET_PASSWORD
End Sub

Private Sub Relock(ByVal ws As Worksheet, ByRef state As ProtectionState)
    If Not state.WasProtected Then Exit Sub
    ws.Protect Password:=SHEET_PASSWORD, DrawingObjects:=state.Drawings, _
        Contents:=state.Contents, Scenarios:=state.Scenarios, UserInterfaceOnly:=True, _
        AllowFormattingCells:=state.FormatCells, AllowFormattingColumns:=state.FormatColumns, _
        AllowFormattingRows:=state.FormatRows, AllowInsertingColumns:=state.InsertColumns, _
        AllowInsertingRows:=state.InsertRows, AllowInsertingHyperlinks:=state.InsertLinks, _
        AllowDeletingColumns:=state.DeleteColumns, AllowDeletingRows:=state.DeleteRows, _
        AllowSorting:=state.Sorting, AllowFiltering:=state.Filtering, _
        AllowUsingPivotTables:=state.Pivots
End Sub

Private Sub ProtectForm(ByVal ws As Worksheet)
    ' Prohibit native row insertion/deletion/sorting: these would detach hidden keys.
    ws.Protect Password:=SHEET_PASSWORD, DrawingObjects:=True, Contents:=True, _
               Scenarios:=True, UserInterfaceOnly:=True
End Sub

Private Sub StartTask(ByRef state As ApplicationState)
    state.Events = Application.EnableEvents
    state.Screen = Application.ScreenUpdating
    mBusy = True
    Application.EnableEvents = False
    Application.ScreenUpdating = False
End Sub

Private Sub EndTask(ByRef state As ApplicationState)
    Application.CutCopyMode = False
    Application.EnableEvents = state.Events
    Application.ScreenUpdating = state.Screen
    mBusy = False
End Sub

Private Sub Fail(ByVal message As String)
    Err.Raise vbObjectError + 2101, "Tree ROW sync", message
End Sub

Private Function IsPaused() As Boolean
    Dim store As Worksheet
    Set store = SheetByName(STORE_SHEET)
    If store Is Nothing Then Exit Function
    IsPaused = (CStr(store.Range("B2").value2) <> "READY")
End Function

Private Sub ReportFailure(ByVal description As String)
    Dim store As Worksheet
    Set store = SheetByName(STORE_SHEET)
    If Not store Is Nothing Then
        store.Range("B2").value2 = "PAUSED"
        store.Range("B4").value2 = description
    End If
    MsgBox "Tree ROW synchronization is paused." & vbCrLf & vbCrLf & description & vbCrLf & vbCrLf & _
        "Automatic rebuilding is now stopped. Keep a saved copy, compare both sides, " & _
        "and correct the cause. TROW_Refresh explicitly rebuilds from the pole sheets; it first " & _
        "backs up the current Tree ROW values on " & STORE_SHEET & ".", vbExclamation, "Tree ROW sync"
End Sub

Private Sub ClearBlock(ByVal ws As Worksheet, ByRef layout As LayoutInfo, ByVal rowNo As Long)
    Dim f As Long, r As Range
    For f = 1 To 14
        Set r = ws.cells(rowNo, layout.FieldCol(f)).MergeArea
        If VarType(r.cells(1, 1).value2) = vbBoolean Or f = 14 Then
            r.cells(1, 1).value2 = False
        Else
            r.ClearContents
        End If
    Next f
End Sub

Private Sub InsertBlock(ByVal ws As Worksheet, ByVal beforeRow As Long)
    ' Caller must have unlocked the worksheet. Copy complete lines, not individual merged cells.
    Dim layout As LayoutInfo, copyRow As Long, newLast As Long
    GetLayout ws, layout
    copyRow = layout.lastRow
    ws.Rows(beforeRow).Resize(layout.BlockHeight).Insert shift:=xlDown
    If beforeRow <= copyRow Then copyRow = copyRow + layout.BlockHeight
    ws.Rows(copyRow).Resize(layout.BlockHeight).Copy Destination:=ws.Rows(beforeRow)
    ClearBlock ws, layout, beforeRow
    If beforeRow > layout.lastRow Then
        newLast = beforeRow
    Else
        newLast = layout.lastRow + layout.BlockHeight
    End If
    PutLocalName ws, "TROWEND", ws.cells(newLast, layout.FieldCol(1)), True
End Sub

Private Sub RemoveBrokenLineNames(ByVal ws As Worksheet)
    Dim i As Long, nm As name, r As Range
    For i = ws.names.count To 1 Step -1
        Set nm = ws.names(i)
        If Left$(ShortName(nm.name), Len(LINE_PREFIX)) = LINE_PREFIX Then
            Set r = NameTarget(nm)
            If r Is Nothing Then nm.Delete
        End If
    Next i
End Sub

Private Sub FormatBlockInputs(ByVal ws As Worksheet, ByRef layout As LayoutInfo, ByVal rowNo As Long)
    ws.cells(rowNo, layout.FieldCol(1)).MergeArea.NumberFormat = "0"
    ws.cells(rowNo, layout.FieldCol(2)).MergeArea.NumberFormat = "0.00"
    ws.cells(rowNo, layout.FieldCol(6)).MergeArea.NumberFormat = "mm-dd-yy"
    ws.cells(rowNo, layout.FieldCol(7)).MergeArea.NumberFormat = "0"
    ws.cells(rowNo, layout.FieldCol(9)).MergeArea.NumberFormat = "@"
    ws.cells(rowNo, layout.FieldCol(10)).MergeArea.NumberFormat = "@"
    ws.cells(rowNo, layout.FieldCol(11)).MergeArea.NumberFormat = "@"
    ws.cells(rowNo, layout.FieldCol(12)).MergeArea.NumberFormat = "0.00"
    ws.cells(rowNo, layout.FieldCol(13)).MergeArea.NumberFormat = "@"
End Sub

Private Sub ConfigureTemplate(ByVal ws As Worksheet)
    Dim layout As LayoutInfo, state As ProtectionState, rowNo As Long, message As String
    On Error GoTo Failed
    GetLayout ws, layout
    UnprotectForSync ws, state
    PutLocalName ws, "TROWSTART", ws.cells(layout.FirstRow - 1, 1), True
    For rowNo = layout.FirstRow To layout.lastRow Step layout.BlockHeight
        FormatBlockInputs ws, layout, rowNo
    Next rowNo
    Relock ws, state
    Exit Sub
Failed:
    message = Err.description
    Relock ws, state
    Err.Raise vbObjectError + 2105, "ConfigureTemplate", message
End Sub

Private Sub NormalizePole(ByVal ws As Worksheet)
    Dim layout As LayoutInfo, state As ProtectionState, rowNo As Long
    Dim message As String, ignoredName As String
    On Error GoTo Failed
    GetLayout ws, layout
    UnprotectForSync ws, state
    ' Fixes the uploaded 12-span template's missing local TROWSTART without
    ' ever following the workbook-level TROWSTART name onto a different sheet.
    PutLocalName ws, "TROWSTART", ws.cells(layout.FirstRow - 1, 1), True
    For rowNo = layout.lastRow - layout.BlockHeight To layout.FirstRow Step -layout.BlockHeight
        If Not BlockHasData(ws, layout, rowNo) Then
            ws.Rows(rowNo).Resize(layout.BlockHeight).Delete shift:=xlUp
        End If
    Next rowNo
    GetLayout ws, layout
    If BlockHasData(ws, layout, layout.lastRow) Then
        InsertBlock ws, layout.lastRow + layout.BlockHeight
    End If
    GetLayout ws, layout
    For rowNo = layout.FirstRow To layout.lastRow Step layout.BlockHeight
        FormatBlockInputs ws, layout, rowNo
        If BlockHasData(ws, layout, rowNo) Then
            ignoredName = LineNameAt(ws, rowNo, layout.FieldCol(1))
        End If
    Next rowNo
    RemoveBrokenLineNames ws
    Relock ws, state
    Exit Sub
Failed:
    message = Err.description
    Relock ws, state
    Err.Raise vbObjectError + 2102, "NormalizePole", message
End Sub

Private Function LineNameAt(ByVal ws As Worksheet, ByVal rowNo As Long, ByVal colNo As Long) As String
    Dim nm As name, r As Range, store As Worksheet, serial As Long, text As String
    For Each nm In ws.names
        text = ShortName(nm.name)
        If Left$(text, Len(LINE_PREFIX)) = LINE_PREFIX Then
            Set r = NameTarget(nm)
            If Not r Is Nothing Then
                If r.Parent Is ws Then
                    If r.row = rowNo And r.Column = colNo Then
                        LineNameAt = text
                        Exit Function
                    End If
                End If
            End If
        End If
    Next nm
    Set store = SheetByName(STORE_SHEET)
    serial = CLng(store.Range("B3").value2)
    Do
        serial = serial + 1
        text = LINE_PREFIX & Format$(serial, "0000000000")
        Set nm = LocalName(ws, text)
    Loop While Not nm Is Nothing
    store.Range("B3").value2 = serial
    PutLocalName ws, text, ws.cells(rowNo, colNo), False
    LineNameAt = text
End Function

Private Function ResolveKey(ByVal key As String, ByRef ws As Worksheet, ByRef r As Range) As Boolean
    Dim p As Long, layout As LayoutInfo
    p = InStr(1, key, "|", vbBinaryCompare)
    If p < 2 Then Exit Function
    Set ws = SheetByCode(Left$(key, p - 1))
    If ws Is Nothing Then Exit Function
    If Not IsPole(ws) Then Exit Function
    Set r = LocalRange(ws, Mid$(key, p + 1))
    If r Is Nothing Then Exit Function
    GetLayout ws, layout
    If r.Column <> layout.FieldCol(1) Then Exit Function
    If r.row < layout.FirstRow Or r.row > layout.lastRow Then Exit Function
    If (r.row - layout.FirstRow) Mod layout.BlockHeight <> 0 Then Exit Function
    ResolveKey = True
End Function

Private Function NaturalCompare(ByVal a As String, ByVal b As String) As Long
    ' Compare digit runs by length/value, avoiding overflow and lexicographic 10-before-2.
    Dim i As Long, j As Long, ai As Long, bj As Long, x As String, y As String, k As Long
    a = LCase$(Trim$(a)): b = LCase$(Trim$(b))
    i = 1: j = 1
    Do While i <= Len(a) And j <= Len(b)
        x = Mid$(a, i, 1): y = Mid$(b, j, 1)
        If x Like "#" And y Like "#" Then
            ai = i: bj = j
            Do While i <= Len(a)
                If Not Mid$(a, i, 1) Like "#" Then Exit Do
                i = i + 1
            Loop
            Do While j <= Len(b)
                If Not Mid$(b, j, 1) Like "#" Then Exit Do
                j = j + 1
            Loop
            x = Mid$(a, ai, i - ai): y = Mid$(b, bj, j - bj)
            Do While Len(x) > 1 And Left$(x, 1) = "0": x = Mid$(x, 2): Loop
            Do While Len(y) > 1 And Left$(y, 1) = "0": y = Mid$(y, 2): Loop
            If Len(x) <> Len(y) Then
                NaturalCompare = Sgn(Len(x) - Len(y)): Exit Function
            End If
            k = StrComp(x, y, vbBinaryCompare)
        Else
            k = StrComp(x, y, vbBinaryCompare)
            i = i + 1: j = j + 1
        End If
        If k <> 0 Then NaturalCompare = Sgn(k): Exit Function
    Loop
    NaturalCompare = Sgn((Len(a) - i) - (Len(b) - j))
End Function

Private Function CompareRecord(ByVal a As Variant, ByVal b As Variant) As Long
    Dim k As Long
    k = NaturalCompare(CStr(a(1)), CStr(b(1)))
    If k = 0 Then k = StrComp(CStr(a(2)), CStr(b(2)), vbTextCompare)
    If k = 0 Then k = Sgn(CLng(a(3)) - CLng(b(3)))
    CompareRecord = k
End Function

Private Sub SortRecords(ByRef records() As Variant, ByVal first As Long, ByVal last As Long)
    Dim i As Long, j As Long, pivot As Variant, temporary As Variant
    i = first: j = last: pivot = records((first + last) \ 2)
    Do
        Do While CompareRecord(records(i), pivot) < 0: i = i + 1: Loop
        Do While CompareRecord(records(j), pivot) > 0: j = j - 1: Loop
        If i <= j Then
            temporary = records(i): records(i) = records(j): records(j) = temporary
            i = i + 1: j = j - 1
        End If
    Loop While i <= j
    If first < j Then SortRecords records, first, j
    If i < last Then SortRecords records, i, last
End Sub

Private Function LastFormRow(ByVal form As Worksheet) As Long
    Dim footer As Range
    Set footer = RequiredRange(form, "FOOTER")
    LastFormRow = footer.row - 2
    If LastFormRow < FIRST_FORM_ROW Then Fail "Invalid Tree ROW footer position."
End Function

Private Sub BackupForm(ByVal form As Worksheet)
    Dim store As Worksheet, lastRow As Long, oldLast As Long
    Set store = SheetByName(STORE_SHEET)
    lastRow = LastFormRow(form)
    oldLast = store.cells(store.Rows.count, 1).End(xlUp).row
    If oldLast >= 10 Then store.Range("A10:T" & CStr(oldLast)).ClearContents
    store.Range("A8").value2 = "Most recent pre-rebuild Tree ROW values; data starts below."
    store.Range("B5").value = Now
    store.Range("A9:T9").value2 = form.Range("A5:T5").value2
    store.Range("A10").Resize(lastRow - FIRST_FORM_ROW + 1, KEY_COLUMN).value2 = _
        form.cells(FIRST_FORM_ROW, 1).Resize(lastRow - FIRST_FORM_ROW + 1, KEY_COLUMN).value2
End Sub

Private Sub SizeForm(ByVal form As Worksheet, ByVal recordCount As Long)
    Dim oldCount As Long, wanted As Long, insertRow As Long, r As Long
    oldCount = LastFormRow(form) - FIRST_FORM_ROW + 1
    wanted = recordCount
    If wanted < MIN_FORM_LINES Then wanted = MIN_FORM_LINES
    If wanted > oldCount Then
        insertRow = FIRST_FORM_ROW + oldCount
        form.Rows(insertRow).Resize(wanted - oldCount).Insert shift:=xlDown
        For r = insertRow To FIRST_FORM_ROW + wanted - 1
            form.Range("A6:T6").Copy Destination:=form.cells(r, 1)
            form.Rows(r).RowHeight = form.Rows(FIRST_FORM_ROW).RowHeight
        Next r
    ElseIf wanted < oldCount Then
        form.Rows(FIRST_FORM_ROW + wanted).Resize(oldCount - wanted).Delete shift:=xlUp
    End If
End Sub

Private Sub RebuildForm(Optional ByVal draftKey As String = "")
    Dim form As Worksheet, ws As Worksheet, layout As LayoutInfo, state As ProtectionState
    Dim records() As Variant, list As Collection, entry As Variant, r As Range
    Dim rowNo As Long, f As Long, n As Long, i As Long, lastRow As Long
    Dim draftSheet As Worksheet, draftAnchor As Range, hasDraft As Boolean
    Dim nm As String, key As String, message As String
    If Len(draftKey) > 0 Then hasDraft = ResolveKey(draftKey, draftSheet, draftAnchor)
    Set form = SheetByName(FORM_SHEET)
    Set list = New Collection
    ' Validate and collect everything BEFORE touching the visible form.
    For Each ws In ThisWorkbook.Worksheets
        If IsPole(ws) Then
            GetLayout ws, layout
            For rowNo = layout.FirstRow To layout.lastRow Step layout.BlockHeight
                If BlockHasData(ws, layout, rowNo) Then
                    nm = LineNameAt(ws, rowNo, layout.FieldCol(1))
                    key = ws.CodeName & "|" & nm
                    list.Add Array(key, CStr(RequiredRange(ws, "POLENUM").value2), ws.CodeName, rowNo, nm)
                ElseIf hasDraft Then
                    If ws Is draftSheet Then
                        If draftAnchor.row = rowNo Then
                            list.Add Array(draftKey, CStr(RequiredRange(ws, "POLENUM").value2), _
                                           ws.CodeName, rowNo, ShortNameFromKey(draftKey))
                        End If
                    End If
                End If
            Next rowNo
        End If
    Next ws
    n = list.count
    If n > 0 Then
        ReDim records(1 To n)
        For i = 1 To n: records(i) = list(i): Next i
        If n > 1 Then SortRecords records, 1, n
    End If
    BackupForm form
    On Error GoTo Failed
    UnprotectForSync form, state
    SizeForm form, n
    lastRow = LastFormRow(form)
    
    form.Range("A6:T" & CStr(lastRow)).ClearContents
    form.Range("A6:T" & CStr(lastRow)).Locked = True
    form.cells(5, KEY_COLUMN).value2 = "Internal line key - do not edit"
    form.Columns(KEY_COLUMN).Hidden = True
    form.Range("B6:B" & CStr(lastRow)).NumberFormat = "General"
    form.Range("C6:C" & CStr(lastRow)).NumberFormat = "0000000"
    form.Range("E6:E" & CStr(lastRow)).NumberFormat = "0"
    form.Range("F6:F" & CStr(lastRow)).NumberFormat = "0.00"
    form.Range("J6:J" & CStr(lastRow)).NumberFormat = "mm-dd-yy"
    form.Range("K6:K" & CStr(lastRow)).NumberFormat = "0"
    form.Range("M6:N" & CStr(lastRow)).NumberFormat = "@"
    form.Range("O6:P" & CStr(lastRow)).NumberFormat = "@"
    form.Range("Q6:Q" & CStr(lastRow)).NumberFormat = "0.00"
    form.Range("R6:R" & CStr(lastRow)).NumberFormat = "@"
    For i = 1 To n
        entry = records(i)
        Set ws = SheetByCode(CStr(entry(2)))
        GetLayout ws, layout
        rowNo = FIRST_FORM_ROW + i - 1
        form.cells(rowNo, 1).Formula = "=ROW()-5"
        form.cells(rowNo, 2).Formula = IdentityFormula(ws, "POLENUM")
        form.cells(rowNo, 3).Formula = IdentityFormula(ws, "CEID")
        form.cells(rowNo, 4).Formula = IdentityFormula(ws, "DL")
        For f = 1 To 14
            Set r = form.cells(rowNo, FormColumn(f))
            r.value2 = ws.cells(CLng(entry(3)), layout.FieldCol(f)).value2
            r.MergeArea.Locked = False
        Next f
        form.cells(rowNo, KEY_COLUMN).value2 = CStr(entry(0))
    Next i
    
    For i = form.Range("FOOTER").row - 2 To n + form.Range("ROWONE").row Step -1
        If i <> form.Range("ROWONE").row Then form.Rows(i).Delete
    Next i
    
    ' Keep identity formulas visually correct even with manual calculation enabled.
    form.Range("A6:D" & CStr(lastRow)).Calculate
    ProtectForm form
    SheetByName(STORE_SHEET).Range("B2").value2 = "READY"
    SheetByName(STORE_SHEET).Range("B4").ClearContents
    Exit Sub
Failed:
    message = Err.description
    ProtectForm form
    Err.Raise vbObjectError + 2103, "RebuildForm", message
End Sub

Private Function ShortNameFromKey(ByVal key As String) As String
    ShortNameFromKey = Mid$(key, InStr(1, key, "|", vbBinaryCompare) + 1)
End Function

Private Function IdentityFormula(ByVal ws As Worksheet, ByVal nameText As String) As String
    Dim address As String
    address = QuoteSheet(ws) & "!" & RequiredRange(ws, nameText).address
    IdentityFormula = "=IF(" & address & "="""",""""," & address & ")"
End Function

Private Sub NormalizeAllPoles()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsPole(ws) Then NormalizePole ws
    Next ws
End Sub

Private Sub ApplyFormChanges(ByVal target As Range)
    Dim form As Worksheet, ws As Worksheet, anchor As Range, editArea As Range, cell As Range
    Dim layout As LayoutInfo, pending As Collection, entry As Variant, seen As Object
    Dim rowNo As Long, f As Long, key As String, token As String
    Dim state As ProtectionState, message As String
    Set form = SheetByName(FORM_SHEET)
    Set editArea = Intersect(target, form.Range("E6:S" & CStr(LastFormRow(form))))
    If editArea Is Nothing Then Exit Sub
    Set pending = New Collection
    Set seen = CreateObject("Scripting.Dictionary")
    ' Preflight every changed row and field; never write half of an invalid paste.
    For Each cell In editArea.cells
        rowNo = cell.row
        key = CStr(form.cells(rowNo, KEY_COLUMN).value2)
        If Len(key) = 0 Then Fail "A blank/unmapped form row was edited. Use TROW_AddLine to create a linked line."
        If Not ResolveKey(key, ws, anchor) Then Fail "A form line no longer has a valid pole-sheet anchor."
        For f = 1 To 14
            If cell.Column = FormColumn(f) Or (f = 9 And cell.Column = 14) Then
                token = key & "|" & CStr(f)
                If Not seen.exists(token) Then
                    Set anchor = form.cells(rowNo, FormColumn(f))
                    If anchor.HasFormula Then Fail "Tree-work input fields accept values, not formulas."
                    If IsError(anchor.value2) Then Fail "An edited tree-work field contains an Excel error."
                    pending.Add Array(key, f, anchor.value2)
                    seen.Add token, True
                End If
                Exit For
            End If
        Next f
    Next cell
    BackupForm form
    For Each entry In pending
        If Not ResolveKey(CStr(entry(0)), ws, anchor) Then Fail "A line anchor changed during synchronization."
        GetLayout ws, layout
        On Error GoTo Failed
        UnprotectForSync ws, state
        f = CLng(entry(1))
        Set cell = ws.cells(anchor.row, layout.FieldCol(f))
        If f = 9 Or f = 10 Or f = 11 Or f = 13 Then cell.MergeArea.NumberFormat = "@"
        If cell.value2 <> entry(2) Then
            If isEmpty(entry(2)) Or (VarType(entry(2)) = vbString And Len(CStr(entry(2))) = 0) Then
                If VarType(cell.value2) = vbBoolean Or f = 14 Then
                    cell.value2 = False
                Else
                    cell.MergeArea.ClearContents
                End If
            Else
                cell.value2 = entry(2)
            End If
        End If
        Relock ws, state
        On Error GoTo 0
    Next entry
    Exit Sub
Failed:
    message = Err.description
    Relock ws, state
    Err.Raise vbObjectError + 2104, "ApplyFormChanges", message
End Sub

Public Sub TROW_Setup()
    Dim app As ApplicationState, ws As Worksheet, form As Worksheet, store As Worksheet
    Dim layout As LayoutInfo, state As ProtectionState, poleCount As Long, message As String
    Dim r As Long, f As Long, anyData As Boolean
    If mBusy Then Exit Sub
    If TROW_IsInstalled Then
        TROW_Refresh
        Exit Sub
    End If
    On Error GoTo PreflightFailed
    If ThisWorkbook.ProtectStructure Then Fail "Unprotect workbook structure before running setup."
    Set form = SheetByName(FORM_SHEET)
    If form Is Nothing Then Fail "The Tree ROW sheet is missing."
    If Not SheetByName(STORE_SHEET) Is Nothing Then Fail "A different sheet already uses the internal name " & STORE_SHEET & "."
    If Application.CountA(form.Columns(KEY_COLUMN)) > 0 Then Fail "Tree ROW column T is not empty; move its contents before setup."
    For r = FIRST_FORM_ROW To LastFormRow(form)
        For f = 1 To 14
            If HasValue(form.cells(r, FormColumn(f)).value2) Then anyData = True
        Next f
        For f = 2 To 4
            If HasValue(form.cells(r, f).value2) Then anyData = True
        Next f
    Next r
    If anyData Then Fail "Tree ROW already contains data. Setup will not overwrite unlinked entries. " & _
        "Save a backup and reconcile those entries onto their pole sheets first, then clear the form body."
    For Each ws In ThisWorkbook.Worksheets
        If IsPole(ws) Or IsTemplate(ws) Then
            GetLayout ws, layout
            Set store = RequiredRange(ws, "CEID").Parent
            Set store = RequiredRange(ws, "DL").Parent
            If IsPole(ws) Then poleCount = poleCount + 1
        End If
    Next ws
    If poleCount = 0 Then Fail "No individual pole sheets were found."
    If MsgBox("Install two-way tree-work sync for " & CStr(poleCount) & " individual pole sheets?" & vbCrLf & _
        "The three template sheets will not appear on the form. Save a backup first." & vbCrLf & _
        "VBA cell updates clear Excel's normal Undo history.", vbOKCancel + vbExclamation, "Tree ROW setup") <> vbOK Then Exit Sub
    StartTask app
    On Error GoTo Failed
    Set store = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
    store.name = STORE_SHEET
    store.Range("A1").value2 = "Implementation": store.Range("B1").value2 = version
    store.Range("A2").value2 = "State": store.Range("B2").value2 = "INITIALIZING"
    store.Range("A3").value2 = "Line serial": store.Range("B3").value2 = 0
    store.Range("A4").value2 = "Last error"
    store.Range("A5").value2 = "Backup time"
    store.visible = xlSheetVeryHidden
    ' Set local boundaries and input formats on templates, without changing their values.
    For Each ws In ThisWorkbook.Worksheets
        If IsTemplate(ws) Then ConfigureTemplate ws
    Next ws
    NormalizeAllPoles
    RebuildForm
    EndTask app
    MsgBox "Tree ROW synchronization is installed for " & CStr(poleCount) & " pole sheets." & vbCrLf & _
        "Use TROW_AddLine and TROW_DeleteLine on either form. Edit tree-work values normally.", vbInformation
    Exit Sub
PreflightFailed:
    MsgBox Err.description, vbExclamation, "Tree ROW setup - no setup changes made"
    Exit Sub
Failed:
    message = Err.description
    EndTask app
    ReportFailure message
End Sub

Public Sub TROW_Refresh()
    Dim originalSheet As Worksheet
    Set originalSheet = ActiveSheet
    RefreshCore False
    originalSheet.Activate
End Sub

Private Sub RefreshCore(ByVal automatic As Boolean)
    Dim app As ApplicationState, message As String
    If mBusy Or Not TROW_IsInstalled Then Exit Sub
    If IsPaused Then
        If automatic Then Exit Sub
        If MsgBox("Sync is paused. Rebuild Tree ROW from the individual pole sheets?" & vbCrLf & _
            "Unsynced form values will be backed up on " & STORE_SHEET & " but will NOT be applied to poles." & _
            vbCrLf & "Save a separate workbook copy first.", vbOKCancel + vbExclamation, "Recover Tree ROW") <> vbOK Then Exit Sub
    End If
    StartTask app
    On Error GoTo Failed
    BackupForm SheetByName(FORM_SHEET)
    NormalizeAllPoles
    RebuildForm
    EndTask app
    Exit Sub
Failed:
    message = Err.description
    EndTask app
    ReportFailure message
End Sub

Public Sub TROW_OnOpen()
    RefreshCore True
End Sub

Public Sub TROW_BeforeSave()
    ' A paused workbook may still be saved to preserve the user's current work.
    RefreshCore True
End Sub

Public Sub TROW_SheetChanged(ByVal sh As Object, ByVal target As Range)
    Dim ws As Worksheet, layout As LayoutInfo, watched As Range
    Dim app As ApplicationState, message As String
    If mBusy Or Not TROW_IsInstalled Then Exit Sub
    If Not TypeOf sh Is Worksheet Then Exit Sub
    Set ws = sh
    On Error GoTo PreflightFailed
    If ws.name = FORM_SHEET Then
        If Intersect(target, ws.Range("A6:T" & CStr(LastFormRow(ws)))) Is Nothing Then Exit Sub
    ElseIf IsPole(ws) Then
        GetLayout ws, layout
        Set watched = ws.Range(ws.cells(layout.FirstRow, layout.FieldCol(1)), _
            ws.cells(layout.lastRow + layout.BlockHeight - 1, layout.FieldCol(14) + 3))
        Set watched = Union(watched, RequiredRange(ws, "POLENUM").MergeArea, _
            RequiredRange(ws, "CEID").MergeArea, RequiredRange(ws, "DL").MergeArea)
        If Intersect(target, watched) Is Nothing Then Exit Sub
    Else
        Exit Sub
    End If
    If IsPaused Then
        MsgBox "Tree ROW sync is paused. This edit has not been mirrored." & vbCrLf & _
            "Resolve the earlier error before editing further; save a copy to preserve both sides.", vbExclamation
        Exit Sub
    End If
    StartTask app
    On Error GoTo Failed
    If ws.name = FORM_SHEET Then ApplyFormChanges target
    NormalizeEditedPoles ws, target
    'RebuildForm
    EndTask app
    Exit Sub
PreflightFailed:
    ReportFailure Err.description
    Exit Sub
Failed:
    message = Err.description
    EndTask app
    ReportFailure message
End Sub

Private Function SelectPole(ByRef afterKey As String) As Worksheet
    Dim active As Worksheet, ws As Worksheet, r As Range, form As Worksheet
    Dim key As String, answer As String, choices As String, candidate As Worksheet, matches As Long
    If Not TypeOf ActiveSheet Is Worksheet Then Exit Function
    Set active = ActiveSheet
    If Not (active.Parent Is ThisWorkbook) Then Exit Function
    If IsPole(active) Then
        Set SelectPole = active
        Exit Function
    End If
    If active.name <> FORM_SHEET Then
        MsgBox "Select Tree ROW or an individual pole sheet first.", vbInformation
        Exit Function
    End If
    Set form = active
    If ActiveCell.row >= FIRST_FORM_ROW And ActiveCell.row <= LastFormRow(form) Then
        key = CStr(form.cells(ActiveCell.row, KEY_COLUMN).value2)
        If ResolveKey(key, ws, r) Then
            afterKey = key
            Set SelectPole = ws
            Exit Function
        End If
    End If
    For Each ws In ThisWorkbook.Worksheets
        If IsPole(ws) Then
            If Len(choices) < 550 Then choices = choices & ws.name & ", "
        End If
    Next ws
    answer = Trim$(InputBox("Enter the pole number or the exact pole-sheet tab name." & vbCrLf & _
        "Available sheets (list may be shortened): " & choices, "Add tree-work line"))
    If Len(answer) = 0 Then Exit Function
    For Each ws In ThisWorkbook.Worksheets
        If IsPole(ws) Then
            If StrComp(ws.name, answer, vbTextCompare) = 0 Then
                Set SelectPole = ws
                Exit Function
            End If
            If StrComp(CStr(RequiredRange(ws, "POLENUM").value2), answer, vbTextCompare) = 0 Then
                matches = matches + 1
                Set candidate = ws
            End If
        End If
    Next ws
    If matches = 1 Then
        Set SelectPole = candidate
    Else
        MsgBox "No unique pole matched. Run Add again and enter its exact worksheet tab name.", vbExclamation
    End If
End Function

Public Sub TROW_AddLine()
    Dim app As ApplicationState, ws As Worksheet, layout As LayoutInfo, form As Worksheet
    Dim state As ProtectionState, afterKey As String, key As String, anchor As Range
    Dim rowNo As Long, selectedRow As Long, n As Long, message As String, unlocked As Boolean
    Dim stayOnPole As Boolean
    If mBusy Then Exit Sub
    If Not TROW_IsInstalled Then MsgBox "Run TROW_Setup first.", vbInformation: Exit Sub
    If IsPaused Then MsgBox "Resolve the sync pause before adding lines.", vbExclamation: Exit Sub
    On Error GoTo PreflightFailed
    Set ws = SelectPole(afterKey)
    If ws Is Nothing Then Exit Sub
    GetLayout ws, layout
    stayOnPole = (ActiveSheet Is ws)
    If stayOnPole Then
        If ActiveCell.row >= layout.FirstRow And ActiveCell.row <= layout.lastRow + 1 Then
            selectedRow = layout.FirstRow + ((ActiveCell.row - layout.FirstRow) \ layout.BlockHeight) * layout.BlockHeight
            If BlockHasData(ws, layout, selectedRow) Then
                afterKey = ws.CodeName & "|" & LineNameAt(ws, selectedRow, layout.FieldCol(1))
            End If
        End If
    End If
    StartTask app
    On Error GoTo Failed
    NormalizeAllPoles
    GetLayout ws, layout
    rowNo = layout.lastRow
    If Len(afterKey) > 0 Then
        If Not ResolveKey(afterKey, ws, anchor) Then Fail "The selected line no longer exists."
        rowNo = anchor.row + layout.BlockHeight
    End If
    UnprotectForSync ws, state
    unlocked = True
    If rowNo < layout.lastRow Then InsertBlock ws, rowNo
    GetLayout ws, layout
    key = ws.CodeName & "|" & LineNameAt(ws, rowNo, layout.FieldCol(1))
    If rowNo = layout.lastRow Then InsertBlock ws, layout.lastRow + layout.BlockHeight
    Relock ws, state
    unlocked = False
    RebuildForm key ' One temporary blank draft, until edited or refreshed.
    Set form = SheetByName(FORM_SHEET)
    If stayOnPole Then
        ws.Activate
        ws.cells(rowNo, layout.FieldCol(1)).Select
    Else
        form.Activate
        For n = FIRST_FORM_ROW To LastFormRow(form)
            If CStr(form.cells(n, KEY_COLUMN).value2) = key Then
                form.cells(n, 5).Select
                Exit For
            End If
        Next n
    End If
    EndTask app
    Exit Sub
PreflightFailed:
    MsgBox Err.description, vbExclamation, "Add tree-work line"
    Exit Sub
Failed:
    message = Err.description
    If unlocked Then Relock ws, state
    EndTask app
    ReportFailure message
End Sub

Public Sub TROW_DeleteLine()
    Dim ws As Worksheet, anchor As Range, layout As LayoutInfo, picked As Object
    Dim key As Variant, rowNo As Long, selectionRange As Range, form As Worksheet
    Dim app As ApplicationState, state As ProtectionState, message As String, unlocked As Boolean
    If mBusy Then Exit Sub
    If Not TROW_IsInstalled Then MsgBox "Run TROW_Setup first.", vbInformation: Exit Sub
    If IsPaused Then MsgBox "Resolve the sync pause before deleting lines.", vbExclamation: Exit Sub
    If Not TypeOf Selection Is Range Then Exit Sub
    If Not (ActiveSheet.Parent Is ThisWorkbook) Then Exit Sub
    On Error GoTo PreflightFailed
    Set selectionRange = Selection
    Set ws = ActiveSheet
    Set picked = CreateObject("Scripting.Dictionary")
    If ws.name = FORM_SHEET Then
        Set form = ws
        For rowNo = FIRST_FORM_ROW To LastFormRow(form)
            If Not Intersect(selectionRange, form.Rows(rowNo)) Is Nothing Then
                key = CStr(form.cells(rowNo, KEY_COLUMN).value2)
                If Len(CStr(key)) > 0 Then picked(CStr(key)) = True
            End If
        Next rowNo
    ElseIf IsPole(ws) Then
        GetLayout ws, layout
        For rowNo = layout.FirstRow To layout.lastRow Step layout.BlockHeight
            If Not Intersect(selectionRange, ws.Rows(rowNo).Resize(layout.BlockHeight)) Is Nothing Then
                If BlockHasData(ws, layout, rowNo) Then
                    key = ws.CodeName & "|" & LineNameAt(ws, rowNo, layout.FieldCol(1))
                    picked(CStr(key)) = True
                End If
            End If
        Next rowNo
    End If
    If picked.count = 0 Then MsgBox "Select a linked tree-work line first.", vbInformation: Exit Sub
    For Each key In picked.keys
        If Not ResolveKey(CStr(key), ws, anchor) Then Fail "A selected line no longer has a valid source."
    Next key
    If MsgBox("Delete " & CStr(picked.count) & " tree-work line(s) from BOTH locations?" & vbCrLf & _
        "This VBA operation cannot be undone with Ctrl+Z.", vbYesNo + vbExclamation, "Delete tree-work lines") <> vbYes Then Exit Sub
    StartTask app
    On Error GoTo Failed
    BackupForm SheetByName(FORM_SHEET)
    For Each key In picked.keys
        If Not ResolveKey(CStr(key), ws, anchor) Then Fail "A selected source line disappeared."
        GetLayout ws, layout
        UnprotectForSync ws, state
        unlocked = True
        ClearBlock ws, layout, anchor.row
        Relock ws, state
        unlocked = False
    Next key
    NormalizeAllPoles
    RebuildForm
    EndTask app
    Exit Sub
PreflightFailed:
    MsgBox Err.description, vbExclamation, "Delete tree-work lines"
    Exit Sub
Failed:
    message = Err.description
    If unlocked Then Relock ws, state
    EndTask app
    ReportFailure message
End Sub

Public Sub TROW_ShowRecoveryBackup()
    Dim store As Worksheet
    Set store = SheetByName(STORE_SHEET)
    If store Is Nothing Then MsgBox "No sync backup exists yet.", vbInformation: Exit Sub
    store.visible = xlSheetVisible
    store.Activate
    MsgBox "This is a values-only recovery snapshot, not a second editable sync form." & vbCrLf & _
        "Copy anything you need to a separate file. Do not edit the internal state cells." & vbCrLf & _
        "Run TROW_HideRecoveryBackup when finished.", vbInformation
End Sub

Public Sub TROW_HideRecoveryBackup()
    Dim store As Worksheet, form As Worksheet
    Set store = SheetByName(STORE_SHEET)
    If store Is Nothing Then Exit Sub
    Set form = SheetByName(FORM_SHEET)
    form.Activate
    store.visible = xlSheetVeryHidden
End Sub

Private Sub NormalizeEditedPoles(ByVal editedSheet As Worksheet, ByVal changed As Range)
    Dim form As Worksheet, area As Range, rowNo As Long
    Dim ws As Worksheet, anchor As Range, key As String
    Dim seen As Object, affected As Collection, item As Variant
    If editedSheet.name <> FORM_SHEET Then
        NormalizePole editedSheet
        Exit Sub
    End If
    Set form = editedSheet
    Set area = Intersect(changed, form.Range("E6:S" & CStr(LastFormRow(form))))
    If area Is Nothing Then Exit Sub
    Set seen = CreateObject("Scripting.Dictionary")
    Set affected = New Collection
    ' Resolve all keys BEFORE normalizing: deleting an empty line invalidates its anchor.
    For rowNo = FIRST_FORM_ROW To LastFormRow(form)
        If Not Intersect(area, form.Rows(rowNo)) Is Nothing Then
            key = CStr(form.cells(rowNo, KEY_COLUMN).value2)
            If Len(key) > 0 Then
                If Not ResolveKey(key, ws, anchor) Then Fail "An edited line has no valid source anchor."
                If Not seen.exists(ws.CodeName) Then
                    seen.Add ws.CodeName, True
                    affected.Add ws
                End If
            End If
        End If
    Next rowNo
    For Each item In affected
        Set ws = item
        NormalizePole ws
    Next item
End Sub


