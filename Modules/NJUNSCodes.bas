Attribute VB_Name = "NJUNSCodes"
Public NJUNSCodes As scripting.Dictionary

Public Sub generateNJUNSCodes()
    Call clearNJUNSCodes
    
    Dim companies As scripting.Dictionary: Set companies = New scripting.Dictionary
    Dim controlWs As Worksheet: Set controlWs = ThisWorkbook.sheets("Control")
    Dim project As project: Set project = New project
    Call project.extractFromSheets
    
    controlWs.Range("NJUNSCODES").offSet(0, 0).value = "Place(Check NJUNS)"
    controlWs.Range("NJUNSCODES").offSet(0, 1).value = project.township
    
    controlWs.Range("NJUNSCODES").offSet(1, 0).value = "Applicant(" & project.applicant & ")"
    controlWs.Range("NJUNSCODES").offSet(1, 1).value = getNJUNSNameMapping(project, project.applicant)
    
    Dim pole As pole
    For Each pole In project.poles
        If pole.njunsTicket <> "" Then
            For Each step In pole.njunsSteps
                company = Application.WorksheetFunction.Proper(Utilities.GetFirstWord(CStr(step)))
                company = Replace(company, ":", "")
                If company = "Ce" Then company = "Consumers"
                If company <> "Consumers" Then
                    If Not companies.exists(company) Then companies.Add company, 0
                    companies(company) = companies(company) + 1
                End If
            Next step
        End If
    Next pole
    
    Dim i As Integer: i = 2
    For Each company In companies
        controlWs.Range("NJUNSCODES").offSet(i, 0).value = company & "(" & companies(company) & ")"
        controlWs.Range("NJUNSCODES").offSet(i, 1).value = getNJUNSNameMapping(project, company)
        i = i + 1
    Next company
    
    Set NJUNSCodes = Nothing
End Sub

Public Sub clearNJUNSCodes()
    Dim controlWs As Worksheet: Set controlWs = ThisWorkbook.sheets("Control")
    
    controlWs.Unprotect
    
    Dim startCell As Range: Set startCell = controlWs.Range("NJUNSCODES")
    
    controlWs.Range(startCell, startCell.offSet(26, 1)).ClearContents
    
    controlWs.Protect _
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
End Sub

Private Function getNJUNSNameMapping(project, ByVal key As String) As String
    key = UCase(Replace(key, " ", ""))
    key = Replace(key, ":", "")
    key = Replace(key, vbLf, "")
    
    If NJUNSCodes Is Nothing Then
        Set NJUNSCodes = New scripting.Dictionary
        Call InitializeNJUNSNameCorrecting
    End If
    
    If NJUNSCodes.exists(key) Then
        getNJUNSNameMapping = NJUNSCodes(key)
    Else
        If NJUNSCodes.exists(key & UCase(project.county)) Then
            getNJUNSNameMapping = NJUNSCodes(key & UCase(project.county))
        Else
            getNJUNSNameMapping = ""
        End If
    End If
End Function

Private Sub InitializeNJUNSNameCorrecting()
    NJUNSCodes("COMCAST") = "COMCMI"
    NJUNSCodes("KEPS") = "KEPTCE"
    NJUNSCodes("METRONET") = "MTRFMI"
    NJUNSCodes("CLIMAX") = "MTRFMI"
    NJUNSCodes("AT&TALCONA") = "ATT101"
    NJUNSCodes("AT&TALLEGAN") = "ATT103"
    NJUNSCodes("AT&TANTRIM") = "ATT105"
    NJUNSCodes("AT&TARENAC") = "ATT106"
    NJUNSCodes("AT&TBARRY") = "ATT108"
    NJUNSCodes("AT&TBAY") = "ATT109"
    NJUNSCodes("AT&TBENZIE") = "ATT110"
    NJUNSCodes("AT&TBERRIEN") = "ATT111"
    NJUNSCodes("AT&TCALHOUN") = "ATT113"
    NJUNSCodes("AT&TCHEBOYGAN") = "ATT116"
    NJUNSCodes("AT&TCHIPPEWA") = "ATT117"
    NJUNSCodes("AT&TCLARE") = "ATT118"
    NJUNSCodes("AT&TCLINTON") = "ATT119"
    NJUNSCodes("AT&TDELTA") = "ATT121"
    NJUNSCodes("AT&TEATON") = "ATT123"
    NJUNSCodes("AT&TEMMET") = "ATT124"
    NJUNSCodes("AT&TGENESEE") = "ATT125"
    NJUNSCodes("AT&TGLADWIN") = "ATT126"
    NJUNSCodes("AT&THILLSDALE") = "ATT130"
    NJUNSCodes("AT&TIONIA") = "ATT134"
    NJUNSCodes("AT&TJACKSON") = "ATT138"
    NJUNSCodes("AT&TKALAMAZOO") = "ATT139"
    NJUNSCodes("AT&TKENT") = "ATT141"
    NJUNSCodes("AT&TMUSKEGON") = "ATT161"
    NJUNSCodes("AT&TNEWAYGO") = "ATT162"
    NJUNSCodes("AT&TOTTAWA") = "ATT170"
    NJUNSCodes("AT&TSAGINAW") = "ATT173"
    NJUNSCodes("AT&TSHIAWASSEE") = "ATT179"
    NJUNSCodes("AT&TWASHTENAW") = "ATT181"
    
    NJUNSCodes("FRONTIERCRAWFORD") = "FCALPN"
    
    NJUNSCodes("CHARTERNEWAYGO") = "CRTROC"
    NJUNSCodes("CHARTERALCONA") = "CRTSAG"
    NJUNSCodes("CHARTERSAGINAW") = "CRTSAG"
    NJUNSCodes("CHARTERCRAWFORD") = "CRTTVC"
    NJUNSCodes("CHARTEROTTAWA") = "CRTTVC"
    
    NJUNSCodes("WOW") = "MILLDG"
    NJUNSCodes("SFN") = "MASDCE"
    NJUNSCodes("MCI") = "BFBRCE"
    NJUNSCodes("WPS") = "WPSDCE"
    NJUNSCodes("PFN") = "PFNCE"
    NJUNSCodes("LYNX") = "BBFIBR"
    NJUNSCodes("MHS") = "MHPSCE"
    NJUNSCodes("SRESD") = "SHSDCE"
    NJUNSCodes("EVERSTREAM") = "BBFIBR"
    NJUNSCodes("GLCOM") = "BBFIBR"
    NJUNSCodes("USSIGNAL") = "RVPFCE"
    NJUNSCodes("US") = "RVPFCE"
    NJUNSCodes("NC") = "NCSDCE"
    NJUNSCodes("CENTURYLINK") = "CNTLCE"
    NJUNSCodes("BRIGHTSPEED") = "CNTLCE"
    
    NJUNSCodes("PLOS") = "PLSCE"
    NJUNSCodes("WINDSTREAM") = "NLGTCE"
    NJUNSCodes("MWFN") = "MWFNCE"
    NJUNSCodes("MDOT") = "BAYTSC"
    NJUNSCodes("MICHIGANDOT") = "BAYTSC"
    NJUNSCodes("GISD") = "GISDCE"
    NJUNSCodes("NEXTGNETWORK") = "CRWNMI"
    NJUNSCodes("CROWNCASTLE") = "CRWNMI"
End Sub

