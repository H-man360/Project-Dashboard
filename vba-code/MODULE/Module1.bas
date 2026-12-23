Attribute VB_Name = "Module1"
Option Explicit
Option Private Module

Private Const SH_MASTER As String = "Master_Sheet"
Private Const SH_DB As String = "Student_DB"
Private Const SH_INBOX As String = "Inbox"
Private Const SH_ALIAS As String = "Alias_Map"
Private Const SH_REVIEW As String = "Review_Queue"
Private Const SH_AUTH As String = "Auth_Config"
Private Const SH_PHOTOS As String = "Photo_Store"

Private gCurrentRole As String
Private gCurrentUser As String

' =============================================================================
' SECURITY & ROLES (100% Offline)
' =============================================================================
Private Function OfflineHash(ByVal rawText As String) As String
    Dim salted As String, i As Long, ch As Long
    Dim h1 As Double, h2 As Double
    salted = "PD_v1::" & rawText & "::LOCAL"
    h1 = 2166136261#
    h2 = 5381#
    For i = 1 To Len(salted)
        ch = AscW(Mid$(salted, i, 1))
        h1 = ((h1 * 16777619#) - Int((h1 * 16777619#) / 4294967296#) * 4294967296#) + ch
        h2 = ((h2 * 33#) - Int((h2 * 33#) / 4294967296#) * 4294967296#) + ch + i
    Next i
    OfflineHash = Right$("00000000" & Hex$(CLng(h1 - Int(h1 / 2147483647#) * 2147483647#)), 8) & _
                  "-" & _
                  Right$("00000000" & Hex$(CLng(h2 - Int(h2 / 2147483647#) * 2147483647#)), 8)
End Function

Public Sub ProtectMasterForUI()
    Dim wsM As Worksheet
    Set wsM = Worksheets(SH_MASTER)
    On Error Resume Next
    wsM.Unprotect
    wsM.Cells.Locked = True
    wsM.Range("B5,D5,F5,H5").Locked = False
    wsM.Protect DrawingObjects:=False, Contents:=True, Scenarios:=True, UserInterfaceOnly:=True
    On Error GoTo 0
End Sub

Public Sub ApplyRoleVisibility(ByVal roleName As String)
    Dim ws As Worksheet
    gCurrentRole = roleName

    On Error Resume Next
    Worksheets(SH_MASTER).Unprotect
    Worksheets(SH_MASTER).Range("B6").Value = roleName
    On Error GoTo 0

    If roleName = "Developer" Then
        For Each ws In ThisWorkbook.Worksheets
            ws.Visible = xlSheetVisible
        Next ws
    ElseIf roleName = "Teacher" Then
        For Each ws In ThisWorkbook.Worksheets
            Select Case ws.Name
                Case SH_MASTER, SH_DB, SH_INBOX, SH_REVIEW, SH_ALIAS, "Marks", "Detection_Dict"
                    ws.Visible = xlSheetVisible
                Case Else
                    ws.Visible = xlSheetVeryHidden
            End Select
        Next ws
    Else
        Worksheets(SH_MASTER).Visible = xlSheetVisible
        For Each ws In ThisWorkbook.Worksheets
            If ws.Name <> SH_MASTER Then ws.Visible = xlSheetVeryHidden
        Next ws
    End If

    Call ProtectMasterForUI
End Sub

Public Sub SetupFirstTime()
    Dim devPw As String, tchrPw As String
    Dim wsAuth As Worksheet
    Set wsAuth = Worksheets(SH_AUTH)
    If CStr(wsAuth.Range("C5").Value) <> "[Run SetupFirstTime]" And Len(Trim$(CStr(wsAuth.Range("C5").Value))) > 0 Then
        MsgBox "Setup is already locked. Log in as Developer and use ChangePasswords instead.", vbCritical, "Security Lock"
        Exit Sub
    End If
    wsAuth.Visible = xlSheetVisible

    devPw = InputBox("Enter initial Developer password:", "Project Dashboard Setup")
    If Len(Trim$(devPw)) = 0 Then Exit Sub
    tchrPw = InputBox("Enter initial Teacher password:", "Project Dashboard Setup")
    If Len(Trim$(tchrPw)) = 0 Then Exit Sub

    wsAuth.Range("C5").Value = OfflineHash(devPw)
    wsAuth.Range("C6").Value = OfflineHash(tchrPw)
    gCurrentUser = "developer"
    ApplyRoleVisibility "Developer"
    MsgBox "Setup complete! You are logged in as Developer.", vbInformation
End Sub

Public Sub ChangePasswords()
    Dim wsAuth As Worksheet
    Dim currPw As String, choice As String, newPw As String

    If gCurrentRole <> "Developer" Then
        MsgBox "Log in as Developer first to change passwords.", vbCritical, "Security Lock"
        Exit Sub
    End If

    Set wsAuth = Worksheets(SH_AUTH)
    currPw = InputBox("Enter CURRENT Developer password:", "Verify Developer")
    If currPw = "" Then Exit Sub
    If OfflineHash(currPw) <> CStr(wsAuth.Range("C5").Value) Then
        MsgBox "Incorrect current Developer password.", vbCritical, "Security Lock"
        Exit Sub
    End If

    choice = UCase$(Trim$(InputBox("Which password to change? Type D (Developer), T (Teacher), or B (Both):", "Change Passwords")))
    If choice = "D" Or choice = "B" Then
        newPw = InputBox("Enter NEW Developer password:", "New Developer Password")
        If Len(Trim$(newPw)) > 0 Then wsAuth.Range("C5").Value = OfflineHash(newPw)
    End If
    If choice = "T" Or choice = "B" Then
        newPw = InputBox("Enter NEW Teacher password:", "New Teacher Password")
        If Len(Trim$(newPw)) > 0 Then wsAuth.Range("C6").Value = OfflineHash(newPw)
    End If
    MsgBox "Password update complete. Save the workbook (Ctrl + S).", vbInformation
End Sub

Public Sub Login()
    Dim pw As String, h As String
    Dim wsAuth As Worksheet
    Dim lastR As Long, r As Long

    pw = InputBox("Enter Developer or Teacher password (leave blank for Viewer):", "Project Dashboard Login")
    If Trim$(pw) = "" Then
        gCurrentUser = "viewer"
        ApplyRoleVisibility "Viewer (Read-Only)"
        Exit Sub
    End If

    h = OfflineHash(pw)
    Set wsAuth = Worksheets(SH_AUTH)
    lastR = wsAuth.Cells(wsAuth.Rows.Count, 1).End(xlUp).Row

    For r = 5 To lastR
        If UCase$(Trim$(CStr(wsAuth.Cells(r, 4).Value))) = "YES" And _
           CStr(wsAuth.Cells(r, 3).Value) = h Then
            gCurrentUser = CStr(wsAuth.Cells(r, 1).Value)
            ApplyRoleVisibility CStr(wsAuth.Cells(r, 2).Value)
            MsgBox "Logged in as " & CStr(wsAuth.Cells(r, 2).Value) & ".", vbInformation
            Exit Sub
        End If
    Next r

    gCurrentUser = "viewer"
    ApplyRoleVisibility "Viewer (Read-Only)"
    MsgBox "Unrecognized password - staying in Viewer (Read-Only) mode.", vbExclamation
End Sub

Public Sub LockAsViewer()
    gCurrentUser = "viewer"
    ApplyRoleVisibility "Viewer (Read-Only)"
End Sub

Private Function RequireAdmin() As Boolean
    If gCurrentRole = "Developer" Or gCurrentRole = "Teacher" Then
        RequireAdmin = True
    Else
        MsgBox "Log in as Developer or Teacher first.", vbExclamation
        RequireAdmin = False
    End If
End Function

' =============================================================================
' DYNAMIC HEADER, KEY & COLUMN HELPERS (Zero Hardcoded Column Numbers)
' =============================================================================
Private Function CleanText(ByVal s As String) As String
    Dim t As String
    t = LCase$(Trim$(s))
    t = Replace(t, "_", " ")
    t = Replace(t, "-", " ")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    CleanText = t
End Function

Private Function NormalizeKey(ByVal s As String) As String
    Dim t As String
    t = UCase$(Trim$(s))
    If InStr(t, ".") > 0 Then t = Left$(t, InStrRev(t, ".") - 1)
    t = Replace(t, " ", "")
    t = Replace(t, "_", "")
    t = Replace(t, "-", "")
    t = Replace(t, "/", "")
    t = Replace(t, "\", "")
    NormalizeKey = t
End Function

Private Function ResolveCanonicalHeader(ByVal rawHeader As String) As String
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long, i As Long
    Dim target As String, aliases() As String

    target = CleanText(rawHeader)
    If target = "" Then Exit Function

    Set wsAlias = Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row

    For r = 5 To lastR
        If CleanText(CStr(wsAlias.Cells(r, 1).Value)) = target Then
            ResolveCanonicalHeader = Trim$(CStr(wsAlias.Cells(r, 1).Value))
            Exit Function
        End If
        aliases = Split(CStr(wsAlias.Cells(r, 4).Value), ",")
        For i = LBound(aliases) To UBound(aliases)
            If CleanText(aliases(i)) = target Then
                ResolveCanonicalHeader = Trim$(CStr(wsAlias.Cells(r, 1).Value))
                Exit Function
            End If
        Next i
    Next r

    ResolveCanonicalHeader = Application.WorksheetFunction.Proper(Replace(Trim$(rawHeader), " ", "_"))
End Function

Private Function FindDBCol(ByVal wsDB As Worksheet, ByVal canonicalName As String) As Long
    Dim lastCol As Long, c As Long
    Dim target As String
    target = CleanText(canonicalName)
    lastCol = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        If CleanText(ResolveCanonicalHeader(CStr(wsDB.Cells(4, c).Value))) = target Then
            FindDBCol = c
            Exit Function
        End If
    Next c
    FindDBCol = 0
End Function

Private Function EnsureDBColumn(ByVal colName As String) As Long
    Dim wsDB As Worksheet
    Dim existingCol As Long, lastCol As Long
    Set wsDB = Worksheets(SH_DB)

    existingCol = FindDBCol(wsDB, colName)
    If existingCol > 0 Then
        EnsureDBColumn = existingCol
        Exit Function
    End If

    lastCol = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column
    EnsureDBColumn = lastCol + 1
    wsDB.Cells(4, EnsureDBColumn).Value = colName
    wsDB.Cells(4, EnsureDBColumn).Font.Bold = True
    wsDB.Cells(4, EnsureDBColumn).Font.Color = RGB(255, 255, 255)
    wsDB.Cells(4, EnsureDBColumn).Interior.Color = RGB(27, 54, 93)
End Function

Private Function GetDBLastRow(ByVal wsDB As Worksheet) As Long
    Dim lastCol As Long, c As Long, r As Long, maxR As Long
    lastCol = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column
    maxR = 4
    For c = 1 To lastCol
        r = wsDB.Cells(wsDB.Rows.Count, c).End(xlUp).Row
        If r > maxR Then maxR = r
    Next c
    GetDBLastRow = maxR
End Function

Private Function IsCoreColumn(ByVal colKey As String) As Boolean
    Select Case CleanText(colKey)
        Case "student id", "division", "roll no", "full name", "dob", "photo file", "last updated"
            IsCoreColumn = True
        Case Else
            IsCoreColumn = False
    End Select
End Function

' =============================================================================
' TEACHER-CONTROLLED CATEGORY & MIN/MAX MARKS CAPS (Reads Alias_Map live)
' =============================================================================
Private Sub AddCategoryDropdown(ByVal cell As Range)
    On Error Resume Next
    cell.Validation.Delete
    cell.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                        Operator:=xlBetween, Formula1:="Core,Marks,Academic,Attendance,Extra"
    cell.Validation.IgnoreBlank = True
    cell.Validation.InCellDropdown = True
    On Error GoTo 0
End Sub

Private Function GetColumnCategory(ByVal colHdr As String, ByVal sampleVal As Variant) As String
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long, i As Long
    Dim target As String, aliases() As String, cat As String

    target = CleanText(colHdr)
    If IsCoreColumn(target) Then
        GetColumnCategory = "Core"
        Exit Function
    End If

    Set wsAlias = Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row

    For r = 5 To lastR
        If CleanText(CStr(wsAlias.Cells(r, 1).Value)) = target Then
            cat = UCase$(Trim$(CStr(wsAlias.Cells(r, 2).Value)))
            GoTo MapCat
        End If
        aliases = Split(CStr(wsAlias.Cells(r, 4).Value), ",")
        For i = LBound(aliases) To UBound(aliases)
            If CleanText(aliases(i)) = target Then
                cat = UCase$(Trim$(CStr(wsAlias.Cells(r, 2).Value)))
                GoTo MapCat
            End If
        Next i
    Next r

    ' Wired live to Detection_Dict (Category_Detect rules), with safe fallback
    Dim dictAtt As Boolean, dictMrk As Boolean, dictExt As Boolean
    dictAtt = False: dictMrk = False: dictExt = False
    On Error Resume Next
    dictAtt = MatchesDictRule(target, "Category_Detect", "Attendance", False)
    dictMrk = MatchesDictRule(target, "Category_Detect", "Marks", False)
    dictExt = MatchesDictRule(target, "Category_Detect", "Extra", False)
    On Error GoTo 0

    If dictAtt Or IsAttendanceColumn(target) Then
        GetColumnCategory = "Attendance"
    ElseIf dictExt Then
        GetColumnCategory = "Extra"
    ElseIf dictMrk Then
        GetColumnCategory = "Marks"
    ElseIf InStr(target, "phone") > 0 Or InStr(target, "mobile") > 0 Or _
           InStr(target, "book") > 0 Or InStr(target, "contact") > 0 Or _
           Not IsNumeric(sampleVal) Then
        GetColumnCategory = "Extra"
    Else
        GetColumnCategory = "Marks"
    End If
    Exit Function

MapCat:
    Select Case cat
        Case "CORE": GetColumnCategory = "Core"
        Case "MARKS", "EXAM", "SCORE": GetColumnCategory = "Marks"
        Case "ACADEMIC": GetColumnCategory = "Academic"
        Case "ATTENDANCE", "ATT": GetColumnCategory = "Attendance"
        Case "EXTRA", "INFO", "PERSONAL": GetColumnCategory = "Extra"
        Case Else
            If IsAttendanceColumn(target) Then
                GetColumnCategory = "Attendance"
            ElseIf IsNumeric(sampleVal) Then
                GetColumnCategory = "Marks"
            Else
                GetColumnCategory = "Extra"
            End If
    End Select
End Function

Private Sub EnsureAliasCategoryRow(ByVal colHdr As String, ByVal sampleVal As Variant)
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long, i As Long
    Dim target As String, aliases() As String, catGuess As String

    target = CleanText(colHdr)
    If target = "" Or IsCoreColumn(target) Then Exit Sub

    Set wsAlias = Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row
    If lastR < 4 Then lastR = 4

    ' Already exists in Alias_Map A:D? Just ensure dropdown is present and skip
    For r = 5 To lastR
        If CleanText(CStr(wsAlias.Cells(r, 1).Value)) = target Then
            Call AddCategoryDropdown(wsAlias.Cells(r, 2))
            Exit Sub
        End If
        aliases = Split(CStr(wsAlias.Cells(r, 4).Value), ",")
        For i = LBound(aliases) To UBound(aliases)
            If CleanText(aliases(i)) = target Then Exit Sub
        Next i
    Next r

    ' Guess initial category once; teacher can switch it anytime via dropdown in Column B
    If IsAttendanceColumn(target) Then
        catGuess = "Attendance"
    ElseIf InStr(target, "phone") > 0 Or InStr(target, "mobile") > 0 Or _
           InStr(target, "book") > 0 Or InStr(target, "contact") > 0 Or _
           Not IsNumeric(sampleVal) Or Trim$(CStr(sampleVal)) = "" Then
        catGuess = "Extra"
    Else
        catGuess = "Marks"
    End If

    r = lastR + 1
    wsAlias.Cells(r, 1).Value = colHdr
    wsAlias.Cells(r, 2).Value = catGuess
    wsAlias.Cells(r, 3).Value = IIf(catGuess = "Attendance", "Percent", IIf(catGuess = "Marks", "Number", "Text"))
    wsAlias.Cells(r, 4).Value = LCase$(Replace(colHdr, "_", " "))
    wsAlias.Cells(r, 5).Value = "Auto-added on import - change Category dropdown if needed"
    wsAlias.Range("A" & r & ":E" & r).Interior.ColorIndex = xlNone
    wsAlias.Range("A" & r & ":E" & r).Borders.Color = RGB(203, 213, 225)
    wsAlias.Cells(r, 2).HorizontalAlignment = xlCenter
    wsAlias.Cells(r, 3).HorizontalAlignment = xlCenter
    Call AddCategoryDropdown(wsAlias.Cells(r, 2))

    If catGuess = "Marks" Then
        Call EnsureExamSchemeRow(colHdr, sampleVal)
    End If
End Sub

Private Sub EnsureExamSchemeRow(ByVal colHdr As String, ByVal sampleVal As Variant)
    ' Disabled permanently: legacy Alias_Map!G:J Marks table has been replaced by the dedicated 'Marks' sheet.
    Exit Sub
End Sub

Private Sub EnsureSubcategoryHeader(ByVal wsAlias As Worksheet)
    ' Disabled permanently: legacy Alias_Map!G:J Marks table has been replaced by the dedicated 'Marks' sheet.
    Exit Sub
End Sub

Private Function GetAssessmentSubcategory(ByVal colHdr As String) As String
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long
    Dim target As String, rowName As String

    target = CleanText(colHdr)
    Set wsAlias = ThisWorkbook.Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 7).End(xlUp).Row

    For r = 5 To lastR
        rowName = CleanText(CStr(wsAlias.Cells(r, 7).Value))
        If rowName = target Then
            GetAssessmentSubcategory = Trim$(CStr(wsAlias.Cells(r, 10).Value))
            Exit Function
        End If
    Next r
    GetAssessmentSubcategory = ""
End Function

Private Function GetAssessmentCaps(ByVal colHdr As String, ByRef outPass As Double) As Double
    Dim wsM As Worksheet, wsAlias As Worksheet
    Dim lastR As Long, r As Long
    Dim target As String, rowName As String

    target = CleanText(colHdr)

    ' 1. Primary source: dedicated 'Marks' sheet (Col C = Name, Col E = Max, Col F = Passing)
    On Error Resume Next
    Set wsM = Worksheets("Marks")
    On Error GoTo 0
    If Not wsM Is Nothing Then
        lastR = wsM.Cells(wsM.Rows.Count, 3).End(xlUp).Row
        For r = 5 To lastR
            rowName = CleanText(CStr(wsM.Cells(r, 3).Value))
            If rowName = target Then
                If IsNumeric(wsM.Cells(r, 5).Value) And val(wsM.Cells(r, 5).Value) > 0 Then
                    GetAssessmentCaps = CDbl(wsM.Cells(r, 5).Value)
                Else
                    GetAssessmentCaps = 100
                End If
                If IsNumeric(wsM.Cells(r, 6).Value) And val(wsM.Cells(r, 6).Value) >= 0 Then
                    outPass = CDbl(wsM.Cells(r, 6).Value)
                Else
                    outPass = GetAssessmentCaps * 0.4
                End If
                Exit Function
            End If
        Next r
    End If

    ' 2. Fallback: legacy Alias_Map!G:I (if present)
    Set wsAlias = Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 7).End(xlUp).Row
    For r = 5 To lastR
        rowName = CleanText(CStr(wsAlias.Cells(r, 7).Value))
        If rowName = target Then
            If IsNumeric(wsAlias.Cells(r, 8).Value) And val(wsAlias.Cells(r, 8).Value) > 0 Then
                GetAssessmentCaps = CDbl(wsAlias.Cells(r, 8).Value)
            Else
                GetAssessmentCaps = 100
            End If
            If IsNumeric(wsAlias.Cells(r, 9).Value) Then
                outPass = CDbl(wsAlias.Cells(r, 9).Value)
            Else
                outPass = GetAssessmentCaps * 0.4
            End If
            Exit Function
        End If
    Next r

    GetAssessmentCaps = 100
    outPass = 40
End Function

' =============================================================================
' ONE-CLICK FILE IMPORT & DYNAMIC MERGE
' =============================================================================
Public Sub ImportFileToInbox()
    If Not RequireAdmin() Then Exit Sub

    Dim fPath As Variant
    Dim srcWB As Workbook, srcWS As Worksheet, wsIn As Worksheet

    fPath = Application.GetOpenFilename("Excel/CSV Files (*.xlsx;*.xls;*.csv),*.xlsx;*.xls;*.csv", , "Select Student Data File")
    If VarType(fPath) = vbBoolean Then Exit Sub

    Application.ScreenUpdating = False
    Set srcWB = Workbooks.Open(CStr(fPath), ReadOnly:=True)
    Set srcWS = srcWB.Worksheets(1)

    ' Mistake-proof check: detect binary (1/0) attendance muster before copying to Inbox
    Dim binColHits As Long
    binColHits = CountBinaryColsQuick(srcWS)
    If binColHits >= 3 Then
        Application.ScreenUpdating = True
        Dim swRes As VbMsgBoxResult
        swRes = MsgBox("This file looks like a binary (1/0) attendance muster (" & binColHits & _
                       " lecture columns detected)." & vbCrLf & vbCrLf & _
                       "Switch to Import Attendance (1/0) instead?", _
                       vbYesNo + vbQuestion, "Smart Import Check")
        If swRes = vbYes Then
            srcWB.Close SaveChanges:=False
            On Error Resume Next
            Application.Run "ImportBinaryAttendanceMuster", CStr(fPath)
            On Error GoTo 0
            Exit Sub
        End If
        Application.ScreenUpdating = False
    End If

    Set wsIn = ThisWorkbook.Worksheets(SH_INBOX)
    wsIn.Range("A4:ZZ1000").UnMerge
    wsIn.Range("A4:ZZ1000").ClearContents

    ' Auto-detect header row (Rows 1..15) so college title banners / blank rows are skipped!
    Dim srcHdrR As Long, srcLastR As Long, srcLastC As Long, cc As Long, rr As Long
    srcLastC = srcWS.UsedRange.Columns.Count + srcWS.UsedRange.Column - 1
    If srcLastC < 1 Then srcLastC = 1
    srcHdrR = DetectDataHeaderRow(srcWS, srcLastC)
    If srcHdrR = 0 Then srcHdrR = 1

    srcLastR = srcHdrR
    For cc = 1 To srcLastC
        rr = srcWS.Cells(srcWS.Rows.Count, cc).End(xlUp).Row
        If rr > srcLastR Then srcLastR = rr
    Next cc

    srcWS.Range(srcWS.Cells(srcHdrR, 1), srcWS.Cells(srcLastR, srcLastC)).Copy Destination:=wsIn.Range("A4")
    wsIn.Range("A4:ZZ1000").UnMerge
    srcWB.Close SaveChanges:=False
    Application.ScreenUpdating = True

    Call OrganizeInboxData
End Sub

Public Sub OrganizeInboxData()
    If Not RequireAdmin() Then Exit Sub

    Dim wsIn As Worksheet, wsDB As Worksheet, wsRev As Worksheet
    Dim inLastR As Long, inLastC As Long, c As Long, r As Long
    Dim mapCols() As Long, canonNames() As String
    Dim divInCol As Long, rollInCol As Long, nameInCol As Long, idInCol As Long
    Dim dbIDCol As Long, dbDivCol As Long, dbRollCol As Long, dbUpdCol As Long
    Dim dbLastR As Long, dbR As Long, matchedRow As Long, newRow As Long
    Dim divVal As String, rollVal As String, nameVal As String, idVal As String
    Dim revNextR As Long, updatedRows As Long, addedRows As Long, queuedRows As Long
    Dim autoAdd As VbMsgBoxResult

    Set wsIn = ThisWorkbook.Worksheets(SH_INBOX)
    Set wsDB = Worksheets(SH_DB)
    Set wsRev = Worksheets(SH_REVIEW)

    inLastR = wsIn.Cells(wsIn.Rows.Count, 1).End(xlUp).Row
    inLastC = wsIn.Cells(4, wsIn.Columns.Count).End(xlToLeft).Column

    If inLastR < 5 Or inLastC < 1 Then
        MsgBox "No data found in Inbox (headers in Row 4, data from Row 5).", vbInformation
        Exit Sub
    End If

    ' Guard: Detect raw binary (1/0) attendance muster sheets imported via Import Data by mistake
    Dim binColCnt As Long, sampleR As Long, maxChkR As Long, isAllBin As Boolean, cellStr As String, nonBlankCnt As Long
    binColCnt = 0
    maxChkR = Application.WorksheetFunction.Min(inLastR, 14)
    For c = 1 To inLastC
        If maxChkR >= 5 Then
            isAllBin = True
            nonBlankCnt = 0
            For sampleR = 5 To maxChkR
                cellStr = Trim$(CStr(wsIn.Cells(sampleR, c).Value))
                If cellStr <> "" Then
                    nonBlankCnt = nonBlankCnt + 1
                    If cellStr <> "0" And cellStr <> "1" Then
                        isAllBin = False
                        Exit For
                    End If
                End If
            Next sampleR
            If isAllBin And nonBlankCnt >= 3 Then binColCnt = binColCnt + 1
        End If
    Next c
    If binColCnt >= 5 Then
        MsgBox "Binary (1/0) Attendance Muster Detected (" & binColCnt & " session columns)!" & vbCrLf & vbCrLf & _
               "Please use the 'Import Attendance (1/0)' button instead of 'Import Data'." & vbCrLf & _
               "Import cancelled so daily session dates are not added as separate subjects.", _
               vbExclamation, "Wrong Import Button"
        Exit Sub
    End If

    autoAdd = MsgBox("If a student in Inbox is NOT yet in Student_DB:" & vbCrLf & _
                     "YES = Add as new student" & vbCrLf & _
                     "NO = Send to Review_Queue", _
                     vbYesNo + vbQuestion, "Handle New Students")

    ReDim mapCols(1 To inLastC)
    ReDim canonNames(1 To inLastC)

    For c = 1 To inLastC
        canonNames(c) = ResolveCanonicalHeader(CStr(wsIn.Cells(4, c).Value))
        If canonNames(c) = "Division" Then divInCol = c
        If canonNames(c) = "Roll_No" Then rollInCol = c
        If canonNames(c) = "Full_Name" Then nameInCol = c
        If canonNames(c) = "Student_ID" Then idInCol = c
        mapCols(c) = EnsureDBColumn(canonNames(c))
        Call EnsureAliasCategoryRow(canonNames(c), wsIn.Cells(5, c).Value)
        Call EnsureExamSchemeRow(canonNames(c), wsIn.Cells(5, c).Value)
    Next c

    dbIDCol = FindDBCol(wsDB, "Student_ID")
    dbDivCol = FindDBCol(wsDB, "Division")
    dbRollCol = FindDBCol(wsDB, "Roll_No")
    dbUpdCol = EnsureDBColumn("Last_Updated")

    revNextR = wsRev.Cells(wsRev.Rows.Count, 1).End(xlUp).Row + 1
    If revNextR < 5 Then revNextR = 5

    Application.ScreenUpdating = False
    For r = 5 To inLastR
        If divInCol > 0 Then divVal = UCase$(Trim$(CStr(wsIn.Cells(r, divInCol).Value))) Else divVal = ""
        If rollInCol > 0 Then rollVal = Trim$(CStr(wsIn.Cells(r, rollInCol).Value)) Else rollVal = ""
        If nameInCol > 0 Then nameVal = Trim$(CStr(wsIn.Cells(r, nameInCol).Value)) Else nameVal = ""
        If idInCol > 0 Then idVal = Trim$(CStr(wsIn.Cells(r, idInCol).Value)) Else idVal = ""

        If divVal = "" And rollVal = "" And nameVal = "" And idVal = "" Then GoTo NextRow

        dbLastR = GetDBLastRow(wsDB)
        matchedRow = 0

        For dbR = 5 To dbLastR
            If dbIDCol > 0 And idVal <> "" Then
                If NormalizeKey(CStr(wsDB.Cells(dbR, dbIDCol).Value)) = NormalizeKey(idVal) Then
                    matchedRow = dbR: Exit For
                End If
            End If
            If matchedRow = 0 And dbDivCol > 0 And dbRollCol > 0 And divVal <> "" And rollVal <> "" Then
                If UCase$(Trim$(CStr(wsDB.Cells(dbR, dbDivCol).Value))) = divVal And _
                   Trim$(CStr(wsDB.Cells(dbR, dbRollCol).Value)) = rollVal Then
                    matchedRow = dbR: Exit For
                End If
            End If
        Next dbR

        If matchedRow > 0 Then
            For c = 1 To inLastC
                If Not IsCoreColumn(canonNames(c)) Or Len(Trim$(CStr(wsDB.Cells(matchedRow, mapCols(c)).Value))) = 0 Then
                    wsDB.Cells(matchedRow, mapCols(c)).Value = wsIn.Cells(r, c).Value
                End If
            Next c
            wsDB.Cells(matchedRow, dbUpdCol).Value = Format$(Date, "YYYY-MM-DD")
            updatedRows = updatedRows + 1
        ElseIf autoAdd = vbYes Then
            newRow = GetDBLastRow(wsDB) + 1
            For c = 1 To inLastC
                wsDB.Cells(newRow, mapCols(c)).Value = wsIn.Cells(r, c).Value
            Next c
            If dbIDCol > 0 Then
                If Trim$(CStr(wsDB.Cells(newRow, dbIDCol).Value)) = "" And divVal <> "" And rollVal <> "" Then
                    wsDB.Cells(newRow, dbIDCol).Value = divVal & "-" & Format$(val(rollVal), "000")
                End If
            End If
            wsDB.Cells(newRow, dbUpdCol).Value = Format$(Date, "YYYY-MM-DD")
            addedRows = addedRows + 1
        Else
            wsRev.Cells(revNextR, 1).Value = "Q-" & Format$(revNextR - 4, "000")
            wsRev.Cells(revNextR, 2).Value = Format$(Now, "YYYY-MM-DD HH:NN")
            wsRev.Cells(revNextR, 3).Value = divVal
            wsRev.Cells(revNextR, 4).Value = rollVal
            wsRev.Cells(revNextR, 5).Value = nameVal
            wsRev.Cells(revNextR, 6).Value = "No matching Div+Roll or Student_ID"
            wsRev.Cells(revNextR, 8).Value = "Pending"
            revNextR = revNextR + 1
            queuedRows = queuedRows + 1
        End If
NextRow:
    Next r

    Call SortStudentDB
    Application.ScreenUpdating = True

    MsgBox "Done!" & vbCrLf & _
           "Matched & Updated: " & updatedRows & vbCrLf & _
           "Added as New: " & addedRows & vbCrLf & _
           "Sent to Review_Queue: " & queuedRows & vbCrLf & vbCrLf & _
           "Tip: Teachers can adjust Categories & Min/Max marks anytime on Alias_Map.", vbInformation
End Sub

Public Sub SortStudentDB()
    Dim wsDB As Worksheet
    Dim lastR As Long, lastC As Long
    Dim divCol As Long, rollCol As Long

    Set wsDB = Worksheets(SH_DB)
    lastR = GetDBLastRow(wsDB)
    lastC = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column
    If lastR < 6 Then Exit Sub

    divCol = FindDBCol(wsDB, "Division")
    rollCol = FindDBCol(wsDB, "Roll_No")
    If divCol = 0 Or rollCol = 0 Then Exit Sub

    With wsDB.Sort
        .SortFields.Clear
        .SortFields.Add key:=wsDB.Range(wsDB.Cells(5, divCol), wsDB.Cells(lastR, divCol)), Order:=xlAscending
        .SortFields.Add key:=wsDB.Range(wsDB.Cells(5, rollCol), wsDB.Cells(lastR, rollCol)), Order:=xlAscending
        .SetRange wsDB.Range(wsDB.Cells(4, 1), wsDB.Cells(lastR, lastC))
        .Header = xlYes
        .Apply
    End With
End Sub

' =============================================================================
' SELF-CONTAINED HIGH-RES PHOTO IMPORT (From ANY Folder -> Photo_Store)
' =============================================================================
Public Sub ImportPhotosInsideWorkbook()
    If Not RequireAdmin() Then Exit Sub

    Dim fd As FileDialog
    Dim folderPath As String, fName As String, baseName As String
    Dim wsStore As Worksheet, shp As Shape
    Dim countImp As Long, topPos As Double

    Set fd = Application.FileDialog(msoFileDialogFolderPicker)
    fd.title = "Select ANY Folder Containing Student Photos (.jpg / .png)"
    If fd.Show <> -1 Then Exit Sub
    folderPath = fd.SelectedItems(1) & "\"

    On Error Resume Next
    Set wsStore = Worksheets(SH_PHOTOS)
    On Error GoTo 0
    If wsStore Is Nothing Then
        Set wsStore = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsStore.Name = SH_PHOTOS
    End If

    wsStore.Visible = xlSheetVisible
    topPos = 10
    fName = Dir$(folderPath & "*.*")

    Application.ScreenUpdating = False
    Do While fName <> ""
        Select Case LCase$(Right$(fName, 4))
            Case ".jpg", ".png", "jpeg"
                baseName = NormalizeKey(fName)
                On Error Resume Next
                wsStore.Shapes("IMG_" & baseName).Delete
                On Error GoTo 0

                Set shp = wsStore.Shapes.AddPicture(folderPath & fName, msoFalse, msoTrue, 10, topPos, -1, -1)
                shp.LockAspectRatio = msoTrue
                shp.Name = "IMG_" & baseName
                On Error Resume Next
                Application.Run "CropToPassportRatio", shp, 105, 135
                On Error GoTo 0
                topPos = topPos + 20
                countImp = countImp + 1
        End Select
        fName = Dir$
    Loop

    wsStore.Visible = xlSheetVeryHidden
    Application.ScreenUpdating = True

    MsgBox "Embedded " & countImp & " photos inside this workbook at full resolution!" & vbCrLf & _
           "Total shapes in Photo_Store: " & wsStore.Shapes.Count, vbInformation
End Sub

' =============================================================================
' SAFE PHOTO PASTE HELPER (Fixes Error #1004 on merged ranges & clipboard lag)
' =============================================================================
Private Sub DisplayStudentPhoto(ByVal wsM As Worksheet, ByVal wsDB As Worksheet, _
                                ByVal foundRow As Long, ByVal idCol As Long, _
                                ByVal divCol As Long, ByVal rollCol As Long, _
                                ByVal photoCol As Long)
    Dim wsStore As Worksheet, srcShp As Shape, shp As Shape
    Dim targetRng As Range
    Dim tryKeys(1 To 4) As String, k As Long, attempt As Long
    Dim scaleW As Double, scaleH As Double, scaleF As Double
    Dim prevShapes As Long, pastedOK As Boolean

    On Error Resume Next
    wsM.Shapes("StudentPhotoShape").Delete
    Set wsStore = Worksheets(SH_PHOTOS)
    On Error GoTo 0

    If wsStore Is Nothing Then
        wsM.Range("A9").Value = "No Photo"
        Exit Sub
    End If

    If idCol > 0 Then tryKeys(1) = NormalizeKey(CStr(wsDB.Cells(foundRow, idCol).Value))
    If divCol > 0 And rollCol > 0 Then
        tryKeys(2) = NormalizeKey(CStr(wsDB.Cells(foundRow, divCol).Value) & CStr(wsDB.Cells(foundRow, rollCol).Value))
        tryKeys(3) = NormalizeKey(CStr(wsDB.Cells(foundRow, divCol).Value) & Format$(val(wsDB.Cells(foundRow, rollCol).Value), "00"))
    End If
    If photoCol > 0 Then tryKeys(4) = NormalizeKey(CStr(wsDB.Cells(foundRow, photoCol).Value))

    For k = 1 To 4
        If tryKeys(k) <> "" Then
            On Error Resume Next
            Set srcShp = wsStore.Shapes("IMG_" & tryKeys(k))
            On Error GoTo 0
            If Not srcShp Is Nothing Then Exit For
        End If
    Next k

    If srcShp Is Nothing Then
        wsM.Range("A9").Value = "No Photo"
        Exit Sub
    End If

    Set targetRng = wsM.Range("A9:B14")
    wsM.Range("A9:B14").ClearContents
    wsStore.Visible = xlSheetVisible
    prevShapes = wsM.Shapes.Count
    pastedOK = False

    ' Retry up to 3 times using single top-left cell A9 (never merged A9:B14!)
    For attempt = 1 To 3
        Err.Clear
        On Error Resume Next
        srcShp.Copy
        DoEvents
        wsM.Paste Destination:=wsM.Range("A9")
        If Err.Number = 0 And wsM.Shapes.Count > prevShapes Then
            pastedOK = True
            On Error GoTo 0
            Exit For
        End If
        Err.Clear
        Application.Wait Now + TimeValue("00:00:01")
        DoEvents
        On Error GoTo 0
    Next attempt

    wsStore.Visible = xlSheetVeryHidden
    Application.CutCopyMode = False

    If pastedOK Then
        Set shp = wsM.Shapes(wsM.Shapes.Count)
        shp.Name = "StudentPhotoShape"
        shp.LockAspectRatio = msoTrue

        scaleW = (targetRng.Width - 8) / shp.Width
        scaleH = (targetRng.Height - 8) / shp.Height
        If scaleW < scaleH Then scaleF = scaleW Else scaleF = scaleH
        shp.Width = shp.Width * scaleF
        shp.Left = targetRng.Left + (targetRng.Width - shp.Width) / 2
        shp.Top = targetRng.Top + (targetRng.Height - shp.Height) / 2
    Else
        wsM.Range("A9").Value = "No Photo"
    End If
End Sub

' =============================================================================
' SINGLE-STUDENT DYNAMIC LOOKUP ON Master_Sheet
' =============================================================================
Public Sub LookupStudent()
    Dim wsM As Worksheet, wsDB As Worksheet
    Dim idCol As Long, divCol As Long, rollCol As Long, nameCol As Long, dobCol As Long, photoCol As Long
    Dim qID As String, qDiv As String, qRoll As String, qText As String
    Dim lastR As Long, lastC As Long, r As Long, c As Long, foundRow As Long
    Dim prevLastR As Long, extraR As Long, acadR As Long
    Dim maxMark As Double, passMark As Double
    Dim lastExamR As Long, subCount As Long, sIdx As Long, foundSub As Long
    Dim subCatName As String, subCatKey As String, subR As Long
    Dim subLabels() As String, subKeys() As String
    Dim subScore() As Double, subMax() As Double
    Dim compCount As Long, cIdx As Long, outMRow As Long
    Dim compSubIdx() As Long, compHdr() As String
    Dim compScore() As Double, compMax() As Double, compPass() As Double
    Dim masterScore As Double, masterMax As Double, pctVal As Double, cgpaVal As Double
    Dim anySubSet As Boolean
    Dim colHdr As String, colCat As String

    Set wsM = Worksheets(SH_MASTER)
    Set wsDB = Worksheets(SH_DB)

    idCol = FindDBCol(wsDB, "Student_ID")
    divCol = FindDBCol(wsDB, "Division")
    rollCol = FindDBCol(wsDB, "Roll_No")
    nameCol = FindDBCol(wsDB, "Full_Name")
    dobCol = FindDBCol(wsDB, "DOB")
    photoCol = FindDBCol(wsDB, "Photo_File")

    qID = UCase$(Trim$(CStr(wsM.Range("B5").Value)))
    qDiv = UCase$(Trim$(CStr(wsM.Range("D5").Value)))
    qRoll = Trim$(CStr(wsM.Range("F5").Value))
    qText = CleanText(CStr(wsM.Range("H5").Value))

    lastR = GetDBLastRow(wsDB)
    lastC = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column

    For r = 5 To lastR
        If qID <> "" Then
            If idCol > 0 Then
                If NormalizeKey(CStr(wsDB.Cells(r, idCol).Value)) = NormalizeKey(qID) Then foundRow = r: Exit For
            End If
            If divCol > 0 And rollCol > 0 Then
                If NormalizeKey(CStr(wsDB.Cells(r, divCol).Value) & CStr(wsDB.Cells(r, rollCol).Value)) = NormalizeKey(qID) Then foundRow = r: Exit For
                If NormalizeKey(CStr(wsDB.Cells(r, divCol).Value) & Format$(val(wsDB.Cells(r, rollCol).Value), "00")) = NormalizeKey(qID) Then foundRow = r: Exit For
            End If
        ElseIf qDiv <> "" And qRoll <> "" And divCol > 0 And rollCol > 0 Then
            If UCase$(Trim$(CStr(wsDB.Cells(r, divCol).Value))) = qDiv And _
               Trim$(CStr(wsDB.Cells(r, rollCol).Value)) = qRoll Then foundRow = r: Exit For
        ElseIf qText <> "" Then
            If nameCol > 0 Then
                If InStr(CleanText(CStr(wsDB.Cells(r, nameCol).Value)), qText) > 0 Then foundRow = r: Exit For
            End If
            If dobCol > 0 Then
                If CleanText(CStr(wsDB.Cells(r, dobCol).Value)) = qText Then foundRow = r: Exit For
            End If
        End If
    Next r

    If foundRow = 0 Then
        MsgBox "No matching student found.", vbExclamation
        Exit Sub
    End If

    If gCurrentRole <> "Developer" And gCurrentRole <> "Teacher" Then
        If qID = "" And (qDiv = "" Or qRoll = "") Then
            MsgBox "Viewer mode requires your Student ID or Division + Roll No (partial Name search is disabled).", vbExclamation
            Exit Sub
        End If
        If dobCol > 0 Then
            Dim enteredDOB As String, realISO As String, realDMY As String
            Dim rawDOB As Variant, normEntered As String
            rawDOB = wsDB.Cells(foundRow, dobCol).Value
            realISO = Format$(rawDOB, "YYYY-MM-DD")
            realDMY = Format$(rawDOB, "DD-MM-YYYY")
            enteredDOB = Trim$(InputBox("Verify your Date of Birth (YYYY-MM-DD or DD-MM-YYYY) to view this profile:", "Student Verification"))
            normEntered = NormalizeKey(enteredDOB)
            If enteredDOB = "" Or _
               (enteredDOB <> realISO And enteredDOB <> realDMY And _
                normEntered <> NormalizeKey(realISO) And normEntered <> NormalizeKey(realDMY)) Then
                MsgBox "Verification failed. You can only view your own profile.", vbCritical, "Student Verification"
                Call ClearSearchBox
                Exit Sub
            End If
        End If
    End If

    Application.EnableEvents = False
    On Error GoTo CleanExit
    wsM.Unprotect

    wsM.Range("D6").Value = foundRow - 4
    If idCol > 0 Then
        wsM.Range("B5").Value = wsDB.Cells(foundRow, idCol).Value
        wsM.Range("D9").Value = wsDB.Cells(foundRow, idCol).Value
    End If
    If nameCol > 0 Then wsM.Range("D10").Value = wsDB.Cells(foundRow, nameCol).Value
    If divCol > 0 Then
        wsM.Range("D5").Value = wsDB.Cells(foundRow, divCol).Value
        wsM.Range("D11").Value = wsDB.Cells(foundRow, divCol).Value
    End If
    If rollCol > 0 Then
        wsM.Range("F5").Value = wsDB.Cells(foundRow, rollCol).Value
        wsM.Range("D12").Value = wsDB.Cells(foundRow, rollCol).Value
    End If
    If dobCol > 0 Then wsM.Range("D13").Value = Format$(wsDB.Cells(foundRow, dobCol).Value, "YYYY-MM-DD")
    If photoCol > 0 Then wsM.Range("D14").Value = wsDB.Cells(foundRow, photoCol).Value

    prevLastR = Application.WorksheetFunction.Max(26, _
                wsM.Cells(wsM.Rows.Count, 1).End(xlUp).Row, _
                wsM.Cells(wsM.Rows.Count, 5).End(xlUp).Row)
    ' Safely unmerge overlapping merged ranges (A19:P) BEFORE clearing so Error 1004 never fires
    Dim umCell As Range
    For Each umCell In wsM.Range("A19:P" & Application.WorksheetFunction.Max(prevLastR, 120))
        If umCell.MergeCells Then umCell.MergeArea.UnMerge
    Next umCell
    wsM.Range("A19:H" & prevLastR).ClearContents
    wsM.Range("E19:H" & prevLastR).Interior.ColorIndex = xlNone
    wsM.Range("E19:H" & prevLastR).Font.Bold = False
    wsM.Range("E19:H" & prevLastR).Font.Color = RGB(15, 23, 42)
    wsM.Range("E19:H" & prevLastR).IndentLevel = 0

    extraR = 19
    acadR = 19
    subCount = 0
    compCount = 0
    anySubSet = False
    masterScore = 0
    masterMax = 0
    For c = 1 To lastC
        colHdr = Trim$(CStr(wsDB.Cells(4, c).Value))
        If colHdr = "" Then GoTo NextCol
        If Trim$(CStr(wsDB.Cells(foundRow, c).Value)) = "" Then GoTo NextCol

        colCat = GetColumnCategory(colHdr, wsDB.Cells(foundRow, c).Value)

        Select Case colCat
            Case "Core", "Attendance"
                ' Core is shown in Section 3; Attendance is shown in Section 7
            Case "Extra", "Academic"
                If extraR > 26 And Not wsM.Cells(extraR, 1).MergeCells Then
                    wsM.Range("A" & extraR & ":B" & extraR).Merge
                    wsM.Range("C" & extraR & ":D" & extraR).Merge
                    wsM.Range("A" & extraR & ":D" & extraR).Borders.Color = RGB(203, 213, 225)
                    wsM.Range("A" & extraR & ":D" & extraR).WrapText = True
                    wsM.Range("A" & extraR & ":D" & extraR).VerticalAlignment = xlCenter
                End If
                wsM.Cells(extraR, 1).Value = colHdr
                wsM.Cells(extraR, 3).Value = wsDB.Cells(foundRow, c).Value
                wsM.Rows(extraR).AutoFit
                extraR = extraR + 1
            Case "Marks"
                If IsNumeric(wsDB.Cells(foundRow, c).Value) Then
                    maxMark = GetAssessmentCaps(colHdr, passMark)
                    subCatName = GetAssessmentSubcategory(colHdr)
                    If subCatName = "" Then
                        subCatName = "General"
                    Else
                        anySubSet = True
                    End If
                    subCatKey = CleanText(subCatName)
                    foundSub = 0
                    For sIdx = 1 To subCount
                        If subKeys(sIdx) = subCatKey Then
                            foundSub = sIdx
                            Exit For
                        End If
                    Next sIdx
                    If foundSub = 0 Then
                        subCount = subCount + 1
                        ReDim Preserve subLabels(1 To subCount)
                        ReDim Preserve subKeys(1 To subCount)
                        ReDim Preserve subScore(1 To subCount)
                        ReDim Preserve subMax(1 To subCount)
                        subLabels(subCount) = subCatName
                        subKeys(subCount) = subCatKey
                        subScore(subCount) = 0
                        subMax(subCount) = 0
                        foundSub = subCount
                    End If
                    subScore(foundSub) = subScore(foundSub) + CDbl(wsDB.Cells(foundRow, c).Value)
                    subMax(foundSub) = subMax(foundSub) + maxMark
                    masterScore = masterScore + CDbl(wsDB.Cells(foundRow, c).Value)
                    masterMax = masterMax + maxMark

                    compCount = compCount + 1
                    ReDim Preserve compSubIdx(1 To compCount)
                    ReDim Preserve compHdr(1 To compCount)
                    ReDim Preserve compScore(1 To compCount)
                    ReDim Preserve compMax(1 To compCount)
                    ReDim Preserve compPass(1 To compCount)
                    compSubIdx(compCount) = foundSub
                    compHdr(compCount) = colHdr
                    compScore(compCount) = CDbl(wsDB.Cells(foundRow, c).Value)
                    compMax(compCount) = maxMark
                    compPass(compCount) = passMark
                End If
        End Select
NextCol:
    Next c

    ' Safely unmerge overlapping merges in E17:J120 before clearing (avoids Error 1004)
    Dim esCell As Range
    For Each esCell In wsM.Range("E17:J17")
        If esCell.MergeCells Then esCell.MergeArea.UnMerge
    Next esCell
    For Each esCell In wsM.Range("E19:J120")
        If esCell.MergeCells Then esCell.MergeArea.UnMerge
    Next esCell
    wsM.Range("E19:J120").Clear
    ' Subtle white visual separator between Extra Fields (D) and Exam Summary (E)
    With wsM.Range("D17:D40").Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = RGB(255, 255, 255)
    End With
    wsM.Range("E17:J17").Merge
    wsM.Range("E17").Value = "6. EXAM SUMMARY"
    With wsM.Range("E17:J17")
        .Interior.Color = RGB(17, 24, 39)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    wsM.Cells(18, 5).Value = "Subject"
    wsM.Cells(18, 6).Value = "Exam / Test"
    wsM.Cells(18, 7).Value = "Marks"
    wsM.Cells(18, 8).Value = "Total"
    wsM.Cells(18, 9).Value = "Percent"
    wsM.Cells(18, 10).Value = "Result"
    With wsM.Range("E18:J18")
        .Interior.Color = RGB(30, 41, 59)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(180, 145, 75)
    End With
    ' Spacious widths & narrow Col K gutter before Attendance (L:P)
    If wsM.Columns(6).ColumnWidth < 21 Then wsM.Columns(6).ColumnWidth = 21
    If wsM.Columns(7).ColumnWidth < 9 Then wsM.Columns(7).ColumnWidth = 9
    If wsM.Columns(8).ColumnWidth < 13 Then wsM.Columns(8).ColumnWidth = 13
    If wsM.Columns(9).ColumnWidth < 10 Then wsM.Columns(9).ColumnWidth = 10
    If wsM.Columns(10).ColumnWidth < 19 Then wsM.Columns(10).ColumnWidth = 19
    wsM.Columns(11).ColumnWidth = 2.5

    ' Build grouped 6-column EXAM SUMMARY with live class Topper / Weakest / Edge badges:
    '   E = Subject (merged) | F = Exam / Test | G = Marks | H = Total (merged) | I = Percent (merged) | J = Result (merged)
    outMRow = 19
    If compCount > 0 Then
        Dim grpDict As Object, grpOrder() As String, grpCount As Long
        Dim gKey As String, gLabel As String, gIdx As Long
        Dim gStartR As Long, gEndR As Long, gScore As Double, gMax As Double, gPass As Double
        Dim rawPrefix As String, resTxt As String, resBg As Long, resFg As Long, resItalic As Boolean, resBold As Boolean, resSize As Single
        Dim clsMax As Double, clsMin As Double, hasClsStats As Boolean

        Set grpDict = CreateObject("Scripting.Dictionary")
        grpCount = 0

        For cIdx = 1 To compCount
            rawPrefix = ExtractSubjectPrefixForSummary(compHdr(cIdx))
            gKey = LCase$(rawPrefix)
            If Not grpDict.exists(gKey) Then
                grpCount = grpCount + 1
                ReDim Preserve grpOrder(1 To grpCount)
                grpOrder(grpCount) = rawPrefix
                grpDict.Add gKey, grpCount
            End If
        Next cIdx

        For gIdx = 1 To grpCount
            gLabel = grpOrder(gIdx)
            gKey = LCase$(gLabel)
            gStartR = outMRow
            gScore = 0
            gMax = 0
            gPass = 0

            For cIdx = 1 To compCount
                If LCase$(ExtractSubjectPrefixForSummary(compHdr(cIdx))) = gKey Then
                    wsM.Cells(outMRow, 6).Value = Replace(compHdr(cIdx), "_", " ")
                    wsM.Cells(outMRow, 6).HorizontalAlignment = xlLeft
                    wsM.Cells(outMRow, 6).VerticalAlignment = xlCenter
                    wsM.Cells(outMRow, 6).IndentLevel = 1
                    wsM.Cells(outMRow, 6).Font.Color = RGB(17, 24, 39)
                    wsM.Cells(outMRow, 6).Font.Size = 9.5

                    wsM.Cells(outMRow, 7).Value = compScore(cIdx)
                    wsM.Cells(outMRow, 7).NumberFormat = "#,##0.0"
                    wsM.Cells(outMRow, 7).HorizontalAlignment = xlCenter
                    wsM.Cells(outMRow, 7).VerticalAlignment = xlCenter
                    wsM.Cells(outMRow, 7).Font.Color = RGB(17, 24, 39)
                    wsM.Cells(outMRow, 7).Font.Size = 9.5

                    ' Exact same 5-tier color badge system on each individual Exam / Test row
                    Dim cMin As Double, cMax As Double, hasCStats As Boolean
                    Dim cBg As Long, cFg As Long, cPass As Double
                    cPass = IIf(compPass(cIdx) > 0, compPass(cIdx), compMax(cIdx) * 0.4)
                    hasCStats = GetComponentClassStats(wsDB, compHdr(cIdx), lastC, cMin, cMax)
                    If compScore(cIdx) < cPass Then
                        If hasCStats And cMax > cMin And Abs(compScore(cIdx) - cMin) < 0.01 Then
                            cBg = RGB(192, 0, 0)      ' Fail (Critical)
                            cFg = RGB(0, 0, 0)
                        Else
                            cBg = RGB(255, 80, 80)    ' Fail
                            cFg = RGB(192, 0, 0)
                        End If
                    Else
                        If hasCStats And cMax > cMin And Abs(compScore(cIdx) - cMax) < 0.01 Then
                            cBg = RGB(219, 234, 254)  ' Pass (Topper)
                            cFg = RGB(29, 78, 216)
                        ElseIf compMax(cIdx) > 0 And compScore(cIdx) <= cPass + (compMax(cIdx) * 0.05) Then
                            cBg = RGB(254, 249, 195)  ' Pass (Edge)
                            cFg = RGB(133, 77, 14)
                        Else
                            cBg = RGB(220, 252, 231)  ' Pass
                            cFg = RGB(21, 128, 61)
                        End If
                    End If
                    ' Keep Exam / Test label (Col F) clean & neutral; color ONLY Marks (Col G)
                    With wsM.Cells(outMRow, 6)
                        .Interior.Color = IIf(outMRow Mod 2 = 0, RGB(248, 247, 243), RGB(255, 255, 255))
                        .Font.Color = RGB(17, 24, 39)
                        .Font.Bold = False
                    End With
                    With wsM.Cells(outMRow, 7)
                        .Interior.Color = cBg
                        .Font.Color = cFg
                        .Font.Bold = True
                    End With
                    With wsM.Range("F" & outMRow & ":G" & outMRow)
                        .Borders.LineStyle = xlContinuous
                        .Borders.Weight = xlThin
                        .Borders.Color = RGB(214, 209, 196)
                    End With

                    wsM.Rows(outMRow).RowHeight = 20
                    gScore = gScore + compScore(cIdx)
                    gMax = gMax + compMax(cIdx)
                    gPass = gPass + IIf(compPass(cIdx) > 0, compPass(cIdx), compMax(cIdx) * 0.4)
                    outMRow = outMRow + 1
                End If
            Next cIdx

            ' Voluntary Attendance Marks row (only when Enabled? = YES in Marks!I:L)
            Dim attBonusScore As Double, attBonusMax As Double, attPassPct As Double, attPctVal As Double
            If GetAttendanceMarksSafe(gLabel, wsDB, foundRow, lastC, attBonusScore, attBonusMax, attPassPct, attPctVal) Then
                wsM.Cells(outMRow, 6).Value = "Attendance (" & Format$(attPctVal, "0.0") & "%)"
                wsM.Cells(outMRow, 6).HorizontalAlignment = xlLeft
                wsM.Cells(outMRow, 6).VerticalAlignment = xlCenter
                wsM.Cells(outMRow, 6).IndentLevel = 1
                wsM.Cells(outMRow, 6).Font.Size = 9.5
                wsM.Cells(outMRow, 6).Interior.Color = IIf(outMRow Mod 2 = 0, RGB(248, 247, 243), RGB(255, 255, 255))
                wsM.Cells(outMRow, 6).Font.Color = RGB(17, 24, 39)
                wsM.Cells(outMRow, 6).Font.Bold = False

                wsM.Cells(outMRow, 7).Value = attBonusScore
                wsM.Cells(outMRow, 7).NumberFormat = "#,##0.0"
                wsM.Cells(outMRow, 7).HorizontalAlignment = xlCenter
                wsM.Cells(outMRow, 7).VerticalAlignment = xlCenter
                wsM.Cells(outMRow, 7).Font.Size = 9.5
                wsM.Cells(outMRow, 7).Font.Bold = True
                If attPctVal < attPassPct Then
                    wsM.Cells(outMRow, 7).Interior.Color = RGB(255, 80, 80)
                    wsM.Cells(outMRow, 7).Font.Color = RGB(192, 0, 0)
                ElseIf attBonusMax > 0 And attBonusScore >= attBonusMax Then
                    wsM.Cells(outMRow, 7).Interior.Color = RGB(219, 234, 254)
                    wsM.Cells(outMRow, 7).Font.Color = RGB(29, 78, 216)
                Else
                    wsM.Cells(outMRow, 7).Interior.Color = RGB(220, 252, 231)
                    wsM.Cells(outMRow, 7).Font.Color = RGB(21, 128, 61)
                End If
                With wsM.Range("F" & outMRow & ":G" & outMRow)
                    .Borders.LineStyle = xlContinuous
                    .Borders.Weight = xlThin
                    .Borders.Color = RGB(214, 209, 196)
                End With
                wsM.Rows(outMRow).RowHeight = 20
                gScore = gScore + attBonusScore
                gMax = gMax + attBonusMax
                gPass = gPass + (attBonusMax * 0.4)
                outMRow = outMRow + 1
            End If

            gEndR = outMRow - 1
            If gEndR >= gStartR Then
                If gEndR > gStartR Then
                    wsM.Range("E" & gStartR & ":E" & gEndR).Merge
                    wsM.Range("H" & gStartR & ":H" & gEndR).Merge
                    wsM.Range("I" & gStartR & ":I" & gEndR).Merge
                    wsM.Range("J" & gStartR & ":J" & gEndR).Merge
                End If

                ' Compute live class Min/Max across Student_DB for this subject
                hasClsStats = GetSubjectClassStats(wsDB, gKey, lastC, clsMin, clsMax)

                ' Determine smart color-coded Result badge (includes Pass/Fail + exceptional case!)
                ' Exact 5 Result badges matching Attendance palette
                resBold = True: resItalic = False: resSize = 9.5
                If gScore < gPass Then
                    If hasClsStats And clsMax > clsMin And Abs(gScore - clsMin) < 0.01 Then
                        resTxt = "Fail (Critical)"
                        resBg = RGB(192, 0, 0)      ' Custom Crimson Red
                        resFg = RGB(0, 0, 0)        ' Black text
                    Else
                        resTxt = "Fail"
                        resBg = RGB(255, 80, 80)    ' Custom Fail Red
                        resFg = RGB(192, 0, 0)      ' Custom Dark Red text
                    End If
                Else
                    If hasClsStats And clsMax > clsMin And Abs(gScore - clsMax) < 0.01 Then
                        resTxt = "Pass (Topper)"
                        resBg = RGB(219, 234, 254)
                        resFg = RGB(29, 78, 216)
                    ElseIf gMax > 0 And gScore <= gPass + (gMax * 0.05) Then
                        resTxt = "Pass (Edge)"
                        resBg = RGB(254, 249, 195)
                        resFg = RGB(133, 77, 14)
                    Else
                        resTxt = "Pass"
                        resBg = RGB(220, 252, 231)
                        resFg = RGB(21, 128, 61)
                    End If
                End If

                wsM.Cells(gStartR, 5).Value = gLabel
                wsM.Cells(gStartR, 8).Value = Format$(gScore, "0.0") & " / " & Format$(gMax, "0.0")
                If gMax > 0 Then
                    wsM.Cells(gStartR, 9).Value = gScore / gMax
                    wsM.Cells(gStartR, 9).NumberFormat = "0.0%"
                Else
                    wsM.Cells(gStartR, 9).Value = "-"
                End If
                wsM.Cells(gStartR, 10).Value = resTxt

                With wsM.Range("E" & gStartR & ":E" & gEndR)
                    .Interior.Color = IIf(gIdx Mod 2 = 0, RGB(248, 247, 243), RGB(255, 255, 255))
                    .Font.Color = RGB(17, 24, 39)
                    .Font.Bold = True
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlCenter
                    .Borders.LineStyle = xlContinuous
                    .Borders.Weight = xlThin
                    .Borders.Color = RGB(214, 209, 196)
                End With
                With wsM.Range("H" & gStartR & ":I" & gEndR)
                    .Interior.Color = IIf(gIdx Mod 2 = 0, RGB(248, 247, 243), RGB(255, 255, 255))
                    .Font.Color = RGB(17, 24, 39)
                    .Font.Bold = True
                    .Font.Size = 9.5
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlCenter
                    .Borders.LineStyle = xlContinuous
                    .Borders.Weight = xlThin
                    .Borders.Color = RGB(214, 209, 196)
                End With
                With wsM.Range("J" & gStartR & ":J" & gEndR)
                    .Interior.Color = resBg
                    .Font.Color = resFg
                    .Font.Bold = resBold
                    .Font.Italic = resItalic
                    .Font.Size = resSize
                    .HorizontalAlignment = xlCenter
                    .VerticalAlignment = xlCenter
                    .Borders.LineStyle = xlContinuous
                    .Borders.Weight = xlThin
                    .Borders.Color = RGB(214, 209, 196)
                End With
                With wsM.Range("E" & gEndR & ":J" & gEndR).Borders(xlEdgeBottom)
                    .LineStyle = xlContinuous
                    .Weight = IIf(gIdx = grpCount, xlMedium, xlThin)
                    .Color = IIf(gIdx = grpCount, RGB(17, 24, 39), RGB(180, 145, 75))
                End With
            End If
        Next gIdx
    End If

    ' Academic Summary KPIs: Master Total, Total Percentage, and CGPA (10-pt scale, / 9.5)
    wsM.Range("F9").Value = "Master Total"
    wsM.Range("F11").Value = "Total Percentage"
    wsM.Range("F13").Value = "CGPA ( / 10 )"
    If masterMax > 0 Then
        pctVal = masterScore / masterMax
        cgpaVal = WorksheetFunction.Min(10, Round((pctVal * 100) / 9.5, 2))
        wsM.Range("F10").Value = Format$(masterScore, "0.0") & " / " & Format$(masterMax, "0.0")
        wsM.Range("F12").Value = pctVal
        wsM.Range("F12").NumberFormat = "0.0%"
        wsM.Range("F14").Value = cgpaVal
        wsM.Range("F14").NumberFormat = "0.00"
    Else
        wsM.Range("F10").Value = "-"
        wsM.Range("F12").Value = "-"
        wsM.Range("F14").Value = "-"
    End If

    Call UpdateAttendanceSection(wsM, wsDB, foundRow, lastC)
    Call DisplayStudentPhoto(wsM, wsDB, foundRow, idCol, divCol, rollCol, photoCol)

CleanExit:
    If Err.Number <> 0 Then
        MsgBox "Error #" & Err.Number & ": " & Err.Description, vbExclamation, "Lookup Debug"
    End If
    Call ProtectMasterForUI
    Application.EnableEvents = True
End Sub

' =============================================================================
' CLEAR SEARCH, EXTRA-SECURE MASTER RESET & BUTTON BUILDER
' =============================================================================
Public Sub ClearSearchBox()
    Dim wsM As Worksheet, prevLastR As Long, maxR As Long
    Dim mCell As Range
    Set wsM = Worksheets(SH_MASTER)

    Application.EnableEvents = False
    On Error GoTo CleanExit
    On Error Resume Next
    wsM.Unprotect
    On Error GoTo CleanExit

    wsM.Range("B5,D5,F5,H5").ClearContents
    wsM.Range("D6").Value = 0
    wsM.Range("F10").Value = "-"
    wsM.Range("F12").Value = "-"
    wsM.Range("F14").Value = "-"
    wsM.Range("D9:E14").ClearContents
    wsM.Range("A9:B14").ClearContents
    wsM.Range("A9").Value = "No Photo"

    prevLastR = Application.WorksheetFunction.Max(26, _
                wsM.Cells(wsM.Rows.Count, 1).End(xlUp).Row, _
                wsM.Cells(wsM.Rows.Count, 5).End(xlUp).Row)
    maxR = Application.WorksheetFunction.Max(prevLastR, 120)

    ' Unmerge ALL overlapping cells in A19:P FIRST to prevent Error #1004
    For Each mCell In wsM.Range("A19:P" & maxR)
        If mCell.MergeCells Then mCell.MergeArea.UnMerge
    Next mCell

    wsM.Range("A19:P" & maxR).ClearContents
    wsM.Range("E19:P" & maxR).Interior.ColorIndex = xlNone
    wsM.Range("E19:P" & maxR).Font.Bold = False
    wsM.Range("E19:P" & maxR).Font.Color = RGB(15, 23, 42)
    wsM.Range("E19:P" & maxR).IndentLevel = 0

    On Error Resume Next
    wsM.Shapes("StudentPhotoShape").Delete
    On Error GoTo CleanExit

CleanExit:
    If Err.Number <> 0 Then
        MsgBox "ClearSearchBox warning (#" & Err.Number & "): " & Err.Description, vbExclamation, "Project Dashboard"
    End If
    Call ProtectMasterForUI
    Application.EnableEvents = True
End Sub

Public Sub MasterResetAllData()
    Dim wsAuth As Worksheet, wsDB As Worksheet, wsIn As Worksheet
    Dim wsRev As Worksheet, wsStore As Worksheet, wsAlias As Worksheet
    Dim devPw As String, hPw As String, confirmTxt As String
    Dim lastCol As Long, lastR As Long, i As Long
    Dim aLastR As Long, r As Long, lastG As Long, g As Long
    Dim catTxt As String, mName As String, keepRow As Boolean

    If Not RequireAdmin() Then Exit Sub

    Set wsAuth = Worksheets(SH_AUTH)
    devPw = InputBox("Re-enter Developer or Teacher password to authorize Master Reset:", "Admin Verification")
    If devPw = "" Then Exit Sub
    hPw = OfflineHash(devPw)
    If hPw <> CStr(wsAuth.Range("C5").Value) And hPw <> CStr(wsAuth.Range("C6").Value) Then
        MsgBox "Incorrect password. Master Reset aborted.", vbCritical, "Security Lock"
        Exit Sub
    End If

    confirmTxt = InputBox("WARNING: This will permanently erase ALL students, marks, " & _
                          "extra columns, Inbox, Review_Queue, and embedded photos." & vbCrLf & vbCrLf & _
                          "Alias_Map keeps Core, Academic, and Marks only." & vbCrLf & vbCrLf & _
                          "Type RESET (all caps) to confirm:", "Confirm Master Reset")
    If confirmTxt <> "RESET" Then
        MsgBox "Master Reset cancelled.", vbInformation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsDB = Worksheets(SH_DB)
    lastR = GetDBLastRow(wsDB)
    lastCol = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column
    If lastR >= 5 Then
        wsDB.Rows("5:" & lastR).ClearContents
        If lastCol > 7 Then wsDB.Range(wsDB.Cells(5, 8), wsDB.Cells(lastR, lastCol)).NumberFormat = "General"
    End If
    If lastCol > 7 Then wsDB.Range(wsDB.Cells(4, 8), wsDB.Cells(4, lastCol)).Clear

    Set wsIn = ThisWorkbook.Worksheets(SH_INBOX)
    wsIn.Range("A4:ZZ1000").UnMerge
    wsIn.Range("A4:ZZ1000").ClearContents

    Set wsRev = Worksheets(SH_REVIEW)
    lastR = wsRev.Cells(wsRev.Rows.Count, 1).End(xlUp).Row
    If lastR >= 5 Then wsRev.Rows("5:" & lastR).ClearContents

    ' Also clear dedicated 'Marks' sheet tree (A5:G) & per-subject toggle rows (keeps headers, buttons & slab rules)
    Dim wsMarks As Worksheet, mLastR As Long, mr As Long
    On Error Resume Next
    Set wsMarks = Worksheets("Marks")
    On Error GoTo 0
    If Not wsMarks Is Nothing Then
        mLastR = Application.WorksheetFunction.Max(5, wsMarks.Cells(wsMarks.Rows.Count, 3).End(xlUp).Row)
        If mLastR >= 5 Then
            wsMarks.Range("A5:G" & mLastR).Clear
        End If
        ' Clear per-subject Attendance toggle rows in I5:L (stops before Slab Rule banner so slabs stay intact)
        For mr = 5 To 40
            If InStr(LCase$(CStr(wsMarks.Cells(mr, 9).Value)), "attendance %") > 0 Or _
               InStr(LCase$(CStr(wsMarks.Cells(mr, 9).Value)), "min attendance") > 0 Then
                Exit For
            End If
            wsMarks.Range("I" & mr & ":L" & mr).Clear
        Next mr
    End If

    On Error Resume Next
    Set wsStore = Worksheets(SH_PHOTOS)
    On Error GoTo 0
    If Not wsStore Is Nothing Then
        wsStore.Visible = xlSheetVisible
        For i = wsStore.Shapes.Count To 1 Step -1
            wsStore.Shapes(i).Delete
        Next i
        wsStore.Visible = xlSheetVeryHidden
    End If

    ' Clean Alias_Map: keep ONLY Core, Academic, and Marks (never deletes G:I rows!)
    Set wsAlias = Worksheets(SH_ALIAS)
    aLastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row
    For r = aLastR To 5 Step -1
        catTxt = UCase$(Trim$(CStr(wsAlias.Cells(r, 2).Value)))
        If catTxt <> "CORE" And catTxt <> "ACADEMIC" And catTxt <> "MARKS" Then
            wsAlias.Range("A" & r & ":E" & r).Delete Shift:=xlUp
        End If
    Next r

    ' Clean Alias_Map G:I: keep ONLY rows that still exist as Marks in A:B
    lastG = wsAlias.Cells(wsAlias.Rows.Count, 7).End(xlUp).Row
    aLastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row
    For g = lastG To 5 Step -1
        mName = LCase$(Replace(Trim$(CStr(wsAlias.Cells(g, 7).Value)), "_", " "))
        keepRow = False
        For r = 5 To aLastR
            If UCase$(Trim$(CStr(wsAlias.Cells(r, 2).Value))) = "MARKS" And _
               LCase$(Replace(Trim$(CStr(wsAlias.Cells(r, 1).Value)), "_", " ")) = mName Then
                keepRow = True
                Exit For
            End If
        Next r
        If Not keepRow Then
            wsAlias.Range("G" & g & ":I" & g).Delete Shift:=xlUp
        End If
    Next g

    Call ClearSearchBox

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "Master Reset complete. System is clean and ready for new data.", vbInformation
End Sub

Public Sub AddDashboardButtons()
    Dim wsM As Worksheet, shp As Shape
    Dim labels As Variant, macros As Variant, colors As Variant
    Dim i As Long, btnTop As Double, btnLeft As Double, btnW As Double, btnH As Double

    Set wsM = Worksheets(SH_MASTER)
    On Error Resume Next
    wsM.Unprotect
    On Error GoTo 0

    btnLeft = wsM.Range("J4").Left
    btnW = 135
    btnH = 26
    btnTop = wsM.Range("J4").Top

    labels = Array("Login (Admin)", "Lock (Viewer)", "Clear Search", "Import Data", "Import Photos", "MASTER RESET")
    macros = Array("Login", "LockAsViewer", "ClearSearchBox", "ImportFileToInbox", "ImportPhotosInsideWorkbook", "MasterResetAllData")
    colors = Array(RGB(27, 54, 93), RGB(71, 85, 105), RGB(51, 92, 129), RGB(15, 118, 110), RGB(30, 64, 175), RGB(185, 28, 28))

    On Error Resume Next
    For i = 0 To UBound(labels)
        wsM.Shapes("PD_BTN_" & i).Delete
    Next i
    On Error GoTo 0

    For i = 0 To UBound(labels)
        Set shp = wsM.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop + (i * 34), btnW, btnH)
        shp.Name = "PD_BTN_" & i
        shp.Fill.ForeColor.RGB = colors(i)
        shp.Line.Visible = msoFalse
        shp.TextFrame2.TextRange.Text = labels(i)
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        shp.TextFrame2.TextRange.Font.Bold = msoTrue
        shp.TextFrame2.TextRange.Font.Size = 10
        shp.TextFrame2.VerticalAnchor = msoAnchorMiddle
        shp.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
        shp.OnAction = macros(i)
    Next i

    Call ProtectMasterForUI
    MsgBox "Dashboard buttons added cleanly in Column J!", vbInformation
End Sub

' =============================================================================
' SECTION 7: SUBJECT-WISE ATTENDANCE (THEORY & PRACTICAL)
' =============================================================================
Private Function IsAttendanceColumn(ByVal colKey As String) As Boolean
    Dim k As String
    k = " " & colKey & " "
    If InStr(k, "attendance") > 0 Or InStr(k, "attend") > 0 Or InStr(k, " att ") > 0 Then
        IsAttendanceColumn = True
    Else
        IsAttendanceColumn = False
    End If
End Function

Private Function ExtractSubjectName(ByVal rawHdr As String) As String
    Dim s As String
    s = " " & CleanText(rawHdr) & " "
    s = Replace(s, " attendance ", " ")
    s = Replace(s, " attend ", " ")
    s = Replace(s, " att ", " ")
    s = Replace(s, " practical ", " ")
    s = Replace(s, " pract ", " ")
    s = Replace(s, " prac ", " ")
    s = Replace(s, " lab ", " ")
    s = Replace(s, " theory ", " ")
    s = Replace(s, " th ", " ")
    s = Replace(s, " pr ", " ")
    s = Replace(s, " pct ", " ")
    s = Replace(s, " percent ", " ")
    s = Replace(s, "%", " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    If s = "" Then s = "Overall"
    ExtractSubjectName = Application.WorksheetFunction.Proper(s)
End Function

Private Function NormalizePct(ByVal v As Variant) As Double
    Dim d As Double
    d = val(v)
    If d > 1 Then d = d / 100#
    NormalizePct = d
End Function

Private Sub ApplyAttendanceStatus(ByVal cell As Range, ByVal pct As Double)
    cell.Font.Bold = True
    If pct >= 0.95 Then
        cell.Value = "Excellent"
        cell.Interior.Color = RGB(219, 234, 254)
        cell.Font.Color = RGB(29, 78, 216)
    ElseIf pct >= 0.85 Then
        cell.Value = "Good"
        cell.Interior.Color = RGB(220, 252, 231)
        cell.Font.Color = RGB(21, 128, 61)
    ElseIf pct >= 0.75 Then
        cell.Value = "OK"
        cell.Interior.Color = RGB(254, 249, 195)
        cell.Font.Color = RGB(133, 77, 14)
    ElseIf pct >= 0.6 Then
        cell.Value = "Poor"
        cell.Interior.Color = RGB(255, 237, 213)
        cell.Font.Color = RGB(194, 65, 12)
    Else
        cell.Value = "Very Poor"
        cell.Interior.Color = RGB(254, 202, 202)
        cell.Font.Color = RGB(153, 27, 27)
    End If
End Sub

Private Sub UpdateAttendanceSection(ByVal wsM As Worksheet, ByVal wsDB As Worksheet, _
                                    ByVal foundRow As Long, ByVal lastC As Long)
    Dim subjects() As String, thVals() As String, prVals() As String
    Dim subjCount As Long, idx As Long, c As Long, i As Long
    Dim colHdr As String, colKey As String, colCat As String, subj As String, kPad As String
    Dim isPr As Boolean
    Dim hdrR As Long, outR As Long, prevLastL As Long, startDataR As Long
    Dim numCount As Long, sumVal As Double, avgVal As Double
    Dim clrObsidian As Long, clrGold As Long, clrAlabaster As Long, clrHair As Long
    Dim mCell As Range

    clrObsidian = RGB(17, 24, 39)
    clrGold = RGB(180, 145, 75)
    clrAlabaster = RGB(248, 247, 243)
    clrHair = RGB(214, 209, 196)

    ' Narrow spacer in Column K between Exam Summary (E:J) and Attendance (L:P)
    wsM.Columns(11).ColumnWidth = 3
    wsM.Columns(12).ColumnWidth = 16
    wsM.Columns(13).ColumnWidth = 12
    wsM.Columns(14).ColumnWidth = 13
    wsM.Columns(15).ColumnWidth = 13
    wsM.Columns(16).ColumnWidth = 15

    ' Safely unmerge & clear previous Attendance area in K17:P60 (never hits merged-cell error)
    prevLastL = Application.WorksheetFunction.Max(60, wsM.Cells(wsM.Rows.Count, 12).End(xlUp).Row)
    For Each mCell In wsM.Range("K17:P" & prevLastL)
        If mCell.MergeCells Then mCell.MergeArea.UnMerge
    Next mCell
    wsM.Range("K17:P" & prevLastL).Clear

    ' Anchor Attendance cleanly at L17:P... (occupies empty space right beside Exam Summary!)
    hdrR = 17
    wsM.Range("L" & hdrR & ":P" & hdrR).Merge
    wsM.Cells(hdrR, 12).Value = "7. SUBJECT-WISE ATTENDANCE [Theory & Practical]"
    With wsM.Range("L" & hdrR & ":P" & hdrR)
        .Borders.LineStyle = xlNone
        .Interior.Color = clrObsidian
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = clrGold
    End With
    wsM.Rows(hdrR).RowHeight = 22

    ' Column Headers (Row 18)
    hdrR = 18
    wsM.Cells(hdrR, 12).Value = "Subject"
    wsM.Cells(hdrR, 13).Value = "Theory %"
    wsM.Cells(hdrR, 14).Value = "Practical %"
    wsM.Cells(hdrR, 15).Value = "Overall %"
    wsM.Cells(hdrR, 16).Value = "Status"
    With wsM.Range("L" & hdrR & ":P" & hdrR)
        .Borders.LineStyle = xlNone
        .Interior.Color = RGB(30, 41, 59)
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders(xlInsideVertical).LineStyle = xlContinuous
        .Borders(xlInsideVertical).Weight = xlThin
        .Borders(xlInsideVertical).Color = RGB(51, 65, 85)
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = clrGold
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = RGB(30, 41, 59)
    End With
    wsM.Cells(hdrR, 12).HorizontalAlignment = xlLeft
    wsM.Cells(hdrR, 12).IndentLevel = 1
    wsM.Rows(hdrR).RowHeight = 20

    subjCount = 0
    For c = 8 To lastC
        colHdr = Trim$(CStr(wsDB.Cells(4, c).Value))
        If colHdr = "" Then GoTo NextAttCol
        If Trim$(CStr(wsDB.Cells(foundRow, c).Value)) = "" Then GoTo NextAttCol
        If Not IsNumeric(wsDB.Cells(foundRow, c).Value) Then GoTo NextAttCol

        colCat = GetColumnCategory(colHdr, wsDB.Cells(foundRow, c).Value)
        colKey = LCase$(colHdr)
        If colCat = "Attendance" Or IsAttendanceColumn(colKey) Then
            kPad = " " & Replace(Replace(Replace(colKey, "_", " "), "-", " "), "%", " ") & " "
            If InStr(kPad, " overall ") = 0 And InStr(kPad, " total ") = 0 And _
               InStr(kPad, " avg ") = 0 And InStr(kPad, " average ") = 0 Then
                isPr = (InStr(kPad, " practical ") > 0 Or InStr(kPad, " prac ") > 0 Or _
                        InStr(kPad, " lab ") > 0 Or InStr(kPad, " pr ") > 0)
                subj = ExtractSubjectName(colHdr)
                idx = 0
                For i = 1 To subjCount
                    If LCase$(subjects(i)) = LCase$(subj) Then
                        idx = i
                        Exit For
                    End If
                Next i
                If idx = 0 Then
                    subjCount = subjCount + 1
                    ReDim Preserve subjects(1 To subjCount)
                    ReDim Preserve thVals(1 To subjCount)
                    ReDim Preserve prVals(1 To subjCount)
                    subjects(subjCount) = subj
                    thVals(subjCount) = ""
                    prVals(subjCount) = ""
                    idx = subjCount
                End If
                If isPr Then
                    prVals(idx) = CStr(wsDB.Cells(foundRow, c).Value)
                Else
                    thVals(idx) = CStr(wsDB.Cells(foundRow, c).Value)
                End If
            End If
        End If
NextAttCol:
    Next c

    outR = 19
    If subjCount = 0 Then
        wsM.Range("L" & outR & ":P" & outR).Merge
        wsM.Cells(outR, 12).Value = "No subject attendance columns imported yet."
        wsM.Cells(outR, 12).Font.Italic = True
        wsM.Cells(outR, 12).Font.Color = RGB(100, 116, 139)
        wsM.Cells(outR, 12).HorizontalAlignment = xlCenter
        Exit Sub
    End If

    startDataR = outR
    For i = 1 To subjCount
        wsM.Cells(outR, 12).Value = subjects(i)
        wsM.Cells(outR, 12).Font.Bold = True
        wsM.Cells(outR, 12).HorizontalAlignment = xlLeft
        wsM.Cells(outR, 12).IndentLevel = 1

        numCount = 0
        sumVal = 0

        Dim thPct As Double, prPct As Double
        If thVals(i) <> "" Then
            thPct = CDbl(thVals(i))
            If thPct > 1 Then thPct = thPct / 100#
            wsM.Cells(outR, 13).Value = thPct
            wsM.Cells(outR, 13).NumberFormat = "0.0%"
            sumVal = sumVal + thPct
            numCount = numCount + 1
        Else
            wsM.Cells(outR, 13).Value = "-"
        End If

        If prVals(i) <> "" Then
            prPct = CDbl(prVals(i))
            If prPct > 1 Then prPct = prPct / 100#
            wsM.Cells(outR, 14).Value = prPct
            wsM.Cells(outR, 14).NumberFormat = "0.0%"
            sumVal = sumVal + prPct
            numCount = numCount + 1
        Else
            wsM.Cells(outR, 14).Value = "-"
        End If

        If numCount > 0 Then
            avgVal = sumVal / numCount
            wsM.Cells(outR, 15).Value = avgVal
            wsM.Cells(outR, 15).NumberFormat = "0.0%"
            Call ApplyAttendanceStatus(wsM.Cells(outR, 16), avgVal)
        Else
            wsM.Cells(outR, 15).Value = "-"
            wsM.Cells(outR, 16).Value = "-"
        End If

        With wsM.Range("L" & outR & ":O" & outR)
            .Interior.Color = IIf(i Mod 2 = 0, clrAlabaster, RGB(255, 255, 255))
            .Font.Color = clrObsidian
        End With
        With wsM.Range("L" & outR & ":P" & outR)
            .Font.Name = "Segoe UI"
            .Font.Size = 9.5
            .VerticalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
            .Borders.Color = clrHair
        End With
        wsM.Range("M" & outR & ":P" & outR).HorizontalAlignment = xlCenter
        wsM.Rows(outR).RowHeight = 20
        outR = outR + 1
    Next i

    ' Overall Average Summary Row
    wsM.Cells(outR, 12).Value = "Overall Average"
    wsM.Cells(outR, 13).Formula = "=IFERROR(AVERAGE(M" & startDataR & ":M" & (outR - 1) & "),""-"")"
    wsM.Cells(outR, 14).Formula = "=IFERROR(AVERAGE(N" & startDataR & ":N" & (outR - 1) & "),""-"")"
    wsM.Cells(outR, 15).Formula = "=IFERROR(AVERAGE(O" & startDataR & ":O" & (outR - 1) & "),""-"")"
    wsM.Calculate
    If IsNumeric(wsM.Cells(outR, 15).Value) Then
        Call ApplyAttendanceStatus(wsM.Cells(outR, 16), CDbl(wsM.Cells(outR, 15).Value))
    Else
        wsM.Cells(outR, 16).Value = "-"
    End If
    wsM.Range("M" & outR & ":O" & outR).NumberFormat = "0.0%"
    With wsM.Range("L" & outR & ":P" & outR)
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Bold = True
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = clrGold
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = clrObsidian
    End With
    wsM.Range("L" & outR & ":O" & outR).Interior.Color = clrAlabaster
    wsM.Cells(outR, 12).HorizontalAlignment = xlLeft
    wsM.Cells(outR, 12).IndentLevel = 1
    wsM.Range("M" & outR & ":P" & outR).HorizontalAlignment = xlCenter
    wsM.Rows(outR).RowHeight = 22
End Sub

' =============================================================================
' ONE-CLICK SYNC: Adds dropdowns to ALL Alias_Map rows & syncs Marks to G:I
' =============================================================================
Public Sub SyncAllFieldsToAliasMap()
    Dim wsDB As Worksheet, wsAlias As Worksheet
    Dim lastC As Long, lastR As Long, c As Long, r As Long
    Dim colHdr As String, sampleVal As Variant

    Set wsDB = ThisWorkbook.Worksheets(SH_DB)
    Set wsAlias = ThisWorkbook.Worksheets(SH_ALIAS)
    Call EnsureSubcategoryHeader(wsAlias)

    ' 1. Ensure every column in Student_DB is in Alias_Map
    lastC = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        colHdr = Trim$(CStr(wsDB.Cells(4, c).Value))
        If colHdr <> "" Then
            sampleVal = wsDB.Cells(5, c).Value
            Call EnsureAliasCategoryRow(colHdr, sampleVal)
        End If
    Next c

    ' 2. Add the 5-option Category dropdown to ALL rows & sync only "Marks" into G:I
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row
    For r = 5 To lastR
        Call AddCategoryDropdown(wsAlias.Cells(r, 2))
        colHdr = Trim$(CStr(wsAlias.Cells(r, 1).Value))
        If UCase$(Trim$(CStr(wsAlias.Cells(r, 2).Value))) = "MARKS" Then
            Call EnsureExamSchemeRow(colHdr, 100)
        End If
    Next r

    MsgBox "Synced all " & (lastR - 4) & " fields!" & vbCrLf & _
           "Dropdowns: Core | Marks | Academic | Attendance | Extra" & vbCrLf & _
           "Only rows set to Marks are added to G:J (set optional Subcategory in Col J!).", vbInformation
End Sub

Private Function CountBinaryColsQuick(ByVal ws As Worksheet) As Long
    Dim maxC As Long, maxR As Long, hdrR As Long
    Dim r As Long, c As Long, score As Long
    Dim validCnt As Long, nonBin As Long
    Dim txt As String, v As Variant

    maxC = ws.UsedRange.Columns.Count + ws.UsedRange.Column - 1
    If maxC > 120 Then maxC = 120
    maxR = ws.UsedRange.Rows.Count + ws.UsedRange.Row - 1
    If maxR > 35 Then maxR = 35 ' Fast sample of first ~30 rows

    hdrR = 0
    For r = 1 To Application.Min(15, maxR)
        score = 0
        For c = 1 To maxC
            txt = LCase$(Trim$(CStr(ws.Cells(r, c).Value)))
            If txt = "sid" Or InStr(txt, "student id") > 0 Or txt = "studentid" _
               Or txt = "roll" Or InStr(txt, "roll no") > 0 Or txt = "r.no" _
               Or txt = "name" Or InStr(txt, "student name") > 0 _
               Or txt = "div" Or txt = "division" Or txt = "sec" Then
                score = score + 1
            End If
        Next c
        If score >= 2 Then
            hdrR = r
            Exit For
        End If
    Next r
    If hdrR = 0 Or hdrR >= maxR Then Exit Function

    For c = 1 To maxC
        txt = LCase$(Trim$(CStr(ws.Cells(hdrR, c).Value)))
        If txt <> "" And InStr(txt, "total") = 0 And InStr(txt, "%") = 0 _
           And InStr(txt, "percent") = 0 And InStr(txt, "roll") = 0 And InStr(txt, "id") = 0 Then
            validCnt = 0
            nonBin = 0
            For r = hdrR + 1 To maxR
                v = ws.Cells(r, c).Value
                If Trim$(CStr(v)) <> "" Then
                    If IsNumeric(v) Then
                        If CDbl(v) = 0 Or CDbl(v) = 1 Then
                            validCnt = validCnt + 1
                        Else
                            nonBin = nonBin + 1
                            Exit For
                        End If
                    Else
                        nonBin = nonBin + 1
                        Exit For
                    End If
                End If
            Next r
            If validCnt >= 2 And nonBin = 0 Then
                CountBinaryColsQuick = CountBinaryColsQuick + 1
            End If
        End If
    Next c
End Function

Private Function DetectDataHeaderRow(ByVal ws As Worksheet, ByVal maxC As Long) As Long
    Dim r As Long, c As Long, score As Long
    Dim txt As String, isIdCol As Boolean
    If maxC > 120 Then maxC = 120
    For r = 1 To 15
        score = 0
        For c = 1 To maxC
            txt = LCase$(Trim$(CStr(ws.Cells(r, c).Value)))
            If txt <> "" Then
                isIdCol = False
                On Error Resume Next
                isIdCol = MatchesDictRule(txt, "ID_Columns", "", True)
                On Error GoTo 0
                If isIdCol Or txt = "sid" Or InStr(txt, "student id") > 0 Or txt = "studentid" _
                   Or txt = "roll" Or InStr(txt, "roll no") > 0 Or txt = "r.no" Or txt = "rno" _
                   Or txt = "name" Or InStr(txt, "student name") > 0 Or txt = "fullname" _
                   Or txt = "div" Or txt = "division" Or txt = "sec" Or txt = "section" Then
                    score = score + 1
                End If
            End If
        Next c
        If score >= 2 Then
            DetectDataHeaderRow = r
            Exit Function
        End If
    Next r
End Function

' =============================================================================
' ONE-CLICK CLEANUP: Removes the legacy G:J Marks table from Alias_Map
' =============================================================================
Public Sub RemoveOldAliasMarksTable()
    Dim wsA As Worksheet, lastR As Long
    On Error Resume Next
    Set wsA = ThisWorkbook.Worksheets(SH_ALIAS)
    On Error GoTo 0
    If wsA Is Nothing Then Exit Sub
    lastR = Application.WorksheetFunction.Max(100, wsA.Cells(wsA.Rows.Count, 7).End(xlUp).Row)
    If MsgBox("Clear legacy Marks table and formatting in Alias_Map!G4:J" & lastR & "?" & vbCrLf & _
              "(Your dedicated 'Marks' sheet replaces it, and it will not reappear.)", vbYesNo + vbQuestion, "Clean Alias_Map") = vbYes Then
        wsA.Range("G4:J" & lastR).Clear
        wsA.Range("G4:J" & lastR).Interior.ColorIndex = xlNone
        wsA.Range("G4:J" & lastR).Borders.LineStyle = xlNone
        MsgBox "Legacy Alias_Map table & formatting removed permanently.", vbInformation, "Done"
    End If
End Sub

Private Function ExtractSubjectPrefixForSummary(ByVal rawHdr As String) As String
    Dim h As String, pos As Long, firstWord As String, restPart As String
    Dim kws As Variant, k As Variant

    h = Trim$(rawHdr)
    pos = InStr(h, "_")
    If pos = 0 Then pos = InStr(h, "-")
    If pos > 1 Then
        ExtractSubjectPrefixForSummary = Application.WorksheetFunction.Proper(Trim$(Left$(h, pos - 1)))
        Exit Function
    End If

    pos = InStr(h, " ")
    If pos > 1 Then
        firstWord = Trim$(Left$(h, pos - 1))
        restPart = LCase$(Trim$(Mid$(h, pos + 1)))
        kws = Empty
        On Error Resume Next
        kws = GetDictKeywords("Marks_Keywords", "Exam_Prefix")
        On Error GoTo 0
        If IsEmpty(kws) Then
            kws = Array("ut", "unit", "mid", "end", "final", "sem", "test", "exam", _
                        "lab", "oral", "prac", "theory", "internal", "external", _
                        "quiz", "assign", "term", "surprise", "sub", "paper", "isa", "ese")
        End If
        For Each k In kws
            If InStr(restPart, CStr(k)) > 0 Then
                ExtractSubjectPrefixForSummary = Application.WorksheetFunction.Proper(firstWord)
                Exit Function
            End If
        Next k
    End If

    ExtractSubjectPrefixForSummary = Trim$(Replace(h, "_", " "))
End Function

' Computes live class Min and Max totals across Student_DB for a given subject prefix
Private Function GetSubjectClassStats(ByVal wsDB As Worksheet, ByVal subjKey As String, _
                                      ByVal lastC As Long, ByRef outMin As Double, ByRef outMax As Double) As Boolean
    Dim lastR As Long, r As Long, c As Long
    Dim matchCols() As Long, mCnt As Long, sTot As Double, hasAny As Boolean
    Dim initialized As Boolean, hdr As String

    lastR = wsDB.Cells(wsDB.Rows.Count, 1).End(xlUp).Row
    If lastR < 5 Then Exit Function

    mCnt = 0
    For c = 1 To lastC
        hdr = Trim$(CStr(wsDB.Cells(4, c).Value))
        If hdr <> "" And LCase$(ExtractSubjectPrefixForSummary(hdr)) = subjKey Then
            If GetColumnCategory(hdr, wsDB.Cells(5, c).Value) = "Marks" Then
                mCnt = mCnt + 1
                ReDim Preserve matchCols(1 To mCnt)
                matchCols(mCnt) = c
            End If
        End If
    Next c
    If mCnt = 0 Then Exit Function

    initialized = False
    For r = 5 To lastR
        sTot = 0
        hasAny = False
        For c = 1 To mCnt
            If IsNumeric(wsDB.Cells(r, matchCols(c)).Value) And Trim$(CStr(wsDB.Cells(r, matchCols(c)).Value)) <> "" Then
                sTot = sTot + CDbl(wsDB.Cells(r, matchCols(c)).Value)
                hasAny = True
            End If
        Next c
        If hasAny Then
            If Not initialized Then
                outMin = sTot
                outMax = sTot
                initialized = True
            Else
                If sTot < outMin Then outMin = sTot
                If sTot > outMax Then outMax = sTot
            End If
        End If
    Next r

    GetSubjectClassStats = initialized
End Function

' Computes live class Min and Max across Student_DB for one individual exam/test column
Private Function GetComponentClassStats(ByVal wsDB As Worksheet, ByVal targetHdr As String, _
                                        ByVal lastC As Long, ByRef outMin As Double, _
                                        ByRef outMax As Double) As Boolean
    Dim c As Long, colIdx As Long, lastR As Long, r As Long
    Dim v As Variant, dv As Double, cnt As Long

    GetComponentClassStats = False
    colIdx = 0
    For c = 1 To lastC
        If LCase$(Trim$(CStr(wsDB.Cells(4, c).Value))) = LCase$(Trim$(targetHdr)) Then
            colIdx = c
            Exit For
        End If
    Next c
    If colIdx = 0 Then Exit Function

    lastR = GetDBLastRow(wsDB)
    cnt = 0
    For r = 5 To lastR
        v = wsDB.Cells(r, colIdx).Value
        If IsNumeric(v) And Trim$(CStr(v)) <> "" Then
            dv = CDbl(v)
            If cnt = 0 Then
                outMin = dv
                outMax = dv
            Else
                If dv < outMin Then outMin = dv
                If dv > outMax Then outMax = dv
            End If
            cnt = cnt + 1
        End If
    Next r

    GetComponentClassStats = (cnt >= 2)
End Function

' Reads Marks!I:L toggle & slab table and computes Attendance Marks for one subject
Private Function GetAttendanceMarksSafe(ByVal subjName As String, ByVal wsDB As Worksheet, _
                                        ByVal foundRow As Long, ByVal lastC As Long, _
                                        ByRef outScore As Double, ByRef outMax As Double, _
                                        ByRef outPassPct As Double, ByRef outAttPct As Double) As Boolean
    Dim wsM As Worksheet, r As Long, nm As String, enabledFlag As String
    Dim c As Long, colHdr As String, colCat As String, kPad As String
    Dim sumP As Double, cntP As Long, dv As Double
    Dim slabStart As Long, minP As Double, maxP As Double, pts As Double

    GetAttendanceMarksSafe = False
    On Error Resume Next
    Set wsM = Worksheets("Marks")
    On Error GoTo 0
    If wsM Is Nothing Then Exit Function

    ' Check voluntary toggle in Marks!I5:L40
    enabledFlag = "NO"
    For r = 5 To 40
        nm = Trim$(CStr(wsM.Cells(r, 9).Value))
        If nm = "" Or InStr(LCase$(nm), "attendance %") > 0 Then Exit For
        If LCase$(nm) = LCase$(Trim$(subjName)) Then
            enabledFlag = UCase$(Trim$(CStr(wsM.Cells(r, 10).Value)))
            outMax = val(wsM.Cells(r, 11).Value)
            outPassPct = val(wsM.Cells(r, 12).Value)
            Exit For
        End If
    Next r
    If enabledFlag <> "YES" Then Exit Function
    If outMax <= 0 Then outMax = 5

    ' Average Theory & Practical attendance for this subject from Student_DB
    sumP = 0: cntP = 0
    For c = 8 To lastC
        colHdr = Trim$(CStr(wsDB.Cells(4, c).Value))
        If colHdr <> "" And IsNumeric(wsDB.Cells(foundRow, c).Value) And Trim$(CStr(wsDB.Cells(foundRow, c).Value)) <> "" Then
            colCat = GetColumnCategory(colHdr, wsDB.Cells(foundRow, c).Value)
            If colCat = "Attendance" Or IsAttendanceColumn(LCase$(colHdr)) Then
                If LCase$(ExtractSubjectName(colHdr)) = LCase$(Trim$(subjName)) Then
                    dv = CDbl(wsDB.Cells(foundRow, c).Value)
                    If dv <= 1 And dv > 0 Then dv = dv * 100#
                    sumP = sumP + dv
                    cntP = cntP + 1
                End If
            End If
        End If
    Next c
    If cntP = 0 Then Exit Function
    outAttPct = sumP / cntP

    ' Lookup awarded marks from slab table in Marks!I:K
    outScore = 0
    slabStart = 0
    For r = 5 To 60
        If InStr(LCase$(CStr(wsM.Cells(r, 9).Value)), "min attendance") > 0 Then
            slabStart = r + 1
            Exit For
        End If
    Next r
    If slabStart > 0 Then
        For r = slabStart To slabStart + 10
            If Trim$(CStr(wsM.Cells(r, 9).Value)) = "" Then Exit For
            minP = val(wsM.Cells(r, 9).Value)
            maxP = val(wsM.Cells(r, 10).Value)
            pts = val(wsM.Cells(r, 11).Value)
            If outAttPct >= minP And outAttPct <= maxP Then
                If pts > outMax Then pts = outMax
                outScore = pts
                Exit For
            End If
        Next r
    End If
    GetAttendanceMarksSafe = True
End Function
