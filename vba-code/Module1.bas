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
    Set wsM = ThisWorkbook.Worksheets(SH_MASTER)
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
    If roleName = "Developer" Or roleName = "Teacher" Then EnsureFutureSetup

    On Error Resume Next
    ThisWorkbook.Worksheets(SH_MASTER).Unprotect
    ThisWorkbook.Worksheets(SH_MASTER).Range("B6").Value = roleName
    On Error GoTo 0

    If roleName = "Developer" Then
        For Each ws In ThisWorkbook.Worksheets
            ws.Visible = xlSheetVisible
        Next ws
    ElseIf roleName = "Teacher" Then
        For Each ws In ThisWorkbook.Worksheets
            Select Case ws.Name
                Case SH_MASTER, SH_DB, SH_INBOX, SH_REVIEW, SH_ALIAS, "Marks", "Detection_Dict", "Class_Insights"
                    ws.Visible = xlSheetVisible
                Case Else
                    ws.Visible = xlSheetVeryHidden
            End Select
        Next ws
    Else
        ThisWorkbook.Worksheets(SH_MASTER).Visible = xlSheetVisible
        For Each ws In ThisWorkbook.Worksheets
            If ws.Name <> SH_MASTER Then ws.Visible = xlSheetVeryHidden
        Next ws
    End If

    Call SetButtonsForRole(IsAdminRole())
    Call ProtectMasterForUI
End Sub

Public Sub SetupFirstTime()
    Dim devPw As String, tchrPw As String
    Dim wsAuth As Worksheet
    Set wsAuth = ThisWorkbook.Worksheets(SH_AUTH)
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

    Set wsAuth = ThisWorkbook.Worksheets(SH_AUTH)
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
    Set wsAuth = ThisWorkbook.Worksheets(SH_AUTH)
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

Public Function IsAdminRole() As Boolean
    IsAdminRole = (gCurrentRole = "Developer" Or gCurrentRole = "Teacher")
End Function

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
Public Function CleanText(ByVal s As String) As String
    Dim t As String
    t = LCase$(Trim$(s))
    t = Replace(t, "_", " ")
    t = Replace(t, "-", " ")
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    CleanText = t
End Function

Public Function NormalizeKey(ByVal s As String) As String
    Dim t As String
    t = UCase$(Trim$(s))
    ' drop a picture extension only: "CS.01" and "CS.02" are different IDs
    Select Case Mid$(t, InStrRev(t, ".") + 1)
        Case "JPG", "JPEG", "PNG", "BMP", "GIF", "WEBP"
            If InStr(t, ".") > 0 Then t = Left$(t, InStrRev(t, ".") - 1)
    End Select
    t = Replace(t, " ", "")
    t = Replace(t, "_", "")
    t = Replace(t, "-", "")
    t = Replace(t, "/", "")
    t = Replace(t, "\", "")
    NormalizeKey = t
End Function

Private Function ResolveCanonicalHeader(ByVal rawHeader As String, Optional ByRef isKnown As Boolean) As String
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long, i As Long
    Dim targetKey As String, aliases() As String

    isKnown = False
    targetKey = CleanText(rawHeader)
    If targetKey = "" Then Exit Function

    Set wsAlias = ThisWorkbook.Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row

    For r = 5 To lastR
        If CleanText(CStr(wsAlias.Cells(r, 1).Value)) = targetKey Then
            ResolveCanonicalHeader = Trim$(CStr(wsAlias.Cells(r, 1).Value))
            isKnown = True
            Exit Function
        End If
        aliases = SplitWords(CStr(wsAlias.Cells(r, 4).Value))
        For i = LBound(aliases) To UBound(aliases)
            If CleanText(aliases(i)) = targetKey Then
                ResolveCanonicalHeader = Trim$(CStr(wsAlias.Cells(r, 1).Value))
                isKnown = True
                Exit Function
            End If
        Next i
    Next r

    ResolveCanonicalHeader = Application.WorksheetFunction.Proper(Replace(Trim$(rawHeader), " ", "_"))
End Function

Public Function FindDBCol(ByVal wsDB As Worksheet, ByVal canonicalName As String) As Long
    Dim lastCol As Long, c As Long
    Dim targetKey As String
    targetKey = CleanText(canonicalName)
    lastCol = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column

    For c = 1 To lastCol
        If CleanText(ResolveCanonicalHeader(CStr(wsDB.Cells(4, c).Value))) = targetKey Then
            FindDBCol = c
            Exit Function
        End If
    Next c
    FindDBCol = 0
End Function

Private Function EnsureDBColumn(ByVal colName As String) As Long
    Dim wsDB As Worksheet
    Dim existingCol As Long, lastCol As Long
    Set wsDB = ThisWorkbook.Worksheets(SH_DB)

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

Public Function GetDBLastRow(ByVal wsDB As Worksheet) As Long
    Dim lastCol As Long, c As Long, r As Long, maxR As Long
    lastCol = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column
    maxR = 4
    For c = 1 To lastCol
        r = wsDB.Cells(wsDB.Rows.Count, c).End(xlUp).Row
        If r > maxR Then maxR = r
    Next c
    GetDBLastRow = maxR
End Function

Public Function IsCoreColumn(ByVal colKey As String) As Boolean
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
    ' the list comes from the Settings sheet, so new categories appear in it
    ApplyCategoryDropdown cell
End Sub

Public Function GetColumnCategory(ByVal colHdr As String, ByVal sampleVal As Variant) As String
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long, i As Long
    Dim targetKey As String, aliases() As String, cat As String

    targetKey = CleanText(colHdr)
    If IsCoreColumn(targetKey) Then
        GetColumnCategory = "Core"
        Exit Function
    End If

    Set wsAlias = ThisWorkbook.Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row

    For r = 5 To lastR
        If CleanText(CStr(wsAlias.Cells(r, 1).Value)) = targetKey Then
            cat = UCase$(Trim$(CStr(wsAlias.Cells(r, 2).Value)))
            GoTo MapCat
        End If
        aliases = SplitWords(CStr(wsAlias.Cells(r, 4).Value))
        For i = LBound(aliases) To UBound(aliases)
            If CleanText(aliases(i)) = targetKey Then
                cat = UCase$(Trim$(CStr(wsAlias.Cells(r, 2).Value)))
                GoTo MapCat
            End If
        Next i
    Next r

    ' Wired live to Detection_Dict (Category_Detect rules), with safe fallback
    Dim dictAtt As Boolean, dictMrk As Boolean, dictExt As Boolean
    dictAtt = False: dictMrk = False: dictExt = False
    On Error Resume Next
    dictAtt = MatchesDictRule(targetKey, "Category_Detect", "Attendance", False)
    dictMrk = MatchesDictRule(targetKey, "Category_Detect", "Marks", False)
    dictExt = MatchesDictRule(targetKey, "Category_Detect", "Extra", False)
    On Error GoTo 0

    If dictAtt Or IsAttendanceColumn(targetKey) Then
        GetColumnCategory = "Attendance"
    ElseIf dictExt Then
        GetColumnCategory = "Extra"
    ElseIf dictMrk Then
        GetColumnCategory = "Marks"
    ElseIf InStr(targetKey, "phone") > 0 Or InStr(targetKey, "mobile") > 0 Or _
           InStr(targetKey, "book") > 0 Or InStr(targetKey, "contact") > 0 Or _
           Not IsNumeric(sampleVal) Then
        GetColumnCategory = "Extra"
    Else
        GetColumnCategory = "Marks"
    End If
    Exit Function

MapCat:
    If cat <> "" Then
        ' built-in names, or your own category mapped by its "Works Like" on Settings
        GetColumnCategory = CategoryBehaviour(cat)
    ElseIf IsAttendanceColumn(targetKey) Then
        GetColumnCategory = "Attendance"
    ElseIf IsNumeric(sampleVal) Then
        GetColumnCategory = "Marks"
    Else
        GetColumnCategory = "Extra"
    End If
End Function

Private Sub EnsureAliasCategoryRow(ByVal colHdr As String, ByVal sampleVal As Variant)
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long, i As Long
    Dim targetKey As String, aliases() As String, catGuess As String

    targetKey = CleanText(colHdr)
    If targetKey = "" Or IsCoreColumn(targetKey) Then Exit Sub

    Set wsAlias = ThisWorkbook.Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row
    If lastR < 4 Then lastR = 4

    ' Already exists in Alias_Map A:D? Just ensure dropdown is present and skip
    For r = 5 To lastR
        If CleanText(CStr(wsAlias.Cells(r, 1).Value)) = targetKey Then
            Call AddCategoryDropdown(wsAlias.Cells(r, 2))
            Exit Sub
        End If
        aliases = SplitWords(CStr(wsAlias.Cells(r, 4).Value))
        For i = LBound(aliases) To UBound(aliases)
            If CleanText(aliases(i)) = targetKey Then Exit Sub
        Next i
    Next r

    ' Guess initial category once; teacher can switch it anytime via dropdown in Column B
    If IsAttendanceColumn(targetKey) Then
        catGuess = "Attendance"
    ElseIf InStr(targetKey, "phone") > 0 Or InStr(targetKey, "mobile") > 0 Or _
           InStr(targetKey, "book") > 0 Or InStr(targetKey, "contact") > 0 Or _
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
    Dim targetKey As String, rowName As String

    targetKey = CleanText(colHdr)
    Set wsAlias = ThisWorkbook.Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 7).End(xlUp).Row

    For r = 5 To lastR
        rowName = CleanText(CStr(wsAlias.Cells(r, 7).Value))
        If rowName = targetKey Then
            GetAssessmentSubcategory = Trim$(CStr(wsAlias.Cells(r, 10).Value))
            Exit Function
        End If
    Next r
    GetAssessmentSubcategory = ""
End Function

Public Function GetAssessmentCaps(ByVal colHdr As String, ByRef outPass As Double) As Double
    Dim wsM As Worksheet, wsAlias As Worksheet
    Dim lastR As Long, r As Long
    Dim targetKey As String, rowName As String

    targetKey = CleanText(colHdr)

    ' 1. Primary source: dedicated 'Marks' sheet (Col C = Name, Col E = Max, Col F = Passing)
    On Error Resume Next
    Set wsM = ThisWorkbook.Worksheets("Marks")
    On Error GoTo 0
    If Not wsM Is Nothing Then
        lastR = wsM.Cells(wsM.Rows.Count, 3).End(xlUp).Row
        For r = 5 To lastR
            rowName = CleanText(CStr(wsM.Cells(r, 3).Value))
            If rowName = targetKey Then
                If IsNumeric(wsM.Cells(r, 5).Value) And Val(wsM.Cells(r, 5).Value) > 0 Then
                    GetAssessmentCaps = CDbl(wsM.Cells(r, 5).Value)
                Else
                    GetAssessmentCaps = 100
                End If
                If IsNumeric(wsM.Cells(r, 6).Value) And Val(wsM.Cells(r, 6).Value) >= 0 Then
                    outPass = CDbl(wsM.Cells(r, 6).Value)
                Else
                    outPass = GetAssessmentCaps * 0.4
                End If
                Exit Function
            End If
        Next r
    End If

    ' 2. Fallback: legacy Alias_Map!G:I (if present)
    Set wsAlias = ThisWorkbook.Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 7).End(xlUp).Row
    For r = 5 To lastR
        rowName = CleanText(CStr(wsAlias.Cells(r, 7).Value))
        If rowName = targetKey Then
            If IsNumeric(wsAlias.Cells(r, 8).Value) And Val(wsAlias.Cells(r, 8).Value) > 0 Then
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

' Clears every row from 4 down, however big the last import was
Public Sub ClearInbox(ByVal wsIn As Worksheet)
    Dim lastUsed As Long
    lastUsed = wsIn.UsedRange.Row + wsIn.UsedRange.Rows.Count
    If lastUsed < 4 Then lastUsed = 4
    wsIn.Rows("4:" & lastUsed).UnMerge
    wsIn.Rows("4:" & lastUsed).ClearContents
End Sub

' A lecture column: only present/absent entries, and not a field Alias_Map files as something else
Public Function IsMusterColumn(ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal lastR As Long, _
                               ByVal colIdx As Long, ByVal minEntries As Long) As Boolean
    Dim catName As String
    If Not IsAttendanceDataColumn(ws, hdrRow, lastR, colIdx, minEntries) Then Exit Function
    catName = CategoryNameOf(CStr(ws.Cells(hdrRow, colIdx).Value))
    If catName <> "" Then
        If CategoryBehaviour(catName) <> "Attendance" Then Exit Function
    End If
    IsMusterColumn = True
End Function

' Manual route (Alt+F8) for rows typed or pasted into Inbox
Public Sub OrganizeInboxData()
    If Not RequireAdmin() Then Exit Sub

    Dim wsIn As Worksheet, inLastR As Long, inLastC As Long, c As Long
    Dim addNew As Long, lectureCols As Long, maxChkR As Long, report As String
    Set wsIn = ThisWorkbook.Worksheets(SH_INBOX)
    inLastR = wsIn.Cells(wsIn.Rows.Count, 1).End(xlUp).Row
    inLastC = wsIn.Cells(4, wsIn.Columns.Count).End(xlToLeft).Column
    If inLastR < 5 Or inLastC < 1 Then
        MsgBox "No data found in Inbox (headers in Row 4, data from Row 5).", vbInformation
        Exit Sub
    End If

    ' Guard: an attendance file pasted here would add every date as a subject
    LoadAttendanceWords
    maxChkR = Application.WorksheetFunction.Min(inLastR, 40)
    For c = 1 To inLastC
        If IsMusterColumn(wsIn, 4, maxChkR, c, 3) Then lectureCols = lectureCols + 1
    Next c
    If lectureCols >= 5 Then
        If MsgBox("This looks like an attendance file (" & lectureCols & " columns of present/absent marks)." & vbCrLf & vbCrLf & _
                  "Attendance files should go through the Import button." & vbCrLf & vbCrLf & _
                  "Load it as a student list anyway?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, "Attendance file?") <> vbYes Then Exit Sub
    End If

    addNew = MsgBox("If a student in Inbox is NOT yet in Student_DB:" & vbCrLf & _
                    "YES = Add as new student" & vbCrLf & _
                    "NO = Send to Review_Queue", vbYesNo + vbQuestion, "Handle New Students")
    If Not BackupNow("before_import") Then Exit Sub

    Application.ScreenUpdating = False
    report = OrganizeInbox(addNew)
    SortStudentDB
    SyncMarksFromAliasMap False
    Application.ScreenUpdating = True
    MsgBox "Done: " & report & vbCrLf & vbCrLf & _
           "IMPORTANT: open the Marks sheet and check Max / Passing Marks. New items get placeholder values.", vbInformation
End Sub

' Merges the Inbox rows into Student_DB and says what happened
Public Function OrganizeInbox(ByVal autoAdd As Long) As String
    Dim wsIn As Worksheet, wsDB As Worksheet, wsRev As Worksheet
    Dim inLastR As Long, inLastC As Long, c As Long, r As Long
    Dim mapCols() As Long, canonNames() As String
    Dim divInCol As Long, rollInCol As Long, nameInCol As Long, idInCol As Long
    Dim dbIDCol As Long, dbDivCol As Long, dbRollCol As Long, dbUpdCol As Long
    Dim dbLastR As Long, dbR As Long, matchedRow As Long, newRow As Long
    Dim divVal As String, rollVal As String, nameVal As String, idVal As String
    Dim revNextR As Long, updatedRows As Long, addedRows As Long, queuedRows As Long
    Dim idClash As Boolean, oldID As String, payload As String

    Set wsIn = ThisWorkbook.Worksheets(SH_INBOX)
    Set wsDB = ThisWorkbook.Worksheets(SH_DB)
    Set wsRev = ThisWorkbook.Worksheets(SH_REVIEW)

    inLastR = wsIn.Cells(wsIn.Rows.Count, 1).End(xlUp).Row
    inLastC = wsIn.Cells(4, wsIn.Columns.Count).End(xlToLeft).Column

    If inLastR < 5 Or inLastC < 1 Then
        OrganizeInbox = "no student rows found"
        Exit Function
    End If

    ReDim mapCols(1 To inLastC)
    ReDim canonNames(1 To inLastC)

    Dim known() As Boolean, c2 As Long, dictName As String, taken As Boolean, rawHdr As String
    ReDim known(1 To inLastC)
    For c = 1 To inLastC
        canonNames(c) = ResolveCanonicalHeader(CStr(wsIn.Cells(4, c).Value), known(c))
    Next c
    ' spellings Alias_Map does not know may be listed in Detection_Dict > ID_Columns
    For c = 1 To inLastC
        rawHdr = CStr(wsIn.Cells(4, c).Value)
        If Not known(c) And Trim$(rawHdr) <> "" And CleanText(rawHdr) <> "batch" Then
            dictName = DictColumnName(rawHdr)
            If dictName <> "" And Not DBHasHeader(canonNames(c)) Then
                taken = False
                For c2 = 1 To inLastC
                    If canonNames(c2) = dictName Then taken = True
                Next c2
                If Not taken Then canonNames(c) = dictName
            End If
        End If
    Next c
    For c = 1 To inLastC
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


    ' index saved students once, so each imported row is found instantly
    Dim idIdx As Object, drIdx As Object, findKey As String
    Set idIdx = CreateObject("Scripting.Dictionary")
    Set drIdx = CreateObject("Scripting.Dictionary")
    dbLastR = GetDBLastRow(wsDB)
    For dbR = 5 To dbLastR
        IndexStudent wsDB, dbR, dbIDCol, dbDivCol, dbRollCol, idIdx, drIdx
    Next dbR

    For r = 5 To inLastR
        If divInCol > 0 Then divVal = UCase$(Trim$(CStr(wsIn.Cells(r, divInCol).Value))) Else divVal = ""
        If rollInCol > 0 Then rollVal = Trim$(CStr(wsIn.Cells(r, rollInCol).Value)) Else rollVal = ""
        If nameInCol > 0 Then nameVal = Trim$(CStr(wsIn.Cells(r, nameInCol).Value)) Else nameVal = ""
        If idInCol > 0 Then idVal = Trim$(CStr(wsIn.Cells(r, idInCol).Value)) Else idVal = ""

        If divVal = "" And rollVal = "" And nameVal = "" And idVal = "" Then GoTo NextRow

        matchedRow = 0
        idClash = False

        If dbIDCol > 0 And idVal <> "" Then
            findKey = NormalizeKey(idVal)
            If idIdx.Exists(findKey) Then
                dbR = idIdx(findKey)
                If NormalizeKey(CStr(wsDB.Cells(dbR, dbIDCol).Value)) = findKey Then matchedRow = dbR
            End If
        End If
        If matchedRow = 0 And dbDivCol > 0 And dbRollCol > 0 And divVal <> "" And rollVal <> "" Then
            findKey = divVal & "|" & rollVal
            If drIdx.Exists(findKey) Then
                dbR = drIdx(findKey)
                oldID = ""
                If dbIDCol > 0 Then oldID = Trim$(CStr(wsDB.Cells(dbR, dbIDCol).Value))
                ' a different real ID on the same Div+Roll is another student: review it
                If idVal = "" Or oldID = "" Or oldID = divVal & "-" & Format$(Val(rollVal), "000") Then
                    matchedRow = dbR
                    If idVal <> "" And dbIDCol > 0 Then wsDB.Cells(dbR, dbIDCol).Value = idVal
                Else
                    idClash = True
                End If
            End If
        End If

        If matchedRow > 0 Then
            For c = 1 To inLastC
                ' blank cells in the import never erase saved data
                If Trim$(CStr(wsIn.Cells(r, c).Value)) <> "" Then
                    If Not IsCoreColumn(canonNames(c)) Or Len(Trim$(CStr(wsDB.Cells(matchedRow, mapCols(c)).Value))) = 0 Then
                        wsDB.Cells(matchedRow, mapCols(c)).Value = wsIn.Cells(r, c).Value
                    End If
                End If
            Next c
            wsDB.Cells(matchedRow, dbUpdCol).Value = Format$(Date, "YYYY-MM-DD")
            IndexStudent wsDB, matchedRow, dbIDCol, dbDivCol, dbRollCol, idIdx, drIdx
            updatedRows = updatedRows + 1
        ElseIf autoAdd = vbYes And Not idClash Then
            dbLastR = dbLastR + 1
            newRow = dbLastR
            For c = 1 To inLastC
                wsDB.Cells(newRow, mapCols(c)).Value = wsIn.Cells(r, c).Value
            Next c
            If dbIDCol > 0 Then
                If Trim$(CStr(wsDB.Cells(newRow, dbIDCol).Value)) = "" And divVal <> "" And rollVal <> "" Then
                    wsDB.Cells(newRow, dbIDCol).Value = divVal & "-" & Format$(Val(rollVal), "000")
                End If
            End If
            wsDB.Cells(newRow, dbUpdCol).Value = Format$(Date, "YYYY-MM-DD")
            IndexStudent wsDB, newRow, dbIDCol, dbDivCol, dbRollCol, idIdx, drIdx
            addedRows = addedRows + 1
        Else
            wsRev.Cells(revNextR, 1).Value = "Q-" & Format$(revNextR - 4, "000")
            wsRev.Cells(revNextR, 2).Value = Format$(Now, "YYYY-MM-DD HH:NN")
            wsRev.Cells(revNextR, 3).Value = divVal
            wsRev.Cells(revNextR, 4).Value = rollVal
            wsRev.Cells(revNextR, 5).Value = nameVal
            wsRev.Cells(revNextR, 6).Value = IIf(idClash, "Same Div+Roll but different Student_ID", "No matching Div+Roll or Student_ID")
            payload = ""
            For c = 1 To inLastC
                payload = payload & canonNames(c) & "=" & CStr(wsIn.Cells(r, c).Value) & "; "
            Next c
            wsRev.Cells(revNextR, 7).Value = payload
            wsRev.Cells(revNextR, 8).Value = "Pending"
            revNextR = revNextR + 1
            queuedRows = queuedRows + 1
        End If
NextRow:
    Next r

    OrganizeInbox = updatedRows & " updated, " & addedRows & " added, " & queuedRows & " sent to Review_Queue"
End Function

Private Sub IndexStudent(ByVal wsDB As Worksheet, ByVal dbR As Long, ByVal idCol As Long, _
                         ByVal divCol As Long, ByVal rollCol As Long, _
                         ByVal idIdx As Object, ByVal drIdx As Object)
    Dim k As String
    If idCol > 0 Then
        k = NormalizeKey(CStr(wsDB.Cells(dbR, idCol).Value))
        If k <> "" Then
            If Not idIdx.Exists(k) Then idIdx.Add k, dbR
        End If
    End If
    If divCol > 0 And rollCol > 0 Then
        k = UCase$(Trim$(CStr(wsDB.Cells(dbR, divCol).Value))) & "|" & Trim$(CStr(wsDB.Cells(dbR, rollCol).Value))
        If k <> "|" Then
            If Not drIdx.Exists(k) Then drIdx.Add k, dbR
        End If
    End If
End Sub

Public Sub SortStudentDB()
    Dim wsDB As Worksheet
    Dim lastR As Long, lastC As Long
    Dim divCol As Long, rollCol As Long

    Set wsDB = ThisWorkbook.Worksheets(SH_DB)
    lastR = GetDBLastRow(wsDB)
    lastC = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column
    If lastR < 6 Then Exit Sub

    divCol = FindDBCol(wsDB, "Division")
    rollCol = FindDBCol(wsDB, "Roll_No")
    If divCol = 0 Or rollCol = 0 Then Exit Sub

    With wsDB.Sort
        .SortFields.Clear
        .SortFields.Add Key:=wsDB.Range(wsDB.Cells(5, divCol), wsDB.Cells(lastR, divCol)), Order:=xlAscending
        .SortFields.Add Key:=wsDB.Range(wsDB.Cells(5, rollCol), wsDB.Cells(lastR, rollCol)), Order:=xlAscending
        .SetRange wsDB.Range(wsDB.Cells(4, 1), wsDB.Cells(lastR, lastC))
        .Header = xlYes
        .Apply
    End With
End Sub

' =============================================================================
' SAFE PHOTO PASTE HELPER (Fixes Error #1004 on merged ranges & clipboard lag)
' =============================================================================
Private Sub DisplayStudentPhoto(ByVal wsM As Worksheet, ByVal wsDB As Worksheet, _
                                ByVal foundRow As Long, ByVal idCol As Long, _
                                ByVal divCol As Long, ByVal rollCol As Long, _
                                ByVal photoCol As Long)
    Dim startName As String
    startName = ActiveSheet.Name
    PasteStudentPhoto wsM, wsDB, foundRow, idCol, divCol, rollCol, photoCol
    ' showing and hiding Photo_Store can move the screen to a neighbouring sheet
    On Error Resume Next
    If ActiveSheet.Name <> startName Then ThisWorkbook.Sheets(startName).Activate
    On Error GoTo 0
End Sub

Private Sub PasteStudentPhoto(ByVal wsM As Worksheet, ByVal wsDB As Worksheet, _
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
    Set wsStore = ThisWorkbook.Worksheets(SH_PHOTOS)
    On Error GoTo 0

    If wsStore Is Nothing Then
        wsM.Range("A9").Value = "No Photo"
        Exit Sub
    End If

    If idCol > 0 Then tryKeys(1) = NormalizeKey(CStr(wsDB.Cells(foundRow, idCol).Value))
    If divCol > 0 And rollCol > 0 Then
        tryKeys(2) = NormalizeKey(CStr(wsDB.Cells(foundRow, divCol).Value) & CStr(wsDB.Cells(foundRow, rollCol).Value))
        tryKeys(3) = NormalizeKey(CStr(wsDB.Cells(foundRow, divCol).Value) & Format$(Val(wsDB.Cells(foundRow, rollCol).Value), "00"))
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
    Dim compHdr() As String, compNote() As String, compCol() As Long
    Dim compScore() As Double, compMax() As Double, compPass() As Double
    Dim masterScore As Double, masterMax As Double, pctVal As Double, cgpaVal As Double
    Dim anySubSet As Boolean
    Dim colHdr As String, colCat As String

    Set wsM = ThisWorkbook.Worksheets(SH_MASTER)
    Set wsDB = ThisWorkbook.Worksheets(SH_DB)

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

    Dim isAdmin As Boolean, hits() As Long, nHits As Long, isHit As Boolean, enteredDOB As String
    Dim keepB As Variant, keepD As Variant, keepF As Variant, keepH As Variant
    isAdmin = IsAdminRole()

    If Not isAdmin And qID = "" And (qDiv = "" Or qRoll = "") Then
        MsgBox "Viewer mode requires your Student ID or Division + Roll No (Name / DOB search is disabled).", vbExclamation
        Exit Sub
    End If

    If qID <> "" Then
        ' exact Student ID first, then the Division+Roll shorthand
        If idCol > 0 Then
            For r = 5 To lastR
                If NormalizeKey(CStr(wsDB.Cells(r, idCol).Value)) = NormalizeKey(qID) Then foundRow = r: Exit For
            Next r
        End If
        If foundRow = 0 And divCol > 0 And rollCol > 0 Then
            For r = 5 To lastR
                If NormalizeKey(CStr(wsDB.Cells(r, divCol).Value) & CStr(wsDB.Cells(r, rollCol).Value)) = NormalizeKey(qID) Then foundRow = r: Exit For
                If NormalizeKey(CStr(wsDB.Cells(r, divCol).Value) & Format$(Val(wsDB.Cells(r, rollCol).Value), "00")) = NormalizeKey(qID) Then foundRow = r: Exit For
            Next r
        End If
    ElseIf qDiv <> "" And qRoll <> "" And divCol > 0 And rollCol > 0 Then
        For r = 5 To lastR
            If UCase$(Trim$(CStr(wsDB.Cells(r, divCol).Value))) = qDiv And _
               Trim$(CStr(wsDB.Cells(r, rollCol).Value)) = qRoll Then foundRow = r: Exit For
        Next r
    ElseIf qText <> "" Then
        For r = 5 To lastR
            isHit = False
            If nameCol > 0 Then
                If InStr(CleanText(CStr(wsDB.Cells(r, nameCol).Value)), qText) > 0 Then isHit = True
            End If
            If dobCol > 0 Then
                If CleanText(CStr(wsDB.Cells(r, dobCol).Value)) = qText Then isHit = True
            End If
            If isHit Then
                nHits = nHits + 1
                ReDim Preserve hits(1 To nHits)
                hits(nHits) = r
            End If
        Next r
        If nHits = 1 Then foundRow = hits(1)
        If nHits > 1 Then
            foundRow = PickMatch(hits, nHits)
            If foundRow = 0 Then Exit Sub
        End If
    End If

    If foundRow = 0 Then
        ' never leave the previous student's profile on screen
        keepB = wsM.Range("B5").Value: keepD = wsM.Range("D5").Value
        keepF = wsM.Range("F5").Value: keepH = wsM.Range("H5").Value
        Call ClearSearchBox
        Application.EnableEvents = False
        wsM.Range("B5").Value = keepB: wsM.Range("D5").Value = keepD
        wsM.Range("F5").Value = keepF: wsM.Range("H5").Value = keepH
        Application.EnableEvents = True
        MsgBox "No matching student found.", vbExclamation
        Exit Sub
    End If

    If Not isAdmin Then
        Dim realDob As Variant
        realDob = ""
        If dobCol > 0 Then realDob = wsDB.Cells(foundRow, dobCol).Value
        If Trim$(CStr(realDob)) = "" Then
            MsgBox "This profile has no Date of Birth on record, so it cannot be opened in Viewer mode. Please ask your teacher.", vbExclamation, "Student Verification"
            Call ClearSearchBox
            Exit Sub
        End If
        enteredDOB = InputBox("Verify your Date of Birth (YYYY-MM-DD or DD-MM-YYYY) to view this profile:", "Student Verification")
        If Not DobMatches(realDob, enteredDOB) Then
            MsgBox "Verification failed. You can only view your own profile.", vbCritical, "Student Verification"
            Call ClearSearchBox
            Exit Sub
        End If
    End If

    Application.EnableEvents = False
    On Error GoTo CleanExit
    Application.ScreenUpdating = False
    wsM.Unprotect
    Call LoadCache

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
    wsM.Rows("19:" & prevLastR).RowHeight = 20
    wsM.Range("E19:H" & prevLastR).Interior.ColorIndex = xlNone
    wsM.Range("E19:H" & prevLastR).Font.Bold = False
    wsM.Range("E19:H" & prevLastR).Font.Color = RGB(15, 23, 42)
    wsM.Range("E19:H" & prevLastR).IndentLevel = 0
    ' undo category headings from the previous profile
    wsM.Range("A19:D" & prevLastR).Font.Bold = False
    wsM.Range("A19:D" & prevLastR).Font.Color = RGB(28, 25, 23)
    If prevLastR > 26 Then wsM.Range("A27:D" & prevLastR).Borders.LineStyle = xlNone

    Dim exName() As String, exGroup() As String, exVal() As Variant, exCount As Long
    Dim i As Long, j As Long, seenGroup As Boolean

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
        colCat = CategoryAt(c)
        If Trim$(CStr(wsDB.Cells(foundRow, c).Value)) = "" And colCat <> "Marks" Then GoTo NextCol

        Select Case colCat
            Case "Core", "Attendance"
                ' Core is shown in Section 3; Attendance is shown in Section 7
            Case "Extra", "Academic"
                exCount = exCount + 1
                ReDim Preserve exName(1 To exCount)
                ReDim Preserve exGroup(1 To exCount)
                ReDim Preserve exVal(1 To exCount)
                exName(exCount) = colHdr
                exGroup(exCount) = CustomGroupName(colHdr)
                exVal(exCount) = wsDB.Cells(foundRow, c).Value
            Case "Marks"
                If IsScore(wsDB.Cells(foundRow, c).Value) Or ColumnConducted(c, foundRow) Then
                    maxMark = GetAssessmentCaps(colHdr, passMark)
                    compCount = compCount + 1
                    ReDim Preserve compHdr(1 To compCount)
                    ReDim Preserve compScore(1 To compCount)
                    ReDim Preserve compMax(1 To compCount)
                    ReDim Preserve compPass(1 To compCount)
                    ReDim Preserve compNote(1 To compCount)
                    ReDim Preserve compCol(1 To compCount)
                    compHdr(compCount) = colHdr
                    compCol(compCount) = c
                    compMax(compCount) = maxMark
                    compPass(compCount) = passMark
                    compNote(compCount) = ""
                    If IsScore(wsDB.Cells(foundRow, c).Value) Then
                        compScore(compCount) = CDbl(wsDB.Cells(foundRow, c).Value)
                    Else
                        ' absent / not entered while classmates have marks: counts as zero
                        compScore(compCount) = 0
                        compNote(compCount) = UCase$(Trim$(CStr(wsDB.Cells(foundRow, c).Value)))
                        If compNote(compCount) = "" Then compNote(compCount) = "AB"
                    End If
                    masterScore = masterScore + compScore(compCount)
                    masterMax = masterMax + maxMark
                End If
        End Select
NextCol:
    Next c

    ' ordinary fields first, then one headed block for each category you created
    For i = 1 To exCount
        If exGroup(i) = "" Then
            WriteExtraRow wsM, extraR, exName(i), exVal(i), False
            extraR = extraR + 1
        End If
    Next i
    For i = 1 To exCount
        If exGroup(i) <> "" Then
            seenGroup = False
            For j = 1 To i - 1
                If LCase$(exGroup(j)) = LCase$(exGroup(i)) Then seenGroup = True
            Next j
            If Not seenGroup Then
                WriteExtraRow wsM, extraR, UCase$(exGroup(i)), "", True
                extraR = extraR + 1
                For j = i To exCount
                    If LCase$(exGroup(j)) = LCase$(exGroup(i)) Then
                        WriteExtraRow wsM, extraR, exName(j), exVal(j), False
                        extraR = extraR + 1
                    End If
                Next j
            End If
        End If
    Next i

    ' Safely unmerge overlapping merges in E17:J120 before clearing (avoids Error 1004)
    Dim esCell As Range
    For Each esCell In wsM.Range("E17:J17")
        If esCell.MergeCells Then esCell.MergeArea.UnMerge
    Next esCell
    For Each esCell In wsM.Range("E19:J" & Application.WorksheetFunction.Max(120, prevLastR))
        If esCell.MergeCells Then esCell.MergeArea.UnMerge
    Next esCell
    wsM.Range("E19:J" & Application.WorksheetFunction.Max(120, prevLastR)).Clear
    ' Subtle white visual separator between Extra Fields (D) and Exam Summary (E)
    With wsM.Range("D17:D40").Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = RGB(255, 255, 255)
    End With
    wsM.Range("E17:J17").Merge
    wsM.Range("E17").Value = "EXAM SUMMARY"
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
        Dim grpOrder() As String, grpCount As Long, grpSeen As Boolean, sIdx2 As Long
        Dim gKey As String, gLabel As String, gIdx As Long
        Dim gStartR As Long, gEndR As Long, gScore As Double, gMax As Double, gPass As Double, gBonus As Double
        Dim rawPrefix As String, resTxt As String, resBg As Long, resFg As Long, resItalic As Boolean, resBold As Boolean, resSize As Single
        Dim clsMax As Double, clsMin As Double, hasClsStats As Boolean

        grpCount = 0
        For cIdx = 1 To compCount
            rawPrefix = SubjectOf(compHdr(cIdx))
            grpSeen = False
            For sIdx2 = 1 To grpCount
                If LCase$(grpOrder(sIdx2)) = LCase$(rawPrefix) Then grpSeen = True: Exit For
            Next sIdx2
            If Not grpSeen Then
                grpCount = grpCount + 1
                ReDim Preserve grpOrder(1 To grpCount)
                grpOrder(grpCount) = rawPrefix
            End If
        Next cIdx

        For gIdx = 1 To grpCount
            gLabel = grpOrder(gIdx)
            gKey = LCase$(gLabel)
            gStartR = outMRow
            gScore = 0
            gMax = 0
            gPass = 0
            gBonus = 0

            For cIdx = 1 To compCount
                If LCase$(SubjectOf(compHdr(cIdx))) = gKey Then
                    wsM.Cells(outMRow, 6).Value = Replace(compHdr(cIdx), "_", " ")
                    wsM.Cells(outMRow, 6).HorizontalAlignment = xlLeft
                    wsM.Cells(outMRow, 6).VerticalAlignment = xlCenter
                    wsM.Cells(outMRow, 6).IndentLevel = 1
                    wsM.Cells(outMRow, 6).Font.Color = RGB(17, 24, 39)
                    wsM.Cells(outMRow, 6).Font.Size = 9.5

                    If compNote(cIdx) <> "" Then
                        wsM.Cells(outMRow, 7).Value = compNote(cIdx)
                    Else
                        wsM.Cells(outMRow, 7).Value = compScore(cIdx)
                    End If
                    wsM.Cells(outMRow, 7).NumberFormat = "#,##0.0"
                    wsM.Cells(outMRow, 7).HorizontalAlignment = xlCenter
                    wsM.Cells(outMRow, 7).VerticalAlignment = xlCenter
                    wsM.Cells(outMRow, 7).Font.Color = RGB(17, 24, 39)
                    wsM.Cells(outMRow, 7).Font.Size = 9.5

                    ' Exact same 5-tier color badge system on each individual Exam / Test row
                    Dim cMin As Double, cMax As Double, hasCStats As Boolean
                    Dim cBg As Long, cFg As Long, cPass As Double
                    cPass = IIf(compPass(cIdx) > 0, compPass(cIdx), compMax(cIdx) * 0.4)
                    hasCStats = ColumnStats(compCol(cIdx), cMin, cMax)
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
            If AttendanceMarks(gLabel, foundRow, attBonusScore, attBonusMax, attPassPct, attPctVal) Then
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
                gBonus = attBonusScore
                masterScore = masterScore + attBonusScore
                masterMax = masterMax + attBonusMax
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
                hasClsStats = SubjectStats(gKey, clsMin, clsMax)

                ' Determine smart color-coded Result badge (includes Pass/Fail + exceptional case!)
                ' Exact 5 Result badges matching Attendance palette
                resBold = True: resItalic = False: resSize = 9.5
                If gScore < gPass Then
                    If hasClsStats And clsMax > clsMin And Abs((gScore - gBonus) - clsMin) < 0.01 Then
                        resTxt = "Fail (Critical)"
                        resBg = RGB(192, 0, 0)      ' Custom Crimson Red
                        resFg = RGB(0, 0, 0)        ' Black text
                    Else
                        resTxt = "Fail"
                        resBg = RGB(255, 80, 80)    ' Custom Fail Red
                        resFg = RGB(192, 0, 0)      ' Custom Dark Red text
                    End If
                Else
                    If hasClsStats And clsMax > clsMin And Abs((gScore - gBonus) - clsMax) < 0.01 Then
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

    ' Academic Summary KPIs: Master Total, Total Percentage, and CGPA (divisor and scale on Settings)
    wsM.Range("F9").Value = "Total Marks"
    wsM.Range("F11").Value = "Percentage"
    wsM.Range("F13").Value = "CGPA (out of " & CgpaMax() & ")"
    If masterMax > 0 Then
        pctVal = masterScore / masterMax
        cgpaVal = CgpaFromFraction(pctVal)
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
    FitExtraRows wsM
    Application.ScreenUpdating = True
    Call DisplayStudentPhoto(wsM, wsDB, foundRow, idCol, divCol, rollCol, photoCol)

CleanExit:
    If Err.Number <> 0 Then
        MsgBox "Error #" & Err.Number & ": " & Err.Description, vbExclamation, "Lookup Debug"
    End If
    Application.ScreenUpdating = True
    Call ProtectMasterForUI
    Application.EnableEvents = True
End Sub

' AutoFit ignores merged cells, so long values get their row height from their length
Private Sub FitExtraRows(ByVal wsM As Worksheet)
    Dim r As Long, textLines As Long, need As Double
    For r = 19 To wsM.Cells(wsM.Rows.Count, 1).End(xlUp).Row
        textLines = (Len(CStr(wsM.Cells(r, 3).Value)) + 29) \ 30
        need = textLines * 13 + 3
        If need > 94 Then need = 94
        If textLines > 1 And need > wsM.Rows(r).RowHeight Then wsM.Rows(r).RowHeight = need
    Next r
End Sub

' One label/value line of the extra-fields list (columns A:D)
Private Sub WriteExtraRow(ByVal wsM As Worksheet, ByVal rowNum As Long, ByVal label As String, _
                          ByVal v As Variant, ByVal isHeading As Boolean)
    If Not wsM.Cells(rowNum, 1).MergeCells Then
        wsM.Range("A" & rowNum & ":B" & rowNum).Merge
        wsM.Range("C" & rowNum & ":D" & rowNum).Merge
        If rowNum > 26 Then wsM.Range("A" & rowNum & ":D" & rowNum).Borders.Color = RGB(203, 213, 225)
        wsM.Range("A" & rowNum & ":D" & rowNum).WrapText = True
        wsM.Range("A" & rowNum & ":D" & rowNum).VerticalAlignment = xlCenter
    End If
    wsM.Cells(rowNum, 1).Value = label
    wsM.Cells(rowNum, 3).Value = v
    If isHeading Then
        wsM.Cells(rowNum, 1).Font.Bold = True
        wsM.Cells(rowNum, 1).Font.Color = RGB(120, 88, 34)
    End If
    wsM.Rows(rowNum).AutoFit
End Sub

' =============================================================================
' CLEAR SEARCH, EXTRA-SECURE MASTER RESET & BUTTON BUILDER
' =============================================================================
Public Sub ClearSearchBox()
    Dim wsM As Worksheet, prevLastR As Long, maxR As Long
    Dim mCell As Range
    Set wsM = ThisWorkbook.Worksheets(SH_MASTER)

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
    wsM.Rows("19:" & prevLastR).RowHeight = 20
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

    Set wsAuth = ThisWorkbook.Worksheets(SH_AUTH)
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

    If Not BackupNow("before_reset") Then Exit Sub
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Worksheets("Class_Insights").Visible = xlSheetVisible
    ThisWorkbook.Worksheets("Class_Insights").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set wsDB = ThisWorkbook.Worksheets(SH_DB)
    lastR = GetDBLastRow(wsDB)
    lastCol = wsDB.Cells(4, wsDB.Columns.Count).End(xlToLeft).Column
    If lastR >= 5 Then
        wsDB.Rows("5:" & lastR).ClearContents
        If lastCol > 7 Then wsDB.Range(wsDB.Cells(5, 8), wsDB.Cells(lastR, lastCol)).NumberFormat = "General"
    End If
    If lastCol > 7 Then wsDB.Range(wsDB.Cells(4, 8), wsDB.Cells(4, lastCol)).Clear

    Set wsIn = ThisWorkbook.Worksheets(SH_INBOX)
    ClearInbox wsIn

    Set wsRev = ThisWorkbook.Worksheets(SH_REVIEW)
    lastR = wsRev.Cells(wsRev.Rows.Count, 1).End(xlUp).Row
    If lastR >= 5 Then wsRev.Rows("5:" & lastR).ClearContents

    ' Also clear dedicated 'Marks' sheet tree (A5:G) & per-subject toggle rows (keeps headers, buttons & slab rules)
    Dim wsMarks As Worksheet, mLastR As Long, mr As Long
    On Error Resume Next
    Set wsMarks = ThisWorkbook.Worksheets("Marks")
    On Error GoTo 0
    If Not wsMarks Is Nothing Then
        mLastR = Application.WorksheetFunction.Max(5, wsMarks.Cells(wsMarks.Rows.Count, 3).End(xlUp).Row)
        If mLastR >= 5 Then
            wsMarks.Range("A5:G" & mLastR).Clear
        End If
        ' Clear per-subject Attendance toggle rows in I5:L (stops before Slab Rule banner so slabs stay intact)
        For mr = 5 To PanelLastRow(wsMarks)
            If InStr(LCase$(CStr(wsMarks.Cells(mr, 9).Value)), "attendance %") > 0 Or _
               InStr(LCase$(CStr(wsMarks.Cells(mr, 9).Value)), "min attendance") > 0 Then
                Exit For
            End If
            wsMarks.Range("I" & mr & ":L" & mr).Clear
        Next mr
    End If

    On Error Resume Next
    Set wsStore = ThisWorkbook.Worksheets(SH_PHOTOS)
    On Error GoTo 0
    If Not wsStore Is Nothing Then
        wsStore.Visible = xlSheetVisible
        For i = wsStore.Shapes.Count To 1 Step -1
            wsStore.Shapes(i).Delete
        Next i
        wsStore.Visible = xlSheetVeryHidden
    End If

    ' Clean Alias_Map: keep ONLY Core, Academic, and Marks (never deletes G:I rows!)
    Set wsAlias = ThisWorkbook.Worksheets(SH_ALIAS)
    aLastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row
    For r = aLastR To 5 Step -1
        catTxt = CategoryBehaviour(CStr(wsAlias.Cells(r, 2).Value))
        If catTxt <> "Core" And catTxt <> "Academic" And catTxt <> "Marks" Then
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
            If CategoryBehaviour(CStr(wsAlias.Cells(r, 2).Value)) = "Marks" And _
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

Public Function ExtractSubjectName(ByVal rawHdr As String) As String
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
    d = Val(v)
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
    wsM.Cells(hdrR, 12).Value = "SUBJECT-WISE ATTENDANCE"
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
    For c = 1 To lastC
        colHdr = Trim$(CStr(wsDB.Cells(4, c).Value))
        If colHdr = "" Then GoTo NextAttCol
        If Trim$(CStr(wsDB.Cells(foundRow, c).Value)) = "" Then GoTo NextAttCol
        If Not IsNumeric(wsDB.Cells(foundRow, c).Value) Then GoTo NextAttCol

        colCat = GetColumnCategory(colHdr, wsDB.Cells(foundRow, c).Value)
        colKey = LCase$(colHdr)
        If colCat = "Attendance" Or (colCat <> "Hidden" And colCat <> "Core" And IsAttendanceColumn(colKey)) Then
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

    ' 2. Add the Category dropdown to ALL rows & sync only Marks-type rows
    RegisterNewCategories
    RefreshCategoryList
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row
    For r = 5 To lastR
        Call AddCategoryDropdown(wsAlias.Cells(r, 2))
        colHdr = Trim$(CStr(wsAlias.Cells(r, 1).Value))
        If CategoryBehaviour(CStr(wsAlias.Cells(r, 2).Value)) = "Marks" Then
            Call EnsureExamSchemeRow(colHdr, 100)
        End If
    Next r

    MsgBox "Synced all " & (lastR - 4) & " fields!" & vbCrLf & _
           "Dropdowns: Core | Marks | Academic | Attendance | Extra, plus your own categories from Settings" & vbCrLf & _
           "Only rows set to Marks are added to G:J (set optional Subcategory in Col J!).", vbInformation
End Sub

Public Function DetectDataHeaderRow(ByVal ws As Worksheet, ByVal maxC As Long) As Long
    Dim r As Long, c As Long, score As Long
    Dim txt As String, isIdCol As Boolean
    If maxC > 200 Then maxC = 200
    For r = 1 To 30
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
    ExtractSubjectPrefixForSummary = SubjectOf(rawHdr)
End Function

' Computes live class Min and Max totals across Student_DB for a given subject prefix


' Computes live class Min and Max across Student_DB for one individual exam/test column


' Reads Marks!I:L toggle & slab table and computes Attendance Marks for one subject

