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
            If ws.Name = SH_PHOTOS Then
                ws.Visible = xlSheetVeryHidden
            Else
                ws.Visible = xlSheetVisible
            End If
        Next ws
    ElseIf roleName = "Teacher" Then
        For Each ws In ThisWorkbook.Worksheets
            Select Case ws.Name
                Case SH_MASTER, SH_DB, SH_INBOX, SH_REVIEW, SH_ALIAS, "Detection_Dict"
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

    ' Smart fallback if teacher hasn't categorized this header yet
    If IsAttendanceColumn(target) Then
        GetColumnCategory = "Attendance"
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
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long
    Dim target As String, cat As String

    cat = GetColumnCategory(colHdr, sampleVal)
    If cat <> "Marks" Then Exit Sub

    target = CleanText(colHdr)
    Set wsAlias = Worksheets(SH_ALIAS)
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 7).End(xlUp).Row
    If lastR < 4 Then lastR = 4

    For r = 5 To lastR
        If CleanText(CStr(wsAlias.Cells(r, 7).Value)) = target Then Exit Sub
    Next r

    ' Auto-add row in Alias_Map G:I highlighted soft yellow for teacher to set Max & Min/Pass caps
    r = lastR + 1
    wsAlias.Cells(r, 7).Value = Trim$(Replace(colHdr, "_", " "))
    wsAlias.Cells(r, 8).Value = 100
    wsAlias.Cells(r, 9).Value = 40
    wsAlias.Range("G" & r & ":I" & r).Interior.ColorIndex = xlNone
    wsAlias.Range("G" & r & ":I" & r).Borders.Color = RGB(203, 213, 225)
    wsAlias.Range("H" & r & ":I" & r).HorizontalAlignment = xlCenter
End Sub

Private Function GetAssessmentCaps(ByVal colHdr As String, ByRef outPass As Double) As Double
    Dim wsAlias As Worksheet
    Dim lastR As Long, r As Long
    Dim target As String, rowName As String

    target = CleanText(colHdr)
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
                outPass = 0
            End If
            Exit Function
        End If
    Next r

    GetAssessmentCaps = 100
    outPass = 0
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
        .SortFields.Add Key:=wsDB.Range(wsDB.Cells(5, divCol), wsDB.Cells(lastR, divCol)), Order:=xlAscending
        .SortFields.Add Key:=wsDB.Range(wsDB.Cells(5, rollCol), wsDB.Cells(lastR, rollCol)), Order:=xlAscending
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
            Dim enteredDOB As String, realDOB As String
            realDOB = Format$(wsDB.Cells(foundRow, dobCol).Value, "YYYY-MM-DD")
            enteredDOB = Trim$(InputBox("Verify your Date of Birth (YYYY-MM-DD) to view this profile:", "Student Verification"))
            If enteredDOB <> realDOB And NormalizeKey(enteredDOB) <> NormalizeKey(realDOB) Then
                Call ClearSearchBox
                MsgBox "Verification failed. You can only view your own profile.", vbCritical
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
    wsM.Range("A19:H" & prevLastR).ClearContents
    wsM.Range("E19:H" & prevLastR).Interior.ColorIndex = xlNone

    extraR = 19
    acadR = 19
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
                    If acadR > 26 Then
                        wsM.Range("E" & acadR & ":H" & acadR).Borders.Color = RGB(203, 213, 225)
                        wsM.Range("F" & acadR & ":G" & acadR).NumberFormat = "#,##0.0"
                        wsM.Range("H" & acadR).NumberFormat = "0.0%"
                    End If
                    maxMark = GetAssessmentCaps(colHdr, passMark)
                    wsM.Cells(acadR, 5).Value = colHdr
                    wsM.Cells(acadR, 6).Value = wsDB.Cells(foundRow, c).Value
                    wsM.Cells(acadR, 7).Value = maxMark
                    wsM.Cells(acadR, 8).Formula = "=IF(OR(F" & acadR & "="""",G" & acadR & "="""",G" & acadR & "=0),"""",F" & acadR & "/G" & acadR & ")"
                    If passMark > 0 And val(wsDB.Cells(foundRow, c).Value) < passMark Then
                        wsM.Range("E" & acadR & ":H" & acadR).Interior.Color = RGB(254, 226, 226)
                    End If
                    acadR = acadR + 1
                End If
        End Select
NextCol:
    Next c

    wsM.Range("F9").Value = "Total Marks"
    wsM.Range("F11").Value = "Total Percentage"
    If acadR > 19 Then
        wsM.Range("F10").Formula = "=IF(SUM(G19:G" & (acadR - 1) & ")=0,""-"",ROUND(SUM(F19:F" & (acadR - 1) & "),1)&"" / ""&ROUND(SUM(G19:G" & (acadR - 1) & "),1))"
        wsM.Range("F12").Formula = "=IF(SUM(G19:G" & (acadR - 1) & ")=0,""-"",SUM(F19:F" & (acadR - 1) & ")/SUM(G19:G" & (acadR - 1) & "))"
        wsM.Range("F12").NumberFormat = "0.0%"
        wsM.Range("F14").Formula = "=IF(COUNT(H19:H" & (acadR - 1) & ")=0,""-"",MAX(H19:H" & (acadR - 1) & "))"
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
    Dim wsM As Worksheet, prevLastR As Long
    Set wsM = Worksheets(SH_MASTER)

    Application.EnableEvents = False
    On Error Resume Next
    wsM.Unprotect
    On Error GoTo 0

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
    wsM.Range("A19:H" & prevLastR).ClearContents
    wsM.Range("E19:H" & prevLastR).Interior.ColorIndex = xlNone
    wsM.Range("J19:N60").UnMerge
    wsM.Range("J19:N60").ClearContents
    wsM.Range("J19:N60").Interior.ColorIndex = xlNone

    On Error Resume Next
    wsM.Shapes("StudentPhotoShape").Delete
    On Error GoTo 0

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
    If lastR >= 5 Then wsDB.Rows("5:" & lastR).ClearContents
    If lastCol > 7 Then wsDB.Range(wsDB.Cells(4, 8), wsDB.Cells(4, lastCol)).Clear

    Set wsIn = ThisWorkbook.Worksheets(SH_INBOX)
    wsIn.Range("A4:ZZ1000").UnMerge
    wsIn.Range("A4:ZZ1000").ClearContents

    Set wsRev = Worksheets(SH_REVIEW)
    lastR = wsRev.Cells(wsRev.Rows.Count, 1).End(xlUp).Row
    If lastR >= 5 Then wsRev.Rows("5:" & lastR).ClearContents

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
        cell.Interior.ColorIndex = xlNone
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
    Dim outR As Long, prevR As Long
    Dim numCount As Long, sumVal As Double, avgVal As Double

    prevR = Application.WorksheetFunction.Max(26, wsM.Cells(wsM.Rows.Count, 10).End(xlUp).Row)
    wsM.Range("J17:N" & prevR).UnMerge
    wsM.Range("J17:N" & prevR).UnMerge
    wsM.Range("J17:N" & prevR).ClearContents
    wsM.Range("J17:N" & prevR).Interior.ColorIndex = xlNone
    wsM.Range("J17:N" & prevR).Borders.LineStyle = xlNone

    wsM.Range("J17:N17").Merge
    wsM.Range("J17").Value = "7. SUBJECT-WISE ATTENDANCE [Theory & Practical]"
    wsM.Range("J17").Font.Bold = True
    wsM.Range("J17").Font.Color = RGB(255, 255, 255)
    wsM.Range("J17:N17").Interior.Color = RGB(27, 54, 93)
    wsM.Range("J17").HorizontalAlignment = xlLeft
    wsM.Range("J17").VerticalAlignment = xlCenter

    wsM.Range("J18:N18").Value = Array("Subject", "Theory %", "Practical %", "Overall %", "Status")
    wsM.Range("J18:N18").Font.Bold = True
    wsM.Range("J18:N18").Font.Color = RGB(255, 255, 255)
    wsM.Range("J18:N18").Interior.Color = RGB(51, 92, 129)
    wsM.Range("J18:N18").HorizontalAlignment = xlCenter
    wsM.Range("J18").HorizontalAlignment = xlLeft

    subjCount = 0
    For c = 1 To lastC
        colHdr = Trim$(CStr(wsDB.Cells(4, c).Value))
        If colHdr = "" Then GoTo NextAttCol
        If Trim$(CStr(wsDB.Cells(foundRow, c).Value)) = "" Then GoTo NextAttCol
        If Not IsNumeric(wsDB.Cells(foundRow, c).Value) Then GoTo NextAttCol

        colCat = GetColumnCategory(colHdr, wsDB.Cells(foundRow, c).Value)
        If colCat <> "Attendance" Then GoTo NextAttCol

        colKey = CleanText(ResolveCanonicalHeader(colHdr))
        kPad = " " & colKey & " "
        isPr = (InStr(kPad, " prac") > 0 Or InStr(kPad, " lab ") > 0 Or InStr(kPad, " pr ") > 0)
        subj = ExtractSubjectName(colHdr)

        idx = 0
        For i = 1 To subjCount
            If LCase$(subjects(i)) = LCase$(subj) Then idx = i: Exit For
        Next i

        If idx = 0 Then
            subjCount = subjCount + 1
            ReDim Preserve subjects(1 To subjCount)
            ReDim Preserve thVals(1 To subjCount)
            ReDim Preserve prVals(1 To subjCount)
            subjects(subjCount) = subj
            idx = subjCount
        End If

        If isPr Then
            prVals(idx) = CStr(NormalizePct(wsDB.Cells(foundRow, c).Value))
        Else
            thVals(idx) = CStr(NormalizePct(wsDB.Cells(foundRow, c).Value))
        End If
NextAttCol:
    Next c

    If subjCount = 0 Then
        wsM.Range("J19:N19").Merge
        wsM.Range("J19").Value = "No subject attendance columns imported yet."
        wsM.Range("J19").Font.Italic = True
        wsM.Range("J19").Font.Color = RGB(100, 116, 139)
        Exit Sub
    End If

    outR = 19
    For i = 1 To subjCount
        wsM.Cells(outR, 10).Value = subjects(i)
        numCount = 0
        sumVal = 0

        If thVals(i) <> "" Then
            wsM.Cells(outR, 11).Value = CDbl(thVals(i))
            wsM.Cells(outR, 11).NumberFormat = "0.0%"
            sumVal = sumVal + CDbl(thVals(i))
            numCount = numCount + 1
        Else
            wsM.Cells(outR, 11).Value = "-"
        End If

        If prVals(i) <> "" Then
            wsM.Cells(outR, 12).Value = CDbl(prVals(i))
            wsM.Cells(outR, 12).NumberFormat = "0.0%"
            sumVal = sumVal + CDbl(prVals(i))
            numCount = numCount + 1
        Else
            wsM.Cells(outR, 12).Value = "-"
        End If

        If numCount > 0 Then
            avgVal = sumVal / numCount
            wsM.Cells(outR, 13).Value = avgVal
            wsM.Cells(outR, 13).NumberFormat = "0.0%"
            Call ApplyAttendanceStatus(wsM.Cells(outR, 14), avgVal)
        End If

        wsM.Range("J" & outR & ":N" & outR).Borders.Color = RGB(203, 213, 225)
        wsM.Range("K" & outR & ":N" & outR).HorizontalAlignment = xlCenter
        outR = outR + 1
    Next i

    wsM.Cells(outR, 10).Value = "Overall Average"
    wsM.Cells(outR, 11).Formula = "=IFERROR(AVERAGE(K19:K" & (outR - 1) & "),""-"")"
    wsM.Cells(outR, 12).Formula = "=IFERROR(AVERAGE(L19:L" & (outR - 1) & "),""-"")"
    wsM.Cells(outR, 13).Formula = "=IFERROR(AVERAGE(M19:M" & (outR - 1) & "),""-"")"
    wsM.Cells(outR, 14).Formula = "=IF(ISNUMBER(M" & outR & "),IF(M" & outR & ">=0.95,""Excellent"",IF(M" & outR & ">=0.85,""Good"",IF(M" & outR & ">=0.75,""OK"",IF(M" & outR & ">=0.6,""Poor"",""Very Poor"")))),""-"")"
    wsM.Calculate
    If IsNumeric(wsM.Cells(outR, 13).Value) Then
        Call ApplyAttendanceStatus(wsM.Cells(outR, 14), CDbl(wsM.Cells(outR, 13).Value))
    End If

    wsM.Range("K" & outR & ":M" & outR).NumberFormat = "0.0%"
    wsM.Range("J" & outR & ":N" & outR).Font.Bold = True
    wsM.Range("J" & outR & ":N" & outR).Interior.Color = RGB(241, 245, 249)
    wsM.Range("J" & outR & ":N" & outR).Borders.Color = RGB(148, 163, 184)
    wsM.Range("K" & outR & ":N" & outR).HorizontalAlignment = xlCenter

    wsM.Columns("J").ColumnWidth = 18
    wsM.Columns("K:N").ColumnWidth = 12
End Sub


' =============================================================================
' ONE-CLICK SYNC: Adds dropdowns to ALL Alias_Map rows & syncs Marks to G:I
' =============================================================================
Public Sub SyncAllFieldsToAliasMap()
    Dim wsDB As Worksheet, wsAlias As Worksheet
    Dim lastC As Long, lastR As Long, c As Long, r As Long
    Dim colHdr As String, sampleVal As Variant

    Set wsDB = Worksheets(SH_DB)
    Set wsAlias = Worksheets(SH_ALIAS)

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
           "Only rows set to Marks are added to the Min/Max table (G:I).", vbInformation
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
