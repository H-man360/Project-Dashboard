Attribute VB_Name = "MarksManager"
Option Explicit

Private Const SH_MARKS As String = "Marks"
Private Const SH_ALIAS As String = "Alias_Map"

Private Const HDR_ROW As Long = 4
Private Const DATA_START As Long = 5

' =============================================================================
' PUBLIC ENTRY: Builds/refreshes the multi-level Marks structure sheet
' Columns:
'   A = Level (0=Subject, 1=Sub-assessment, 2=Nested Sub-assessment, etc.)
'   B = Group / Subject Name
'   C = Assessment / Subject Name (matches Student_DB Row 4 for graded items)
'   D = Has Sub-items? (YES/NO auto-maintained)
'   E = Max Marks (sub-assessment sum cannot exceed its group's Max Marks)
'   F = Passing Marks (must be between 0 and Max Marks)
' =============================================================================
Public Sub SetupMarksSheet()
    Dim wsM As Worksheet, created As Boolean
    Set wsM = GetOrCreateMarksSheet(created)
    wsM.Activate
    Application.ScreenUpdating = False

    wsM.Range("A1:G1").Merge
    wsM.Range("A1").Value = "MARKS CONFIGURATION  --  SUBJECT & ASSESSMENT STRUCTURE"
    With wsM.Range("A1:G1")
        .Interior.Color = RGB(17, 24, 39)
        .Font.Name = "Segoe UI"
        .Font.Size = 13
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
        .Borders(xlEdgeBottom).Color = RGB(180, 145, 75)
        .Borders(xlEdgeBottom).Weight = xlMedium
    End With
    wsM.Rows(1).RowHeight = 30

    wsM.Range("A2:G2").Merge
    wsM.Range("A2").Value = "Select any Subject or Sub-assessment row and click '+ Add Subcategory' to break it down further. Totals are validated automatically."
    With wsM.Range("A2:G2")
        .Interior.Color = RGB(248, 247, 243)
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .Font.Italic = True
        .Font.Color = RGB(71, 85, 105)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    wsM.Rows(2).RowHeight = 20
    wsM.Rows(3).RowHeight = 30

    wsM.Cells(HDR_ROW, 1).Value = "Level"
    wsM.Cells(HDR_ROW, 2).Value = "Direct Group"
    wsM.Cells(HDR_ROW, 3).Value = "Assessment / Subject Name"
    wsM.Cells(HDR_ROW, 4).Value = "Has Sub-items?"
    wsM.Cells(HDR_ROW, 5).Value = "Max Marks"
    wsM.Cells(HDR_ROW, 6).Value = "Passing Marks"
    wsM.Cells(HDR_ROW, 7).Value = "Status / Balance"
    With wsM.Range("A4:G4")
        .Interior.Color = RGB(30, 41, 59)
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Color = RGB(180, 145, 75)
    End With
    wsM.Rows(HDR_ROW).RowHeight = 24

    wsM.Columns(1).ColumnWidth = 9
    wsM.Columns(2).ColumnWidth = 20
    wsM.Columns(3).ColumnWidth = 30
    wsM.Columns(4).ColumnWidth = 14
    wsM.Columns(5).ColumnWidth = 13
    wsM.Columns(6).ColumnWidth = 15
    wsM.Columns(7).ColumnWidth = 24

    wsM.Tab.Color = RGB(180, 145, 75)
    wsM.Visible = xlSheetVisible
    ActiveWindow.DisplayGridlines = True
    ActiveWindow.DisplayHeadings = True

    Call BuildMarksButtons(wsM)
    Call SyncMarksFromAliasMap(False)
    Call BuildAttendanceMarksPanel(wsM)

    Application.ScreenUpdating = True
    MsgBox "Marks structure sheet is ready." & vbCrLf & _
           "- Select any row and click '+ Add Subcategory' to add nested assessments." & vbCrLf & _
           "- Sub-assessment marks are strictly capped by their group's Max Marks.", _
           vbInformation, "Marks Setup Complete"
End Sub

' =============================================================================
' BUTTON 1: Add a top-level Subject
' =============================================================================
Public Sub AddNewMarksSubject()
    Dim wsM As Worksheet, subjName As String, r As Long
    Dim prevEvents As Boolean
    Set wsM = ThisWorkbook.Worksheets(SH_MARKS)

    subjName = Trim$(InputBox("Enter top-level Subject Name (e.g., Maths, Physics, BEE):", "Add Subject (Level 0)"))
    If subjName = "" Then Exit Sub

    prevEvents = Application.EnableEvents
    On Error GoTo CleanExit
    Application.EnableEvents = False

    r = FindLastMarksRow(wsM) + 1
    wsM.Cells(r, 1).Value = 0
    wsM.Cells(r, 2).Value = subjName
    wsM.Cells(r, 3).Value = subjName
    wsM.Cells(r, 4).Value = "NO"
    wsM.Cells(r, 5).Value = 100
    wsM.Cells(r, 6).Value = 40

    Call StyleTreeRow(wsM, r, 0, False)
    Call RecalcTreeTotals(wsM)
    wsM.Cells(r, 3).Select

CleanExit:
    Application.EnableEvents = prevEvents
End Sub

' =============================================================================
' BUTTON 2: Add a sub-assessment to any selected Subject or Group row
' =============================================================================
Public Sub AddSubcategoryForSelected()
    Dim wsM As Worksheet
    Dim selR As Long, parentLvl As Long, parentName As String
    Dim childLvl As Long, insertR As Long, lastR As Long, r As Long
    Dim childName As String, childMax As Double, childPass As Double
    Dim parentMax As Double, usedMax As Double, remainMax As Double
    Dim parentHasKids As Boolean, suggestedName As String, suggestedPass As Long
    Dim maxTxt As String, passTxt As String, subIdx As Long
    Dim ans As VbMsgBoxResult, prevEvents As Boolean

    Set wsM = ThisWorkbook.Worksheets(SH_MARKS)
    selR = ActiveCell.Row
    If selR < DATA_START Or Trim$(CStr(wsM.Cells(selR, 3).Value)) = "" Then
        MsgBox "First click on a Subject or Sub-assessment row in Column C, then click '+ Add Subcategory'.", _
               vbExclamation, "Select a Row First"
        Exit Sub
    End If

    parentLvl = GetNodeLevel(wsM, selR)
    parentName = Trim$(CStr(wsM.Cells(selR, 3).Value))
    parentMax = val(wsM.Cells(selR, 5).Value)
    childLvl = parentLvl + 1

    ' Calculate already-allocated marks among direct sub-assessments
    lastR = FindLastMarksRow(wsM)
    insertR = selR + 1
    subIdx = 0
    usedMax = 0
    For r = selR + 1 To lastR
        If GetNodeLevel(wsM, r) <= parentLvl Then Exit For
        If GetNodeLevel(wsM, r) = childLvl Then
            subIdx = subIdx + 1
            usedMax = usedMax + val(wsM.Cells(r, 5).Value)
        End If
        insertR = r + 1
    Next r

    parentHasKids = (subIdx > 0)
    remainMax = parentMax - usedMax

    ' Strict room check: no room = no extra sub-assessment
    If parentMax <= 0 Then
        MsgBox "Sorry, we cannot create a new sub-assessment under '" & parentName & "'." & vbCrLf & vbCrLf & _
               "Its Max Marks limit is currently 0, so there is no room to allocate marks." & vbCrLf & _
               "Suggestion: Increase '" & parentName & "' Max Marks in Column E first, then try again.", _
               vbExclamation, "Max Marks Limit Required"
        Exit Sub
    End If
    If remainMax <= 0 Then
        MsgBox "Sorry, we cannot create a new category or sub-assessment under '" & parentName & "'." & vbCrLf & vbCrLf & _
               "All " & usedMax & " / " & parentMax & " marks are already allocated (0 room left)." & vbCrLf & _
               "Suggestion: Increase '" & parentName & "' Max Marks cap in Column E first, or reduce an existing sub-assessment's marks.", _
               vbCritical, "No Room Left -- Increase Cap"
        Exit Sub
    End If

    ' Step 1 of 3: Name (distinguish splitting a leaf's own marks vs filling remaining room)
    suggestedName = parentName & "_Part" & (subIdx + 1)
    Dim step1Hdr As String
    If Not parentHasKids Then
        step1Hdr = "Splitting '" & parentName & "' (" & parentMax & " marks) into parts (Level " & parentLvl & " -> " & childLvl & ")" & vbCrLf & _
                   "This divides '" & parentName & "' -- it does NOT add extra marks above its cap." & vbCrLf & _
                   "Available to split: " & remainMax & " / " & parentMax & " marks"
    Else
        step1Hdr = "Adding a sub-assessment inside: '" & parentName & "' (Level " & parentLvl & " -> " & childLvl & ")" & vbCrLf & _
                   "Marks Limit: " & parentMax & "  |  Already Used: " & usedMax & "  |  Room Left: " & remainMax
    End If
    childName = Trim$(InputBox( _
        step1Hdr & vbCrLf & vbCrLf & _
        "Type a custom name below, or press OK to keep the suggested name:", _
        "Step 1 of 3: Sub-assessment Name", suggestedName))
    If childName = "" Then Exit Sub

    ' Block duplicate names directly under the same group
    For r = selR + 1 To lastR
        If GetNodeLevel(wsM, r) <= parentLvl Then Exit For
        If GetNodeLevel(wsM, r) = childLvl Then
            If LCase$(Trim$(CStr(wsM.Cells(r, 3).Value))) = LCase$(childName) Then
                MsgBox "A sub-assessment named '" & childName & "' already exists inside '" & parentName & "'." & vbCrLf & _
                       "Please choose a different name.", vbExclamation, "Duplicate Name"
                Exit Sub
            End If
        End If
    Next r

    ' Step 2 of 3: Max Marks (blank default forces intentional marks split)
    maxTxt = Trim$(InputBox( _
        "How many MAX MARKS should '" & childName & "' carry?" & vbCrLf & _
        "Room left inside '" & parentName & "': " & remainMax & " marks (out of " & parentMax & ")" & vbCrLf & vbCrLf & _
        "Enter a number between 1 and " & remainMax & " (leave room if adding more parts):", _
        "Step 2 of 3: Max Marks", ""))
    If maxTxt = "" Then Exit Sub
    If Not IsNumeric(maxTxt) Then
        MsgBox "Please enter a valid number for Max Marks.", vbExclamation, "Invalid Marks"
        Exit Sub
    End If
    childMax = CDbl(maxTxt)
    If childMax <= 0 Then
        MsgBox "Max Marks must be greater than 0.", vbExclamation, "Invalid Marks"
        Exit Sub
    End If
    If childMax > remainMax Then
        MsgBox "Sorry, we cannot create '" & childName & "' with " & childMax & " marks." & vbCrLf & vbCrLf & _
               "Only " & remainMax & " marks of room remain under '" & parentName & "' (limit: " & parentMax & ")." & vbCrLf & _
               "Suggestion: Enter " & remainMax & " or less, or increase '" & parentName & "' Max Marks cap in Column E first.", _
               vbCritical, "No Room Left -- Increase Cap"
        Exit Sub
    End If

    ' Deep-chain check: verify EVERY ancestor up to Level 0 (subgroup -> sub-subgroup -> root)
    Dim ancR As Long, ancLvl As Long, ancMax As Double, ancLeafSum As Double, ancName As String
    ancR = selR
    Do While ancR >= DATA_START
        ancLvl = GetNodeLevel(wsM, ancR)
        ancMax = val(wsM.Cells(ancR, 5).Value)
        ancLeafSum = GetSubtreeLeafSum(wsM, ancR, 0)
        ' If selR is currently a leaf being converted into a group, its own value is replaced by children
        If ancR = selR And Not parentHasKids Then
            ancLeafSum = 0
        ElseIf Not parentHasKids Then
            ' Replacing selR (leaf with parentMax) with childMax: net change is 0 if childMax <= parentMax
            ancLeafSum = ancLeafSum - parentMax
        End If
        If ancLeafSum + childMax > ancMax Then
            ancName = Trim$(CStr(wsM.Cells(ancR, 3).Value))
            MsgBox "Sorry, we cannot add '" & childName & "' (" & childMax & " marks) -- operation stopped." & vbCrLf & vbCrLf & _
                   "This would push '" & ancName & "' (Level " & ancLvl & ") to " & (ancLeafSum + childMax) & " / " & ancMax & " marks (over limit)." & vbCrLf & _
                   "Suggestion: Increase '" & ancName & "' Max Marks cap in Column E first, or reduce an existing sub-assessment.", _
                   vbCritical, "Limit Exceeded -- Increase Cap"
            Exit Sub
        End If
        If ancLvl = 0 Then Exit Do
        ancR = FindDirectParentRow(wsM, ancR)
    Loop

    ' Step 3 of 3: Passing Marks (clearly labeled with suggested 40%)
    suggestedPass = Round(childMax * 0.4, 0)
    passTxt = Trim$(InputBox( _
        "What is the minimum PASSING MARKS for '" & childName & "'?" & vbCrLf & _
        "Allowed range: 0 to " & childMax & " (suggested 40% = " & suggestedPass & ")" & vbCrLf & vbCrLf & _
        "Type a number below, or press OK to use " & suggestedPass & ":", _
        "Step 3 of 3: Passing Marks", CStr(suggestedPass)))
    If passTxt = "" Then Exit Sub
    If Not IsNumeric(passTxt) Then
        MsgBox "Please enter a valid number for Passing Marks.", vbExclamation, "Invalid Marks"
        Exit Sub
    End If
    childPass = CDbl(passTxt)
    If childPass < 0 Then childPass = 0
    If childPass > childMax Then
        MsgBox "Passing Marks cannot exceed Max Marks (" & childMax & "). Adjusted to " & childMax & ".", _
               vbExclamation, "Capped to Max Marks"
        childPass = childMax
    End If

    prevEvents = Application.EnableEvents
    On Error GoTo CleanExit
    Application.EnableEvents = False

    wsM.Rows(insertR).Insert Shift:=xlDown
    wsM.Cells(insertR, 1).Value = childLvl
    wsM.Cells(insertR, 2).Value = parentName
    wsM.Cells(insertR, 3).Value = childName
    wsM.Cells(insertR, 4).Value = "NO"
    wsM.Cells(insertR, 5).Value = childMax
    wsM.Cells(insertR, 6).Value = childPass

    Call StyleTreeRow(wsM, insertR, childLvl, False)
    Call RecalcTreeTotals(wsM)
    wsM.Cells(insertR, 3).Select
    Application.EnableEvents = prevEvents

    ' Same missing-marks check for every level when total < parent cap
    Dim newTotal As Double, missing As Double
    newTotal = usedMax + childMax
    missing = parentMax - newTotal
    If missing > 0 Then
        MsgBox "Added '" & childName & "' (" & childMax & " marks) inside '" & parentName & "'." & vbCrLf & vbCrLf & _
               "MISSING MARKS: Total is now " & newTotal & " / " & parentMax & " (still missing " & missing & " marks)." & vbCrLf & _
               "Add another sub-assessment using the remaining " & missing & " marks, or adjust '" & parentName & "' Max Marks in Column E.", _
               vbExclamation, "Missing Marks (" & missing & " Left)"
    End If
    Exit Sub

CleanExit:
    Application.EnableEvents = prevEvents
End Sub

' =============================================================================
' BUTTON 3: Delete selected Subject/Assessment and any nested sub-assessments
' =============================================================================
Public Sub DeleteSelectedMarksRow()
    Dim wsM As Worksheet
    Dim selR As Long, selLvl As Long, nm As String
    Dim lastR As Long, endR As Long, r As Long, ans As VbMsgBoxResult

    Set wsM = ThisWorkbook.Worksheets(SH_MARKS)
    selR = ActiveCell.Row
    If selR < DATA_START Or Trim$(CStr(wsM.Cells(selR, 3).Value)) = "" Then Exit Sub

    selLvl = GetNodeLevel(wsM, selR)
    nm = Trim$(CStr(wsM.Cells(selR, 3).Value))
    lastR = FindLastMarksRow(wsM)

    endR = selR
    For r = selR + 1 To lastR
        If GetNodeLevel(wsM, r) <= selLvl Then Exit For
        endR = r
    Next r

    If endR > selR Then
        ans = MsgBox("Delete '" & nm & "' and all " & (endR - selR) & " nested sub-assessment row(s) beneath it?", _
                     vbYesNo + vbExclamation, "Delete Section")
    Else
        ans = MsgBox("Delete '" & nm & "'?", vbYesNo + vbQuestion, "Delete Row")
    End If
    If ans <> vbYes Then Exit Sub

    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents
    On Error GoTo CleanExit
    Application.EnableEvents = False

    wsM.Rows(selR & ":" & endR).Delete
    Call RecalcTreeTotals(wsM)

CleanExit:
    Application.EnableEvents = prevEvents
End Sub

' =============================================================================
' AUTO-VALIDATION HELPER (called by actions & Worksheet_Change event)
' Guarantees:
'   1. Passing Marks stay between 0 and Max Marks on every graded row.
'   2. Sub-assessment Max Marks never exceed their group's Max Marks.
'      (Violations are highlighted red if edited without Worksheet_Change.)
' =============================================================================
Public Function RecalcTreeTotals(ByVal wsM As Worksheet) As Long
    Dim lastR As Long, r As Long, k As Long, lvl As Long
    Dim sumMax As Double, sumPass As Double, childCnt As Long
    Dim pMax As Double, lMax As Double, lPass As Double
    Dim grpLabel As String
    Dim violations As Long

    lastR = FindLastMarksRow(wsM)
    violations = 0
    If lastR < DATA_START Then Exit Function

    ' Pass 1: Normalize any old text labels ("SUBJECT", "Sub") to numeric Levels
    For r = DATA_START To lastR
        If Trim$(CStr(wsM.Cells(r, 3).Value)) <> "" Then
            wsM.Cells(r, 1).Value = GetNodeLevel(wsM, r)
        End If
    Next r

    ' Pass 2: Validate totals, refresh cell colors, and sync Group / Subject (Col B)
    For r = DATA_START To lastR
        If Trim$(CStr(wsM.Cells(r, 3).Value)) <> "" Then
            lvl = GetNodeLevel(wsM, r)

            ' Ensure Level 0 Group / Subject is populated (remains user-customizable)
            If lvl = 0 And Trim$(CStr(wsM.Cells(r, 2).Value)) = "" Then
                wsM.Cells(r, 2).Value = Trim$(CStr(wsM.Cells(r, 3).Value))
            End If
            grpLabel = Trim$(CStr(wsM.Cells(r, 2).Value))

            sumMax = 0
            sumPass = 0
            childCnt = 0
            For k = r + 1 To lastR
                If GetNodeLevel(wsM, k) <= lvl Then Exit For
                If GetNodeLevel(wsM, k) = lvl + 1 Then
                    sumMax = sumMax + val(wsM.Cells(k, 5).Value)
                    sumPass = sumPass + val(wsM.Cells(k, 6).Value)
                    childCnt = childCnt + 1
                    ' Keep direct sub-assessments synced to their parent group label
                    If lvl = 0 And grpLabel <> "" Then
                        wsM.Cells(k, 2).Value = grpLabel
                    ElseIf Trim$(CStr(wsM.Cells(k, 2).Value)) = "" Then
                        wsM.Cells(k, 2).Value = Trim$(CStr(wsM.Cells(r, 3).Value))
                    End If
                End If
            Next k

            If childCnt > 0 Then
                wsM.Cells(r, 4).Value = "YES"
                pMax = val(wsM.Cells(r, 5).Value)
                ' Use the full deep-subtree leaf sum (never double-counts intermediate group headers!)
                sumMax = GetSubtreeLeafSum(wsM, r, 0)
                ' Always reset base styling first so fixed cells clear old red/amber!
                Call StyleTreeRow(wsM, r, lvl, True)
                If sumMax > pMax Then
                    ' Exceeds limit -> Red
                    violations = violations + 1
                    wsM.Range("E" & r & ":G" & r).Interior.Color = RGB(220, 38, 38)
                    wsM.Range("E" & r & ":G" & r).Font.Color = RGB(255, 255, 255)
                    wsM.Cells(r, 7).Value = "OVER by " & (sumMax - pMax) & " (" & sumMax & " / " & pMax & ")"
                ElseIf sumMax < pMax Then
                    ' Under-allocated (missing sub-marks) -> Amber
                    wsM.Range("E" & r & ":G" & r).Interior.Color = RGB(217, 119, 6)
                    wsM.Range("E" & r & ":G" & r).Font.Color = RGB(255, 255, 255)
                    wsM.Cells(r, 7).Value = "Missing " & (pMax - sumMax) & " (" & sumMax & " / " & pMax & ")"
                Else
                    ' Balanced exact match
                    wsM.Cells(r, 7).Value = "OK (" & sumMax & " / " & pMax & ")"
                    If lvl = 0 Then
                        wsM.Cells(r, 7).Font.Color = RGB(110, 231, 183)
                    Else
                        wsM.Cells(r, 7).Font.Color = RGB(21, 128, 61)
                    End If
                End If
            Else
                wsM.Cells(r, 4).Value = "NO"
                lMax = val(wsM.Cells(r, 5).Value)
                If lMax < 0 Then lMax = 0
                lPass = val(wsM.Cells(r, 6).Value)
                If lPass < 0 Then lPass = 0
                If lPass > lMax Then lPass = lMax
                wsM.Cells(r, 5).Value = lMax
                wsM.Cells(r, 6).Value = lPass
                Call StyleTreeRow(wsM, r, lvl, False)
                wsM.Cells(r, 7).Value = "Graded Item"
                wsM.Cells(r, 7).Font.Color = IIf(lvl = 0, RGB(203, 213, 225), RGB(100, 116, 139))
            End If
        End If
    Next r

    RecalcTreeTotals = violations
End Function

' =============================================================================
' REAL-TIME EDIT HANDLER (called by 3-line Worksheet_Change on 'Marks' sheet)
'   - Instant color refresh on edit (red/amber clears as soon as sum = Max)
'   - Auto-syncs custom Group / Subject edits down to sub-assessments
'   - Checks exact balance: warns if sum > Max, prompts if sum < Max
' =============================================================================
Public Sub OnMarksCellChanged(ByVal wsM As Worksheet, ByVal target As Range)
    Dim rng As Range, cell As Range, r As Long, grpR As Long
    Dim grpName As String, itemName As String, lvl As Long, k As Long, lastR As Long
    Dim pMax As Double, sumMax As Double, otherMax As Double, childCnt As Long
    Dim allowedMax As Double, prevEvents As Boolean, ansFix As VbMsgBoxResult

    ' Live handler for Attendance vs Marks toggles (Col J) and Max Att Marks (Col K)
    Dim attRng As Range, aCell As Range, aRow As Long, aSubj As String, aFlag As String, aMax As Double
    Set attRng = Intersect(target, wsM.Range("J5:K40"))
    If Not attRng Is Nothing Then
        prevEvents = Application.EnableEvents
        On Error GoTo CleanExit
        Application.EnableEvents = False
        For Each aCell In attRng.Cells
            aRow = aCell.Row
            aSubj = Trim$(CStr(wsM.Cells(aRow, 9).Value))
            If aSubj <> "" And InStr(LCase$(aSubj), "attendance %") = 0 And InStr(LCase$(aSubj), "min attendance") = 0 Then
                aFlag = UCase$(Trim$(CStr(wsM.Cells(aRow, 10).Value)))
                aMax = val(wsM.Cells(aRow, 11).Value)
                If aMax <= 0 Then
                    aMax = 5
                    wsM.Cells(aRow, 11).Value = aMax
                End If
                If aFlag = "YES" Then
                    wsM.Cells(aRow, 10).Font.Bold = True
                    wsM.Cells(aRow, 10).Font.Color = RGB(21, 128, 61)
                    wsM.Cells(aRow, 10).Interior.Color = RGB(220, 252, 231)
                    Call SyncSubjectAttendanceRow(wsM, aSubj, True, aMax)
                Else
                    wsM.Cells(aRow, 10).Font.Bold = True
                    wsM.Cells(aRow, 10).Font.Color = RGB(100, 116, 139)
                    wsM.Cells(aRow, 10).Interior.Color = IIf(aRow Mod 2 = 0, RGB(248, 247, 243), RGB(255, 255, 255))
                    Call SyncSubjectAttendanceRow(wsM, aSubj, False, 0)
                End If
            End If
        Next aCell
        Application.EnableEvents = prevEvents
        If Intersect(target, wsM.Range("B" & DATA_START & ":F" & wsM.Rows.Count)) Is Nothing Then Exit Sub
    End If

    Set rng = Intersect(target, wsM.Range("B" & DATA_START & ":F" & wsM.Rows.Count))
    If rng Is Nothing Then Exit Sub

    prevEvents = Application.EnableEvents
    On Error GoTo CleanExit
    Application.EnableEvents = False

    ' Pass 1: Block invalid / negative input and Passing > Max
    For Each cell In rng.Cells
        r = cell.Row
        If Trim$(CStr(wsM.Cells(r, 3).Value)) <> "" Then
            If cell.Column = 5 Or cell.Column = 6 Then
                If Not IsNumeric(cell.Value) Or Trim$(CStr(cell.Value)) = "" Then
                    cell.Value = 0
                ElseIf CDbl(cell.Value) < 0 Then
                    MsgBox "Marks cannot be negative. Reset to 0.", vbExclamation, "Invalid Marks"
                    cell.Value = 0
                End If
                If cell.Column = 6 Then
                    If val(wsM.Cells(r, 6).Value) > val(wsM.Cells(r, 5).Value) Then
                        MsgBox "Passing Marks cannot exceed Max Marks (" & val(wsM.Cells(r, 5).Value) & "). Adjusted to match Max Marks.", _
                               vbExclamation, "Passing Marks Capped"
                        wsM.Cells(r, 6).Value = val(wsM.Cells(r, 5).Value)
                    End If
                End If
            End If
        End If
    Next cell

    ' Pass 2: STRICT overflow ban on Col E edits (never allow sum > Max to persist!)
    If Not Intersect(rng, wsM.Range("E:E")) Is Nothing Then
        r = target.Cells(1, 1).Row
        If Trim$(CStr(wsM.Cells(r, 3).Value)) <> "" Then
            itemName = Trim$(CStr(wsM.Cells(r, 3).Value))
            lastR = FindLastMarksRow(wsM)

            ' Case A: User lowered a GROUP row's Max Marks below its existing sub-assessments sum
            lvl = GetNodeLevel(wsM, r)
            sumMax = 0
            childCnt = 0
            For k = r + 1 To lastR
                If GetNodeLevel(wsM, k) <= lvl Then Exit For
                If GetNodeLevel(wsM, k) = lvl + 1 Then
                    sumMax = sumMax + val(wsM.Cells(k, 5).Value)
                    childCnt = childCnt + 1
                End If
            Next k
            If childCnt > 0 And val(wsM.Cells(r, 5).Value) < sumMax Then
                MsgBox "BLOCKED: '" & itemName & "' Max Marks cannot be less than its sub-assessments total (" & sumMax & ")." & vbCrLf & vbCrLf & _
                       "Automatically restored to " & sumMax & ".", vbCritical, "Overflow Blocked"
                wsM.Cells(r, 5).Value = sumMax
            End If

            ' Case B: STRICT FULL-CHAIN ancestor check (every level up to Level 0!)
            Dim curVal As Double, ancR2 As Long, ancMax2 As Double, ancOtherLeaf As Double
            Dim tightestAllowed As Double, tightestName As String
            curVal = val(wsM.Cells(r, 5).Value)
            tightestAllowed = curVal
            tightestName = ""

            grpR = FindDirectParentRow(wsM, r)
            Do While grpR >= DATA_START
                ancMax2 = val(wsM.Cells(grpR, 5).Value)
                ancOtherLeaf = GetSubtreeLeafSum(wsM, grpR, r)
                allowedMax = ancMax2 - ancOtherLeaf
                If allowedMax < 0 Then allowedMax = 0
                If curVal > allowedMax And allowedMax < tightestAllowed Then
                    tightestAllowed = allowedMax
                    tightestName = Trim$(CStr(wsM.Cells(grpR, 3).Value))
                End If
                If GetNodeLevel(wsM, grpR) = 0 Then Exit Do
                grpR = FindDirectParentRow(wsM, grpR)
            Loop

            If tightestName <> "" Then
                MsgBox "Sorry, we cannot set '" & itemName & "' to " & curVal & " marks." & vbCrLf & vbCrLf & _
                       "Only " & tightestAllowed & " marks remain under '" & tightestName & "'." & vbCrLf & _
                       "Suggestion: Increase '" & tightestName & "' Max Marks cap in Column E first. Automatically capped to " & tightestAllowed & ".", _
                       vbCritical, "Limit Exceeded -- Increase Cap"
                wsM.Cells(r, 5).Value = tightestAllowed
                If val(wsM.Cells(r, 6).Value) > tightestAllowed Then wsM.Cells(r, 6).Value = tightestAllowed
            End If
        End If
    End If

    ' Pass 3: Refresh ALL colors & Col G Status immediately (balanced rows restore original color!)
    Call RecalcTreeTotals(wsM)

    ' Pass 4: If under-allocated (sum < Max), offer Yes/No to keep or snap to exact sum
    If Not Intersect(rng, wsM.Range("E:F")) Is Nothing Then
        r = target.Cells(1, 1).Row
        If Trim$(CStr(wsM.Cells(r, 3).Value)) <> "" Then
            grpR = FindOwningGroupRow(wsM, r)
            If grpR >= DATA_START Then
                lvl = GetNodeLevel(wsM, grpR)
                grpName = Trim$(CStr(wsM.Cells(grpR, 3).Value))
                pMax = val(wsM.Cells(grpR, 5).Value)
                sumMax = 0
                childCnt = 0
                lastR = FindLastMarksRow(wsM)
                For k = grpR + 1 To lastR
                    If GetNodeLevel(wsM, k) <= lvl Then Exit For
                    If GetNodeLevel(wsM, k) = lvl + 1 Then
                        sumMax = sumMax + val(wsM.Cells(k, 5).Value)
                        childCnt = childCnt + 1
                    End If
                Next k

                If childCnt > 0 And sumMax < pMax Then
                    ansFix = MsgBox("Sub-assessments for '" & grpName & "' total " & sumMax & _
                                    " out of " & pMax & " (missing " & (pMax - sumMax) & " marks)." & vbCrLf & vbCrLf & _
                                    "Click YES to keep " & pMax & " (add the remaining " & (pMax - sumMax) & " marks later)." & vbCrLf & _
                                    "Click NO to adjust '" & grpName & "' Max Marks down to " & sumMax & ".", _
                                    vbYesNo + vbExclamation, "Marks Total Mismatch")
                    If ansFix = vbNo Then
                        wsM.Cells(grpR, 5).Value = sumMax
                        If val(wsM.Cells(grpR, 6).Value) > sumMax Then wsM.Cells(grpR, 6).Value = sumMax
                        Call RecalcTreeTotals(wsM)
                    End If
                End If
            End If
        End If
    End If

CleanExit:
    Application.EnableEvents = prevEvents
End Sub

Private Function FindDirectParentRow(ByVal wsM As Worksheet, ByVal targetR As Long) As Long
    Dim r As Long, lvl As Long
    lvl = GetNodeLevel(wsM, targetR)
    If lvl = 0 Then
        FindDirectParentRow = 0
        Exit Function
    End If
    For r = targetR - 1 To DATA_START Step -1
        If GetNodeLevel(wsM, r) = lvl - 1 Then
            FindDirectParentRow = r
            Exit Function
        End If
    Next r
    FindDirectParentRow = 0
End Function

' Computes the exact sum of ALL graded LEAF rows (Has Sub-items = NO) inside grpR's subtree.
' Never double-counts intermediate group headers. Optionally excludes one row (excludeR) and its subtree.
Private Function GetSubtreeLeafSum(ByVal wsM As Worksheet, ByVal grpR As Long, ByVal excludeR As Long) As Double
    Dim lastR As Long, grpLvl As Long, r As Long, rLvl As Long
    Dim nxtR As Long, hasChild As Boolean, total As Double
    Dim skipUntilLvl As Long, skipping As Boolean

    lastR = FindLastMarksRow(wsM)
    grpLvl = GetNodeLevel(wsM, grpR)
    total = 0
    skipping = False
    skipUntilLvl = -1

    For r = grpR + 1 To lastR
        rLvl = GetNodeLevel(wsM, r)
        If rLvl <= grpLvl Then Exit For

        If skipping Then
            If rLvl <= skipUntilLvl Then
                skipping = False
            Else
                GoTo NextLeafRow
            End If
        End If

        If excludeR > 0 And r = excludeR Then
            skipping = True
            skipUntilLvl = rLvl
            GoTo NextLeafRow
        End If

        ' Check if row r has any child directly beneath it
        hasChild = False
        If r < lastR Then
            nxtR = r + 1
            If GetNodeLevel(wsM, nxtR) > rLvl Then hasChild = True
        End If

        If Not hasChild Then
            total = total + val(wsM.Cells(r, 5).Value)
        End If
NextLeafRow:
    Next r

    GetSubtreeLeafSum = total
End Function

Private Function FindOwningGroupRow(ByVal wsM As Worksheet, ByVal targetR As Long) As Long
    Dim r As Long, lvl As Long, k As Long, lastR As Long
    Dim hasKids As Boolean

    lvl = GetNodeLevel(wsM, targetR)
    lastR = FindLastMarksRow(wsM)

    ' If targetR itself has sub-assessments, validate targetR
    hasKids = False
    For k = targetR + 1 To lastR
        If GetNodeLevel(wsM, k) <= lvl Then Exit For
        If GetNodeLevel(wsM, k) = lvl + 1 Then
            hasKids = True
            Exit For
        End If
    Next k
    If hasKids Then
        FindOwningGroupRow = targetR
        Exit Function
    End If

    ' Otherwise walk upward to find its direct group row
    If lvl = 0 Then
        FindOwningGroupRow = 0
        Exit Function
    End If
    For r = targetR - 1 To DATA_START Step -1
        If GetNodeLevel(wsM, r) = lvl - 1 Then
            FindOwningGroupRow = r
            Exit Function
        End If
    Next r
    FindOwningGroupRow = 0
End Function

' =============================================================================
' BUTTON 4: Smart Prefix Sync from Alias_Map (auto-groups Level 0 + Level 1)
' =============================================================================
Public Sub SyncMarksFromAliasMap(Optional ByVal showPopup As Boolean = True)
    Dim wsM As Worksheet, wsA As Worksheet
    Dim lastA As Long, lastM As Long, r As Long, mr As Long
    Dim hdr As String, cat As String, exists As Boolean, added As Long
    Dim subjPrefix As String, subjKey As String
    Dim allHdrs() As String, allPrefixes() As String, hdrCount As Long
    Dim prefixCounts As Object, i As Long
    Dim parentRow As Long, insertR As Long, oldHdr As String

    Dim prevEvents As Boolean
    prevEvents = Application.EnableEvents
    On Error GoTo CleanExit
    Application.EnableEvents = False

    Set wsM = ThisWorkbook.Worksheets(SH_MARKS)
    Set wsA = ThisWorkbook.Worksheets(SH_ALIAS)
    Set prefixCounts = CreateObject("Scripting.Dictionary")

    lastA = wsA.Cells(wsA.Rows.Count, 1).End(xlUp).Row
    hdrCount = 0
    For r = 5 To lastA
        hdr = Trim$(CStr(wsA.Cells(r, 1).Value))
        cat = UCase$(Trim$(CStr(wsA.Cells(r, 2).Value)))
        If hdr <> "" And (cat = "MARKS" Or cat = "EXAM" Or cat = "SCORE") Then
            subjPrefix = ExtractSubjectPrefix(hdr)
            subjKey = LCase$(subjPrefix)
            hdrCount = hdrCount + 1
            ReDim Preserve allHdrs(1 To hdrCount)
            ReDim Preserve allPrefixes(1 To hdrCount)
            allHdrs(hdrCount) = hdr
            allPrefixes(hdrCount) = subjPrefix
            If prefixCounts.exists(subjKey) Then
                prefixCounts(subjKey) = prefixCounts(subjKey) + 1
            Else
                prefixCounts.Add subjKey, 1
            End If
        End If
    Next r

    added = 0
    For i = 1 To hdrCount
        hdr = allHdrs(i)
        subjPrefix = allPrefixes(i)
        subjKey = LCase$(subjPrefix)

        exists = False
        lastM = FindLastMarksRow(wsM)
        For mr = DATA_START To lastM
            If NormalizeHeaderKey(CStr(wsM.Cells(mr, 3).Value)) = NormalizeHeaderKey(hdr) Then
                exists = True
                Exit For
            End If
        Next mr
        If exists Then GoTo NextHdr

        parentRow = 0
        insertR = lastM + 1
        For mr = DATA_START To lastM
            If GetNodeLevel(wsM, mr) = 0 And LCase$(Trim$(CStr(wsM.Cells(mr, 3).Value))) = subjKey Then
                parentRow = mr
                Exit For
            End If
            If GetNodeLevel(wsM, mr) = 0 And LCase$(ExtractSubjectPrefix(CStr(wsM.Cells(mr, 3).Value))) = subjKey Then
                parentRow = mr
                Exit For
            End If
        Next mr

        If parentRow > 0 Then
            ' Find bottom of this group's rows
            insertR = parentRow + 1
            For mr = parentRow + 1 To lastM
                If GetNodeLevel(wsM, mr) <= 0 Then Exit For
                insertR = mr + 1
            Next mr

            oldHdr = Trim$(CStr(wsM.Cells(parentRow, 3).Value))
            If UCase$(Trim$(CStr(wsM.Cells(parentRow, 4).Value))) <> "YES" Then
                If NormalizeHeaderKey(oldHdr) <> NormalizeHeaderKey(subjPrefix) Then
                    wsM.Rows(parentRow + 1).Insert Shift:=xlDown
                    wsM.Cells(parentRow + 1, 1).Value = 1
                    wsM.Cells(parentRow + 1, 2).Value = subjPrefix
                    wsM.Cells(parentRow + 1, 3).Value = oldHdr
                    wsM.Cells(parentRow + 1, 4).Value = "NO"
                    wsM.Cells(parentRow + 1, 5).Value = wsM.Cells(parentRow, 5).Value
                    wsM.Cells(parentRow + 1, 6).Value = wsM.Cells(parentRow, 6).Value
                    wsM.Cells(parentRow, 3).Value = subjPrefix
                    insertR = insertR + 1
                End If
            End If

            wsM.Rows(insertR).Insert Shift:=xlDown
            wsM.Cells(insertR, 1).Value = 1
            wsM.Cells(insertR, 2).Value = subjPrefix
            wsM.Cells(insertR, 3).Value = hdr
            wsM.Cells(insertR, 4).Value = "NO"
            wsM.Cells(insertR, 5).Value = 30
            wsM.Cells(insertR, 6).Value = 12
            added = added + 1
        ElseIf prefixCounts(subjKey) >= 2 Then
            mr = lastM + 1
            wsM.Cells(mr, 1).Value = 0
            wsM.Cells(mr, 2).Value = subjPrefix
            wsM.Cells(mr, 3).Value = subjPrefix
            wsM.Cells(mr, 4).Value = "YES"
            wsM.Cells(mr, 5).Value = 0
            wsM.Cells(mr, 6).Value = 0

            mr = mr + 1
            wsM.Cells(mr, 1).Value = 1
            wsM.Cells(mr, 2).Value = subjPrefix
            wsM.Cells(mr, 3).Value = hdr
            wsM.Cells(mr, 4).Value = "NO"
            wsM.Cells(mr, 5).Value = 30
            wsM.Cells(mr, 6).Value = 12
            added = added + 1
        Else
            mr = lastM + 1
            wsM.Cells(mr, 1).Value = 0
            wsM.Cells(mr, 2).Value = subjPrefix
            wsM.Cells(mr, 3).Value = hdr
            wsM.Cells(mr, 4).Value = "NO"
            wsM.Cells(mr, 5).Value = 100
            wsM.Cells(mr, 6).Value = 40
            added = added + 1
        End If
NextHdr:
    Next i

    ' Auto-initialize any newly created group row whose Max Marks is 0 to its sub-assessments sum
    Dim gR As Long, cR As Long, sMax As Double, sPass As Double, cCnt As Long
    lastM = FindLastMarksRow(wsM)
    For gR = DATA_START To lastM
        If GetNodeLevel(wsM, gR) = 0 And val(wsM.Cells(gR, 5).Value) = 0 Then
            sMax = 0
            sPass = 0
            cCnt = 0
            For cR = gR + 1 To lastM
                If GetNodeLevel(wsM, cR) <= 0 Then Exit For
                If GetNodeLevel(wsM, cR) = 1 Then
                    sMax = sMax + val(wsM.Cells(cR, 5).Value)
                    sPass = sPass + val(wsM.Cells(cR, 6).Value)
                    cCnt = cCnt + 1
                End If
            Next cR
            If cCnt > 0 Then
                wsM.Cells(gR, 5).Value = sMax
                wsM.Cells(gR, 6).Value = sPass
            End If
        End If
    Next gR

    Call RecalcTreeTotals(wsM)
    Application.EnableEvents = prevEvents
    If showPopup Then
        MsgBox "Smart Sync complete! Auto-organized " & added & " new Marks header(s).", vbInformation, "Smart Sync Complete"
    End If
    Exit Sub

CleanExit:
    Application.EnableEvents = prevEvents
End Sub

' =============================================================================
' HELPERS
' =============================================================================
Private Function GetNodeLevel(ByVal wsM As Worksheet, ByVal r As Long) As Long
    Dim v As Variant
    v = wsM.Cells(r, 1).Value
    If IsNumeric(v) Then
        GetNodeLevel = CLng(v)
        If GetNodeLevel < 0 Then GetNodeLevel = 0
    ElseIf UCase$(Trim$(CStr(v))) = "SUBJECT" Then
        GetNodeLevel = 0
    Else
        GetNodeLevel = 1
    End If
End Function

Private Function GetOrCreateMarksSheet(ByRef wasCreated As Boolean) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SH_MARKS)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(SH_ALIAS))
        ws.Name = SH_MARKS
        wasCreated = True
    Else
        wasCreated = False
    End If
    Set GetOrCreateMarksSheet = ws
End Function

Private Function FindLastMarksRow(ByVal wsM As Worksheet) As Long
    Dim r As Long
    r = wsM.Cells(wsM.Rows.Count, 3).End(xlUp).Row
    If r < HDR_ROW Then r = HDR_ROW
    FindLastMarksRow = r
End Function

Private Sub StyleTreeRow(ByVal wsM As Worksheet, ByVal r As Long, ByVal lvl As Long, ByVal hasKids As Boolean)
    Dim bg As Long, fg As Long, isBold As Boolean
    If lvl = 0 Then
        bg = RGB(30, 41, 59)       ' Deep Slate
        fg = RGB(255, 255, 255)
        isBold = True
    ElseIf hasKids Then
        bg = RGB(226, 232, 240)    ' Soft Slate for intermediate group rows
        fg = RGB(17, 24, 39)
        isBold = True
    Else
        bg = RGB(248, 247, 243)    ' Warm Alabaster for graded assessment rows
        fg = RGB(30, 41, 59)
        isBold = False
    End If

    With wsM.Range("A" & r & ":G" & r)
        .Interior.Color = bg
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Bold = isBold
        .Font.Color = fg
        .VerticalAlignment = xlCenter
        .Borders.Color = IIf(lvl = 0, RGB(180, 145, 75), RGB(220, 217, 210))
    End With
    wsM.Cells(r, 1).HorizontalAlignment = xlCenter
    wsM.Cells(r, 2).HorizontalAlignment = xlLeft
    wsM.Cells(r, 3).HorizontalAlignment = xlLeft
    wsM.Cells(r, 3).IndentLevel = Application.Min(lvl, 12)
    wsM.Cells(r, 4).HorizontalAlignment = xlCenter
    wsM.Cells(r, 5).HorizontalAlignment = xlCenter
    wsM.Cells(r, 6).HorizontalAlignment = xlCenter
    wsM.Cells(r, 7).HorizontalAlignment = xlCenter
    wsM.Rows(r).RowHeight = IIf(lvl = 0, 22, 20)
End Sub

Private Function ExtractSubjectPrefix(ByVal rawHdr As String) As String
    Dim h As String, pos As Long, firstWord As String, restPart As String
    Dim kws As Variant, k As Variant

    h = Trim$(rawHdr)
    pos = InStr(h, "_")
    If pos = 0 Then pos = InStr(h, "-")
    If pos > 1 Then
        ExtractSubjectPrefix = Application.WorksheetFunction.Proper(Trim$(Left$(h, pos - 1)))
        Exit Function
    End If

    pos = InStr(h, " ")
    If pos > 1 Then
        firstWord = Trim$(Left$(h, pos - 1))
        restPart = LCase$(Trim$(Mid$(h, pos + 1)))
        ' Wired to Detection_Dict (Marks_Keywords -> Exam_Prefix), with safe fallback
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
                ExtractSubjectPrefix = Application.WorksheetFunction.Proper(firstWord)
                Exit Function
            End If
        Next k
    End If

    ExtractSubjectPrefix = Trim$(Replace(h, "_", " "))
End Function

Private Function NormalizeHeaderKey(ByVal txt As String) As String
    Dim t As String
    t = LCase$(Trim$(txt))
    t = Replace(t, "_", "")
    t = Replace(t, "-", "")
    t = Replace(t, " ", "")
    NormalizeHeaderKey = t
End Function

Private Sub BuildMarksButtons(ByVal wsM As Worksheet)
    Dim shp As Shape
    For Each shp In wsM.Shapes
        If Left$(shp.Name, 9) = "MarksBtn_" Then shp.Delete
    Next shp

    Call MakeBtn(wsM, "MarksBtn_AddSubj", "+ Add Subject", "AddNewMarksSubject", _
                 4, wsM.Rows(3).Top + 4, 128, 22, RGB(17, 24, 39), RGB(180, 145, 75))
    Call MakeBtn(wsM, "MarksBtn_AddSub", "+ Add Subcategory", "AddSubcategoryForSelected", _
                 140, wsM.Rows(3).Top + 4, 142, 22, RGB(17, 94, 89), RGB(255, 255, 255))
    Call MakeBtn(wsM, "MarksBtn_Del", "Delete Section", "DeleteSelectedMarksRow", _
                 290, wsM.Rows(3).Top + 4, 128, 22, RGB(153, 27, 27), RGB(255, 255, 255))
    Call MakeBtn(wsM, "MarksBtn_Sync", "Sync Alias_Map", "SyncMarksFromAliasMap", _
                 426, wsM.Rows(3).Top + 4, 144, 22, RGB(51, 65, 85), RGB(255, 255, 255))
End Sub

Private Sub MakeBtn(ByVal ws As Worksheet, ByVal btnName As String, ByVal captionTxt As String, _
                    ByVal macroName As String, ByVal lf As Double, ByVal tp As Double, _
                    ByVal wd As Double, ByVal ht As Double, ByVal bgClr As Long, ByVal fgClr As Long)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, lf, tp, wd, ht)
    shp.Name = btnName
    shp.OnAction = macroName
    shp.Fill.ForeColor.RGB = bgClr
    shp.Line.ForeColor.RGB = RGB(180, 145, 75)
    shp.Line.Weight = 1
    With shp.TextFrame2
        .TextRange.Text = captionTxt
        .TextRange.Font.Name = "Segoe UI"
        .TextRange.Font.Size = 8.8
        .TextRange.Font.Bold = msoTrue
        .TextRange.Font.Fill.ForeColor.RGB = fgClr
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
End Sub

' =============================================================================
' MANDATORY ATTENDANCE vs MARKS PANEL (Marks!I:L)
' Voluntary per subject (YES / NO dropdown), changeable anytime.
' Includes editable Attendance % -> Marks slab table right below.
' =============================================================================
Public Sub SetupAttendanceMarksTable()
    Dim wsM As Worksheet, wasCreated As Boolean
    Set wsM = GetOrCreateMarksSheet(wasCreated)
    Call BuildAttendanceMarksPanel(wsM)
    wsM.Activate
    wsM.Range("I4").Select
    MsgBox "Attendance vs Marks panel is ready beside the main Marks table (I:L)." & vbCrLf & _
           "Toggle Enabled? = YES/NO per subject anytime (default: NO).", vbInformation, "Attendance vs Marks"
End Sub

Private Sub BuildAttendanceMarksPanel(ByVal wsM As Worksheet)
    Dim lastTreeR As Long, r As Long, outR As Long
    Dim subjName As String, lvl As Long
    Dim existingToggle As Object, existingMax As Object, existingPass As Object
    Dim keyLow As String

    Set existingToggle = CreateObject("Scripting.Dictionary")
    Set existingMax = CreateObject("Scripting.Dictionary")
    Set existingPass = CreateObject("Scripting.Dictionary")

    ' Preserve user's existing YES/NO choices & max/pass values
    For r = 5 To 40
        subjName = Trim$(CStr(wsM.Cells(r, 9).Value))
        If subjName = "" Or InStr(LCase$(subjName), "min attendance") > 0 Or _
           InStr(LCase$(subjName), "attendance %") > 0 Then Exit For
        keyLow = LCase$(subjName)
        existingToggle(keyLow) = UCase$(Trim$(CStr(wsM.Cells(r, 10).Value)))
        existingMax(keyLow) = wsM.Cells(r, 11).Value
        existingPass(keyLow) = wsM.Cells(r, 12).Value
    Next r

    ' Save existing slab rows if already customized
    Dim slabStartOld As Long, hasCustomSlabs As Boolean
    Dim savedSlabs(1 To 5, 1 To 3) As Variant
    hasCustomSlabs = False
    slabStartOld = 0
    For r = 5 To 60
        If InStr(LCase$(CStr(wsM.Cells(r, 9).Value)), "min attendance") > 0 Then
            slabStartOld = r + 1
            Exit For
        End If
    Next r
    If slabStartOld > 0 Then
        Dim sIdx As Long
        For sIdx = 1 To 5
            If Trim$(CStr(wsM.Cells(slabStartOld + sIdx - 1, 9).Value)) <> "" Then
                savedSlabs(sIdx, 1) = wsM.Cells(slabStartOld + sIdx - 1, 9).Value
                savedSlabs(sIdx, 2) = wsM.Cells(slabStartOld + sIdx - 1, 10).Value
                savedSlabs(sIdx, 3) = wsM.Cells(slabStartOld + sIdx - 1, 11).Value
                hasCustomSlabs = True
            End If
        Next sIdx
    End If

    ' Narrow spacer in Col H + clean widths for I:L
    wsM.Columns(8).ColumnWidth = 3
    wsM.Columns(9).ColumnWidth = 19
    wsM.Columns(10).ColumnWidth = 12
    wsM.Columns(11).ColumnWidth = 15
    wsM.Columns(12).ColumnWidth = 13

    ' Clear old panel area cleanly (I1:L60)
    On Error Resume Next
    wsM.Range("I1:L60").UnMerge
    On Error GoTo 0
    wsM.Range("I1:L60").Clear

    ' Hero banner (I1:L1)
    With wsM.Range("I1:L1")
        .Merge
        .Value = "ATTENDANCE vs MARKS  (VOLUNTARY PER SUBJECT)"
        .Font.Name = "Segoe UI"
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(17, 24, 39)
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = RGB(180, 145, 75)
    End With

    ' Hint row (I2:L2)
    With wsM.Range("I2:L2")
        .Merge
        .Value = "Set Enabled? = YES/NO anytime per subject. Slabs below map % Attendance -> marks."
        .Font.Name = "Segoe UI"
        .Font.Size = 8.5
        .Font.Italic = True
        .Font.Color = RGB(100, 116, 139)
        .Interior.Color = RGB(248, 247, 243)
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With

    ' Section A Header: Per-subject toggle (Row 4)
    wsM.Cells(4, 9).Value = "Subject"
    wsM.Cells(4, 10).Value = "Enabled?"
    wsM.Cells(4, 11).Value = "Max Att Marks"
    wsM.Cells(4, 12).Value = "Pass % Req."
    With wsM.Range("I4:L4")
        .Font.Name = "Segoe UI"
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(30, 41, 59)
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(30, 41, 59)
    End With

    ' Populate one row per Level-0 Subject from main Marks tree (A:G)
    lastTreeR = FindLastMarksRow(wsM)
    outR = 5
    For r = 5 To lastTreeR
        lvl = GetNodeLevel(wsM, r)
        If lvl = 0 Then
            subjName = Trim$(CStr(wsM.Cells(r, 3).Value))
            If subjName <> "" Then
                keyLow = LCase$(subjName)
                wsM.Cells(outR, 9).Value = subjName
                wsM.Cells(outR, 9).Font.Bold = True
                wsM.Cells(outR, 9).HorizontalAlignment = xlLeft
                wsM.Cells(outR, 9).IndentLevel = 1

                If existingToggle.exists(keyLow) And (existingToggle(keyLow) = "YES" Or existingToggle(keyLow) = "NO") Then
                    wsM.Cells(outR, 10).Value = existingToggle(keyLow)
                Else
                    wsM.Cells(outR, 10).Value = "NO"
                End If
                If existingMax.exists(keyLow) And IsNumeric(existingMax(keyLow)) And val(existingMax(keyLow)) > 0 Then
                    wsM.Cells(outR, 11).Value = CDbl(existingMax(keyLow))
                Else
                    wsM.Cells(outR, 11).Value = 5
                End If
                If existingPass.exists(keyLow) And IsNumeric(existingPass(keyLow)) And val(existingPass(keyLow)) >= 0 Then
                    wsM.Cells(outR, 12).Value = CDbl(existingPass(keyLow))
                Else
                    wsM.Cells(outR, 12).Value = 75
                End If

                wsM.Range("J" & outR & ":L" & outR).HorizontalAlignment = xlCenter
                With wsM.Cells(outR, 10).Validation
                    .Delete
                    .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                         Operator:=xlBetween, Formula1:="YES,NO"
                End With
                With wsM.Range("I" & outR & ":L" & outR)
                    .Font.Name = "Segoe UI"
                    .Font.Size = 9.5
                    .VerticalAlignment = xlCenter
                    .Interior.Color = IIf(outR Mod 2 = 0, RGB(248, 247, 243), RGB(255, 255, 255))
                    .Borders.LineStyle = xlContinuous
                    .Borders.Weight = xlThin
                    .Borders.Color = RGB(214, 209, 196)
                End With
                wsM.Cells(outR, 10).Font.Bold = True
                If wsM.Cells(outR, 10).Value = "YES" Then
                    wsM.Cells(outR, 10).Font.Color = RGB(21, 128, 61)
                    wsM.Cells(outR, 10).Interior.Color = RGB(220, 252, 231)
                Else
                    wsM.Cells(outR, 10).Font.Color = RGB(100, 116, 139)
                End If
                outR = outR + 1
            End If
        End If
    Next r

    If outR = 5 Then
        wsM.Range("I5:L5").Merge
        wsM.Cells(5, 9).Value = "Add subjects in Marks tree (or click Sync Alias_Map) first."
        wsM.Cells(5, 9).Font.Italic = True
        wsM.Cells(5, 9).Font.Color = RGB(100, 116, 139)
        wsM.Cells(5, 9).HorizontalAlignment = xlCenter
        outR = 6
    End If

    ' Section B: Mandatory Attendance % -> Marks Slab Table
    outR = outR + 1
    With wsM.Range("I" & outR & ":K" & outR)
        .Merge
        .Value = "ATTENDANCE % TO MARKS SLABS (Fixed or %)"
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(17, 24, 39)
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = RGB(180, 145, 75)
    End With
    outR = outR + 1

    wsM.Cells(outR, 9).Value = "Min Attendance %"
    wsM.Cells(outR, 10).Value = "Max Attendance %"
    wsM.Cells(outR, 11).Value = "Awarded Marks"
    With wsM.Range("I" & outR & ":K" & outR)
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(30, 41, 59)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(30, 41, 59)
    End With
    outR = outR + 1

    Dim defSlabs As Variant
    defSlabs = Array(Array(90, 100, 5), Array(80, 89.9, 4), Array(75, 79.9, 3), Array(65, 74.9, 2), Array(0, 64.9, 0))
    Dim k As Long
    For k = 0 To 7
        If k <= 4 Then
            If hasCustomSlabs And Trim$(CStr(savedSlabs(k + 1, 1))) <> "" Then
                wsM.Cells(outR, 9).Value = savedSlabs(k + 1, 1)
                wsM.Cells(outR, 10).Value = savedSlabs(k + 1, 2)
                wsM.Cells(outR, 11).Value = savedSlabs(k + 1, 3)
            Else
                wsM.Cells(outR, 9).Value = defSlabs(k)(0)
                wsM.Cells(outR, 10).Value = defSlabs(k)(1)
                wsM.Cells(outR, 11).Value = defSlabs(k)(2)
            End If
        End If
        With wsM.Range("I" & outR & ":K" & outR)
            .Font.Name = "Segoe UI"
            .Font.Size = 9.5
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Interior.Color = IIf(k Mod 2 = 0, RGB(255, 255, 255), RGB(248, 247, 243))
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
            .Borders.Color = RGB(214, 209, 196)
        End With
        outR = outR + 1
    Next k
    wsM.Cells(outR, 9).Value = "Tip: Awarded Marks accepts numbers (e.g. 5) OR % of Max Att Marks (e.g. 80%)."
    wsM.Range("I" & outR & ":L" & outR).Merge
    wsM.Cells(outR, 9).Font.Name = "Segoe UI"
    wsM.Cells(outR, 9).Font.Size = 8
    wsM.Cells(outR, 9).Font.Italic = True
    wsM.Cells(outR, 9).Font.Color = RGB(100, 116, 139)
End Sub

Public Function GetAttendanceMarksConfig(ByVal subjName As String, _
                                         ByRef outMaxMarks As Double, _
                                         ByRef outPassPct As Double) As Boolean
    Dim wsM As Worksheet, r As Long, nm As String
    GetAttendanceMarksConfig = False
    On Error Resume Next
    Set wsM = ThisWorkbook.Worksheets("Marks")
    On Error GoTo 0
    If wsM Is Nothing Then Exit Function

    For r = 5 To 40
        nm = Trim$(CStr(wsM.Cells(r, 9).Value))
        If nm = "" Or InStr(LCase$(nm), "attendance %") > 0 Then Exit For
        If LCase$(nm) = LCase$(Trim$(subjName)) Then
            If UCase$(Trim$(CStr(wsM.Cells(r, 10).Value))) = "YES" Then
                outMaxMarks = val(wsM.Cells(r, 11).Value)
                outPassPct = val(wsM.Cells(r, 12).Value)
                GetAttendanceMarksConfig = True
            End If
            Exit Function
        End If
    Next r
End Function

Public Function CalcMarksFromAttendance(ByVal attPct As Double, ByVal maxAttMarks As Double) As Double
    Dim wsM As Worksheet, r As Long, slabStart As Long
    Dim minP As Double, maxP As Double, pts As Double

    CalcMarksFromAttendance = 0
    If attPct <= 1 And attPct > 0 Then attPct = attPct * 100#

    On Error Resume Next
    Set wsM = ThisWorkbook.Worksheets("Marks")
    On Error GoTo 0
    If wsM Is Nothing Then Exit Function

    slabStart = 0
    For r = 5 To 60
        If InStr(LCase$(CStr(wsM.Cells(r, 9).Value)), "min attendance") > 0 Then
            slabStart = r + 1
            Exit For
        End If
    Next r
    If slabStart = 0 Then Exit Function

    For r = slabStart To slabStart + 10
        If Trim$(CStr(wsM.Cells(r, 9).Value)) = "" Then Exit For
        minP = val(wsM.Cells(r, 9).Value)
        maxP = val(wsM.Cells(r, 10).Value)
        pts = val(wsM.Cells(r, 11).Value)
        If attPct >= minP And attPct <= maxP Then
            If maxAttMarks > 0 And pts > maxAttMarks Then pts = maxAttMarks
            CalcMarksFromAttendance = pts
            Exit Function
        End If
    Next r
End Function

' =============================================================================
' INSTANT SYNC: Adds or removes <Subject>_Attendance row & auto-adjusts parent Max
' =============================================================================
Private Sub SyncSubjectAttendanceRow(ByVal wsM As Worksheet, ByVal subjName As String, _
                                     ByVal enableAtt As Boolean, ByVal newMax As Double)
    Dim lastR As Long, r As Long, subjR As Long, attR As Long, insR As Long
    Dim attName As String, oldMax As Double, delta As Double

    attName = Trim$(subjName) & "_Attendance"
    lastR = FindLastMarksRow(wsM)
    subjR = 0
    attR = 0

    ' Locate parent Subject row (Level 0) and any existing <Subject>_Attendance child row
    For r = DATA_START To lastR
        If GetNodeLevel(wsM, r) = 0 And LCase$(Trim$(CStr(wsM.Cells(r, 3).Value))) = LCase$(Trim$(subjName)) Then
            subjR = r
            Exit For
        End If
    Next r
    If subjR = 0 Then Exit Sub

    insR = subjR + 1
    For r = subjR + 1 To lastR
        If GetNodeLevel(wsM, r) <= 0 Then Exit For
        If LCase$(Trim$(CStr(wsM.Cells(r, 3).Value))) = LCase$(attName) Then
            attR = r
            Exit For
        End If
        insR = r + 1
    Next r

    If enableAtt Then
        If attR > 0 Then
            ' Update existing <Subject>_Attendance Max Marks and adjust parent by delta
            oldMax = val(wsM.Cells(attR, 5).Value)
            delta = newMax - oldMax
            wsM.Cells(attR, 5).Value = newMax
            wsM.Cells(subjR, 5).Value = val(wsM.Cells(subjR, 5).Value) + delta
        Else
            ' Insert new <Subject>_Attendance row inside A:G ONLY (never shifts I:L!)
            wsM.Range("A" & insR & ":G" & insR).Insert Shift:=xlDown
            wsM.Cells(insR, 1).Value = 1
            wsM.Cells(insR, 2).Value = subjName
            wsM.Cells(insR, 3).Value = attName
            wsM.Cells(insR, 4).Value = "NO"
            wsM.Cells(insR, 5).Value = newMax
            wsM.Cells(insR, 6).Value = 0
            wsM.Cells(insR, 7).Value = "Attendance Bonus"
            Call StyleTreeRow(wsM, insR, 1, False)
            ' Auto-adjust parent Subject Max Marks upward
            wsM.Cells(subjR, 5).Value = val(wsM.Cells(subjR, 5).Value) + newMax
        End If
    Else
        If attR > 0 Then
            ' Remove <Subject>_Attendance row inside A:G ONLY & subtract from parent Max Marks
            oldMax = val(wsM.Cells(attR, 5).Value)
            wsM.Range("A" & attR & ":G" & attR).Delete Shift:=xlUp
            If val(wsM.Cells(subjR, 5).Value) >= oldMax Then
                wsM.Cells(subjR, 5).Value = val(wsM.Cells(subjR, 5).Value) - oldMax
            End If
        End If
    End If

    Call RecalcTreeTotals(wsM)
End Sub
