Attribute VB_Name = "DetectionDict"
Option Explicit

Public Const SH_DICT As String = "Detection_Dict"

' =============================================================================
' CENTRALIZED, FULLY CUSTOMIZABLE AUTO-DETECTION DICTIONARY
' Creates and reads the "Detection_Dict" sheet so Developer / Teacher can add,
' edit, or disable keywords for EVERY auto-detection rule WITHOUT touching VBA.
' =============================================================================
Public Sub SetupDetectionDictionary()
    Dim wsD As Worksheet
    Dim r As Long
    Dim createdNew As Boolean

    On Error Resume Next
    Set wsD = ThisWorkbook.Worksheets(SH_DICT)
    On Error GoTo 0

    createdNew = (wsD Is Nothing)
    If createdNew Then
        Set wsD = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("Alias_Map"))
        wsD.Name = SH_DICT
    End If

    wsD.Cells.Font.Name = "Segoe UI"
    wsD.Cells.Font.Size = 9.5

    ' Hero banner
    With wsD.Range("A1:E1")
        .Merge
        .Value = "AUTO-DETECTION DICTIONARY  -  EDIT KEYWORDS ANYTIME (NO VBA NEEDED)"
        .Font.Size = 12
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(17, 24, 39)
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = RGB(180, 145, 75)
    End With
    wsD.Rows(1).RowHeight = 28

    With wsD.Range("A2:E2")
        .Merge
        .Value = "Separate multiple keywords with commas. Set Active = NO to disable a rule temporarily. Save (Ctrl + S) after editing."
        .Font.Size = 8.5
        .Font.Italic = True
        .Font.Color = RGB(100, 116, 139)
        .Interior.Color = RGB(248, 247, 243)
        .VerticalAlignment = xlCenter
        .IndentLevel = 1
    End With
    wsD.Rows(2).RowHeight = 18
    wsD.Rows(3).RowHeight = 8

    ' Table headers (Row 4)
    wsD.Cells(4, 1).Value = "Rule Group"
    wsD.Cells(4, 2).Value = "Action / Target"
    wsD.Cells(4, 3).Value = "Keywords (comma-separated)"
    wsD.Cells(4, 4).Value = "Active"
    wsD.Cells(4, 5).Value = "Notes / Where Used"
    With wsD.Range("A4:E4")
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(30, 41, 59)
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlLeft
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(30, 41, 59)
    End With
    wsD.Cells(4, 4).HorizontalAlignment = xlCenter
    wsD.Rows(4).RowHeight = 22

    ' Seed default rules ONLY if sheet is new (never overwrites user edits!)
    If createdNew Or Trim$(CStr(wsD.Cells(5, 1).Value)) = "" Then
        r = 5
        SeedRule wsD, r, "ID_Columns", "Student_ID", "studentid, sid, student id, enrollment, prn, reg no, id", "YES", "Matches student ID column on imports"
        SeedRule wsD, r, "ID_Columns", "Division", "division, div, sec, section, batch", "YES", "Matches division / section column"
        SeedRule wsD, r, "ID_Columns", "Roll_No", "rollno, roll no, roll, r.no, rno, srno, sr", "YES", "Matches roll number column"
        SeedRule wsD, r, "ID_Columns", "Full_Name", "studentname, fullname, full name, name", "YES", "Matches student name column"
        SeedRule wsD, r, "Attendance_Type", "Practical", "prac, practical, lab, pr, tutorial, tut", "YES", "Routes binary (1/0) columns or tabs to Practical"
        SeedRule wsD, r, "Attendance_Type", "Theory", "theory, th, lect, lecture, lec", "YES", "Routes binary (1/0) columns or tabs to Theory"
        SeedRule wsD, r, "Attendance_Skip", "Skip", "total, percent, %, avg, average, sum, remark, remarks, status", "YES", "Skips summary columns during binary scan"
        SeedRule wsD, r, "PDF_LongCard", "Main_Card", "remark, remarks, note, notes, comment, comments, feedback, bio, summary, address", "YES", "Places matching fields as full-width PDF cards"
        SeedRule wsD, r, "PDF_Year", "Year_Field", "academic year, ay, year, yr, batch", "YES", "Finds academic year for PDF filename"
        SeedRule wsD, r, "PDF_Department", "Dept_Field", "department, dept, branch, stream, program, course, class", "YES", "Fallback if Master_Sheet C3 is blank"
        SeedRule wsD, r, "Photo_Keys", "Photo_Match", "photo, pic, image, img, filename, portrait", "YES", "Detects photo filename column on import"
        SeedRule wsD, r, "Date_Format", "Display_Format", "dd-mm-yyyy", "YES", "Examples: dd-mm-yyyy, dd/mm/yyyy, dd mmm yyyy, yyyy-mm-dd"
        SeedRule wsD, r, "Marks_Keywords", "Exam_Prefix", "ut, unit, mid, end, final, sem, test, exam, lab, oral, prac, theory, internal, external, quiz, assign, term, surprise, sub, paper, isa, ese", "YES", "Splits subject prefix for Marks sheet auto-grouping"
        SeedRule wsD, r, "Category_Detect", "Attendance", "attendance, attend, att, present, absent, muster, lect, lecture, prac, practical, lab", "YES", "Auto-detects Attendance headers in Alias_Map"
        SeedRule wsD, r, "Category_Detect", "Marks", "marks, mark, score, exam, test, ut, unit, mid, end, final, sem, quiz, viva, isa, ese", "YES", "Auto-detects Marks headers in Alias_Map"
        SeedRule wsD, r, "Category_Detect", "Extra", "phone, mobile, book, contact, email, address, parent, guardian, dob, blood, city, state, remark, note", "YES", "Auto-detects Extra/Info headers in Alias_Map"
    Else
        ' Safe migration: add missing rule rows without overwriting user edits
        Dim lastChk As Long, rr As Long, hasDateRule As Boolean
        lastChk = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
        hasDateRule = False
        For rr = 5 To lastChk
            If LCase$(Trim$(CStr(wsD.Cells(rr, 1).Value))) = "date_format" Then
                hasDateRule = True
                Exit For
            End If
        Next rr
        If Not hasDateRule Then
            r = lastChk + 1
            SeedRule wsD, r, "Date_Format", "Display_Format", "dd-mm-yyyy", "YES", "Examples: dd-mm-yyyy, dd/mm/yyyy, dd mmm yyyy, yyyy-mm-dd"
        End If
        Dim hasMarksKw As Boolean, hasCatAtt As Boolean, hasCatMrk As Boolean, hasCatExt As Boolean
        hasMarksKw = False: hasCatAtt = False: hasCatMrk = False: hasCatExt = False
        lastChk = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
        For rr = 5 To lastChk
            Select Case LCase$(Trim$(CStr(wsD.Cells(rr, 1).Value))) & "|" & LCase$(Trim$(CStr(wsD.Cells(rr, 2).Value)))
                Case "marks_keywords|exam_prefix": hasMarksKw = True
                Case "category_detect|attendance": hasCatAtt = True
                Case "category_detect|marks": hasCatMrk = True
                Case "category_detect|extra": hasCatExt = True
            End Select
        Next rr
        r = lastChk + 1
        If Not hasMarksKw Then SeedRule wsD, r, "Marks_Keywords", "Exam_Prefix", "ut, unit, mid, end, final, sem, test, exam, lab, oral, prac, theory, internal, external, quiz, assign, term, surprise, sub, paper, isa, ese", "YES", "Splits subject prefix for Marks sheet auto-grouping"
        If Not hasCatAtt Then SeedRule wsD, r, "Category_Detect", "Attendance", "attendance, attend, att, present, absent, muster, lect, lecture, prac, practical, lab", "YES", "Auto-detects Attendance headers in Alias_Map"
        If Not hasCatMrk Then SeedRule wsD, r, "Category_Detect", "Marks", "marks, mark, score, exam, test, ut, unit, mid, end, final, sem, quiz, viva, isa, ese", "YES", "Auto-detects Marks headers in Alias_Map"
        If Not hasCatExt Then SeedRule wsD, r, "Category_Detect", "Extra", "phone, mobile, book, contact, email, address, parent, guardian, dob, blood, city, state, remark, note", "YES", "Auto-detects Extra/Info headers in Alias_Map"
    End If

    AddRuleIfMissing "Attendance_Value", "Present", "p, present, y, yes", "Words that mean present in an attendance file (1 always works)"
    AddRuleIfMissing "Attendance_Value", "Absent", "a, ab, absent, n, no", "Words that mean absent in an attendance file (0 always works)"

    ' Dropdown validation for Active column (YES / NO)
    With wsD.Range("D5:D2000").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="YES,NO"
    End With

    ' Column widths & polish
    wsD.Columns("A").ColumnWidth = 18
    wsD.Columns("B").ColumnWidth = 16
    wsD.Columns("C").ColumnWidth = 52
    wsD.Columns("D").ColumnWidth = 9
    wsD.Columns("E").ColumnWidth = 38
    wsD.Range("C5:C2000").WrapText = True
    wsD.Range("D5:D2000").HorizontalAlignment = xlCenter

    ' Clean up any leftover temporary Result Colors swatch table in G:H
    On Error Resume Next
    wsD.Range("G1:H20").UnMerge
    wsD.Range("G1:H20").Clear
    On Error GoTo 0

    wsD.Activate
    ActiveWindow.DisplayGridlines = True
    wsD.Range("A5").Select
    ActiveWindow.FreezePanes = True

    If createdNew Then
        MsgBox "Created 'Detection_Dict' sheet with customizable rule groups!" & vbCrLf & _
               "You can add, edit, or toggle any keywords anytime.", vbInformation, "Detection Dictionary"
    Else
        MsgBox "'Detection_Dict' updated - kept your custom rules intact.", vbInformation, "Detection Dictionary"
    End If
End Sub


Private Sub SeedRule(ByVal ws As Worksheet, ByRef r As Long, _
                     ByVal grp As String, ByVal actionName As String, _
                     ByVal kwCsv As String, ByVal activeFlag As String, _
                     ByVal notes As String)
    ws.Cells(r, 1).Value = grp
    ws.Cells(r, 2).Value = actionName
    ws.Cells(r, 3).Value = kwCsv
    ws.Cells(r, 4).Value = activeFlag
    ws.Cells(r, 5).Value = notes

    With ws.Range("A" & r & ":E" & r)
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(224, 222, 216)
        If r Mod 2 = 0 Then
            .Interior.Color = RGB(248, 247, 243)
        Else
            .Interior.Color = RGB(255, 255, 255)
        End If
    End With
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Color = RGB(30, 41, 59)
    ws.Cells(r, 2).Font.Bold = True
    ws.Cells(r, 2).Font.Color = RGB(120, 88, 34)
    ws.Cells(r, 4).HorizontalAlignment = xlCenter
    ws.Cells(r, 4).Font.Bold = True
    ws.Rows(r).RowHeight = 24
    r = r + 1
End Sub

' Adds a rule row only when that group + actionName pair is not there yet (never edits yours)
Public Sub AddRuleIfMissing(ByVal grp As String, ByVal actionName As String, _
                            ByVal kwCsv As String, ByVal notes As String)
    Dim wsD As Worksheet, r As Long, lastR As Long
    On Error Resume Next
    Set wsD = ThisWorkbook.Worksheets(SH_DICT)
    On Error GoTo 0
    If wsD Is Nothing Then Exit Sub
    lastR = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
    For r = 5 To lastR
        If LCase$(Trim$(CStr(wsD.Cells(r, 1).Value))) = LCase$(grp) And _
           LCase$(Trim$(CStr(wsD.Cells(r, 2).Value))) = LCase$(actionName) Then Exit Sub
    Next r
    If lastR < 4 Then lastR = 4
    r = lastR + 1
    SeedRule wsD, r, grp, actionName, kwCsv, "YES", notes
End Sub

' Keyword lists may be separated by commas, semicolons, | or new lines; there is no length limit
Public Function SplitWords(ByVal csv As String) As String()
    Dim s As String
    s = Replace(csv, ";", ",")
    s = Replace(s, "|", ",")
    s = Replace(s, vbCr, ",")
    s = Replace(s, vbLf, ",")
    SplitWords = Split(s, ",")
End Function

' =============================================================================
' PUBLIC LOOKUP API (Used by BinaryAttendance, PDFExport, or any custom macro)
' =============================================================================
Public Function GetDictKeywords(ByVal ruleGroup As String, _
                                Optional ByVal actionTarget As String = "") As Variant
    Dim wsD As Worksheet
    Dim lastR As Long, r As Long, i As Long
    Dim grp As String, tgt As String, act As String, csv As String
    Dim parts() As String, outList() As String, cnt As Long
    Dim tok As String

    On Error Resume Next
    Set wsD = ThisWorkbook.Worksheets(SH_DICT)
    On Error GoTo 0

    If wsD Is Nothing Then
        GetDictKeywords = Array()
        Exit Function
    End If

    lastR = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
    cnt = 0

    For r = 5 To lastR
        grp = LCase$(Trim$(CStr(wsD.Cells(r, 1).Value)))
        tgt = LCase$(Trim$(CStr(wsD.Cells(r, 2).Value)))
        act = UCase$(Trim$(CStr(wsD.Cells(r, 4).Value)))
        If act = "" Then act = "YES"

        If grp = LCase$(Trim$(ruleGroup)) And act = "YES" Then
            If actionTarget = "" Or tgt = LCase$(Trim$(actionTarget)) Then
                csv = CStr(wsD.Cells(r, 3).Value)
                If Trim$(csv) <> "" Then
                    parts = SplitWords(csv)
                    For i = LBound(parts) To UBound(parts)
                        tok = LCase$(Trim$(parts(i)))
                        If tok <> "" Then
                            cnt = cnt + 1
                            ReDim Preserve outList(0 To cnt - 1)
                            outList(cnt - 1) = tok
                        End If
                    Next i
                End If
            End If
        End If
    Next r

    If cnt = 0 Then
        GetDictKeywords = Array()
    Else
        GetDictKeywords = outList
    End If
End Function

Public Function MatchesDictRule(ByVal textToCheck As String, ByVal ruleGroup As String, _
                                Optional ByVal actionTarget As String = "", _
                                Optional ByVal exactOnly As Boolean = False) As Boolean
    Dim kws As Variant, i As Long
    Dim tNorm As String, kNorm As String

    kws = GetDictKeywords(ruleGroup, actionTarget)
    If UBound(kws) < LBound(kws) Then Exit Function

    tNorm = LCase$(Trim$(Replace(Replace(textToCheck, "_", " "), "-", " ")))
    For i = LBound(kws) To UBound(kws)
        kNorm = LCase$(Trim$(Replace(Replace(CStr(kws(i)), "_", " "), "-", " ")))
        If exactOnly Then
            If Replace(tNorm, " ", "") = Replace(kNorm, " ", "") Then
                MatchesDictRule = True
                Exit Function
            End If
        Else
            If HasKeyword(tNorm, kNorm) Then
                MatchesDictRule = True
                Exit Function
            End If
        End If
    Next i
End Function

Public Function ClassifyByDict(ByVal textToCheck As String, ByVal ruleGroup As String, _
                               Optional ByVal defaultVal As String = "") As String
    Dim wsD As Worksheet
    Dim lastR As Long, r As Long, i As Long
    Dim grp As String, tgt As String, act As String
    Dim parts() As String, tNorm As String, kNorm As String

    On Error Resume Next
    Set wsD = ThisWorkbook.Worksheets(SH_DICT)
    On Error GoTo 0
    If wsD Is Nothing Then
        ClassifyByDict = defaultVal
        Exit Function
    End If

    tNorm = " " & LCase$(Trim$(Replace(Replace(textToCheck, "_", " "), "-", " "))) & " "
    lastR = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row

    For r = 5 To lastR
        grp = LCase$(Trim$(CStr(wsD.Cells(r, 1).Value)))
        act = UCase$(Trim$(CStr(wsD.Cells(r, 4).Value)))
        If act = "" Then act = "YES"

        If grp = LCase$(Trim$(ruleGroup)) And act = "YES" Then
            tgt = Trim$(CStr(wsD.Cells(r, 2).Value))
            parts = SplitWords(CStr(wsD.Cells(r, 3).Value))
            For i = LBound(parts) To UBound(parts)
                kNorm = LCase$(Trim$(Replace(Replace(parts(i), "_", " "), "-", " ")))
                If kNorm <> "" Then
                    If HasKeyword(tNorm, kNorm) Then
                        ClassifyByDict = tgt
                        Exit Function
                    End If
                End If
            Next i
        End If
    Next r

    ClassifyByDict = defaultVal
End Function

Public Function GetDateFormat(Optional ByVal fallbackFmt As String = "dd-mm-yyyy") As String
    Dim wsD As Worksheet
    Dim lastR As Long, r As Long
    Dim grp As String, act As String, fmtVal As String

    GetDateFormat = fallbackFmt
    On Error Resume Next
    Set wsD = ThisWorkbook.Worksheets(SH_DICT)
    On Error GoTo 0
    If wsD Is Nothing Then Exit Function

    lastR = wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
    For r = 5 To lastR
        grp = LCase$(Trim$(CStr(wsD.Cells(r, 1).Value)))
        act = UCase$(Trim$(CStr(wsD.Cells(r, 4).Value)))
        If act = "" Then act = "YES"
        If grp = "date_format" And act = "YES" Then
            fmtVal = Trim$(CStr(wsD.Cells(r, 3).Value))
            If fmtVal <> "" Then
                GetDateFormat = fmtVal
                Exit Function
            End If
        End If
    Next r
End Function
