Attribute VB_Name = "DashboardPlus"
Option Explicit

' =============================================================================
' DASHBOARD PLUS (v0.0.4)
' Shared calculation helpers, browse buttons, name picker, backups and the
' Class Insights sheet.
' =============================================================================
Private Const SH_INS As String = "Class_Insights"

' One in-memory copy of Student_DB, so class statistics do not re-read cells
Private cData As Variant          ' row 1 = header row (sheet row 4)
Private cRows As Long
Private cCols As Long
Private cCat() As String
Private cDivs() As String         ' divisions that have at least one score, per column
Private cDivCol As Long
Private cPanel As Variant         ' Marks!I1:L<last slab row>

Public Function IsScore(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If Trim$(CStr(v)) = "" Then Exit Function
    IsScore = IsNumeric(v)
End Function

' Whole-word keyword test. "pr" no longer matches "C_Prog" or "April".
Public Function HasKeyword(ByVal txt As String, ByVal kw As String) As Boolean
    Dim t As String, k As String
    t = " " & WordsOnly(txt) & " "
    k = WordsOnly(kw)
    If k = "" Then Exit Function
    HasKeyword = (InStr(t, " " & k & " ") > 0) Or (InStr(t, " " & k & "s ") > 0)
End Function

Private Function WordsOnly(ByVal txt As String) As String
    Dim s As String, seps As Variant, i As Long, parts() As String, w As String, outS As String
    s = LCase$(Trim$(txt))
    seps = Array("_", "-", ".", "(", ")", "/", "\", ",")
    For i = LBound(seps) To UBound(seps)
        s = Replace(s, seps(i), " ")
    Next i
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    If s = "" Then Exit Function
    parts = Split(s, " ")
    For i = LBound(parts) To UBound(parts)
        w = StripDigits(parts(i))
        If w = "" Then w = parts(i)
        If outS = "" Then outS = w Else outS = outS & " " & w
    Next i
    WordsOnly = outS
End Function

Private Function StripDigits(ByVal w As String) As String
    Do While Len(w) > 0
        If Right$(w, 1) Like "#" Then w = Left$(w, Len(w) - 1) Else Exit Do
    Loop
    StripDigits = w
End Function

Private Function IsAssessmentWord(ByVal w As String) As Boolean
    Const BASE_WORDS As String = ",ut,unit,mid,midsem,midterm,end,endsem,final,sem,test,exam,lab,oral,prac,practical,theory,internal,external,quiz,assign,assignment,term,surprise,paper,isa,ese,mse,viva,tw,marks,mark,score,attendance,"
    Dim s As String, kws As Variant, i As Long
    s = StripDigits(LCase$(Trim$(w)))
    If s = "" Then IsAssessmentWord = True: Exit Function
    If InStr(BASE_WORDS, "," & s & ",") > 0 Then IsAssessmentWord = True: Exit Function
    On Error Resume Next
    kws = GetDictKeywords("Marks_Keywords", "Exam_Prefix")
    For i = LBound(kws) To UBound(kws)
        If s = CStr(kws(i)) Then IsAssessmentWord = True
    Next i
    On Error GoTo 0
End Function

' "C_Prog_Ut1" -> "C Prog"     "Maths_Mid_Sem" -> "Maths"     "Unit_Test_1" -> unchanged
Public Function SubjectOf(ByVal hdr As String) As String
    Dim s As String, parts() As String, i As Long, lastKeep As Long, outS As String
    s = Trim$(Replace(Replace(hdr, "_", " "), "-", " "))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    If s = "" Then Exit Function
    parts = Split(s, " ")
    lastKeep = UBound(parts)
    Do While lastKeep >= 0
        If Not IsAssessmentWord(parts(lastKeep)) Then Exit Do
        lastKeep = lastKeep - 1
    Loop
    If lastKeep < 0 Then lastKeep = UBound(parts)
    outS = parts(0)
    For i = 1 To lastKeep
        outS = outS & " " & parts(i)
    Next i
    SubjectOf = Application.WorksheetFunction.Proper(outS)
End Function

Public Function DBHasHeader(ByVal hdr As String) As Boolean
    Dim ws As Worksheet, c As Long, lastC As Long
    Set ws = ThisWorkbook.Worksheets("Student_DB")
    lastC = ws.Cells(4, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastC
        If CleanText(CStr(ws.Cells(4, c).Value)) = CleanText(hdr) Then DBHasHeader = True: Exit Function
    Next c
End Function

Public Sub LoadCache()
    Dim ws As Worksheet, lastR As Long, c As Long, r As Long, sample As Variant, d As String
    Set ws = ThisWorkbook.Worksheets("Student_DB")
    lastR = GetDBLastRow(ws)
    cCols = ws.Cells(4, ws.Columns.Count).End(xlToLeft).Column
    If cCols < 2 Then cCols = 2
    If lastR < 5 Then lastR = 5
    cData = ws.Range(ws.Cells(4, 1), ws.Cells(lastR, cCols)).Value
    cRows = lastR - 4
    cDivCol = FindDBCol(ws, "Division")
    ReDim cCat(1 To cCols)
    ReDim cDivs(1 To cCols)
    For c = 1 To cCols
        If Trim$(CStr(cData(1, c))) <> "" Then
            sample = Empty
            For r = 2 To cRows + 1
                If Trim$(CStr(cData(r, c))) <> "" Then sample = cData(r, c): Exit For
            Next r
            cCat(c) = GetColumnCategory(CStr(cData(1, c)), sample)
            cDivs(c) = "|"
            For r = 2 To cRows + 1
                If IsScore(cData(r, c)) Then
                    d = DivOf(r)
                    If InStr(cDivs(c), "|" & d & "|") = 0 Then cDivs(c) = cDivs(c) & d & "|"
                End If
            Next r
        End If
    Next c
    cPanel = ThisWorkbook.Worksheets("Marks").Range("I1:L" & PanelLastRow(ThisWorkbook.Worksheets("Marks"))).Value
End Sub

Private Function DivOf(ByVal idx As Long) As String
    If cDivCol > 0 Then DivOf = UCase$(Trim$(CStr(cData(idx, cDivCol))))
End Function

Public Function CategoryAt(ByVal c As Long) As String
    If c >= 1 And c <= cCols Then CategoryAt = cCat(c)
End Function

' True when anyone in this student's division has a score in this column
Public Function ColumnConducted(ByVal c As Long, ByVal sheetRow As Long) As Boolean
    ColumnConducted = InStr(cDivs(c), "|" & DivOf(sheetRow - 3) & "|") > 0
End Function

Public Function ColumnStats(ByVal c As Long, ByRef outMin As Double, ByRef outMax As Double) As Boolean
    Dim r As Long, v As Double, n As Long
    For r = 2 To cRows + 1
        If IsScore(cData(r, c)) Then
            v = CDbl(cData(r, c))
            If n = 0 Then outMin = v: outMax = v
            If v < outMin Then outMin = v
            If v > outMax Then outMax = v
            n = n + 1
        End If
    Next r
    ColumnStats = (n >= 2)
End Function

Public Function SubjectStats(ByVal subjKey As String, ByRef outMin As Double, ByRef outMax As Double) As Boolean
    Dim r As Long, c As Long, k As Long, n As Long, cols() As Long
    Dim tot As Double, hasAny As Boolean, found As Boolean
    ReDim cols(1 To cCols)
    For c = 1 To cCols
        If cCat(c) = "Marks" Then
            If LCase$(SubjectOf(CStr(cData(1, c)))) = subjKey Then n = n + 1: cols(n) = c
        End If
    Next c
    If n = 0 Then Exit Function
    For r = 2 To cRows + 1
        tot = 0: hasAny = False
        For k = 1 To n
            If IsScore(cData(r, cols(k))) Then tot = tot + CDbl(cData(r, cols(k))): hasAny = True
        Next k
        If hasAny Then
            If Not found Then outMin = tot: outMax = tot: found = True
            If tot < outMin Then outMin = tot
            If tot > outMax Then outMax = tot
        End If
    Next r
    SubjectStats = found
End Function

' Attendance bonus for one subject (only when Enabled? = YES on the Marks sheet)
Public Function AttendanceMarks(ByVal subjName As String, ByVal sheetRow As Long, _
                                ByRef outScore As Double, ByRef outMax As Double, _
                                ByRef outPassPct As Double, ByRef outAttPct As Double) As Boolean
    Dim r As Long, c As Long, n As Long, idx As Long, nm As String
    Dim total As Double, v As Double, enabled As Boolean
    Dim slabStart As Long, minP As Double, bestMin As Double, wsMk As Worksheet

    outScore = 0
    Set wsMk = ThisWorkbook.Worksheets("Marks")
    For r = 5 To UBound(cPanel, 1)
        nm = Trim$(CStr(cPanel(r, 1)))
        If nm = "" Or InStr(LCase$(nm), "attendance %") > 0 Then Exit For
        If LCase$(nm) = LCase$(Trim$(subjName)) Then
            enabled = (UCase$(Trim$(CStr(cPanel(r, 2)))) = "YES")
            outMax = Val(CStr(cPanel(r, 3)))
            outPassPct = PercentPoints(cPanel(r, 4), wsMk.Cells(r, 12).NumberFormat)
            If outPassPct < 0 Then outPassPct = 0
            Exit For
        End If
    Next r
    If Not enabled Then Exit Function
    If outMax <= 0 Then outMax = 5

    idx = sheetRow - 3
    For c = 1 To cCols
        If cCat(c) = "Attendance" And IsScore(cData(idx, c)) Then
            If LCase$(ExtractSubjectName(CStr(cData(1, c)))) = LCase$(Trim$(subjName)) Then
                v = CDbl(cData(idx, c))
                If v <= 1 Then v = v * 100
                total = total + v
                n = n + 1
            End If
        End If
    Next c
    If n = 0 Then Exit Function
    outAttPct = total / n

    For r = 5 To UBound(cPanel, 1)
        If InStr(LCase$(CStr(cPanel(r, 1))), "min attendance") > 0 Then slabStart = r + 1: Exit For
    Next r
    If slabStart > 0 Then
        bestMin = -1
        ' every row below the header that holds a number is a slab; blanks and notes are ignored
        For r = slabStart To UBound(cPanel, 1)
            minP = PercentPoints(cPanel(r, 1), wsMk.Cells(r, 9).NumberFormat)
            ' highest threshold reached wins, so there are no gaps between slabs
            If minP >= 0 And outAttPct >= minP - 0.0000001 And minP > bestMin Then
                bestMin = minP
                outScore = AwardedMarks(cPanel(r, 3), wsMk.Cells(r, 11).NumberFormat, outMax)
            End If
        Next r
    End If
    AttendanceMarks = True
End Function

Public Function DobMatches(ByVal realValue As Variant, ByVal entered As String) As Boolean
    Dim e As String, d As Date
    If Trim$(CStr(realValue)) = "" Or Trim$(entered) = "" Then Exit Function
    e = Replace(Replace(Trim$(entered), "/", "-"), ".", "-")
    If Not IsDate(realValue) Then
        DobMatches = (e = Replace(Replace(Trim$(CStr(realValue)), "/", "-"), ".", "-"))
        Exit Function
    End If
    d = CDate(realValue)
    DobMatches = (e = Format$(d, "yyyy-mm-dd")) Or (e = Format$(d, "dd-mm-yyyy"))
End Function

Public Function PickMatch(ByRef hits() As Long, ByVal n As Long) As Long
    Dim ws As Worksheet, i As Long, shown As Long, msg As String, ans As String
    Dim idC As Long, nmC As Long, dvC As Long, rlC As Long, r As Long
    Set ws = ThisWorkbook.Worksheets("Student_DB")
    idC = FindDBCol(ws, "Student_ID"): nmC = FindDBCol(ws, "Full_Name")
    dvC = FindDBCol(ws, "Division"): rlC = FindDBCol(ws, "Roll_No")
    shown = n
    If shown > 12 Then shown = 12
    For i = 1 To shown
        r = hits(i)
        msg = msg & i & ".  "
        If nmC > 0 Then msg = msg & ws.Cells(r, nmC).Value
        If idC > 0 Then msg = msg & "   " & ws.Cells(r, idC).Value
        If dvC > 0 And rlC > 0 Then msg = msg & "   (" & ws.Cells(r, dvC).Value & "-" & ws.Cells(r, rlC).Value & ")"
        msg = msg & vbCrLf
    Next i
    If n > shown Then msg = msg & "... " & (n - shown) & " more. Type more of the name to narrow it down." & vbCrLf
    ans = InputBox(n & " students match. Type the number to open:" & vbCrLf & vbCrLf & msg, "Choose Student", "1")
    i = CLng(Val(ans))
    If i >= 1 And i <= shown Then PickMatch = hits(i)
End Function

Public Function BackupNow(ByVal tag As String) As Boolean
    Dim ans As VbMsgBoxResult, p As String, saved As Boolean
    ans = MsgBox("Save an optional backup copy before continuing?" & vbCrLf & vbCrLf & _
                 "  YES  =  Save backup and continue" & vbCrLf & _
                 "  NO   =  Skip backup and continue" & vbCrLf & _
                 "  CANCEL =  Stop", _
                 vbYesNoCancel + vbQuestion, "Optional Backup")
    If ans = vbCancel Then
        BackupNow = False
        Exit Function
    End If
    If ans = vbNo Then
        BackupNow = True
        Exit Function
    End If
    p = ThisWorkbook.Path
    If p <> "" And InStr(1, p, "http", vbTextCompare) <> 1 Then
        On Error Resume Next
        Err.Clear
        ThisWorkbook.SaveCopyAs p & Application.PathSeparator & "Backup_" & tag & "_" & _
                                Format$(Now, "yyyymmdd_hhnnss") & ".xlsm"
        saved = (Err.Number = 0)
        On Error GoTo 0
    End If
    If Not saved Then
        MsgBox "Could not save a backup copy (cloud folder or unsaved file)." & vbCrLf & _
               "Continuing without a backup.", vbInformation, "Optional Backup"
    End If
    BackupNow = True
End Function

' ------------------------------- Browse buttons -------------------------------
Public Sub NextStudent()
    StepStudent 1
End Sub

Public Sub PrevStudent()
    StepStudent -1
End Sub

Private Sub StepStudent(ByVal delta As Long)
    Dim lastR As Long, cur As Long, n As Long
    If Not IsAdminRole() Then MsgBox "Log in as Developer or Teacher first.", vbExclamation: Exit Sub
    lastR = GetDBLastRow(ThisWorkbook.Worksheets("Student_DB"))
    If lastR < 5 Then MsgBox "No students in the database yet.", vbInformation: Exit Sub
    cur = CLng(Val(CStr(ThisWorkbook.Worksheets("Master_Sheet").Range("D6").Value))) + 4
    If cur < 5 Or cur > lastR Then
        If delta > 0 Then n = 5 Else n = lastR
    Else
        n = cur + delta
        If n > lastR Then n = 5
        If n < 5 Then n = lastR
    End If
    ShowStudentRow n
End Sub

Public Sub ShowStudentRow(ByVal sheetRow As Long)
    Dim wsM As Worksheet, ws As Worksheet, idC As Long, dvC As Long, rlC As Long, studentKey As String
    Set wsM = ThisWorkbook.Worksheets("Master_Sheet")
    Set ws = ThisWorkbook.Worksheets("Student_DB")
    idC = FindDBCol(ws, "Student_ID"): dvC = FindDBCol(ws, "Division"): rlC = FindDBCol(ws, "Roll_No")
    If idC > 0 Then studentKey = Trim$(CStr(ws.Cells(sheetRow, idC).Value))
    Application.EnableEvents = False
    wsM.Range("B5").Value = ""
    wsM.Range("D5").Value = ""
    wsM.Range("F5").Value = ""
    wsM.Range("H5").Value = ""
    If studentKey <> "" Then
        wsM.Range("B5").Value = studentKey
    ElseIf dvC > 0 And rlC > 0 Then
        wsM.Range("D5").Value = ws.Cells(sheetRow, dvC).Value
        wsM.Range("F5").Value = ws.Cells(sheetRow, rlC).Value
    End If
    Application.EnableEvents = True
    LookupStudent
    wsM.Activate   ' stay on the dashboard, whatever the photo paste did
End Sub

' ------------------------------- Class Insights -------------------------------
Public Sub ExportPDFMenu()
    Dim ans As VbMsgBoxResult
    If Not IsAdminRole() Then
        Call ExportStudentReportPDF
        Exit Sub
    End If
    ans = MsgBox("Choose PDF report to export:" & vbCrLf & vbCrLf & _
                 "  YES  =  Student Profile PDF (current student)" & vbCrLf & _
                 "  NO   =  Class Insights Report PDF (tables + graphs)" & vbCrLf & _
                 "  CANCEL =  Cancel", _
                 vbYesNoCancel + vbQuestion, "Export PDF")
    If ans = vbYes Then
        Call ExportStudentReportPDF
    ElseIf ans = vbNo Then
        Call ExportClassInsightsPDF
    End If
End Sub

Public Sub BuildClassInsights()
    Dim ws As Worksheet, wsI As Worksheet
    Dim groupBy As String, pick As String, chartStyleName As String, metricName As String
    Dim groupList As String, filterList As String, styleList As String, metricList As String
    Dim warnAt As Double, idC As Long, nmC As Long, dobC As Long, grpCol As Long, isVirtualAge As Boolean
    Dim subNames() As String, colSub() As Long, colMax() As Double, colPass() As Double
    Dim nSub As Long, c As Long, s As Long, idx As Long, n As Long
    Dim sumPct() As Double, hiPct() As Double, nStu() As Long, nFail() As Long
    Dim rowOf() As Long, pct() As Double, att() As Double, fails() As String, sortIdx() As Long
    Dim grpOf() As String, uGrpNames() As String, uGrpCnt() As Long, uGrpSumPct() As Double
    Dim uGrpClear() As Long, uGrpAttSum() As Double, uGrpAttN() As Long, uGrpFail() As Long
    Dim nGrp As Long, gIdx As Long, gVal As String, subKey As String, pass As Double
    Dim sc() As Double, mx() As Double, ps() As Double
    Dim tot As Double, totMax As Double, p As Double
    Dim aScore As Double, aMax As Double, aPassPct As Double, aPct As Double
    Dim attName() As String, attSum() As Double, attN() As Long, nAtt As Long, v As Double, atSum As Double
    Dim sumAll As Double, nScored As Long, nClear As Long, nRisk As Long
    Dim i As Long, j As Long, t As Long, out As Long, shown As Long
    Dim grpHdrRow As Long, grpStartRow As Long, grpEndRow As Long
    Dim subHdrRow As Long, subStartRow As Long, subEndRow As Long
    Dim topHdrRow As Long, riskHdrRow As Long
    Dim cType As XlChartType, chObj As ChartObject, ch2 As ChartObject
    Dim chartValCol As Long, chartSeriesTitle As String, chartNumFmt As String
    Dim hNorm As String, hdrText As String
    Dim clrObsidian As Long, clrSlate As Long, clrGold As Long, clrAlabaster As Long, clrBorder As Long
    Dim btnShp As Shape

    clrObsidian = RGB(17, 24, 39)
    clrSlate = RGB(30, 41, 59)
    clrGold = RGB(180, 145, 75)
    clrAlabaster = RGB(248, 247, 243)
    clrBorder = RGB(214, 209, 196)

    Set ws = ThisWorkbook.Worksheets("Student_DB")
    If GetDBLastRow(ws) < 5 Then MsgBox "Import student data first.", vbInformation: Exit Sub

    On Error Resume Next
    Set wsI = ThisWorkbook.Worksheets(SH_INS)
    On Error GoTo 0
    If wsI Is Nothing Then
        Set wsI = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets("Master_Sheet"))
        wsI.Name = SH_INS
    End If

    groupBy = Trim$(CStr(wsI.Range("B3").Value))
    pick = Trim$(CStr(wsI.Range("D3").Value))
    chartStyleName = Trim$(CStr(wsI.Range("F3").Value))
    metricName = Trim$(CStr(wsI.Range("H3").Value))
    If groupBy = "" Then groupBy = "Division"
    If pick = "" Then pick = "All"
    If chartStyleName = "" Then chartStyleName = "Column"
    If metricName = "" Then metricName = "Average %"

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo CleanExit
    LoadCache
    warnAt = WarningLevel()
    idC = FindDBCol(ws, "Student_ID")
    nmC = FindDBCol(ws, "Full_Name")
    dobC = FindDBCol(ws, "DOB")

    ' Build dynamic Group By parameter list from EVERY usable Student_DB column (+ Age from DOB)
    groupList = "Division"
    grpCol = 0
    isVirtualAge = False
    For c = 1 To cCols
        hdrText = Trim$(CStr(cData(1, c)))
        If hdrText <> "" Then
            hNorm = LCase$(Replace(Replace(hdrText, "_", " "), "-", " "))
            ' Include categorical/extra parameters; skip pure Student_ID/Photo/Last Updated and raw Marks/Attendance columns
            If cCat(c) <> "Marks" And cCat(c) <> "Attendance" Then
                If hNorm <> "student id" And hNorm <> "full name" And hNorm <> "name" _
                   And hNorm <> "photo file" And hNorm <> "photo filename" And hNorm <> "last updated" _
                   And hNorm <> "dob" And hNorm <> "date of birth" And hNorm <> "email" _
                   And hNorm <> "student phone" And hNorm <> "parent phone" And hNorm <> "phone" _
                   And hNorm <> "division" Then
                    If InStr("," & groupList & ",", "," & hdrText & ",") = 0 Then
                        groupList = groupList & "," & hdrText
                    End If
                End If
            End If
        End If
    Next c
    If dobC > 0 And InStr("," & LCase$(groupList) & ",", ",age,") = 0 Then
        groupList = groupList & ",Age"
    End If

    ' Resolve selected Group By column
    If LCase$(groupBy) = "division" Then
        grpCol = cDivCol
    ElseIf LCase$(groupBy) = "age" And FindDBCol(ws, "Age") = 0 And dobC > 0 Then
        isVirtualAge = True
        grpCol = dobC
    Else
        grpCol = FindDBCol(ws, groupBy)
        If grpCol = 0 Then
            For c = 1 To cCols
                If LCase$(Trim$(CStr(cData(1, c)))) = LCase$(groupBy) Then
                    grpCol = c
                    Exit For
                End If
            Next c
        End If
    End If
    If grpCol = 0 And Not isVirtualAge Then
        groupBy = "Division"
        grpCol = cDivCol
    End If

    ' Subjects and caps, worked out once per column
    ReDim subNames(1 To cCols): ReDim colSub(1 To cCols)
    ReDim colMax(1 To cCols): ReDim colPass(1 To cCols)
    For c = 1 To cCols
        If cCat(c) = "Marks" Then
            subKey = SubjectOf(CStr(cData(1, c)))
            For s = 1 To nSub
                If LCase$(subNames(s)) = LCase$(subKey) Then colSub(c) = s: Exit For
            Next s
            If colSub(c) = 0 Then nSub = nSub + 1: subNames(nSub) = subKey: colSub(c) = nSub
            pass = 0
            colMax(c) = GetAssessmentCaps(CStr(cData(1, c)), pass)
            If pass <= 0 Then pass = colMax(c) * 0.4
            colPass(c) = pass
        End If
    Next c
    If nSub = 0 Then
        MsgBox "No marks columns found yet.", vbInformation
        GoTo CleanExit
    End If

    ReDim sumPct(1 To nSub): ReDim hiPct(1 To nSub): ReDim nStu(1 To nSub): ReDim nFail(1 To nSub)
    ReDim rowOf(1 To cRows): ReDim pct(1 To cRows): ReDim att(1 To cRows)
    ReDim fails(1 To cRows): ReDim sortIdx(1 To cRows): ReDim grpOf(1 To cRows)
    ReDim uGrpNames(1 To cRows + 1): ReDim uGrpCnt(1 To cRows + 1): ReDim uGrpSumPct(1 To cRows + 1)
    ReDim uGrpClear(1 To cRows + 1): ReDim uGrpAttSum(1 To cRows + 1): ReDim uGrpAttN(1 To cRows + 1)
    ReDim uGrpFail(1 To cRows + 1)

    filterList = "All"
    For idx = 2 To cRows + 1
        gVal = ResolveGroupValue(idx, grpCol, isVirtualAge, groupBy)
        If gVal = "" Then gVal = "(Unspecified)"
        If InStr("," & filterList & ",", "," & gVal & ",") = 0 Then
            If Len(filterList) + Len(gVal) + 1 <= 250 Then
                filterList = filterList & "," & gVal
            End If
        End If

        If LCase$(pick) = "all" Or LCase$(gVal) = LCase$(pick) Then
            n = n + 1
            rowOf(n) = idx + 3
            grpOf(n) = gVal

            ReDim sc(1 To nSub): ReDim mx(1 To nSub): ReDim ps(1 To nSub)
            For c = 1 To cCols
                If colSub(c) > 0 Then
                    s = colSub(c)
                    If IsScore(cData(idx, c)) Then
                        sc(s) = sc(s) + CDbl(cData(idx, c))
                        mx(s) = mx(s) + colMax(c): ps(s) = ps(s) + colPass(c)
                    ElseIf ColumnConducted(c, idx + 3) Then
                        mx(s) = mx(s) + colMax(c): ps(s) = ps(s) + colPass(c)
                    End If
                End If
            Next c
            tot = 0: totMax = 0
            For s = 1 To nSub
                If mx(s) > 0 Then
                    If AttendanceMarks(subNames(s), idx + 3, aScore, aMax, aPassPct, aPct) Then
                        sc(s) = sc(s) + aScore: mx(s) = mx(s) + aMax: ps(s) = ps(s) + aMax * 0.4
                    End If
                    p = sc(s) / mx(s)
                    nStu(s) = nStu(s) + 1
                    sumPct(s) = sumPct(s) + p
                    If p > hiPct(s) Then hiPct(s) = p
                    If sc(s) < ps(s) Then
                        nFail(s) = nFail(s) + 1
                        If fails(n) = "" Then fails(n) = subNames(s) Else fails(n) = fails(n) & ", " & subNames(s)
                    End If
                    tot = tot + sc(s): totMax = totMax + mx(s)
                End If
            Next s
            If totMax > 0 Then pct(n) = tot / totMax Else pct(n) = -1

            ' Attendance: average each subject (theory + practical), then average subjects
            nAtt = 0
            ReDim attName(1 To cCols): ReDim attSum(1 To cCols): ReDim attN(1 To cCols)
            For c = 1 To cCols
                If cCat(c) = "Attendance" And IsScore(cData(idx, c)) Then
                    subKey = LCase$(ExtractSubjectName(CStr(cData(1, c))))
                    If subKey <> "overall" Then
                        v = CDbl(cData(idx, c))
                        If v > 1 Then v = v / 100
                        t = 0
                        For s = 1 To nAtt
                            If attName(s) = subKey Then t = s: Exit For
                        Next s
                        If t = 0 Then nAtt = nAtt + 1: t = nAtt: attName(t) = subKey
                        attSum(t) = attSum(t) + v: attN(t) = attN(t) + 1
                    End If
                End If
            Next c
            att(n) = -1
            If nAtt > 0 Then
                atSum = 0
                For s = 1 To nAtt
                    atSum = atSum + attSum(s) / attN(s)
                Next s
                att(n) = atSum / nAtt
            End If

            If pct(n) >= 0 Then
                sumAll = sumAll + pct(n): nScored = nScored + 1
                If fails(n) = "" Then nClear = nClear + 1
            End If
            If fails(n) <> "" Or (att(n) >= 0 And att(n) < warnAt) Then nRisk = nRisk + 1

            ' Accumulate group breakdown stats
            gIdx = 0
            For i = 1 To nGrp
                If LCase$(uGrpNames(i)) = LCase$(gVal) Then gIdx = i: Exit For
            Next i
            If gIdx = 0 Then
                nGrp = nGrp + 1
                gIdx = nGrp
                uGrpNames(gIdx) = gVal
            End If
            uGrpCnt(gIdx) = uGrpCnt(gIdx) + 1
            If pct(n) >= 0 Then
                uGrpSumPct(gIdx) = uGrpSumPct(gIdx) + pct(n)
                If fails(n) = "" Then uGrpClear(gIdx) = uGrpClear(gIdx) + 1
            End If
            If att(n) >= 0 Then
                uGrpAttSum(gIdx) = uGrpAttSum(gIdx) + att(n)
                uGrpAttN(gIdx) = uGrpAttN(gIdx) + 1
            End If
            If fails(n) <> "" Then uGrpFail(gIdx) = uGrpFail(gIdx) + 1
        End If
    Next idx

    ' Sort groups alphabetically (numeric if all are digits like Age)
    For i = 2 To nGrp
        Dim tmpN As String, tmpC As Long, tmpSP As Double, tmpCl As Long, tmpAS As Double, tmpAN As Long, tmpF As Long
        tmpN = uGrpNames(i): tmpC = uGrpCnt(i): tmpSP = uGrpSumPct(i): tmpCl = uGrpClear(i)
        tmpAS = uGrpAttSum(i): tmpAN = uGrpAttN(i): tmpF = uGrpFail(i)
        j = i - 1
        Do While j >= 1
            Dim swapIt As Boolean
            If IsNumeric(uGrpNames(j)) And IsNumeric(tmpN) Then
                swapIt = (CDbl(uGrpNames(j)) > CDbl(tmpN))
            Else
                swapIt = (LCase$(uGrpNames(j)) > LCase$(tmpN))
            End If
            If Not swapIt Then Exit Do
            uGrpNames(j + 1) = uGrpNames(j): uGrpCnt(j + 1) = uGrpCnt(j): uGrpSumPct(j + 1) = uGrpSumPct(j)
            uGrpClear(j + 1) = uGrpClear(j): uGrpAttSum(j + 1) = uGrpAttSum(j): uGrpAttN(j + 1) = uGrpAttN(j)
            uGrpFail(j + 1) = uGrpFail(j)
            j = j - 1
        Loop
        uGrpNames(j + 1) = tmpN: uGrpCnt(j + 1) = tmpC: uGrpSumPct(j + 1) = tmpSP: uGrpClear(j + 1) = tmpCl
        uGrpAttSum(j + 1) = tmpAS: uGrpAttN(j + 1) = tmpAN: uGrpFail(j + 1) = tmpF
    Next i

    ' Sort students by percentage, highest first
    For i = 1 To n
        sortIdx(i) = i
    Next i
    For i = 2 To n
        t = sortIdx(i)
        j = i - 1
        Do While j >= 1
            If pct(sortIdx(j)) >= pct(t) Then Exit Do
            sortIdx(j + 1) = sortIdx(j)
            j = j - 1
        Loop
        sortIdx(j + 1) = t
    Next i

    ' Rebuild Class_Insights sheet cleanly with Obsidian/Slate/Gold/Alabaster theme
    For i = wsI.ChartObjects.Count To 1 Step -1
        wsI.ChartObjects(i).Delete
    Next i
    On Error Resume Next
    wsI.Shapes("CI_BTN_EXPORT_PDF").Delete
    On Error GoTo CleanExit
    wsI.Cells.Clear
    wsI.Cells.Font.Name = "Segoe UI"
    wsI.Cells.Font.Size = 9.5
    wsI.Columns("A").ColumnWidth = 20
    wsI.Columns("B").ColumnWidth = 14
    wsI.Columns("C").ColumnWidth = 22
    wsI.Columns("D").ColumnWidth = 14
    wsI.Columns("E").ColumnWidth = 15
    wsI.Columns("F").ColumnWidth = 20
    wsI.Columns("G").ColumnWidth = 12
    wsI.Columns("H").ColumnWidth = 16
    wsI.Columns("I").ColumnWidth = 3

    ' Banner
    wsI.Range("A1:H1").Merge
    wsI.Range("A1").Value = "CLASS & PARAMETER INSIGHTS"
    wsI.Range("A1").Font.Size = 15
    wsI.Range("A1").Font.Bold = True
    wsI.Range("A1").Font.Color = RGB(255, 255, 255)
    wsI.Range("A1:H1").Interior.Color = clrObsidian
    wsI.Range("A1:H1").VerticalAlignment = xlCenter
    wsI.Range("A1").IndentLevel = 1
    wsI.Rows(1).RowHeight = 32
    With wsI.Range("A1:H1").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlMedium: .Color = clrGold
    End With

    wsI.Range("A2:H2").Merge
    wsI.Range("A2").Value = "Choose any parameter (Division, Department, Age, Teacher, etc.), filter, metric, and chart style."
    wsI.Range("A2").Font.Italic = True
    wsI.Range("A2").Font.Size = 8.5
    wsI.Range("A2").Font.Color = RGB(75, 85, 99)
    wsI.Range("A2:H2").Interior.Color = clrAlabaster
    wsI.Rows(2).RowHeight = 18

    ' Row 3 Control Bar
    styleList = "Column,Bar,Line,Pie,Doughnut,Area"
    metricList = "Average %,Pass Rate %,Student Count,Avg Attendance %"

    wsI.Range("A3").Value = "Group By": wsI.Range("C3").Value = "Filter"
    wsI.Range("E3").Value = "Chart Style": wsI.Range("G3").Value = "Metric"
    With wsI.Range("A3,C3,E3,G3")
        .Font.Bold = True: .Font.Color = clrObsidian: .HorizontalAlignment = xlRight: .VerticalAlignment = xlCenter
    End With
    wsI.Range("B3").Value = groupBy
    wsI.Range("D3").Value = pick
    wsI.Range("F3").Value = chartStyleName
    wsI.Range("H3").Value = metricName
    With wsI.Range("B3,D3,F3,H3")
        .Interior.Color = RGB(254, 249, 195)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Color = clrGold
        .Borders.Weight = xlThin
    End With
    wsI.Rows(3).RowHeight = 24
    wsI.Rows(4).RowHeight = 8

    On Error Resume Next
    wsI.Range("B3").Validation.Delete
    wsI.Range("B3").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=groupList
    wsI.Range("D3").Validation.Delete
    wsI.Range("D3").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=filterList
    wsI.Range("F3").Validation.Delete
    wsI.Range("F3").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=styleList
    wsI.Range("H3").Validation.Delete
    wsI.Range("H3").Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=metricList
    On Error GoTo CleanExit

    ' Export Class Insights PDF button (right above the charts)
    Set btnShp = wsI.Shapes.AddShape(msoShapeRoundedRectangle, wsI.Range("J3").Left, wsI.Range("J3").Top + 1, 165, 22)
    With btnShp
        .Name = "CI_BTN_EXPORT_PDF"
        .OnAction = "ExportClassInsightsPDF"
        .Fill.ForeColor.RGB = clrObsidian
        .Line.ForeColor.RGB = clrGold
        .Line.Weight = 1
        .Shadow.Visible = msoFalse
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.Text = "Export Class PDF"
        .TextFrame2.TextRange.Font.Name = "Segoe UI"
        .TextFrame2.TextRange.Font.Size = 9
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = clrGold
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With

    ' KPI Row (A5:H6)
    wsI.Range("A5:B5").Merge: wsI.Range("A5").Value = "Students"
    wsI.Range("C5:D5").Merge: wsI.Range("C5").Value = "Overall Average"
    wsI.Range("E5:F5").Merge: wsI.Range("E5").Value = "Cleared All Subjects"
    wsI.Range("G5:H5").Merge: wsI.Range("G5").Value = "Need Attention"
    StyleHeader wsI.Range("A5:H5")
    wsI.Range("A6:B6").Merge: wsI.Range("A6").Value = n
    wsI.Range("C6:D6").Merge: If nScored > 0 Then wsI.Range("C6").Value = sumAll / nScored
    wsI.Range("E6:F6").Merge: If nScored > 0 Then wsI.Range("E6").Value = nClear / nScored
    wsI.Range("G6:H6").Merge: wsI.Range("G6").Value = nRisk
    wsI.Range("C6,E6").NumberFormat = "0.0%"
    With wsI.Range("A6:H6")
        .Font.Size = 17: .Font.Bold = True: .Font.Color = clrObsidian
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = clrAlabaster
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = clrGold
        .Borders(xlInsideVertical).LineStyle = xlContinuous
        .Borders(xlInsideVertical).Color = clrBorder
    End With
    wsI.Rows(5).RowHeight = 20
    wsI.Rows(6).RowHeight = 32

    ' Section 1: Grouped Breakdown Table
    out = 8
    wsI.Cells(out, 1).Value = "GROUPED BREAKDOWN -- BY " & UCase$(groupBy)
    wsI.Cells(out, 1).Font.Bold = True: wsI.Cells(out, 1).Font.Color = clrObsidian
    out = out + 1
    grpHdrRow = out
    wsI.Range("A" & out & ":F" & out).Value = Array(groupBy, "Students", "Average %", "Pass Rate %", "Avg Attendance %", "Failed Count")
    StyleHeader wsI.Range("A" & out & ":F" & out)
    grpStartRow = out + 1
    For i = 1 To nGrp
        out = out + 1
        wsI.Cells(out, 1).Value = uGrpNames(i)
        wsI.Cells(out, 2).Value = uGrpCnt(i)
        If uGrpCnt(i) > 0 Then
            wsI.Cells(out, 3).Value = uGrpSumPct(i) / uGrpCnt(i)
            wsI.Cells(out, 4).Value = uGrpClear(i) / uGrpCnt(i)
        End If
        If uGrpAttN(i) > 0 Then wsI.Cells(out, 5).Value = uGrpAttSum(i) / uGrpAttN(i)
        wsI.Cells(out, 6).Value = uGrpFail(i)
        wsI.Range("C" & out & ":E" & out).NumberFormat = "0.0%"
        wsI.Range("A" & out & ":F" & out).Interior.Color = IIf(i Mod 2 = 0, clrAlabaster, RGB(255, 255, 255))
        wsI.Range("A" & out & ":F" & out).Borders.Color = clrBorder
        wsI.Range("A" & out & ":F" & out).Borders.Weight = xlThin
        wsI.Range("B" & out & ":F" & out).HorizontalAlignment = xlCenter
    Next i
    grpEndRow = out

    ' Section 2: Subject Performance Table
    out = out + 2
    wsI.Cells(out, 1).Value = "SUBJECT PERFORMANCE"
    wsI.Cells(out, 1).Font.Bold = True: wsI.Cells(out, 1).Font.Color = clrObsidian
    out = out + 1
    subHdrRow = out
    wsI.Range("A" & out & ":E" & out).Value = Array("Subject", "Students", "Average", "Highest", "Failed")
    StyleHeader wsI.Range("A" & out & ":E" & out)
    subStartRow = out + 1
    For s = 1 To nSub
        out = out + 1
        wsI.Cells(out, 1).Value = subNames(s)
        wsI.Cells(out, 2).Value = nStu(s)
        If nStu(s) > 0 Then
            wsI.Cells(out, 3).Value = sumPct(s) / nStu(s)
            wsI.Cells(out, 4).Value = hiPct(s)
        End If
        wsI.Cells(out, 5).Value = nFail(s)
        wsI.Range("C" & out & ":D" & out).NumberFormat = "0.0%"
        wsI.Range("A" & out & ":E" & out).Interior.Color = IIf(s Mod 2 = 0, clrAlabaster, RGB(255, 255, 255))
        wsI.Range("A" & out & ":E" & out).Borders.Color = clrBorder
        wsI.Range("A" & out & ":E" & out).Borders.Weight = xlThin
        wsI.Range("B" & out & ":E" & out).HorizontalAlignment = xlCenter
    Next s
    subEndRow = out

    ' Resolve Chart Style & Metric
    cType = ResolveChartType(chartStyleName)
    Select Case LCase$(metricName)
        Case "pass rate %": chartValCol = 4: chartSeriesTitle = "Pass Rate %": chartNumFmt = "0.0%"
        Case "student count": chartValCol = 2: chartSeriesTitle = "Students": chartNumFmt = "0"
        Case "avg attendance %": chartValCol = 5: chartSeriesTitle = "Avg Attendance %": chartNumFmt = "0.0%"
        Case Else: chartValCol = 3: chartSeriesTitle = "Average %": chartNumFmt = "0.0%"
    End Select

    ' Chart 1: Selected Metric by Selected Parameter
    On Error Resume Next
    If nGrp > 0 Then
        Set chObj = wsI.ChartObjects.Add(wsI.Range("J5").Left, wsI.Range("J5").Top, 460, 250)
        StyleInsightChart chObj.Chart, cType, _
            wsI.Range(wsI.Cells(grpStartRow, chartValCol), wsI.Cells(grpEndRow, chartValCol)), _
            wsI.Range(wsI.Cells(grpStartRow, 1), wsI.Cells(grpEndRow, 1)), _
            chartSeriesTitle & " by " & groupBy, chartSeriesTitle, clrSlate, clrGold, chartNumFmt
    End If

    ' Chart 2: Average Score by Subject
    If nSub > 0 Then
        Set ch2 = wsI.ChartObjects.Add(wsI.Range("J20").Left, wsI.Range("J20").Top, 460, 250)
        StyleInsightChart ch2.Chart, cType, _
            wsI.Range("C" & subStartRow & ":C" & subEndRow), _
            wsI.Range("A" & subStartRow & ":A" & subEndRow), _
            "Average Score by Subject", "Average %", clrObsidian, clrGold, "0.0%"
    End If
    On Error GoTo CleanExit

CleanExit:
    If Err.Number <> 0 Then MsgBox "Class Insights error #" & Err.Number & ": " & Err.Description, vbExclamation
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If Not wsI Is Nothing Then
        wsI.Visible = xlSheetVisible
        wsI.Activate
    End If
End Sub

Private Function ResolveGroupValue(ByVal idx As Long, ByVal grpCol As Long, ByVal isVirtualAge As Boolean, ByVal groupBy As String) As String
    Dim rawV As Variant, dt As Date, ageY As Long
    If LCase$(groupBy) = "division" Then
        ResolveGroupValue = DivOf(idx)
        Exit Function
    End If
    If grpCol <= 0 Then Exit Function
    rawV = cData(idx, grpCol)
    If IsError(rawV) Or IsEmpty(rawV) Then Exit Function
    If isVirtualAge Then
        If IsDate(rawV) Then
            dt = CDate(rawV)
            ageY = DateDiff("yyyy", dt, Date)
            If DateSerial(Year(Date), Month(dt), Day(dt)) > Date Then ageY = ageY - 1
            If ageY > 0 And ageY < 120 Then ResolveGroupValue = CStr(ageY)
        End If
    Else
        ResolveGroupValue = Trim$(CStr(rawV))
    End If
End Function

Private Function ResolveChartType(ByVal styleName As String) As XlChartType
    Select Case LCase$(Trim$(styleName))
        Case "bar": ResolveChartType = xlBarClustered
        Case "line": ResolveChartType = xlLineMarkers
        Case "pie": ResolveChartType = xlPie
        Case "doughnut": ResolveChartType = xlDoughnut
        Case "area": ResolveChartType = xlArea
        Case Else: ResolveChartType = xlColumnClustered
    End Select
End Function

Private Sub StyleInsightChart(ByVal ch As Chart, ByVal cType As XlChartType, _
                              ByVal valRng As Range, ByVal xRng As Range, _
                              ByVal titleTxt As String, ByVal seriesName As String, _
                              ByVal barClr As Long, ByVal accentClr As Long, ByVal numFmt As String)
    Dim ser As Series
    With ch
        .ChartType = cType
        Set ser = .SeriesCollection.NewSeries
        ser.Name = seriesName
        ser.Values = valRng
        ser.XValues = xRng
        .HasTitle = True
        .ChartTitle.Text = titleTxt
        .ChartTitle.Font.Name = "Segoe UI"
        .ChartTitle.Font.Size = 11
        .ChartTitle.Font.Bold = True
        .ChartTitle.Font.Color = RGB(17, 24, 39)
        .HasLegend = (cType = xlPie Or cType = xlDoughnut)
        If .HasLegend Then .Legend.Position = xlLegendPositionRight
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ChartArea.Format.Line.ForeColor.RGB = accentClr
        .ChartArea.Format.Line.Weight = 1
        If cType <> xlPie And cType <> xlDoughnut Then
            .PlotArea.Format.Fill.ForeColor.RGB = RGB(248, 247, 243)
            ser.Format.Fill.ForeColor.RGB = barClr
            ser.Format.Line.ForeColor.RGB = accentClr
            .Axes(xlValue).TickLabels.NumberFormat = numFmt
            .Axes(xlValue).TickLabels.Font.Name = "Segoe UI"
            .Axes(xlValue).TickLabels.Font.Size = 8.5
            .Axes(xlCategory).TickLabels.Font.Name = "Segoe UI"
            .Axes(xlCategory).TickLabels.Font.Size = 8.5
        Else
            ser.HasDataLabels = True
            ser.DataLabels.ShowPercentage = True
            ser.DataLabels.ShowValue = False
        End If
    End With
End Sub

Public Sub ExportClassInsightsPDF()
    Dim wsI As Worksheet, wsP As Worksheet
    Dim savePath As Variant, defaultName As String
    Dim groupBy As String, pick As String, chartStyleName As String, metricName As String
    Dim lastR As Long, r As Long, outR As Long, k As Long
    Dim chObj As ChartObject, pic As Shape, chartLeft As Double, chartTop As Double
    Dim clrObsidian As Long, clrSlate As Long, clrGold As Long, clrAlabaster As Long, clrBorder As Long
    Dim prevCalc As XlCalculation, errNum As Long, errTxt As String

    clrObsidian = RGB(17, 24, 39)
    clrSlate = RGB(30, 41, 59)
    clrGold = RGB(180, 145, 75)
    clrAlabaster = RGB(248, 247, 243)
    clrBorder = RGB(214, 209, 196)

    On Error Resume Next
    Set wsI = ThisWorkbook.Worksheets(SH_INS)
    On Error GoTo 0
    If wsI Is Nothing Then
        Call BuildClassInsights
        On Error Resume Next
        Set wsI = ThisWorkbook.Worksheets(SH_INS)
        On Error GoTo 0
        If wsI Is Nothing Then Exit Sub
    End If

    groupBy = Trim$(CStr(wsI.Range("B3").Value)): If groupBy = "" Then groupBy = "Division"
    pick = Trim$(CStr(wsI.Range("D3").Value)): If pick = "" Then pick = "All"
    chartStyleName = Trim$(CStr(wsI.Range("F3").Value)): If chartStyleName = "" Then chartStyleName = "Column"
    metricName = Trim$(CStr(wsI.Range("H3").Value)): If metricName = "" Then metricName = "Average %"

    defaultName = "Class_Insights_" & Replace(groupBy, " ", "_") & "_" & Format$(Date, "yyyy-mm-dd") & ".pdf"
    If Len(ThisWorkbook.Path) > 0 Then defaultName = ThisWorkbook.Path & "\" & defaultName
    savePath = Application.GetSaveAsFilename(InitialFileName:=defaultName, _
                                             FileFilter:="PDF Files (*.pdf), *.pdf", _
                                             Title:="Save Class Insights Report PDF")
    If VarType(savePath) = vbBoolean Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    prevCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    On Error GoTo CleanExit

    On Error Resume Next
    ThisWorkbook.Worksheets("__ClassInsights_PDF_Temp").Delete
    On Error GoTo CleanExit
    Set wsP = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsP.Name = "__ClassInsights_PDF_Temp"
    wsP.Cells.Font.Name = "Segoe UI"
    wsP.Cells.Font.Size = 9.5
    wsP.Cells.Interior.Color = RGB(255, 255, 255)

    wsP.Columns("A").ColumnWidth = 22
    wsP.Columns("B").ColumnWidth = 14
    wsP.Columns("C").ColumnWidth = 22
    wsP.Columns("D").ColumnWidth = 15
    wsP.Columns("E").ColumnWidth = 16
    wsP.Columns("F").ColumnWidth = 22

    ' Header banner matching Project Dashboard theme
    wsP.Range("A1:F1").Merge
    wsP.Range("A1").Value = "CLASS INSIGHTS ANALYTICS REPORT"
    wsP.Range("A1").Font.Size = 17
    wsP.Range("A1").Font.Bold = True
    wsP.Range("A1").Font.Color = RGB(255, 255, 255)
    wsP.Range("A1:F1").Interior.Color = clrObsidian
    wsP.Range("A1:F1").VerticalAlignment = xlCenter
    wsP.Range("A1").IndentLevel = 1
    wsP.Rows(1).RowHeight = 36
    With wsP.Range("A1:F1").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlMedium: .Color = clrGold
    End With

    wsP.Range("A2:F2").Merge
    wsP.Range("A2").Value = "Group By: " & groupBy & "   |   Filter: " & pick & "   |   Metric: " & metricName & _
                            "   |   Chart Style: " & chartStyleName & "   |   Generated: " & Format$(Date, "dd mmm yyyy")
    wsP.Range("A2").Font.Size = 8.5
    wsP.Range("A2").Font.Color = RGB(75, 85, 99)
    wsP.Range("A2:F2").Interior.Color = clrAlabaster
    wsP.Range("A2:F2").VerticalAlignment = xlCenter
    wsP.Range("A2").IndentLevel = 1
    wsP.Rows(2).RowHeight = 18
    wsP.Rows(3).RowHeight = 8

    ' Copy KPI summary + all tables from Class_Insights (A5:F...)
    lastR = wsI.Cells(wsI.Rows.Count, 1).End(xlUp).Row
    If lastR < 6 Then lastR = 6

    ' KPI Block
    wsP.Range("A4:F4").Value = Array("Students", "", "Overall Average", "", "Cleared All", "Need Attention")
    wsP.Range("A4:B4").Merge: wsP.Range("C4:D4").Merge
    StyleHeader wsP.Range("A4:F4")
    wsP.Range("A5:B5").Merge: wsP.Range("A5").Value = wsI.Range("A6").Value
    wsP.Range("C5:D5").Merge: wsP.Range("C5").Value = wsI.Range("C6").Value: wsP.Range("C5").NumberFormat = "0.0%"
    wsP.Range("E5").Value = wsI.Range("E6").Value: wsP.Range("E5").NumberFormat = "0.0%"
    wsP.Range("F5").Value = wsI.Range("G6").Value
    With wsP.Range("A5:F5")
        .Font.Size = 15: .Font.Bold = True: .Font.Color = clrObsidian
        .HorizontalAlignment = xlCenter: .VerticalAlignment = xlCenter
        .Interior.Color = clrAlabaster
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = clrGold
        .Borders(xlInsideVertical).LineStyle = xlContinuous
        .Borders(xlInsideVertical).Color = clrBorder
    End With
    wsP.Rows(4).RowHeight = 18
    wsP.Rows(5).RowHeight = 28

    ' Embed both charts as high-clarity bitmaps side-by-side right below KPIs
    outR = 7
    If wsI.ChartObjects.Count > 0 Then
        wsP.Rows(6).RowHeight = 8
        wsP.Cells(outR, 1).Value = "VISUAL CHARTS (" & UCase$(chartStyleName) & ")"
        wsP.Cells(outR, 1).Font.Bold = True: wsP.Cells(outR, 1).Font.Color = clrObsidian
        outR = outR + 1
        chartTop = wsP.Rows(outR).Top
        chartLeft = wsP.Range("A" & outR).Left
        For k = 1 To wsI.ChartObjects.Count
            Set chObj = wsI.ChartObjects(k)
            chObj.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
            wsP.Paste Destination:=wsP.Cells(outR, IIf(k = 1, 1, 4))
            Set pic = wsP.Shapes(wsP.Shapes.Count)
            pic.LockAspectRatio = msoTrue
            pic.Width = IIf(wsI.ChartObjects.Count = 1, 480, 265)
            pic.Top = chartTop + 2
            pic.Left = IIf(k = 1, chartLeft, wsP.Range("D" & outR).Left)
            If k >= 2 Then Exit For
        Next k
        outR = outR + 11
    End If

    ' Copy all table rows cleanly from Row 8 onward
    wsI.Range("A8:F" & lastR).Copy
    wsP.Cells(outR, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
    wsP.Cells(outR, 1).PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    ' Page setup: A4 Portrait, multi-page natural flow, crisp footer
    With wsP.PageSetup
        .Orientation = xlPortrait
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .TopMargin = Application.InchesToPoints(0.4)
        .BottomMargin = Application.InchesToPoints(0.5)
        .HeaderMargin = Application.InchesToPoints(0.2)
        .FooterMargin = Application.InchesToPoints(0.2)
        .LeftFooter = "Project Dashboard v0.0.6  |  Class Insights Report"
        .RightFooter = "Page &P of &N"
    End With
    wsP.PageSetup.PrintArea = "A1:F" & wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row

    wsP.ExportAsFixedFormat Type:=xlTypePDF, Filename:=CStr(savePath), Quality:=xlQualityStandard, _
                            IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=False

    MsgBox "Class Insights PDF exported successfully:" & vbCrLf & CStr(savePath), vbInformation, "Export PDF"

CleanExit:
    errNum = Err.Number: errTxt = Err.Description
    On Error Resume Next
    If Not wsP Is Nothing Then wsP.Delete
    Application.CutCopyMode = False
    Application.Calculation = prevCalc
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If errNum <> 0 Then MsgBox "Class Insights PDF error #" & errNum & ": " & errTxt, vbExclamation, "Export PDF"
End Sub

Private Sub StyleHeader(ByVal rng As Range)
    rng.Interior.Color = RGB(30, 41, 59)
    rng.Font.Color = RGB(255, 255, 255)
    rng.Font.Bold = True
    rng.HorizontalAlignment = xlCenter
    rng.VerticalAlignment = xlCenter
End Sub
