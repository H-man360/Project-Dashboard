Attribute VB_Name = "BinaryAttendance"
Option Explicit

' =============================================================================
' BINARY ATTENDANCE IMPORTER (1 = Present, 0 = Absent)
' Handles real college teacher muster workbooks WITHOUT reformatting:
'   - Works when Theory & Practical are on SEPARATE TABS in the same workbook.
'   - Works when Theory & Practical are SIDE-BY-SIDE on the same sheet
'     (detects "Theory"/"Th"/"Lect" vs "Prac"/"Lab"/"Pr" in headers OR the
'     merged banner row directly above the header row).
'   - Auto-registers "<Subject>_Theory" and "<Subject>_Practical" as
'     "Attendance" in Alias_Map and refreshes Master_Sheet Section 7 live.
' =============================================================================
Public Sub ImportBinaryAttendanceMuster(Optional ByVal preselectedPath As String = "")
    Dim fd As FileDialog
    Dim filePath As String
    Dim wbSrc As Workbook, wsSrc As Worksheet
    Dim wsDB As Worksheet, wsAlias As Worksheet
    Dim subj As String
    Dim hdrRow As Long, lastSrcR As Long, lastSrcC As Long
    Dim idColSrc As Long, divColSrc As Long, rollColSrc As Long, nameColSrc As Long
    Dim thCols() As Long, thCount As Long
    Dim prCols() As Long, prCount As Long
    Dim r As Long, c As Long
    Dim dbLastR As Long, dbLastC As Long, dbHdrRow As Long
    Dim dbIDCol As Long, dbDivCol As Long, dbRollCol As Long
    Dim thTargetCol As Long, prTargetCol As Long
    Dim thHdr As String, prHdr As String
    Dim sheetTag As String, colType As String
    Dim thTotalUsed As Long, prTotalUsed As Long
    Dim sheetsProcessed As Long
    Dim totalThUpdated As Long, totalPrUpdated As Long, totalUnmatched As Long
    Dim summaryMsg As String

    Set wsDB = Worksheets("Student_DB")
    Set wsAlias = Worksheets("Alias_Map")
    dbHdrRow = 4

    ' 1. Use preselected file path (from Import Data auto-detect) or pick file
    If Len(Trim$(preselectedPath)) > 0 Then
        filePath = preselectedPath
    Else
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        With fd
            .title = "Select Teacher Binary Attendance Muster (Theory & Practical)"
            .Filters.Clear
            .Filters.Add "Excel / CSV Files", "*.xlsx; *.xlsm; *.xls; *.csv"
            .AllowMultiSelect = False
            If .Show <> -1 Then Exit Sub
            filePath = .SelectedItems(1)
        End With
    End If

    ' 2. Auto-detect Subject per tab (falls back to single prompt ONLY for generic tab names)
    Dim tabSubj As String, fallbackSubj As String
    fallbackSubj = ""

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo CleanExit

    Set wbSrc = Workbooks.Open(Filename:=filePath, ReadOnly:=True)

    dbLastC = wsDB.Cells(dbHdrRow, wsDB.Columns.Count).End(xlToLeft).Column
    dbLastR = wsDB.Cells(wsDB.Rows.Count, 1).End(xlUp).Row
    If dbLastR < dbHdrRow + 1 Then dbLastR = wsDB.Cells(wsDB.Rows.Count, 2).End(xlUp).Row

    dbIDCol = FindHeaderInRow(wsDB, dbHdrRow, dbLastC, Array("studentid", "sid", "student id"))
    dbDivCol = FindHeaderInRow(wsDB, dbHdrRow, dbLastC, Array("division", "div", "sec", "section"))
    dbRollCol = FindHeaderInRow(wsDB, dbHdrRow, dbLastC, Array("rollno", "roll no", "roll", "r.no", "rno"))

    sheetsProcessed = 0
    totalThUpdated = 0
    totalPrUpdated = 0
    totalUnmatched = 0
    summaryMsg = ""

    For Each wsSrc In wbSrc.Worksheets
        lastSrcC = wsSrc.UsedRange.Columns.Count + wsSrc.UsedRange.Column - 1
        If lastSrcC < 2 Then GoTo NextSheet

        hdrRow = DetectHeaderRow(wsSrc, lastSrcC)
        If hdrRow = 0 Then GoTo NextSheet

        lastSrcR = hdrRow
        For c = 1 To lastSrcC
            r = wsSrc.Cells(wsSrc.Rows.Count, c).End(xlUp).Row
            If r > lastSrcR Then lastSrcR = r
        Next c
        If lastSrcR <= hdrRow Then GoTo NextSheet

        idColSrc = FindHeaderInRow(wsSrc, hdrRow, lastSrcC, Array("studentid", "sid", "student id", "enrollment", "prn", "id"))
        divColSrc = FindHeaderInRow(wsSrc, hdrRow, lastSrcC, Array("division", "div", "sec", "section", "batch"))
        rollColSrc = FindHeaderInRow(wsSrc, hdrRow, lastSrcC, Array("rollno", "roll no", "roll", "r.no", "rno", "srno", "sr"))
        nameColSrc = FindHeaderInRow(wsSrc, hdrRow, lastSrcC, Array("studentname", "fullname", "name"))
        If idColSrc = 0 And rollColSrc = 0 Then GoTo NextSheet

        ' Default type from sheet tab name ("Practical"/"Lab" vs "Theory")
        sheetTag = ClassifyTypeText(wsSrc.Name)
        If sheetTag = "" Then sheetTag = "Theory"

        ' Sort every detected binary (0/1) column into Theory vs Practical
        thCount = 0
        prCount = 0
        For c = 1 To lastSrcC
            If c <> idColSrc And c <> divColSrc And c <> rollColSrc And c <> nameColSrc Then
                If IsBinaryLectureColumn(wsSrc, hdrRow, lastSrcR, c) Then
                    colType = ClassifyColumnType(wsSrc, hdrRow, c, sheetTag)
                    If colType = "Practical" Then
                        prCount = prCount + 1
                        ReDim Preserve prCols(1 To prCount)
                        prCols(prCount) = c
                    Else
                        thCount = thCount + 1
                        ReDim Preserve thCols(1 To thCount)
                        thCols(thCount) = c
                    End If
                End If
            End If
        Next c

        If thCount = 0 And prCount = 0 Then GoTo NextSheet

        ' Extract Subject name directly from this tab name (multi-subject one-click mode)
        tabSubj = ExtractSubjectFromTabName(wsSrc.Name)
        If tabSubj = "" Then
            If fallbackSubj = "" Then
                Application.ScreenUpdating = True
                fallbackSubj = Trim$(InputBox("Could not detect subject from tab '" & wsSrc.Name & "'." & vbCrLf & _
                                              "Enter Subject Name (e.g. Maths, Physics, BEE, C_Prog, EG):", _
                                              "Binary Attendance Import"))
                Application.ScreenUpdating = False
                If fallbackSubj = "" Then GoTo NextSheet
                fallbackSubj = Replace(fallbackSubj, " ", "_")
            End If
            tabSubj = fallbackSubj
        End If
        subj = tabSubj
        thHdr = subj & "_Theory"
        prHdr = subj & "_Practical"

        sheetsProcessed = sheetsProcessed + 1

        If thCount > 0 Then
            thTargetCol = GetOrAddDBCol(wsDB, dbHdrRow, dbLastC, thHdr)
            RegisterAttendanceAlias wsAlias, thHdr
            thTotalUsed = thCount
            Call ImportColumnGroup(wsSrc, hdrRow, lastSrcR, idColSrc, divColSrc, rollColSrc, _
                                   thCols, thCount, thTotalUsed, _
                                   wsDB, dbHdrRow + 1, dbLastR, dbIDCol, dbDivCol, dbRollCol, _
                                   thTargetCol, totalThUpdated, totalUnmatched)
            summaryMsg = summaryMsg & vbCrLf & "  - " & wsSrc.Name & " -> " & thHdr & " (" & thCount & " lectures)"
        End If

        If prCount > 0 Then
            prTargetCol = GetOrAddDBCol(wsDB, dbHdrRow, dbLastC, prHdr)
            RegisterAttendanceAlias wsAlias, prHdr
            prTotalUsed = prCount
            Call ImportColumnGroup(wsSrc, hdrRow, lastSrcR, idColSrc, divColSrc, rollColSrc, _
                                   prCols, prCount, prTotalUsed, _
                                   wsDB, dbHdrRow + 1, dbLastR, dbIDCol, dbDivCol, dbRollCol, _
                                   prTargetCol, totalPrUpdated, totalUnmatched)
            summaryMsg = summaryMsg & vbCrLf & "  - " & wsSrc.Name & " -> " & prHdr & " (" & prCount & " practicals)"
        End If
NextSheet:
    Next wsSrc

    wbSrc.Close SaveChanges:=False
    Set wbSrc = Nothing

    If sheetsProcessed = 0 Then
        MsgBox "No binary (1 / 0) attendance columns were found in this workbook.", vbExclamation, "Binary Attendance"
        GoTo CleanExit
    End If

    If Trim$(CStr(Worksheets("Master_Sheet").Range("B5").Value)) <> "" Then
        On Error Resume Next
        Application.Run "LookupStudent"
        On Error GoTo CleanExit
    End If

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox "Binary attendance import complete!" & vbCrLf & _
           summaryMsg & vbCrLf & vbCrLf & _
           "Theory rows updated: " & totalThUpdated & vbCrLf & _
           "Practical rows updated: " & totalPrUpdated & vbCrLf & _
           "Unmatched rows skipped: " & totalUnmatched, vbInformation, "Binary Attendance"
    Exit Sub

CleanExit:
    If Not wbSrc Is Nothing Then
        On Error Resume Next
        wbSrc.Close SaveChanges:=False
        On Error GoTo 0
    End If
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Binary attendance import error #" & Err.Number & ": " & Err.Description, vbExclamation, "Binary Attendance"
    End If
End Sub

Public Sub AddImportAttendanceButton()
    Dim wsM As Worksheet
    Dim btn As Shape
    Dim btnLeft As Double, btnTop As Double, btnW As Double, btnH As Double

    Set wsM = Worksheets("Master_Sheet")

    On Error Resume Next
    wsM.Shapes("PD_BTN_ATT").Delete
    On Error GoTo 0

    wsM.Rows(15).RowHeight = 26
    wsM.Rows(16).RowHeight = 8

    btnLeft = wsM.Range("J15").Left
    btnTop = wsM.Range("J15").Top + 1
    btnW = wsM.Range("J15:N15").Width
    btnH = 24

    Set btn = wsM.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop, btnW, btnH)
    With btn
        .Name = "PD_BTN_ATT"
        .OnAction = "ImportBinaryAttendanceMuster"
        .Fill.ForeColor.RGB = RGB(17, 94, 89)
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(180, 145, 75)
        .Line.Weight = 1
        .Shadow.Visible = msoFalse
        .TextFrame2.TextRange.Text = "Import Attendance (1/0)"
        .TextFrame2.TextRange.Font.Name = "Segoe UI"
        .TextFrame2.TextRange.Font.Size = 9
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With

    MsgBox "Added 'Import Attendance (1/0)' button at J15:N15!", vbInformation
End Sub

Private Sub ImportColumnGroup(ByVal wsSrc As Worksheet, ByVal hdrRow As Long, ByVal lastSrcR As Long, _
                              ByVal idColSrc As Long, ByVal divColSrc As Long, ByVal rollColSrc As Long, _
                              ByRef cols() As Long, ByVal colCount As Long, ByVal totalConducted As Long, _
                              ByVal wsDB As Worksheet, ByVal dbStartR As Long, ByVal dbLastR As Long, _
                              ByVal dbIDCol As Long, ByVal dbDivCol As Long, ByVal dbRollCol As Long, _
                              ByVal targetColDB As Long, ByRef updatedCnt As Long, ByRef unmatchedCnt As Long)
    Dim r As Long, k As Long
    Dim srcID As String, srcDiv As String, srcRoll As String
    Dim cellVal As Variant, attended As Long, rowCond As Long
    Dim pct As Double, matchR As Long

    For r = hdrRow + 1 To lastSrcR
        srcID = ""
        srcDiv = ""
        srcRoll = ""
        If idColSrc > 0 Then srcID = Trim$(CStr(wsSrc.Cells(r, idColSrc).Value))
        If divColSrc > 0 Then srcDiv = Trim$(CStr(wsSrc.Cells(r, divColSrc).Value))
        If rollColSrc > 0 Then srcRoll = Trim$(CStr(wsSrc.Cells(r, rollColSrc).Value))
        If srcID = "" And srcRoll = "" Then GoTo NextRow

        attended = 0
        rowCond = 0
        For k = 1 To colCount
            cellVal = wsSrc.Cells(r, cols(k)).Value
            If Trim$(CStr(cellVal)) <> "" And IsNumeric(cellVal) Then
                If CDbl(cellVal) = 1 Then
                    attended = attended + 1
                    rowCond = rowCond + 1
                ElseIf CDbl(cellVal) = 0 Then
                    rowCond = rowCond + 1
                End If
            End If
        Next k

        If totalConducted > 0 Then
            pct = CDbl(attended) / CDbl(totalConducted)
        ElseIf rowCond > 0 Then
            pct = CDbl(attended) / CDbl(rowCond)
        Else
            pct = 0
        End If
        If pct > 1 Then pct = 1

        matchR = MatchStudentRow(wsDB, dbStartR, dbLastR, dbIDCol, dbDivCol, dbRollCol, srcID, srcDiv, srcRoll)
        If matchR > 0 Then
            wsDB.Cells(matchR, targetColDB).Value = pct
            wsDB.Cells(matchR, targetColDB).NumberFormat = "0.0%"
            updatedCnt = updatedCnt + 1
        Else
            unmatchedCnt = unmatchedCnt + 1
        End If
NextRow:
    Next r
End Sub

Private Function ClassifyColumnType(ByVal ws As Worksheet, ByVal hdrRow As Long, _
                                    ByVal colIdx As Long, ByVal defaultType As String) As String
    Dim hdrTxt As String, aboveTxt As String, res As String
    Dim bannerCell As Range

    hdrTxt = CStr(ws.Cells(hdrRow, colIdx).Value)
    res = ClassifyTypeText(hdrTxt)
    If res <> "" Then
        ClassifyColumnType = res
        Exit Function
    End If

    If hdrRow > 1 Then
        Set bannerCell = ws.Cells(hdrRow - 1, colIdx)
        If bannerCell.MergeCells Then
            aboveTxt = CStr(bannerCell.MergeArea.Cells(1, 1).Value)
        Else
            aboveTxt = CStr(bannerCell.Value)
        End If
        res = ClassifyTypeText(aboveTxt)
        If res <> "" Then
            ClassifyColumnType = res
            Exit Function
        End If
    End If

    ClassifyColumnType = defaultType
End Function

Private Function ClassifyTypeText(ByVal rawTxt As String) As String
    Dim dictRes As String
    On Error Resume Next
    dictRes = ClassifyByDict(rawTxt, "Attendance_Type", "")
    On Error GoTo 0
    If dictRes <> "" Then
        ClassifyTypeText = dictRes
        Exit Function
    End If
    ' Safe fallback if Detection_Dict sheet has not been created yet
    Dim t As String
    t = " " & LCase$(Trim$(Replace(Replace(rawTxt, "_", " "), "-", " "))) & " "
    If InStr(t, "prac") > 0 Or InStr(t, " lab ") > 0 Or InStr(t, " pr ") > 0 _
       Or InStr(t, "tutorial") > 0 Then
        ClassifyTypeText = "Practical"
    ElseIf InStr(t, "theory") > 0 Or InStr(t, " th ") > 0 Or InStr(t, "lect") > 0 Then
        ClassifyTypeText = "Theory"
    Else
        ClassifyTypeText = ""
    End If
End Function

Private Function GetOrAddDBCol(ByVal wsDB As Worksheet, ByVal hdrRow As Long, _
                               ByRef dbLastC As Long, ByVal hdrName As String) As Long
    Dim c As Long
    c = FindExactHeader(wsDB, hdrRow, dbLastC, hdrName)
    If c = 0 Then
        dbLastC = dbLastC + 1
        c = dbLastC
        wsDB.Cells(hdrRow, c).Value = hdrName
    End If
    GetOrAddDBCol = c
End Function

Private Function DetectHeaderRow(ByVal ws As Worksheet, ByVal maxC As Long) As Long
    Dim r As Long, c As Long, score As Long
    Dim txt As String
    For r = 1 To 15
        score = 0
        For c = 1 To maxC
            txt = LCase$(Trim$(Replace(Replace(CStr(ws.Cells(r, c).Value), "_", " "), "-", " ")))
            If txt = "sid" Or txt = "id" Or InStr(txt, "student id") > 0 Or txt = "studentid" _
               Or InStr(txt, "prn") > 0 Or InStr(txt, "enrollment") > 0 _
               Or txt = "roll" Or InStr(txt, "roll no") > 0 Or txt = "r.no" Or txt = "rno" _
               Or txt = "name" Or InStr(txt, "student name") > 0 Or InStr(txt, "full name") > 0 _
               Or txt = "div" Or InStr(txt, "division") > 0 Or txt = "sec" Or txt = "section" Then
                score = score + 1
            End If
        Next c
        If score >= 2 Then
            DetectHeaderRow = r
            Exit Function
        End If
    Next r
End Function

Private Function IsBinaryLectureColumn(ByVal ws As Worksheet, ByVal hdrRow As Long, _
                                       ByVal lastR As Long, ByVal colIdx As Long) As Boolean
    Dim r As Long, hdr As String
    Dim validCount As Long, nonBinCount As Long
    Dim v As Variant

    hdr = LCase$(Trim$(CStr(ws.Cells(hdrRow, colIdx).Value)))
    If hdr = "" Then Exit Function
    Dim isSkip As Boolean
    On Error Resume Next
    isSkip = MatchesDictRule(hdr, "Attendance_Skip", "Skip", False)
    On Error GoTo 0
    If isSkip Then Exit Function
    If InStr(hdr, "total") > 0 Or InStr(hdr, "percent") > 0 Or InStr(hdr, "%") > 0 _
       Or InStr(hdr, "avg") > 0 Or InStr(hdr, "sum") > 0 Or InStr(hdr, "remark") > 0 Then
        Exit Function
    End If

    validCount = 0
    nonBinCount = 0
    For r = hdrRow + 1 To lastR
        v = ws.Cells(r, colIdx).Value
        If Trim$(CStr(v)) <> "" Then
            If IsNumeric(v) Then
                If CDbl(v) = 0 Or CDbl(v) = 1 Then
                    validCount = validCount + 1
                Else
                    nonBinCount = nonBinCount + 1
                    Exit For
                End If
            Else
                nonBinCount = nonBinCount + 1
                Exit For
            End If
        End If
    Next r

    IsBinaryLectureColumn = (validCount >= 1 And nonBinCount = 0)
End Function

Private Function FindHeaderInRow(ByVal ws As Worksheet, ByVal hdrRow As Long, _
                                 ByVal maxC As Long, ByVal aliases As Variant) As Long
    Dim c As Long, i As Long
    Dim hNorm As String
    For c = 1 To maxC
        hNorm = LCase$(Trim$(Replace(Replace(CStr(ws.Cells(hdrRow, c).Value), "_", ""), " ", "")))
        For i = LBound(aliases) To UBound(aliases)
            If hNorm = Replace(CStr(aliases(i)), " ", "") Then
                FindHeaderInRow = c
                Exit Function
            End If
        Next i
    Next c
End Function

Private Function FindExactHeader(ByVal ws As Worksheet, ByVal hdrRow As Long, _
                                 ByVal maxC As Long, ByVal target As String) As Long
    Dim c As Long
    Dim tNorm As String
    tNorm = LCase$(Trim$(target))
    For c = 1 To maxC
        If LCase$(Trim$(CStr(ws.Cells(hdrRow, c).Value))) = tNorm Then
            FindExactHeader = c
            Exit Function
        End If
    Next c
End Function

Private Function MatchStudentRow(ByVal wsDB As Worksheet, ByVal startR As Long, ByVal lastR As Long, _
                                 ByVal idCol As Long, ByVal divCol As Long, ByVal rollCol As Long, _
                                 ByVal srcID As String, ByVal srcDiv As String, ByVal srcRoll As String) As Long
    Dim r As Long
    Dim dbID As String, dbDiv As String, dbRoll As String
    Dim sIDNorm As String, sDivNorm As String, sRollNorm As String

    sIDNorm = UCase$(Trim$(Replace(srcID, "-", "")))
    sDivNorm = UCase$(Trim$(srcDiv))
    sRollNorm = CStr(val(srcRoll))

    For r = startR To lastR
        If idCol > 0 And sIDNorm <> "" Then
            dbID = UCase$(Trim$(Replace(CStr(wsDB.Cells(r, idCol).Value), "-", "")))
            If dbID = sIDNorm Then
                MatchStudentRow = r
                Exit Function
            End If
        End If
        If divCol > 0 And rollCol > 0 And sRollNorm <> "0" Then
            dbDiv = UCase$(Trim$(CStr(wsDB.Cells(r, divCol).Value)))
            dbRoll = CStr(val(CStr(wsDB.Cells(r, rollCol).Value)))
            If dbRoll = sRollNorm And (sDivNorm = "" Or dbDiv = sDivNorm) Then
                MatchStudentRow = r
                Exit Function
            End If
        End If
    Next r
End Function

Private Sub RegisterAttendanceAlias(ByVal wsAlias As Worksheet, ByVal colName As String)
    Dim lastR As Long, r As Long
    lastR = wsAlias.Cells(wsAlias.Rows.Count, 1).End(xlUp).Row
    If lastR < 4 Then lastR = 4
    For r = 5 To lastR
        If LCase$(Trim$(CStr(wsAlias.Cells(r, 1).Value))) = LCase$(Trim$(colName)) Then
            wsAlias.Cells(r, 2).Value = "Attendance"
            Exit Sub
        End If
    Next r
    lastR = lastR + 1
    wsAlias.Cells(lastR, 1).Value = colName
    wsAlias.Cells(lastR, 2).Value = "Attendance"
    wsAlias.Cells(lastR, 3).Value = "Percentage"
    wsAlias.Cells(lastR, 5).Value = "Imported from binary (1/0) muster"
End Sub

' =============================================================================
' AUTO-DETECT SUBJECT FROM TAB NAME (Supports multi-subject workbooks in 1 click)
' Examples:
'   "Maths_Theory" -> "Maths"
'   "C_Prog_Practical" -> "C_Prog"
'   "Physics Lab" -> "Physics"
'   "Sheet1" / "Theory" / "Practical" -> "" (triggers single fallback prompt)
' =============================================================================
Private Function ExtractSubjectFromTabName(ByVal tabName As String) As String
    Dim s As String, tokens() As String, outTok() As String
    Dim i As Long, cnt As Long, low As String

    s = Trim$(tabName)
    s = Replace(s, "-", "_")
    s = Replace(s, " ", "_")
    Do While InStr(s, "__") > 0
        s = Replace(s, "__", "_")
    Loop

    If s = "" Then Exit Function
    tokens = Split(s, "_")
    cnt = 0

    For i = LBound(tokens) To UBound(tokens)
        low = LCase$(Trim$(tokens(i)))
        Select Case low
            Case "", "theory", "practical", "prac", "lab", "th", "pr", _
                 "lect", "lecture", "lec", "tut", "tutorial", _
                 "attendance", "attend", "att", "muster", "sheet", "data"
                ' Strip mode / generic suffix
            Case Else
                ' Skip generic Sheet1 / Sheet2 / Tab1
                If Left$(low, 5) = "sheet" And IsNumeric(Mid$(low, 6)) Then
                ElseIf Left$(low, 3) = "tab" And IsNumeric(Mid$(low, 4)) Then
                Else
                    cnt = cnt + 1
                    ReDim Preserve outTok(0 To cnt - 1)
                    outTok(cnt - 1) = Trim$(tokens(i))
                End If
        End Select
    Next i

    If cnt > 0 Then
        ExtractSubjectFromTabName = Join(outTok, "_")
    Else
        ExtractSubjectFromTabName = ""
    End If
End Function
