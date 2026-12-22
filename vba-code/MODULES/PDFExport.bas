Attribute VB_Name = "PDFExport"
Option Explicit

Public Sub ExportStudentReportPDF()
    Dim wsM As Worksheet, wsP As Worksheet
    Dim shp As Shape, picCopy As Shape
    Dim sID As String, sName As String, sDiv As String, sRoll As String, sDOB As String
    Dim savePath As Variant, defaultName As String
    Dim r As Long, outR As Long, sideR As Long, finalR As Long
    Dim maxLeft As Double, maxTop As Double, boxW As Double, boxH As Double
    Dim scaleW As Double, scaleH As Double, sc As Double

    ' Dynamic content buckets
    Dim shortLbls() As String, shortVals() As String, shortCount As Long
    Dim longLbls() As String, longVals() As String, longCount As Long
    Dim hasMarks As Boolean, hasAtt As Boolean
    Dim attOverallTxt As String, attTheoryTxt As String, attPracTxt As String
    Dim fldLbl As String, fldVal As String, fldKey As String
    Dim isRemark As Boolean

    ' Palette matching Jay_Kadam_Premium_Academic_Profile.pdf
    Dim clrCharcoal As Long, clrGold As Long, clrSideBg As Long
    Dim clrPhotoBg As Long, clrCardBg As Long, clrBorder As Long
    Dim clrSideText As Long, clrSideMute As Long, clrDark As Long, clrMute As Long
    Dim clrFailBg As Long, clrFailTxt As Long

    clrCharcoal = RGB(17, 24, 39)      ' #111827 Obsidian headings & table headers
    clrGold = RGB(180, 145, 75)        ' #B4914B Champagne Gold accents
    clrSideBg = RGB(24, 32, 46)        ' #18202E Deep Navy-Charcoal sidebar
    clrPhotoBg = RGB(36, 46, 62)       ' #242E3E Photo frame backdrop
    clrCardBg = RGB(248, 247, 243)     ' #F8F7F3 Alabaster KPI & remark cards
    clrBorder = RGB(224, 222, 216)     ' Subtle hairline rule
    clrSideText = RGB(243, 244, 246)   ' Soft white sidebar value text
    clrSideMute = RGB(156, 163, 175)   ' Muted silver sidebar labels
    clrDark = RGB(31, 41, 55)          ' Charcoal body text
    clrMute = RGB(100, 116, 139)       ' Muted subtitle / footer text
    clrFailBg = RGB(254, 226, 226)     ' Soft red fail highlight
    clrFailTxt = RGB(153, 27, 27)      ' Deep red fail text

    Set wsM = Worksheets("Master_Sheet")
    sID = Trim$(CStr(wsM.Range("D9").Value))
    sName = Trim$(CStr(wsM.Range("D10").Value))
    sDiv = Trim$(CStr(wsM.Range("D11").Value))
    sRoll = Trim$(CStr(wsM.Range("D12").Value))
    Dim pdfDateFmt As String
    pdfDateFmt = "dd-mm-yyyy"
    On Error Resume Next
    pdfDateFmt = GetDateFormat("dd-mm-yyyy")
    On Error GoTo 0
    If IsDate(wsM.Range("D13").Value) Then
        sDOB = Format$(CDate(wsM.Range("D13").Value), pdfDateFmt)
    Else
        sDOB = Trim$(CStr(wsM.Range("D13").Text))
    End If

    If sID = "" Then
        MsgBox "Look up a student first before exporting a PDF.", vbExclamation, "Export PDF"
        Exit Sub
    End If

    ' 1. Analyze Master_Sheet dynamically (zero hardcoded fields or row counts)
    shortCount = 0
    longCount = 0
    For r = 19 To 120
        fldLbl = Trim$(CStr(wsM.Cells(r, 1).Value))
        If fldLbl = "" Then Exit For
        fldVal = Trim$(CStr(wsM.Cells(r, 3).Text))
        If fldVal <> "" Then
            fldKey = LCase$(fldLbl)
            Dim dictCard As Boolean
            dictCard = False
            On Error Resume Next
            dictCard = MatchesDictRule(fldKey, "PDF_LongCard", "Main_Card", False)
            On Error GoTo CleanExit
            isRemark = (Len(fldVal) > 38) Or dictCard Or _
                       (InStr(fldKey, "remark") > 0) Or _
                       (InStr(fldKey, "note") > 0) Or _
                       (InStr(fldKey, "comment") > 0) Or _
                       (InStr(fldKey, "feedback") > 0) Or _
                       (InStr(fldKey, "bio") > 0) Or _
                       (InStr(fldKey, "summary") > 0) Or _
                       (InStr(fldKey, "address") > 0)
            If isRemark Then
                longCount = longCount + 1
                ReDim Preserve longLbls(1 To longCount)
                ReDim Preserve longVals(1 To longCount)
                longLbls(longCount) = Replace(fldLbl, "_", " ")
                longVals(longCount) = fldVal
            Else
                shortCount = shortCount + 1
                ReDim Preserve shortLbls(1 To shortCount)
                ReDim Preserve shortVals(1 To shortCount)
                shortLbls(shortCount) = Replace(fldLbl, "_", " ")
                shortVals(shortCount) = fldVal
            End If
        End If
    Next r

    hasMarks = (Trim$(CStr(wsM.Range("E19").Value)) <> "")

    hasAtt = False
    attOverallTxt = "-"
    attTheoryTxt = "-"
    attPracTxt = "-"
    For r = 19 To 120
        fldLbl = Trim$(CStr(wsM.Cells(r, 10).Value))
        If fldLbl = "" Then Exit For
        If InStr(LCase$(fldLbl), "no subject attendance") = 0 Then
            hasAtt = True
            If LCase$(fldLbl) = "overall average" Then
                attTheoryTxt = Trim$(CStr(wsM.Cells(r, 11).Text))
                attPracTxt = Trim$(CStr(wsM.Cells(r, 12).Text))
                attOverallTxt = Trim$(CStr(wsM.Cells(r, 13).Text))
            End If
        End If
    Next r

    ' Dynamic underscore-free filename: "2627 FE B49 Jay Kadam.pdf"
    Dim fYear As String, fDept As String
    Dim yrList As Variant
    On Error Resume Next
    yrList = GetDictKeywords("PDF_Year", "Year_Field")
    On Error GoTo 0
    If IsEmpty(yrList) Or UBound(yrList) < LBound(yrList) Then yrList = Array("academic year", "year", "yr", "batch")
    fYear = FindStudentField(wsM, yrList)
    If fYear = "" Then
        Dim startYr As Long
        If Month(Date) >= 6 Then
            startYr = Year(Date)
        Else
            startYr = Year(Date) - 1
        End If
        fYear = Right$(CStr(startYr), 2) & Right$(CStr(startYr + 1), 2)
    End If
    ' Read Department from Master_Sheet input cell C3 first; fall back to Student_DB extra fields
    fDept = Trim$(CStr(wsM.Range("C3").Value))
    If fDept = "" Then
        Dim dpList As Variant
        On Error Resume Next
        dpList = GetDictKeywords("PDF_Department", "Dept_Field")
        On Error GoTo 0
        If IsEmpty(dpList) Or UBound(dpList) < LBound(dpList) Then dpList = Array("department", "dept", "branch", "stream", "program", "course", "class")
        fDept = FindStudentField(wsM, dpList)
    End If
    defaultName = BuildFileName(fYear, fDept, sDiv, sRoll, sName, sID)
    If Len(ThisWorkbook.Path) > 0 Then defaultName = ThisWorkbook.Path & "\" & defaultName

    savePath = Application.GetSaveAsFilename( _
        InitialFileName:=defaultName, _
        FileFilter:="PDF Files (*.pdf), *.pdf", _
        title:="Save Student Profile PDF")
    If VarType(savePath) = vbBoolean Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo CleanExit

    On Error Resume Next
    Worksheets("_PDF_Report").Delete
    On Error GoTo CleanExit

    Set wsP = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    wsP.Name = "_PDF_Report"
    wsP.Cells.Font.Name = "Segoe UI"
    wsP.Cells.Font.Size = 9
    wsP.Cells.Interior.Color = RGB(255, 255, 255)
    wsP.Activate
    ActiveWindow.DisplayGridlines = False

    ' Resume Column Proportions (30% Sidebar | Gutter | 70% Main)
    wsP.Columns("A").ColumnWidth = 14
    wsP.Columns("B").ColumnWidth = 17
    wsP.Columns("C").ColumnWidth = 3
    wsP.Columns("D").ColumnWidth = 22
    wsP.Columns("E").ColumnWidth = 11.5
    wsP.Columns("F").ColumnWidth = 11.5
    wsP.Columns("G").ColumnWidth = 11.5
    wsP.Columns("H").ColumnWidth = 12.5

    wsP.Rows(1).RowHeight = 14
    wsP.Rows("2:8").RowHeight = 21

    ' --- LEFT SIDEBAR: PHOTO SLOT (A2:B8) ---
    With wsP.Range("A2:B8")
        .Merge
        .Interior.Color = clrPhotoBg
        .Borders.LineStyle = xlNone
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Value = "NO PHOTO"
        .Font.Size = 8
        .Font.Color = clrSideMute
    End With

    ' Copy live photo from Master_Sheet (single-cell paste avoids merged Error 1004)
    Set picCopy = Nothing
    For Each shp In wsM.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            If Not Intersect(shp.TopLeftCell, wsM.Range("A9:B14")) Is Nothing Then
                wsP.Range("A2:B8").ClearContents
                shp.Copy
                DoEvents
                wsP.Paste Destination:=wsP.Range("A2")
                If wsP.Shapes.Count > 0 Then
                    Set picCopy = wsP.Shapes(wsP.Shapes.Count)
                End If
                Exit For
            End If
        End If
    Next shp

    If Not picCopy Is Nothing Then
        ' Force exact 3.5 x 4.5 passport ratio (84pt x 108pt) centered inside A2:B8
        Call CropToPassportRatio(picCopy, 84, 108)
        With picCopy
            .Left = wsP.Range("A2").Left + (wsP.Range("A2:B8").Width - .Width) / 2
            .Top = wsP.Range("A2").Top + (wsP.Range("A2:B8").Height - .Height) / 2
            .Line.Visible = msoTrue
            .Line.ForeColor.RGB = clrGold
            .Line.Weight = 1.5
            .Placement = xlFreeFloating
        End With
    End If

    ' --- LEFT SIDEBAR: STUDENT PROFILE ---
    sideR = 10
    wsP.Rows(9).RowHeight = 14
    AddSideSection wsP, sideR, "STUDENT PROFILE", clrGold

    If sID <> "" Then AddSideRow wsP, sideR, "Student ID", sID, clrSideMute, clrSideText
    If sDiv <> "" Then AddSideRow wsP, sideR, "Division", sDiv, clrSideMute, clrSideText
    If sRoll <> "" Then AddSideRow wsP, sideR, "Roll No", sRoll, clrSideMute, clrSideText
    If sDOB <> "" Then AddSideRow wsP, sideR, "Date of Birth", sDOB, clrSideMute, clrSideText

    ' --- LEFT SIDEBAR: ADDITIONAL DETAILS (DYNAMIC) ---
    If shortCount > 0 Then
        wsP.Rows(sideR).RowHeight = 12
        sideR = sideR + 1
        AddSideSection wsP, sideR, "ADDITIONAL DETAILS", clrGold
        For r = 1 To shortCount
            AddSideRow wsP, sideR, shortLbls(r), shortVals(r), clrSideMute, clrSideText
        Next r
    End If

    ' --- RIGHT MAIN: TOP GOLD ACCENT RULE + HEADER ---
    With wsP.Range("D1:H1").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = clrGold
    End With

    With wsP.Range("D2:H3")
        .Merge
        .Value = UCase$(sName)
        .Font.Name = "Segoe UI"
        .Font.Size = 21
        .Font.Bold = True
        .Font.Color = clrCharcoal
        .VerticalAlignment = xlBottom
        .HorizontalAlignment = xlLeft
    End With

    Dim subParts As String
    subParts = "ACADEMIC PROFILE"
    If fDept <> "" Then subParts = subParts & " / " & UCase$(fDept)
    If sID <> "" Then subParts = subParts & " / " & sID
    If sDiv <> "" Then subParts = subParts & " / DIV " & sDiv
    If sRoll <> "" Then subParts = subParts & " / ROLL " & sRoll
    With wsP.Range("D4:H4")
        .Merge
        .Value = subParts
        .Font.Size = 8.5
        .Font.Bold = True
        .Font.Color = clrGold
        .VerticalAlignment = xlCenter
    End With

    ' --- RIGHT MAIN: ADAPTIVE KPI STRIP (Rows 6-7) ---
    outR = 6
    If hasMarks Then
        wsP.Rows(5).RowHeight = 10
        wsP.Rows(6).RowHeight = 16
        wsP.Rows(7).RowHeight = 25
        MakeKpiCard wsP, "D6:D7", "TOTAL MARKS", CStr(wsM.Range("F10").Text), clrCardBg, clrBorder, clrMute, clrCharcoal
        MakeKpiCard wsP, "E6:F7", "TOTAL PERCENTAGE", CStr(wsM.Range("F12").Text), clrCardBg, clrBorder, clrMute, clrCharcoal
        MakeKpiCard wsP, "G6:H7", "HIGHEST SCORE", CStr(wsM.Range("F14").Text), clrCardBg, clrBorder, clrMute, clrCharcoal
        outR = 9
    ElseIf hasAtt Then
        wsP.Rows(5).RowHeight = 10
        wsP.Rows(6).RowHeight = 16
        wsP.Rows(7).RowHeight = 25
        MakeKpiCard wsP, "D6:D7", "OVERALL ATTENDANCE", attOverallTxt, clrCardBg, clrBorder, clrMute, clrCharcoal
        MakeKpiCard wsP, "E6:F7", "THEORY AVERAGE", attTheoryTxt, clrCardBg, clrBorder, clrMute, clrCharcoal
        MakeKpiCard wsP, "G6:H7", "PRACTICAL AVERAGE", attPracTxt, clrCardBg, clrBorder, clrMute, clrCharcoal
        outR = 9
    Else
        wsP.Rows(5).RowHeight = 8
        outR = 6
    End If

    ' --- RIGHT MAIN: ACADEMIC PERFORMANCE (only shown when Marks exist) ---
    If hasMarks Then
        wsP.Rows(outR).RowHeight = 10
        outR = outR + 1
        AddMainSection wsP, outR, "ACADEMIC PERFORMANCE", clrCharcoal

        wsP.Range("D" & outR & ":E" & outR).Merge
        wsP.Cells(outR, 4).Value = "ASSESSMENT"
        wsP.Cells(outR, 6).Value = "SCORE"
        wsP.Cells(outR, 7).Value = "MAX"
        wsP.Cells(outR, 8).Value = "PERCENT"
        StyleTableHeader wsP.Range("D" & outR & ":H" & outR), clrCharcoal
        wsP.Range("F" & outR & ":H" & outR).HorizontalAlignment = xlCenter
        wsP.Rows(outR).RowHeight = 21
        outR = outR + 1

        For r = 19 To 120
            If Trim$(CStr(wsM.Cells(r, 5).Value)) = "" Then Exit For
            wsP.Range("D" & outR & ":E" & outR).Merge
            wsP.Cells(outR, 4).Value = Replace(CStr(wsM.Cells(r, 5).Value), "_", " ")
            wsP.Cells(outR, 6).Value = wsM.Cells(r, 6).Text
            wsP.Cells(outR, 7).Value = wsM.Cells(r, 7).Text
            wsP.Cells(outR, 8).Value = wsM.Cells(r, 8).Text
            With wsP.Range("D" & outR & ":H" & outR)
                .Font.Size = 8.5
                .Font.Color = clrDark
                .VerticalAlignment = xlCenter
                .Borders(xlEdgeBottom).LineStyle = xlContinuous
                .Borders(xlEdgeBottom).Weight = xlThin
                .Borders(xlEdgeBottom).Color = clrBorder
                If wsM.Cells(r, 5).Interior.Color = clrFailBg Then
                    .Interior.Color = clrFailBg
                    .Font.Color = clrFailTxt
                End If
            End With
            wsP.Range("F" & outR & ":H" & outR).HorizontalAlignment = xlCenter
            wsP.Rows(outR).RowHeight = 19
            outR = outR + 1
        Next r
    End If

    ' --- RIGHT MAIN: SUBJECT-WISE ATTENDANCE (only shown when Attendance exists) ---
    If hasAtt Then
        wsP.Rows(outR).RowHeight = 12
        outR = outR + 1
        AddMainSection wsP, outR, "SUBJECT-WISE ATTENDANCE", clrCharcoal

        wsP.Cells(outR, 4).Value = "SUBJECT"
        wsP.Cells(outR, 5).Value = "THEORY %"
        wsP.Cells(outR, 6).Value = "PRACTICAL %"
        wsP.Cells(outR, 7).Value = "OVERALL %"
        wsP.Cells(outR, 8).Value = "STATUS"
        StyleTableHeader wsP.Range("D" & outR & ":H" & outR), clrCharcoal
        wsP.Range("E" & outR & ":H" & outR).HorizontalAlignment = xlCenter
        wsP.Rows(outR).RowHeight = 21
        outR = outR + 1

        For r = 19 To 120
            fldLbl = Trim$(CStr(wsM.Cells(r, 10).Value))
            If fldLbl = "" Then Exit For
            If InStr(LCase$(fldLbl), "no subject attendance") = 0 Then
                wsP.Cells(outR, 4).Value = Replace(fldLbl, "_", " ")
                wsP.Cells(outR, 5).Value = wsM.Cells(r, 11).Text
                wsP.Cells(outR, 6).Value = wsM.Cells(r, 12).Text
                wsP.Cells(outR, 7).Value = wsM.Cells(r, 13).Text
                wsP.Cells(outR, 8).Value = wsM.Cells(r, 14).Text
                With wsP.Range("D" & outR & ":H" & outR)
                    .Font.Size = 8.5
                    .Font.Color = clrDark
                    .VerticalAlignment = xlCenter
                    .Borders(xlEdgeBottom).LineStyle = xlContinuous
                    .Borders(xlEdgeBottom).Weight = xlThin
                    .Borders(xlEdgeBottom).Color = clrBorder
                    If LCase$(fldLbl) = "overall average" Then
                        .Font.Bold = True
                        .Interior.Color = clrCardBg
                        .Borders(xlEdgeTop).LineStyle = xlContinuous
                        .Borders(xlEdgeTop).Weight = xlMedium
                        .Borders(xlEdgeTop).Color = clrGold
                    End If
                End With
                If wsM.Cells(r, 14).Interior.ColorIndex <> xlNone Then
                    wsP.Cells(outR, 8).Interior.Color = wsM.Cells(r, 14).Interior.Color
                    wsP.Cells(outR, 8).Font.Color = wsM.Cells(r, 14).Font.Color
                    wsP.Cells(outR, 8).Font.Bold = True
                End If
                wsP.Range("E" & outR & ":H" & outR).HorizontalAlignment = xlCenter
                wsP.Rows(outR).RowHeight = 19
                outR = outR + 1
            End If
        Next r
    End If

    ' --- RIGHT MAIN: DYNAMIC LONG-TEXT / REMARK CARDS (Mentor Remarks, Notes, etc.) ---
    If longCount > 0 Then
        For r = 1 To longCount
            wsP.Rows(outR).RowHeight = 12
            outR = outR + 1
            AddMainSection wsP, outR, UCase$(longLbls(r)), clrCharcoal
            With wsP.Range("D" & outR & ":H" & outR)
                .Merge
                .Value = longVals(r)
                .Font.Size = 8.5
                .Font.Color = clrDark
                .Interior.Color = clrCardBg
                .WrapText = True
                .VerticalAlignment = xlCenter
                .HorizontalAlignment = xlLeft
                .IndentLevel = 1
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = clrBorder
            End With
            wsP.Rows(outR).RowHeight = CalcCardHeight(longVals(r), 65)
            outR = outR + 1
        Next r
    End If

    ' --- DYNAMIC PAGE HEIGHT & SIDEBAR PAINT ---
    finalR = Application.Max(sideR, outR) + 2
    If finalR < 44 Then finalR = 44

    With wsP.Range("A1:B" & finalR)
        .Interior.Color = clrSideBg
    End With
    ' Re-apply photo backdrop box tint so it pops against sidebar
    wsP.Range("A2:B8").Interior.Color = clrPhotoBg
    With wsP.Range("B1:B" & finalR).Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = clrGold
    End With

    ' --- FOOTER ---
    With wsP.Range("D" & (finalR - 1) & ":H" & (finalR - 1))
        .Merge
        .Value = "Generated on " & Format$(Date, pdfDateFmt) & "   |   Student Academic Record  -  Confidential"
        .Font.Size = 7.5
        .Font.Italic = True
        .Font.Color = clrMute
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeTop).Weight = xlThin
        .Borders(xlEdgeTop).Color = clrBorder
    End With
    wsP.Rows(finalR - 1).RowHeight = 16

    ' --- PAGE SETUP: PORTRAIT A4 (1 page when compact, auto-flow when very long) ---
    With wsP.PageSetup
        .Orientation = xlPortrait
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        If finalR <= 58 Then
            .FitToPagesTall = 1
        Else
            .FitToPagesTall = 0
        End If
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.25)
        .BottomMargin = Application.InchesToPoints(0.25)
        .HeaderMargin = 0
        .FooterMargin = 0
        .CenterHorizontally = True
        .PrintArea = "A1:H" & finalR
    End With

    wsP.ExportAsFixedFormat Type:=xlTypePDF, Filename:=CStr(savePath), _
                            Quality:=xlQualityStandard, IncludeDocProperties:=True, _
                            IgnorePrintAreas:=False, OpenAfterPublish:=True

CleanExit:
    If Not wsP Is Nothing Then
        On Error Resume Next
        wsP.Delete
        On Error GoTo 0
    End If
    wsM.Activate
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "PDF export error #" & Err.Number & ": " & Err.Description, vbExclamation, "Export PDF"
    End If
End Sub

Private Sub AddSideSection(ByVal ws As Worksheet, ByRef r As Long, _
                           ByVal title As String, ByVal clrGold As Long)
    With ws.Range("A" & r & ":B" & r)
        .Merge
        .Value = title
        .Font.Size = 8.5
        .Font.Bold = True
        .Font.Color = clrGold
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(r).RowHeight = 18
    r = r + 1
End Sub

Private Sub AddSideRow(ByVal ws As Worksheet, ByRef r As Long, _
                       ByVal lbl As String, ByVal val As String, _
                       ByVal clrLbl As Long, ByVal clrVal As Long)
    With ws.Range("A" & r & ":B" & r)
        .Merge
        .NumberFormat = "@"
        .Value = UCase$(lbl)
        .Font.Size = 6.8
        .Font.Color = clrLbl
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .VerticalAlignment = xlBottom
    End With
    ws.Rows(r).RowHeight = 12
    r = r + 1
    With ws.Range("A" & r & ":B" & r)
        .Merge
        .NumberFormat = "@"
        .Value = CStr(val)
        .Font.Size = 8.5
        .Font.Bold = True
        .Font.Color = clrVal
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .WrapText = True
        .VerticalAlignment = xlTop
    End With
    ws.Rows(r).RowHeight = IIf(Len(val) > 26, 26, 15)
    r = r + 1
End Sub

Private Sub AddMainSection(ByVal ws As Worksheet, ByRef r As Long, _
                           ByVal title As String, ByVal clrTxt As Long)
    With ws.Range("D" & r & ":H" & r)
        .Merge
        .Value = title
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = clrTxt
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(r).RowHeight = 20
    r = r + 1
End Sub

Private Sub StyleTableHeader(ByVal rng As Range, ByVal bg As Long)
    With rng
        .Interior.Color = bg
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = 8
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub MakeKpiCard(ByVal ws As Worksheet, ByVal rngAddr As String, _
                        ByVal lbl As String, ByVal val As String, _
                        ByVal bg As Long, ByVal brd As Long, _
                        ByVal clrLbl As Long, ByVal clrVal As Long)
    Dim rng As Range
    Set rng = ws.Range(rngAddr)
    With rng
        .Interior.Color = bg
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = brd
    End With
    With rng.Rows(1)
        .Merge
        .Value = lbl
        .Font.Size = 7.2
        .Font.Bold = True
        .Font.Color = clrLbl
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
    End With
    With rng.Rows(2)
        .Merge
        .Value = val
        .Font.Size = 13
        .Font.Bold = True
        .Font.Color = clrVal
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Function CalcCardHeight(ByVal txt As String, ByVal charsPerLine As Long) As Double
    Dim lines As Long
    lines = Int((Len(txt) + charsPerLine - 1) / charsPerLine)
    If lines < 1 Then lines = 1
    CalcCardHeight = 14 + (lines * 13)
    If CalcCardHeight < 30 Then CalcCardHeight = 30
End Function

Private Function CleanFileToken(ByVal txt As String) As String
    Dim bad As Variant, i As Long
    CleanFileToken = Trim$(txt)
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        CleanFileToken = Replace(CleanFileToken, bad(i), " ")
    Next i
    Do While InStr(CleanFileToken, "  ") > 0
        CleanFileToken = Replace(CleanFileToken, "  ", " ")
    Loop
    CleanFileToken = Trim$(CleanFileToken)
End Function

' =============================================================================
' PASSPORT PHOTO NORMALIZER (Standard 3.5 x 4.5 ratio = 7 : 9)
' Crops landscape/square photos equally left/right; trims bottom more than top
' on tall selfies so heads are never cut off. Call on import OR on PDF export.
' =============================================================================
Public Sub CropToPassportRatio(ByVal shp As Shape, ByVal targetW As Double, ByVal targetH As Double)
    Dim origW As Double, origH As Double
    Dim curRatio As Double, targetRatio As Double
    Dim excessW As Double, excessH As Double

    On Error GoTo ExitSafe
    targetRatio = 3.5 / 4.5

    With shp
        ' Reset existing crop & scale to native image size for exact crop math
        .PictureFormat.CropLeft = 0
        .PictureFormat.CropRight = 0
        .PictureFormat.CropTop = 0
        .PictureFormat.CropBottom = 0
        .LockAspectRatio = msoTrue
        .ScaleHeight 1, msoTrue
        .ScaleWidth 1, msoTrue

        origW = .Width
        origH = .Height
        If origW <= 0 Or origH <= 0 Then GoTo ExitSafe

        curRatio = origW / origH
        If curRatio > targetRatio + 0.005 Then
            ' Too wide (landscape / square): center-crop left & right equally
            excessW = origW - (origH * targetRatio)
            .PictureFormat.CropLeft = excessW / 2
            .PictureFormat.CropRight = excessW / 2
        ElseIf curRatio < targetRatio - 0.005 Then
            ' Too tall (phone selfie): crop 25% top, 75% bottom to preserve head
            excessH = origH - (origW / targetRatio)
            .PictureFormat.CropTop = excessH * 0.25
            .PictureFormat.CropBottom = excessH * 0.75
        End If

        .LockAspectRatio = msoFalse
        .Width = targetW
        .Height = targetH
        .LockAspectRatio = msoTrue
    End With
ExitSafe:
End Sub

Public Sub NormalizeExistingPhotosToPassport()
    Dim wsStore As Worksheet
    Dim shp As Shape
    Dim cnt As Long

    On Error Resume Next
    Set wsStore = Worksheets("Photo_Store")
    On Error GoTo 0
    If wsStore Is Nothing Then
        MsgBox "Photo_Store sheet not found.", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    wsStore.Visible = xlSheetVisible
    cnt = 0
    For Each shp In wsStore.Shapes
        If shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            Call CropToPassportRatio(shp, 105, 135)
            cnt = cnt + 1
        End If
    Next shp
    wsStore.Visible = xlSheetVeryHidden
    Application.ScreenUpdating = True

    MsgBox "Normalized " & cnt & " photos in Photo_Store to exact 3.5:4.5 passport ratio!", vbInformation
End Sub

Private Function FindStudentField(ByVal wsM As Worksheet, ByVal aliases As Variant) As String
    Dim r As Long, i As Long
    Dim lbl As String, val As String
    For r = 19 To 120
        lbl = LCase$(Trim$(Replace(CStr(wsM.Cells(r, 1).Value), "_", " ")))
        If lbl = "" Then Exit For
        val = Trim$(CStr(wsM.Cells(r, 3).Text))
        If val <> "" Then
            For i = LBound(aliases) To UBound(aliases)
                If lbl = CStr(aliases(i)) Or InStr(lbl, CStr(aliases(i))) > 0 Then
                    FindStudentField = val
                    Exit Function
                End If
            Next i
        End If
    Next r
End Function

Private Function BuildFileName(ByVal yr As String, ByVal dept As String, _
                               ByVal div As String, ByVal roll As String, _
                               ByVal studName As String, ByVal fallbackID As String) As String
    Dim parts As String, divRoll As String
    parts = ""
    If Trim$(yr) <> "" Then parts = AppendToken(parts, CleanFileToken(yr))
    If Trim$(dept) <> "" Then parts = AppendToken(parts, CleanFileToken(dept))
    divRoll = Trim$(CleanFileToken(div) & CleanFileToken(roll))
    If divRoll <> "" Then parts = AppendToken(parts, divRoll)
    If Trim$(studName) <> "" Then parts = AppendToken(parts, CleanFileToken(studName))
    If parts = "" Then parts = CleanFileToken(fallbackID)
    BuildFileName = parts & ".pdf"
End Function

Private Function AppendToken(ByVal base As String, ByVal tok As String) As String
    If base = "" Then
        AppendToken = tok
    Else
        AppendToken = base & " " & tok
    End If
End Function

' =============================================================================
' ONE-CLICK SETUP: Adds themed Department heading (A3) & input box (B3)
' Matches the Obsidian Charcoal + Champagne Gold Master_Sheet aesthetic.
' =============================================================================
Public Sub AddDepartmentInputCells()
    Dim wsM As Worksheet
    Dim existingDept As String
    Set wsM = Worksheets("Master_Sheet")

    ' Preserve any department already typed in C3
    existingDept = Trim$(CStr(wsM.Range("C3").Value))

    ' Clean up old J2:N2 placement
    With wsM.Range("J2:N2")
        .UnMerge
        .Clear
    End With

    ' Clean slate for A3:H3
    With wsM.Range("A3:H3")
        .UnMerge
        .Clear
    End With

    wsM.Rows(3).RowHeight = 20

    ' Heading cell: A3:B3 (Obsidian Slate, white bold text)
    With wsM.Range("A3:B3")
        .Merge
        .Value = "Department"
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(30, 41, 59)
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(30, 41, 59)
    End With

    ' Input cell: C3:H3 (crisp white, subtle border, Champagne Gold bottom accent)
    With wsM.Range("C3:H3")
        .Merge
        .Value = existingDept
        .Font.Name = "Segoe UI"
        .Font.Size = 9.5
        .Font.Bold = True
        .Font.Color = RGB(17, 24, 39)
        .Interior.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = RGB(214, 211, 204)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = RGB(180, 145, 75)
    End With

    MsgBox "Department bar ready!" & vbCrLf & _
           "Label: A3:B3  |  Input: C3:H3", vbInformation
End Sub
