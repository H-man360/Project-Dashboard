Attribute VB_Name = "Toolbar"
Option Explicit

' =============================================================================
' DASHBOARD LAYOUT
' One row of buttons under the search boxes, plain labels, frozen top area.
' Runs when the workbook opens; safe to run again at any time.
' =============================================================================
Public Sub BuildToolbar()
    Dim ws As Worksheet, oldName As Variant
    Set ws = ThisWorkbook.Worksheets("Master_Sheet")
    On Error Resume Next
    ws.Unprotect
    For Each oldName In Array("PD_BTN_0", "PD_BTN_1", "PD_BTN_2", "PD_BTN_3", "PD_BTN_4", "PD_BTN_5", _
                              "PD_BTN_PDF", "PD_BTN_ATT", "PD_BTN_PREV", "PD_BTN_NEXT", "PD_BTN_INSIGHTS")
        ws.Shapes(oldName).Delete
    Next oldName
    On Error GoTo 0

    TidyDashboard ws
    ToolButton ws, "PD_TB_IMPORT", "Import", "ImportAnything", 82, "primary"
    ToolButton ws, "PD_TB_PDF", "Export PDF", "ExportPDFMenu", 74, "normal"
    ToolButton ws, "PD_TB_CLEAR", "Clear", "ClearSearchBox", 52, "normal"
    ToolButton ws, "PD_TB_PREV", ChrW(9664) & " Previous", "PrevStudent", 70, "normal"
    ToolButton ws, "PD_TB_NEXT", "Next " & ChrW(9654), "NextStudent", 56, "normal"
    ToolButton ws, "PD_TB_CLASS", "Class Insights", "BuildClassInsights", 82, "normal"
    ToolButton ws, "PD_TB_LOGIN", "Log in", "Login", 50, "normal"
    ToolButton ws, "PD_TB_LOCK", "Lock", "LockAsViewer", 44, "normal"
    ToolButton ws, "PD_TB_RESET", "Reset", "MasterResetAllData", 50, "danger"
    SetButtonsForRole IsAdminRole()
    ProtectMasterForUI
End Sub

' Viewers see Export PDF, Clear and Log in; admins see everything
Public Sub SetButtonsForRole(ByVal isAdmin As Boolean)
    Dim ws As Worksheet, shp As Shape, nm As Variant, x As Double
    Set ws = ThisWorkbook.Worksheets("Master_Sheet")
    On Error Resume Next
    x = ws.Range("A7").Left + 2
    For Each nm In Array("PD_TB_IMPORT", "PD_TB_PDF", "PD_TB_CLEAR", "PD_TB_PREV", "PD_TB_NEXT", "PD_TB_CLASS")
        Set shp = Nothing
        Set shp = ws.Shapes(nm)
        If Not shp Is Nothing Then
            shp.Visible = (isAdmin Or nm = "PD_TB_PDF" Or nm = "PD_TB_CLEAR")
            If isAdmin Or nm = "PD_TB_PDF" Or nm = "PD_TB_CLEAR" Then
                shp.Left = x
                x = x + shp.Width + 5
            End If
        End If
    Next nm
    x = ws.Range("H7").Left + ws.Range("H7").Width - 2
    For Each nm In Array("PD_TB_RESET", "PD_TB_LOCK", "PD_TB_LOGIN")
        Set shp = Nothing
        Set shp = ws.Shapes(nm)
        If Not shp Is Nothing Then
            shp.Visible = (isAdmin Or nm = "PD_TB_LOGIN")
            If isAdmin Or nm = "PD_TB_LOGIN" Then
                x = x - shp.Width
                shp.Left = x
                x = x - 5
            End If
        End If
    Next nm
    On Error GoTo 0
End Sub

Private Sub ToolButton(ByVal ws As Worksheet, ByVal btnName As String, ByVal label As String, _
                       ByVal macroName As String, ByVal btnWidth As Double, ByVal look As String)
    ' the buttons are saved in the sheet; one is drawn again only if it has been deleted
    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(btnName)
    On Error GoTo 0
    If shp Is Nothing Then Set shp = DrawButton(ws, btnName, label, look)

    shp.OnAction = macroName
    shp.Top = ws.Range("A7").Top + 5
    shp.Width = btnWidth
    shp.Height = 24
End Sub

Private Function DrawButton(ByVal ws As Worksheet, ByVal btnName As String, _
                            ByVal label As String, ByVal look As String) As Shape
    Dim shp As Shape, fillClr As Long, textClr As Long, lineClr As Long
    fillClr = RGB(255, 255, 255): textClr = RGB(31, 41, 55): lineClr = RGB(203, 197, 182)
    If look = "primary" Then fillClr = RGB(17, 24, 39): textClr = RGB(255, 255, 255): lineClr = RGB(180, 145, 75)
    If look = "danger" Then textClr = RGB(185, 28, 28): lineClr = RGB(233, 183, 183)

    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("A7").Left + 2, ws.Range("A7").Top + 5, 60, 24)
    With shp
        .Name = btnName
        .Fill.ForeColor.RGB = fillClr
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = lineClr
        .Line.Weight = 1
        .Shadow.Visible = msoFalse
        .Placement = xlMove
        .TextFrame2.MarginLeft = 2
        .TextFrame2.MarginRight = 2
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.Text = label
        .TextFrame2.TextRange.Font.Name = "Segoe UI"
        .TextFrame2.TextRange.Font.Size = 9
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = textClr
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
    Set DrawButton = shp
End Function

' Plain headings, a toolbar row, highlighted search boxes and a frozen top area
Private Sub TidyDashboard(ByVal ws As Worksheet)
    On Error Resume Next
    ws.Range("A1").Value = "PROJECT DASHBOARD"
    ws.Range("A2").Value = "Type a Student ID, Division + Roll No, or Name in a white box, then press Enter."
    ws.Range("A4").Value = "SEARCH"
    ws.Range("A6").Value = "Signed in as"
    ws.Range("C6").Value = ""
    ws.Range("D6").NumberFormat = ";;;"      ' row number used by formulas, not for reading
    ws.Range("E6").Value = "Status"
    ws.Range("A8").Value = "PHOTO"
    ws.Range("C8").Value = "DETAILS"
    ws.Range("F8").Value = "RESULTS"
    ws.Range("F9").Value = "Total Marks"
    ws.Range("F11").Value = "Percentage"
    ws.Range("F13").Value = "CGPA (out of " & CgpaMax() & ")"
    ws.Range("C14").Value = "Photo File"
    ws.Range("A17").Value = "MORE DETAILS"
    ws.Range("A18").Value = "Field"
    ws.Range("E17").Value = "EXAM SUMMARY"
    ws.Range("L17").Value = "SUBJECT-WISE ATTENDANCE"
    ws.Rows(7).RowHeight = 34
    ws.Rows(15).RowHeight = 6
    ws.Rows(16).RowHeight = 6
    With ws.Range("B5,D5,F5,H5").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlMedium
        .Color = RGB(180, 145, 75)
    End With
    If ActiveSheet.Name = ws.Name Then
        ActiveWindow.FreezePanes = False
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        ws.Range("A8").Select
        ActiveWindow.FreezePanes = True
        ws.Range("B5").Select
    End If
    On Error GoTo 0
End Sub
