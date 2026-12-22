VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal target As Range)
    Dim rng As Range, cell As Range
    Dim colHdr As String, newCat As String
    Dim lastG As Long, r As Long, foundR As Long
    
    If Not Intersect(target, Me.Range("H5:I500")) Is Nothing Then
        If Trim$(CStr(Worksheets("Master_Sheet").Range("B5").Value)) <> "" Then
            Call LookupStudent
        End If
        Exit Sub
    End If


    Set rng = Intersect(target, Me.Range("B5:B500"))
    If rng Is Nothing Then Exit Sub

    Application.EnableEvents = False
    On Error GoTo Done

    For Each cell In rng.Cells
        colHdr = Trim$(CStr(Me.Cells(cell.Row, 1).Value))
        If colHdr = "" Then GoTo NextCell

        newCat = UCase$(Trim$(CStr(cell.Value)))
        lastG = Me.Cells(Me.Rows.Count, 7).End(xlUp).Row
        If lastG < 4 Then lastG = 4

        foundR = 0
        For r = 5 To lastG
            If LCase$(Replace(Trim$(CStr(Me.Cells(r, 7).Value)), "_", " ")) = _
               LCase$(Replace(colHdr, "_", " ")) Then
                foundR = r
                Exit For
            End If
        Next r

        If newCat = "MARKS" Then
            If foundR = 0 Then
                r = lastG + 1
                Me.Cells(r, 7).Value = Replace(colHdr, "_", " ")
                Me.Cells(r, 8).Value = 100
                Me.Cells(r, 9).Value = 40
                Me.Range("G" & r & ":I" & r).Interior.ColorIndex = xlNone
                Me.Range("G" & r & ":I" & r).Borders.Color = RGB(203, 213, 225)
                Me.Range("H" & r & ":I" & r).HorizontalAlignment = xlCenter
            End If
        Else
            If foundR > 0 Then
                Me.Range("G" & foundR & ":I" & foundR).Delete Shift:=xlUp
            End If
        End If
NextCell:
    Next cell
    
Call FormatMarksTable

If Trim$(CStr(Worksheets("Master_Sheet").Range("B5").Value)) <> "" Then
        Call LookupStudent
    End If

Done:
    Application.EnableEvents = True
End Sub

Private Sub FormatMarksTable()
    Dim lastG As Long, r As Long
    lastG = Me.Cells(Me.Rows.Count, 7).End(xlUp).Row
    If lastG < 4 Then Exit Sub

    ' Header row (G4:I4)
    With Me.Range("G4:I4")
        .Interior.Color = RGB(27, 54, 93)
        .Font.Name = "Calibri"
        .Font.Size = 10
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.Color = RGB(27, 54, 93)
    End With

    ' Data rows (G5:I...)
    For r = 5 To lastG
        ' Assessment name cell (G): matching slate-blue, bold white
        With Me.Cells(r, 7)
            .Interior.Color = RGB(45, 85, 130)
            .Font.Name = "Calibri"
            .Font.Size = 10
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

        ' Max / Passing Marks cells (H:I): alternating white & soft gray
        With Me.Range("H" & r & ":I" & r)
            If r Mod 2 = 0 Then
                .Interior.Color = RGB(241, 245, 249)
            Else
                .Interior.Color = RGB(255, 255, 255)
            End If
            .Font.Name = "Calibri"
            .Font.Size = 10
            .Font.Bold = False
            .Font.Color = RGB(30, 41, 59)
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .NumberFormat = "#,##0"
        End With

        Me.Range("G" & r & ":I" & r).Borders.Color = RGB(203, 213, 225)
    Next r

    Me.Columns("G").ColumnWidth = 18
    Me.Columns("H:I").ColumnWidth = 14
End Sub
