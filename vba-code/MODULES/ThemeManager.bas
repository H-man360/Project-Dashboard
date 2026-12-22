Attribute VB_Name = "ThemeManager"
Option Explicit

' =============================================================================
' ONE-CLICK GLOBAL THEME: Matches EVERY sheet to Master_Sheet's
' Obsidian Charcoal + Deep Slate + Champagne Gold + Warm Alabaster aesthetic.
' Safe: NEVER clears data, formulas, dropdowns, passwords, or Photo_Store.
' =============================================================================
Public Sub ApplyThemeToAllSheets()
    Dim clrHero As Long, clrSlate As Long, clrSubHdr As Long
    Dim clrGold As Long, clrCardBg As Long, clrBorder As Long, clrText As Long
    Dim ws As Worksheet

    clrHero = RGB(17, 24, 39)        ' #111827 Obsidian Charcoal
    clrSlate = RGB(30, 41, 59)       ' #1E293B Deep Slate
    clrSubHdr = RGB(51, 65, 85)      ' #334155 Charcoal Slate
    clrGold = RGB(180, 145, 75)      ' #B4914B Champagne Gold
    clrCardBg = RGB(248, 247, 243)   ' #F8F7F3 Warm Alabaster
    clrBorder = RGB(220, 217, 210)   ' Subtle neutral hairline
    clrText = RGB(31, 41, 55)        ' Charcoal body text

    Application.ScreenUpdating = False
    On Error GoTo CleanExit

    For Each ws In ThisWorkbook.Worksheets
        Select Case ws.Name
            Case "Master_Sheet"
                ws.Tab.Color = clrHero

            Case "Student_DB"
                ws.Tab.Color = clrSlate
                StyleDataSheet ws, 4, clrHero, clrSlate, clrGold, clrCardBg, clrBorder, clrText

            Case "Inbox"
                ws.Tab.Color = RGB(71, 85, 105)
                StyleDataSheet ws, 4, clrHero, clrSlate, clrGold, clrCardBg, clrBorder, clrText

            Case "Review_Queue"
                ws.Tab.Color = RGB(120, 88, 34)
                StyleDataSheet ws, 4, clrHero, clrSlate, clrGold, clrCardBg, clrBorder, clrText

            Case "Alias_Map"
                ws.Tab.Color = clrGold
                StyleAliasMapSheet ws, clrHero, clrSlate, clrSubHdr, clrGold, clrCardBg, clrBorder, clrText

            Case "Detection_Dict"
                ws.Tab.Color = RGB(17, 94, 89)
                StyleDataSheet ws, 4, clrHero, clrSlate, clrGold, clrCardBg, clrBorder, clrText

            Case "Auth_Config"
                ws.Tab.Color = RGB(136, 30, 38)
                If ws.Visible = xlSheetVisible Then
                    StyleDataSheet ws, 4, clrHero, clrSlate, clrGold, clrCardBg, clrBorder, clrText
                End If
        End Select
    Next ws

    ThisWorkbook.Worksheets("Master_Sheet").Activate
    Application.ScreenUpdating = True
    MsgBox "Applied the Obsidian & Champagne Gold theme across all sheets!", vbInformation, "Theme Applied"
    Exit Sub

CleanExit:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then
        MsgBox "Theme error #" & Err.Number & ": " & Err.Description, vbExclamation, "Theme Manager"
    End If
End Sub

Private Sub StyleDataSheet(ByVal ws As Worksheet, ByVal hdrRow As Long, _
                           ByVal clrHero As Long, ByVal clrSlate As Long, _
                           ByVal clrGold As Long, ByVal clrCardBg As Long, _
                           ByVal clrBorder As Long, ByVal clrText As Long)
    Dim lastC As Long, lastR As Long, r As Long, endCol As Long
    Dim rngBanner As Range, rngSub As Range, rngHdr As Range

    lastC = ws.Cells(hdrRow, ws.Columns.Count).End(xlToLeft).Column
    If lastC < 5 Then lastC = 5
    endCol = lastC

    lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastR < hdrRow Then lastR = hdrRow

    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 9.5

    ' Hero banner (Row 1) & subtitle (Row 2) - match Master_Sheet
    Set rngBanner = ws.Range(ws.Cells(1, 1), ws.Cells(1, endCol))
    With rngBanner
        .Interior.Color = clrHero
        .Font.Name = "Segoe UI"
        .Font.Size = 12
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = clrGold
    End With
    ws.Rows(1).RowHeight = 26

    Set rngSub = ws.Range(ws.Cells(2, 1), ws.Cells(2, endCol))
    With rngSub
        .Interior.Color = clrCardBg
        .Font.Name = "Segoe UI"
        .Font.Size = 8.5
        .Font.Italic = True
        .Font.Color = RGB(100, 116, 139)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = clrBorder
    End With
    ws.Rows(2).RowHeight = 18
    ws.Rows(3).RowHeight = 8

    ' Table header row
    Set rngHdr = ws.Range(ws.Cells(hdrRow, 1), ws.Cells(hdrRow, lastC))
    With rngHdr
        .Interior.Color = clrSlate
        .Font.Name = "Segoe UI"
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = clrSlate
    End With
    ws.Rows(hdrRow).RowHeight = 22

    ' Data rows (clean hairline borders + subtle alabaster zebra tint)
    If lastR > hdrRow Then
        For r = hdrRow + 1 To lastR
            With ws.Range(ws.Cells(r, 1), ws.Cells(r, lastC))
                .Font.Color = clrText
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = clrBorder
                If r Mod 2 = 0 Then
                    .Interior.Color = clrCardBg
                Else
                    .Interior.Color = RGB(255, 255, 255)
                End If
            End With
        Next r
    End If

    ws.Activate
    ActiveWindow.DisplayGridlines = True
    ActiveWindow.DisplayHeadings = True
End Sub

Private Sub StyleAliasMapSheet(ByVal ws As Worksheet, _
                               ByVal clrHero As Long, ByVal clrSlate As Long, _
                               ByVal clrSubHdr As Long, ByVal clrGold As Long, _
                               ByVal clrCardBg As Long, ByVal clrBorder As Long, _
                               ByVal clrText As Long)
    Dim lastMapR As Long, lastMarkR As Long, r As Long

    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Size = 9.5

    ' Hero banner A1:I1 & subtitle A2:I2
    With ws.Range("A1:I1")
        .Interior.Color = clrHero
        .Font.Size = 12
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = clrGold
    End With
    ws.Rows(1).RowHeight = 26

    With ws.Range("A2:I2")
        .Interior.Color = clrCardBg
        .Font.Size = 8.5
        .Font.Italic = True
        .Font.Color = RGB(100, 116, 139)
        .VerticalAlignment = xlCenter
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlThin
        .Borders(xlEdgeBottom).Color = clrBorder
    End With
    ws.Rows(2).RowHeight = 18
    ws.Rows(3).RowHeight = 8

    ' Left table: A4:E...
    With ws.Range("A4:E4")
        .Interior.Color = clrSlate
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = clrSlate
    End With
    ws.Rows(4).RowHeight = 22

    lastMapR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastMapR >= 5 Then
        For r = 5 To lastMapR
            With ws.Range("A" & r & ":E" & r)
                .Font.Color = clrText
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = clrBorder
                If r Mod 2 = 0 Then
                    .Interior.Color = clrCardBg
                Else
                    .Interior.Color = RGB(255, 255, 255)
                End If
            End With
        Next r
    End If

    ' Right table: G4:I... (Marks Min/Max Caps) - matching Obsidian/Slate + Gold accent
    With ws.Range("G4:I4")
        .Interior.Color = clrSubHdr
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = clrSubHdr
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
        .Borders(xlEdgeBottom).Color = clrGold
    End With

    lastMarkR = ws.Cells(ws.Rows.Count, 7).End(xlUp).Row
    If lastMarkR >= 5 Then
        For r = 5 To lastMarkR
            With ws.Range("G" & r & ":I" & r)
                .Font.Color = clrText
                .VerticalAlignment = xlCenter
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                .Borders.Color = clrBorder
                If r Mod 2 = 0 Then
                    .Interior.Color = clrCardBg
                Else
                    .Interior.Color = RGB(255, 255, 255)
                End If
            End With
            ws.Range("H" & r & ":I" & r).HorizontalAlignment = xlCenter
        Next r
    End If

    ws.Columns("F").ColumnWidth = 3
    ws.Activate
    ActiveWindow.DisplayGridlines = True
    ActiveWindow.DisplayHeadings = True
End Sub
