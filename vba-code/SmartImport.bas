Attribute VB_Name = "SmartImport"
Option Explicit

' =============================================================================
' ONE IMPORT BUTTON
' Pick any mix of student lists, attendance files and photos in one go. Each
' file is recognised, you confirm the plan once, then everything is loaded in
' order: student lists, then attendance, then photos.
' =============================================================================
Public Sub ImportAnything()
    Dim fd As FileDialog, i As Long, picked As Collection
    Dim ans As VbMsgBoxResult, folderPath As String, fName As String, ext As String
    If Not IsAdminRole() Then
        MsgBox "Log in as Developer or Teacher first.", vbExclamation, "Import"
        Exit Sub
    End If
    ans = MsgBox("What would you like to import?" & vbCrLf & vbCrLf & _
                 "  YES     =  Pick files (Excel, CSV, or photos)" & vbCrLf & _
                 "  NO      =  Pick a folder (loads all photos inside)" & vbCrLf & _
                 "  CANCEL  =  Cancel", _
                 vbYesNoCancel + vbQuestion, "Import")
    If ans = vbCancel Then Exit Sub

    Set picked = New Collection
    If ans = vbNo Then
        Set fd = Application.FileDialog(msoFileDialogFolderPicker)
        With fd
            .Title = "Select folder containing student photos"
            If .Show <> -1 Then Exit Sub
            folderPath = .SelectedItems(1)
        End With
        If Right$(folderPath, 1) <> Application.PathSeparator Then
            folderPath = folderPath & Application.PathSeparator
        End If
        fName = Dir$(folderPath & "*.*")
        Do While fName <> ""
            ext = LCase$(Mid$(fName, InStrRev(fName, ".") + 1))
            If ext = "jpg" Or ext = "jpeg" Or ext = "png" Or ext = "bmp" Or ext = "webp" Then
                picked.Add folderPath & fName
            End If
            fName = Dir$()
        Loop
        If picked.Count = 0 Then
            MsgBox "No image files (.jpg, .jpeg, .png, .bmp, .webp) found in:" & vbCrLf & folderPath, vbInformation, "Import Photos"
            Exit Sub
        End If
    Else
        Set fd = Application.FileDialog(msoFileDialogFilePicker)
        With fd
            .Title = "Import student lists, attendance files or photos (select one or many)"
            .Filters.Clear
            .Filters.Add "Excel, CSV and photos", "*.xlsx; *.xlsm; *.xls; *.csv; *.jpg; *.jpeg; *.png"
            .AllowMultiSelect = True
            If .Show <> -1 Then Exit Sub
        End With
        For i = 1 To fd.SelectedItems.Count
            picked.Add CStr(fd.SelectedItems(i))
        Next i
    End If
    RunImport picked
End Sub

Public Sub RunImport(ByVal picked As Collection)
    Dim dataFiles As Collection, attFiles As Collection, photoFiles As Collection
    Dim item As Variant, p As String, plan As String, skipped As String, report As String
    Dim addNew As Long, calcMode As Long, dataDone As Long
    Set dataFiles = New Collection
    Set attFiles = New Collection
    Set photoFiles = New Collection

    ' 1. Recognise every file
    LoadAttendanceWords
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    For Each item In picked
        p = CStr(item)
        Select Case ImportKind(p)
            Case "photo"
                photoFiles.Add p
            Case "attendance"
                attFiles.Add p
            Case "data"
                dataFiles.Add p
            Case "unsure"
                Select Case MsgBox("'" & ShortFileName(p) & "' has some present/absent style columns." & vbCrLf & vbCrLf & _
                                   "YES = it is an attendance file" & vbCrLf & "NO = it is a student list" & vbCrLf & _
                                   "CANCEL = skip it", vbYesNoCancel + vbQuestion, "Import")
                    Case vbYes
                        attFiles.Add p
                    Case vbNo
                        dataFiles.Add p
                    Case Else
                        skipped = skipped & vbCrLf & "Skipped: " & ShortFileName(p)
                End Select
            Case Else
                skipped = skipped & vbCrLf & "Could not read: " & ShortFileName(p)
        End Select
    Next item
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    If dataFiles.Count + attFiles.Count + photoFiles.Count = 0 Then
        If skipped <> "" Then MsgBox "Nothing was imported." & skipped, vbExclamation, "Import"
        Exit Sub
    End If

    ' 2. One confirmation before anything changes
    If dataFiles.Count > 0 Then plan = plan & vbCrLf & "Student lists: " & NameList(dataFiles)
    If attFiles.Count > 0 Then plan = plan & vbCrLf & "Attendance: " & NameList(attFiles)
    If photoFiles.Count > 0 Then plan = plan & vbCrLf & "Photos: " & photoFiles.Count
    If MsgBox("Ready to import:" & vbCrLf & plan & vbCrLf & vbCrLf & "Continue with this import? (Backup is optional in the next step.)", _
              vbOKCancel + vbQuestion, "Import") <> vbOK Then Exit Sub
    addNew = vbYes
    If dataFiles.Count > 0 Then
        addNew = MsgBox("If a student in the list is not saved yet:" & vbCrLf & vbCrLf & _
                        "YES = add as a new student" & vbCrLf & "NO = send to Review_Queue", _
                        vbYesNoCancel + vbQuestion, "New students")
        If addNew = vbCancel Then Exit Sub
    End If
    If Not BackupNow("before_import") Then Exit Sub

    ' 3. Load everything with screen, events and recalculation paused
    calcMode = Application.Calculation
    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    For Each item In dataFiles
        report = report & vbCrLf & ImportDataFile(CStr(item), addNew)
        dataDone = dataDone + 1
    Next item
    If dataDone > 0 Then
        SortStudentDB
        SyncMarksFromAliasMap False
    End If
    For Each item In attFiles
        report = report & vbCrLf & ImportAttendanceFile(CStr(item))
    Next item
    If photoFiles.Count > 0 Then
        Dim photosAdded As Long
        photosAdded = ImportPhotoFiles(photoFiles)
        report = report & vbCrLf & "Photos added: " & photosAdded
        If photosAdded < photoFiles.Count Then report = report & " (" & (photoFiles.Count - photosAdded) & " could not be added)"
    End If
    RegisterNewCategories

Finished:
    On Error Resume Next
    Application.Calculation = calcMode
    Application.EnableEvents = True
    ThisWorkbook.Activate
    ThisWorkbook.Worksheets("Master_Sheet").Activate
    RefreshCurrentStudent
    Application.ScreenUpdating = True
    On Error GoTo 0
    If dataDone > 0 Then report = report & vbCrLf & vbCrLf & "Check Max / Passing Marks on the Marks sheet for any new exam."
    MsgBox "Import finished." & vbCrLf & report & skipped, vbInformation, "Import"
    Exit Sub
Failed:
    report = report & vbCrLf & "Stopped by an error: " & Err.Description
    Resume Finished
End Sub

Private Sub RefreshCurrentStudent()
    With ThisWorkbook.Worksheets("Master_Sheet")
        If Trim$(CStr(.Range("B5").Value)) & Trim$(CStr(.Range("D5").Value)) & _
           Trim$(CStr(.Range("F5").Value)) & Trim$(CStr(.Range("H5").Value)) <> "" Then LookupStudent
    End With
End Sub

' "photo", "attendance", "data", "unsure" or "" (not readable)
Private Function ImportKind(ByVal p As String) As String
    Dim ext As String, wb As Workbook, ws As Worksheet
    Dim nAtt As Long, nData As Long, nUnsure As Long

    ext = LCase$(Mid$(p, InStrRev(p, ".") + 1))
    Select Case ext
        Case "jpg", "jpeg", "png"
            ImportKind = "photo"
            Exit Function
        Case "xlsx", "xlsm", "xls", "csv"
        Case Else
            Exit Function
    End Select
    If LCase$(p) = LCase$(ThisWorkbook.FullName) Then Exit Function

    On Error GoTo Failed
    Set wb = Workbooks.Open(Filename:=p, ReadOnly:=True)
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            Select Case TabKind(ws, ShortFileName(p))
                Case "attendance"
                    nAtt = nAtt + 1
                Case "unsure"
                    nUnsure = nUnsure + 1
                Case "data"
                    nData = nData + 1
            End Select
        End If
    Next ws
    wb.Close SaveChanges:=False

    If nAtt > 0 And nAtt >= nData + nUnsure Then
        ImportKind = "attendance"
    ElseIf nAtt + nUnsure > 0 And nData = 0 Then
        ImportKind = "unsure"
    Else
        ImportKind = "data"
    End If
    Exit Function
Failed:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    ImportKind = ""
End Function

' What one tab looks like. "" = no student header row on it (cover page etc.)
Private Function TabKind(ByVal ws As Worksheet, ByVal fileHint As String) As String
    Dim maxC As Long, maxR As Long, hdrR As Long, c As Long, minSeen As Long
    Dim markCols As Long, otherCols As Long, h As String, hinted As Boolean

    maxC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If maxC > 200 Then maxC = 200
    maxR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If maxR > 60 Then maxR = 60
    hdrR = DetectDataHeaderRow(ws, maxC)
    If hdrR = 0 Or hdrR >= maxR Then Exit Function
    If maxR - hdrR > 1 Then minSeen = 2 Else minSeen = 1

    For c = 1 To maxC
        h = Trim$(CStr(ws.Cells(hdrR, c).Value))
        If h <> "" Then
            If IsMusterColumn(ws, hdrR, maxR, c, minSeen) Then
                markCols = markCols + 1
            ElseIf Not IsAttendanceSkipHeader(h) Then
                otherCols = otherCols + 1
            End If
        End If
    Next c

    h = LCase$(fileHint & " " & ws.Name)
    hinted = (InStr(h, "attend") > 0 Or InStr(h, "muster") > 0)
    If markCols >= 1 And hinted Then
        TabKind = "attendance"
    ElseIf markCols >= 3 And markCols * 10 >= (markCols + otherCols) * 6 Then
        TabKind = "attendance"
    ElseIf markCols >= 3 Then
        TabKind = "unsure"
    Else
        TabKind = "data"
    End If
End Function

Private Function ImportDataFile(ByVal p As String, ByVal addNew As Long) As String
    Dim srcWB As Workbook, srcWS As Worksheet, wsTry As Worksheet, wsIn As Worksheet
    Dim lastC As Long, lastR As Long, hdrR As Long, c As Long, r As Long

    On Error GoTo Failed
    Set srcWB = Workbooks.Open(Filename:=p, ReadOnly:=True)
    ' first visible tab that holds a student list (cover pages are skipped)
    For Each wsTry In srcWB.Worksheets
        If wsTry.Visible = xlSheetVisible Then
            If TabKind(wsTry, "") = "data" Then
                Set srcWS = wsTry
                Exit For
            End If
        End If
    Next wsTry
    If srcWS Is Nothing Then Set srcWS = srcWB.Worksheets(1)

    Set wsIn = ThisWorkbook.Worksheets("Inbox")
    ClearInbox wsIn
    lastC = srcWS.UsedRange.Column + srcWS.UsedRange.Columns.Count - 1
    If lastC < 1 Then lastC = 1
    hdrR = DetectDataHeaderRow(srcWS, lastC)
    If hdrR = 0 Then hdrR = 1
    lastR = hdrR
    For c = 1 To lastC
        r = srcWS.Cells(srcWS.Rows.Count, c).End(xlUp).Row
        If r > lastR Then lastR = r
    Next c
    srcWS.Range(srcWS.Cells(hdrR, 1), srcWS.Cells(lastR, lastC)).Copy Destination:=wsIn.Range("A4")
    wsIn.Rows("4:" & (lastR - hdrR + 4)).UnMerge
    ' formulas in the source file become plain values, so no links back to it remain
    For r = hdrR To lastR
        For c = 1 To lastC
            If srcWS.Cells(r, c).HasFormula Then wsIn.Cells(r - hdrR + 4, c).Value = srcWS.Cells(r, c).Value
        Next c
    Next r
    srcWB.Close SaveChanges:=False
    Set srcWB = Nothing
    ThisWorkbook.Activate

    ImportDataFile = ShortFileName(p) & ": " & OrganizeInbox(addNew)
    Exit Function
Failed:
    ImportDataFile = ShortFileName(p) & ": not imported (" & Err.Description & ")"
    On Error Resume Next
    If Not srcWB Is Nothing Then srcWB.Close SaveChanges:=False
    ThisWorkbook.Activate
End Function

Private Function ImportAttendanceFile(ByVal p As String) As String
    Dim note As String
    ImportBinaryAttendanceMuster p, True, note
    If note = "" Then note = "nothing imported"
    ImportAttendanceFile = ShortFileName(p) & ": " & note
End Function

Private Function ImportPhotoFiles(ByVal files As Collection) As Long
    Dim wsStore As Worksheet, shp As Shape, item As Variant
    Dim p As String, photoKey As String, topPos As Double

    On Error Resume Next
    Set wsStore = ThisWorkbook.Worksheets("Photo_Store")
    On Error GoTo 0
    If wsStore Is Nothing Then
        Set wsStore = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsStore.Name = "Photo_Store"
    End If
    wsStore.Visible = xlSheetVisible
    topPos = 10
    For Each item In files
        p = CStr(item)
        photoKey = NormalizeKey(ShortFileName(p))
        On Error Resume Next
        wsStore.Shapes("IMG_" & photoKey).Delete
        Set shp = Nothing
        Set shp = wsStore.Shapes.AddPicture(p, msoFalse, msoTrue, 10, topPos, -1, -1)
        If Not shp Is Nothing Then
            shp.LockAspectRatio = msoTrue
            shp.Name = "IMG_" & photoKey
            CropToPassportRatio shp, 105, 135
            topPos = topPos + 20
            ImportPhotoFiles = ImportPhotoFiles + 1
        End If
        On Error GoTo 0
    Next item
    wsStore.Visible = xlSheetVeryHidden
End Function

Private Function ShortFileName(ByVal p As String) As String
    Dim cut As Long
    cut = InStrRev(p, "\")
    If InStrRev(p, "/") > cut Then cut = InStrRev(p, "/")
    ShortFileName = Mid$(p, cut + 1)
End Function

Private Function NameList(ByVal files As Collection) As String
    Dim i As Long, s As String
    For i = 1 To files.Count
        If i > 3 Then
            s = s & " and " & (files.Count - 3) & " more"
            Exit For
        End If
        If s <> "" Then s = s & ", "
        s = s & ShortFileName(CStr(files(i)))
    Next i
    NameList = s
End Function
