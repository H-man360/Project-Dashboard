VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

Private Sub Worksheet_Change(ByVal target As Range)
    If target.CountLarge > 1 Then Exit Sub
    If Intersect(target, Me.Range("B5,D5,F5,H5")) Is Nothing Then Exit Sub
    If Trim$(CStr(target.Value)) = "" Then Exit Sub

    Application.EnableEvents = False
    On Error GoTo CleanExit

    ' Clear other search boxes so you only type ONE identifier
    Select Case target.Address(False, False)
        Case "B5"
            Me.Range("D5,F5,H5").ClearContents
        Case "D5", "F5"
            Me.Range("B5,H5").ClearContents
            ' Wait until both Division and Roll No have values
            If Trim$(CStr(Me.Range("D5").Value)) = "" Or Trim$(CStr(Me.Range("F5").Value)) = "" Then
                GoTo CleanExit
            End If
        Case "H5"
            Me.Range("B5,D5,F5").ClearContents
    End Select

    Call LookupStudent

CleanExit:
    Application.EnableEvents = True
End Sub
