Option Explicit

Private Sub Workbook_SheetPivotTableUpdate(ByVal Sh As Object, ByVal Target As PivotTable)
    Dim picker As SlicerCache, item As SlicerItem, labels As Worksheet
    Dim title As String, picked As Long, pos As Long, wasEnabled As Boolean
    wasEnabled = Application.EnableEvents
    On Error GoTo CleanUp
    Select Case Target.Name
        Case "ProductionPivot1": Set picker = Me.SlicerCaches("Slicer_Picker1")
        Case "ProductionPivot2": Set picker = Me.SlicerCaches("Slicer_Picker3")
        Case Else: Exit Sub
    End Select
    Set labels = Me.Worksheets("PivotSource1")
    If picker.FilterCleared Then
        title = labels.Range("G1").Value2
    Else
        For Each item In picker.SlicerItems
            If item.Selected Then
                picked = picked + 1
                If picked = 1 Then
                    title = item.Caption
                    pos = InStr(title, " | ")
                    If pos > 0 And pos + 3 <= Len(title) Then title = Mid$(title, pos + 3)
                End If
            End If
        Next item
        If picked <> 1 Then title = CStr(picked) & " " & labels.Range("G2").Value2
    End If
    title = Left$(title, 250)
    If Target.DataPivotField.Caption <> title Then
        Application.EnableEvents = False
        On Error Resume Next
        Err.Clear
        Target.DataPivotField.Caption = title
        If Err.Number <> 0 Then
            Err.Clear
            Target.DataPivotField.Caption = title & " "
        End If
        On Error GoTo CleanUp
    End If
CleanUp:
    Application.EnableEvents = wasEnabled
End Sub
