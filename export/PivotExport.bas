Attribute VB_Name = "PivotExport"
Option Explicit

Private Function ProductLabel(ByVal cache As SlicerCache, ByVal cfg As Worksheet) As String
    Dim it As SlicerItem, n As Long, label As String, p As Long
    If cache.FilterCleared Then
        ProductLabel = cfg.Range("G1").Value2
        Exit Function
    End If
    For Each it In cache.SlicerItems
        If it.Selected Then
            n = n + 1
            If n = 1 Then
                label = it.Caption
                p = InStr(label, " | ")
                If p > 0 Then label = Mid$(label, p + 3)
            End If
        End If
    Next it
    If n <> 1 Then label = CStr(n) & " " & cfg.Range("G2").Value2
    ProductLabel = Trim$(label)
End Function

Private Function FileLabel(ByVal label As String) As String
    Dim i As Long, ch As String, result As String
    For i = 1 To Len(label)
        ch = Mid$(label, i, 1)
        If InStr("\/:*?""<>|", ch) Or (AscW(ch) >= 0 And AscW(ch) < 32) Then ch = "-"
        result = result & ch
    Next i
    FileLabel = Left$(Trim$(result), 140)
End Function

Public Sub ExportPivot()
    Dim src As Worksheet, cfg As Worksheet, area As Range, body As Range, model As Range
    Dim out As Workbook, ws As Worksheet, path As Variant, msg As String
    Dim pt As PivotTable, product As String, period As String, title As String
    Dim n As Long, j As Long, last As Long, cursor As Range, dest As Range
    On Error GoTo Failed
    Set src = ThisWorkbook.ActiveSheet
    Set pt = src.PivotTables(1)
    Set cfg = ThisWorkbook.Worksheets("PivotSource1")
    Select Case pt.Name
        Case "ProductionPivot1": n = 1
        Case "ProductionPivot2": n = 2
        Case Else: Exit Sub
    End Select
    product = ProductLabel(ThisWorkbook.SlicerCaches("Slicer_Picker" & (2 * n - 1)), cfg)
    period = cfg.Cells(2 + n, 7).Value2
    title = product & " - " & period
    path = Application.GetSaveAsFilename(InitialFileName:=FileLabel(product) & " - " & period & ".xlsx", FileFilter:="Excel Workbook (*.xlsx), *.xlsx")
    If VarType(path) = vbBoolean Then Exit Sub
    If LCase$(Right$(CStr(path), 5)) <> ".xlsx" Then path = path & ".xlsx"
    Set area = pt.TableRange1
    Set body = pt.DataBodyRange
    If body Is Nothing Then Exit Sub
    Set area = src.Range(src.Cells(body.Row - 1, area.Column), area.Cells(area.Rows.Count, area.Columns.Count))
    Set model = cfg.Cells(1 + 6 * (n - 1), 11).Resize(4, 5)
    Set out = Application.Workbooks.Add(xlWBATWorksheet)
    Set ws = out.Worksheets(1)
    ws.Name = src.Name
    ws.DisplayRightToLeft = True
    ActiveWindow.DisplayGridlines = False
    last = area.Rows.Count + 1
    For Each cursor In area.Cells
        Set dest = ws.Cells(2 + cursor.Row - area.Row, 1 + cursor.Column - area.Column)
        If VarType(cursor.Value2) = vbString Then
            dest.Value2 = "'" & cursor.Value2
        Else
            dest.Value2 = cursor.Value2
        End If
    Next cursor
    model.Rows(1).Copy
    ws.Range("A1:E1").PasteSpecial xlPasteFormats
    ws.Range("A1:E1").Merge
    ws.Range("A1").Value2 = "'" & title
    model.Rows(2).Copy
    ws.Range("A2:E2").PasteSpecial xlPasteFormats
    If last > 3 Then
        model.Rows(3).Copy
        ws.Range("A3:E" & last - 1).PasteSpecial xlPasteFormats
    End If
    model.Rows(4).Copy
    ws.Range("A" & last & ":E" & last).PasteSpecial xlPasteFormats
    Application.CutCopyMode = False
    For j = 1 To 5
        ws.Columns(j).ColumnWidth = model.Columns(j).ColumnWidth
    Next j
    ws.Rows(1).RowHeight = 34
    ws.Rows(2).RowHeight = 28
    ws.Rows("3:" & last).RowHeight = 23
    out.SaveAs Filename:=CStr(path), FileFormat:=xlOpenXMLWorkbook
    out.Close SaveChanges:=False
    Exit Sub
Failed:
    msg = Err.Description
    On Error Resume Next
    Application.CutCopyMode = False
    If Not out Is Nothing Then out.Close SaveChanges:=False
    MsgBox "Export not completed: " & msg, vbExclamation
End Sub
