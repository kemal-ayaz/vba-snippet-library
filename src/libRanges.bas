Attribute VB_Name = "libRanges"
Option Explicit

' Helpers for ranges, tables (ListObjects), arrays, sorting and filtering.

' Returns the last used row of a sheet, or of one column when columnRef is given
' ("B" or 2). Returns 0 when the sheet or column is empty.
Public Function LastRow(ByVal ws As Worksheet, Optional ByVal columnRef As Variant) As Long
    Dim searchArea As Range
    Dim found As Range

    If IsMissing(columnRef) Then
        Set searchArea = ws.Cells
    Else
        Set searchArea = ws.Columns(columnRef)
    End If

    Set found = searchArea.Find(What:="*", After:=searchArea.Cells(1), LookIn:=xlFormulas, _
        LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)

    If Not found Is Nothing Then LastRow = found.Row
End Function

' Returns the last used column of a sheet, or of one row when rowRef is given.
' Returns 0 when the sheet or row is empty.
Public Function LastColumn(ByVal ws As Worksheet, Optional ByVal rowRef As Variant) As Long
    Dim searchArea As Range
    Dim found As Range

    If IsMissing(rowRef) Then
        Set searchArea = ws.Cells
    Else
        Set searchArea = ws.Rows(rowRef)
    End If

    Set found = searchArea.Find(What:="*", After:=searchArea.Cells(1), LookIn:=xlFormulas, _
        LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)

    If Not found Is Nothing Then LastColumn = found.Column
End Function

' Returns the number of data rows in a table (header excluded). 0 when the table is empty.
Public Function TableDataRowCount(ByVal lo As ListObject) As Long
    If Not lo.DataBodyRange Is Nothing Then TableDataRowCount = lo.DataBodyRange.Rows.Count
End Function

' Returns the number of rows in a table including the header row.
Public Function TableRowCountWithHeader(ByVal lo As ListObject) As Long
    TableRowCountWithHeader = lo.Range.Rows.Count
End Function

' Deletes all data rows of a table and keeps the header.
Public Sub ClearTableData(ByVal lo As ListObject)
    If Not lo.DataBodyRange Is Nothing Then lo.DataBodyRange.Delete
End Sub

' Writes a 2D array to the sheet, starting at the top-left cell of destination.
Public Sub WriteArray(ByVal destination As Range, ByRef data As Variant)
    Dim rowCount As Long
    Dim colCount As Long
    rowCount = UBound(data, 1) - LBound(data, 1) + 1
    colCount = UBound(data, 2) - LBound(data, 2) + 1
    destination.Cells(1, 1).Resize(rowCount, colCount).Value = data
End Sub

' Writes only the first columnCount columns of a 2D array.
Public Sub WriteFirstColumns(ByVal destination As Range, ByRef data As Variant, ByVal columnCount As Long)
    Dim rowCount As Long
    rowCount = UBound(data, 1) - LBound(data, 1) + 1
    destination.Cells(1, 1).Resize(rowCount, columnCount).Value = data
End Sub

' Returns one column of a 2D array as a 1-based (n x 1) array, ready to write to a range.
' A plain loop is used because Application.Index has row limits on large arrays.
Public Function GetArrayColumn(ByRef data As Variant, ByVal columnIndex As Long) As Variant
    Dim result() As Variant
    Dim i As Long
    Dim n As Long

    ReDim result(1 To UBound(data, 1) - LBound(data, 1) + 1, 1 To 1)
    For i = LBound(data, 1) To UBound(data, 1)
        n = n + 1
        result(n, 1) = data(i, columnIndex)
    Next i
    GetArrayColumn = result
End Function

' Swaps rows and columns of a 2D array. Returns a 1-based array.
' Useful for ADO GetRows output, which comes back as (field, record).
Public Function TransposeArray(ByRef data As Variant) As Variant
    Dim result() As Variant
    Dim i As Long
    Dim j As Long
    Dim r As Long
    Dim c As Long

    ReDim result(1 To UBound(data, 2) - LBound(data, 2) + 1, 1 To UBound(data, 1) - LBound(data, 1) + 1)
    For i = LBound(data, 1) To UBound(data, 1)
        c = c + 1
        r = 0
        For j = LBound(data, 2) To UBound(data, 2)
            r = r + 1
            result(r, c) = data(i, j)
        Next j
    Next i
    TransposeArray = result
End Function

' Returns True when arr is a 2D array that has at least one element in both dimensions.
Public Function Is2DArray(ByRef arr As Variant) As Boolean
    On Error GoTo NotValid
    If Not IsArray(arr) Then Exit Function
    Is2DArray = (LBound(arr, 1) <= UBound(arr, 1)) And (LBound(arr, 2) <= UBound(arr, 2))
    Exit Function
NotValid:
    Is2DArray = False
End Function

' Replaces text inside a range. wholeCell = True matches only complete cell values.
Public Sub ReplaceInRange(ByVal rng As Range, ByVal findText As String, ByVal replaceText As String, _
                          Optional ByVal wholeCell As Boolean = False)
    Dim lookAtMode As XlLookAt
    If wholeCell Then lookAtMode = xlWhole Else lookAtMode = xlPart
    rng.Replace What:=findText, Replacement:=replaceText, LookAt:=lookAtMode, MatchCase:=False
End Sub

' Sorts a range by one of its columns (keyColumn is the position inside the range).
Public Sub SortRangeByColumn(ByVal rng As Range, ByVal keyColumn As Long, _
                             Optional ByVal ascending As Boolean = True, _
                             Optional ByVal hasHeader As Boolean = True)
    Dim sortOrder As XlSortOrder
    Dim headerMode As XlYesNoGuess

    If ascending Then sortOrder = xlAscending Else sortOrder = xlDescending
    If hasHeader Then headerMode = xlYes Else headerMode = xlNo

    With rng.Worksheet.Sort
        .SortFields.Clear
        .SortFields.Add Key:=rng.Columns(keyColumn), SortOn:=xlSortOnValues, Order:=sortOrder, DataOption:=xlSortNormal
        .SetRange rng
        .Header = headerMode
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
    End With
End Sub

' Clears all filters on a sheet: the sheet AutoFilter and the filters of every table.
Public Sub ClearAllFilters(ByVal ws As Worksheet)
    Dim lo As ListObject

    If ws.FilterMode Then ws.ShowAllData
    For Each lo In ws.ListObjects
        If lo.ShowAutoFilter Then
            If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
        End If
    Next lo
End Sub

' Unhides all rows and columns of a sheet.
Public Sub UnhideAll(ByVal ws As Worksheet)
    ws.Rows.Hidden = False
    ws.Columns.Hidden = False
End Sub

' Filters a range (header row included) on one field. Example: FilterColumn ws.Range("A1:E100"), 5, "Open"
Public Sub FilterColumn(ByVal rng As Range, ByVal fieldIndex As Long, ByVal criteria As String)
    rng.AutoFilter Field:=fieldIndex, Criteria1:=criteria
End Sub

' Copies values only, without using the clipboard.
Public Sub CopyValues(ByVal source As Range, ByVal destination As Range)
    destination.Cells(1, 1).Resize(source.Rows.Count, source.Columns.Count).Value = source.Value
End Sub

' Pastes the clipboard content as values and clears the copy marquee.
Public Sub PasteValuesFromClipboard(ByVal destination As Range)
    destination.PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
End Sub

' Copies cell formats from source to destination.
Public Sub CopyFormats(ByVal source As Range, ByVal destination As Range)
    source.Copy
    destination.PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
End Sub

' Copies data validation rules from source to destination.
Public Sub CopyValidation(ByVal source As Range, ByVal destination As Range)
    source.Copy
    destination.PasteSpecial Paste:=xlPasteValidation
    Application.CutCopyMode = False
End Sub

' Deletes one or more whole rows, starting at firstRow.
Public Sub DeleteRows(ByVal ws As Worksheet, ByVal firstRow As Long, Optional ByVal rowCount As Long = 1)
    ws.Rows(firstRow).Resize(rowCount).EntireRow.Delete
End Sub

' Deletes one or more whole columns, starting at columnRef ("C" or 3).
Public Sub DeleteColumns(ByVal ws As Worksheet, ByVal columnRef As Variant, Optional ByVal columnCount As Long = 1)
    ws.Columns(columnRef).Resize(, columnCount).EntireColumn.Delete
End Sub
