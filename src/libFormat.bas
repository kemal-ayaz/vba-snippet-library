Attribute VB_Name = "libFormat"
Option Explicit

' Formatting and view helpers.

' Adds thin borders around and inside a range.
Public Sub AddThinBorders(ByVal rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With
End Sub

' Removes the fill color of a range.
Public Sub ClearFill(ByVal rng As Range)
    rng.Interior.ColorIndex = xlColorIndexNone
End Sub

' Formats cells as Text, so values such as leading zeros are kept.
Public Sub SetTextFormat(ByVal rng As Range)
    rng.NumberFormat = "@"
End Sub

' Turns text wrapping on or off.
Public Sub SetWrapText(ByVal rng As Range, Optional ByVal wrapOn As Boolean = True)
    rng.WrapText = wrapOn
End Sub

' Sets horizontal and vertical alignment.
Public Sub SetAlignment(ByVal rng As Range, _
                        Optional ByVal horizontal As XlHAlign = xlHAlignLeft, _
                        Optional ByVal vertical As XlVAlign = xlVAlignCenter)
    rng.HorizontalAlignment = horizontal
    rng.VerticalAlignment = vertical
End Sub

' Autofits the height of the rows in a range.
Public Sub AutoFitRows(ByVal rng As Range)
    rng.EntireRow.AutoFit
End Sub

' Sets the width of a column ("A" or 1).
Public Sub SetColumnWidth(ByVal ws As Worksheet, ByVal columnRef As Variant, ByVal width As Double)
    ws.Columns(columnRef).ColumnWidth = width
End Sub

' Hides or shows a column ("A" or 1).
Public Sub HideColumn(ByVal ws As Worksheet, ByVal columnRef As Variant, Optional ByVal hideIt As Boolean = True)
    ws.Columns(columnRef).EntireColumn.Hidden = hideIt
End Sub

' Freezes panes above and to the left of a cell. "A2" freezes the header row.
Public Sub FreezePanesAt(ByVal ws As Worksheet, ByVal cellAddress As String)
    ws.Activate
    With ActiveWindow
        .FreezePanes = False
        .ScrollRow = 1
        .ScrollColumn = 1
        ws.Range(cellAddress).Select
        .FreezePanes = True
    End With
End Sub

' Scrolls a sheet back to cell A1.
Public Sub ScrollToTop(ByVal ws As Worksheet)
    ws.Activate
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
End Sub

' Makes a hidden or very hidden sheet visible.
Public Sub ShowSheet(ByVal ws As Worksheet)
    ws.Visible = xlSheetVisible
End Sub

' Sets or removes bold font.
Public Sub SetBold(ByVal rng As Range, Optional ByVal boldOn As Boolean = True)
    rng.Font.Bold = boldOn
End Sub

' Sets the font color. Example: SetFontColor ws.Range("A1"), RGB(192, 0, 0)
Public Sub SetFontColor(ByVal rng As Range, ByVal fontColor As Long)
    rng.Font.Color = fontColor
End Sub
