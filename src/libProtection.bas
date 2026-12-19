Attribute VB_Name = "libProtection"
Option Explicit

' Sheet protection helpers. Avoid hard-coding real passwords in code.

' Protects a sheet: users can format cells, rows and columns and insert hyperlinks,
' but cannot insert or delete rows and columns or sort.
Public Sub ProtectSheet(ByVal ws As Worksheet, ByVal sheetPassword As String, _
                        Optional ByVal filteringAllowed As Boolean = False)
    ws.Protect Password:=sheetPassword, DrawingObjects:=False, Contents:=True, Scenarios:=False, _
        AllowFormattingCells:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True, _
        AllowInsertingColumns:=False, AllowInsertingRows:=False, AllowInsertingHyperlinks:=True, _
        AllowDeletingColumns:=False, AllowDeletingRows:=False, AllowSorting:=False, _
        AllowFiltering:=filteringAllowed, AllowUsingPivotTables:=False
    ws.EnableSelection = xlNoRestrictions
End Sub

' Removes sheet protection.
Public Sub UnprotectSheet(ByVal ws As Worksheet, ByVal sheetPassword As String)
    ws.Unprotect Password:=sheetPassword
End Sub

' Locks cells and optionally hides their formulas. Takes effect once the sheet is protected.
Public Sub LockCells(ByVal rng As Range, Optional ByVal hideFormulas As Boolean = True)
    rng.Locked = True
    rng.FormulaHidden = hideFormulas
End Sub
