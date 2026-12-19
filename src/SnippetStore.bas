Attribute VB_Name = "SnippetStore"
Option Explicit

' Snippet storage for the Snippet Library form.
' Snippets live in the table tblSnippets on the hidden sheet "Snippets":
'   Name | Category | Description | Code | Updated
' The description is the first comment line of the code.

Private Const SHEET_NAME As String = "Snippets"
Private Const TABLE_NAME As String = "tblSnippets"
Private Const COL_NAME As Long = 1
Private Const COL_CATEGORY As Long = 2
Private Const COL_DESCRIPTION As Long = 3
Private Const COL_CODE As Long = 4
Private Const COL_UPDATED As Long = 5
Private Const MODULE_PREFIX As String = "lib"
Private Const COMPONENT_STD_MODULE As Long = 1
Private Const MAX_CELL_LENGTH As Long = 32000

Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal destination As LongPtr, ByVal source As LongPtr, ByVal length As LongPtr)

' Opens the Snippet Library form (also on Ctrl+Shift+L).
' The form is created by name, so this module compiles even before the form exists.
Public Sub ShowSnippetLibrary()
    VBA.UserForms.Add("frmSnippetLibrary").Show vbModeless
End Sub

Private Function SnippetTable() As ListObject
    Set SnippetTable = ThisWorkbook.Worksheets(SHEET_NAME).ListObjects(TABLE_NAME)
End Function

' Number of stored snippets.
Public Function SnippetCount() As Long
    Dim lo As ListObject
    Set lo = SnippetTable()
    If Not lo.DataBodyRange Is Nothing Then SnippetCount = lo.DataBodyRange.Rows.Count
End Function

' All snippets as a 1-based 2D array (Name, Category, Description, Code, Updated), or Empty.
Public Function SnippetData() As Variant
    Dim lo As ListObject
    Dim result() As Variant
    Dim c As Long

    Set lo = SnippetTable()
    If lo.DataBodyRange Is Nothing Then Exit Function

    If lo.DataBodyRange.Rows.Count = 1 Then
        ReDim result(1 To 1, 1 To lo.ListColumns.Count)
        For c = 1 To lo.ListColumns.Count
            result(1, c) = lo.DataBodyRange.Cells(1, c).Value
        Next c
        SnippetData = result
    Else
        SnippetData = lo.DataBodyRange.Value
    End If
End Function

' Position of a snippet inside the table (case-insensitive), or 0 when it does not exist.
Public Function FindSnippetRow(ByVal snippetName As String) As Long
    Dim data As Variant
    Dim i As Long

    data = SnippetData()
    If IsEmpty(data) Then Exit Function
    For i = 1 To UBound(data, 1)
        If StrComp(CStr(data(i, COL_NAME)), snippetName, vbTextCompare) = 0 Then
            FindSnippetRow = i
            Exit Function
        End If
    Next i
End Function

' Returns True when a snippet with this name exists.
Public Function SnippetExists(ByVal snippetName As String) As Boolean
    SnippetExists = (FindSnippetRow(snippetName) > 0)
End Function

' Reads a snippet. Returns False when it does not exist.
Public Function GetSnippet(ByVal snippetName As String, ByRef category As String, ByRef code As String) As Boolean
    Dim rowIndex As Long
    Dim lo As ListObject

    rowIndex = FindSnippetRow(snippetName)
    If rowIndex = 0 Then Exit Function

    Set lo = SnippetTable()
    category = CStr(lo.DataBodyRange.Cells(rowIndex, COL_CATEGORY).Value)
    code = CStr(lo.DataBodyRange.Cells(rowIndex, COL_CODE).Value)
    GetSnippet = True
End Function

' Adds a new snippet. The name must not exist yet.
Public Sub AddSnippet(ByVal snippetName As String, ByVal category As String, ByVal code As String)
    Dim newRow As ListRow
    If SnippetExists(snippetName) Then Err.Raise vbObjectError + 513, "AddSnippet", snippetName & " already exists."

    Set newRow = SnippetTable().ListRows.Add
    WriteSnippetRow newRow.Range, snippetName, category, code
    SortSnippets
End Sub

' Replaces the code of a snippet. The snippet is renamed when newName differs from oldName.
Public Sub UpdateSnippet(ByVal oldName As String, ByVal newName As String, ByVal code As String)
    Dim rowIndex As Long
    Dim lo As ListObject

    rowIndex = FindSnippetRow(oldName)
    If rowIndex = 0 Then Err.Raise vbObjectError + 514, "UpdateSnippet", oldName & " was not found."
    If StrComp(oldName, newName, vbTextCompare) <> 0 And SnippetExists(newName) Then
        Err.Raise vbObjectError + 513, "UpdateSnippet", newName & " already exists."
    End If

    Set lo = SnippetTable()
    WriteSnippetRow lo.ListRows(rowIndex).Range, newName, _
                    CStr(lo.DataBodyRange.Cells(rowIndex, COL_CATEGORY).Value), code
    SortSnippets
End Sub

' Deletes a snippet. Returns False when it does not exist.
Public Function DeleteSnippet(ByVal snippetName As String) As Boolean
    Dim rowIndex As Long
    rowIndex = FindSnippetRow(snippetName)
    If rowIndex = 0 Then Exit Function
    SnippetTable().ListRows(rowIndex).Delete
    DeleteSnippet = True
End Function

Private Sub WriteSnippetRow(ByVal rowRange As Range, ByVal snippetName As String, _
                            ByVal category As String, ByVal code As String)
    code = NormalizeLineBreaks(code)
    If Len(code) > MAX_CELL_LENGTH Then Err.Raise vbObjectError + 515, "WriteSnippetRow", "The code is too long for one cell."

    ' A leading apostrophe makes Excel store the text exactly as typed
    ' (no formulas, and a comment mark at the start is kept).
    rowRange.Cells(1, COL_NAME).Value = "'" & snippetName
    rowRange.Cells(1, COL_CATEGORY).Value = "'" & category
    rowRange.Cells(1, COL_DESCRIPTION).Value = "'" & FirstCommentLine(code)
    rowRange.Cells(1, COL_CODE).Value = "'" & code
    rowRange.Cells(1, COL_UPDATED).Value = Now
End Sub

Private Sub SortSnippets()
    Dim lo As ListObject
    Set lo = SnippetTable()
    If lo.DataBodyRange Is Nothing Then Exit Sub
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add Key:=lo.ListColumns(COL_NAME).DataBodyRange, SortOn:=xlSortOnValues, Order:=xlAscending
        .Header = xlYes
        .Apply
    End With
End Sub

' Stored code uses line feeds only; the form and the clipboard use CR+LF.
Public Function NormalizeLineBreaks(ByVal code As String) As String
    code = Replace(code, vbCrLf, vbLf)
    NormalizeLineBreaks = Replace(code, vbCr, vbLf)
End Function

' Name of the first Sub, Function or Property in the code, or "" when there is none.
Public Function ProcedureNameFromCode(ByVal code As String) As String
    Dim codeLines() As String
    Dim i As Long
    Dim t As String
    Dim keywords As Variant
    Dim keyword As Variant
    Dim cutAt As Long
    Dim changed As Boolean

    codeLines = Split(NormalizeLineBreaks(code), vbLf)
    keywords = Array("Sub ", "Function ", "Property Get ", "Property Let ", "Property Set ")

    For i = LBound(codeLines) To UBound(codeLines)
        t = Trim$(codeLines(i))
        Do
            changed = False
            For Each keyword In Array("Public ", "Private ", "Friend ", "Static ")
                If StrComp(Left$(t, Len(keyword)), keyword, vbTextCompare) = 0 Then
                    t = Trim$(Mid$(t, Len(keyword) + 1))
                    changed = True
                End If
            Next keyword
        Loop While changed

        For Each keyword In keywords
            If StrComp(Left$(t, Len(keyword)), keyword, vbTextCompare) = 0 Then
                t = Trim$(Mid$(t, Len(keyword) + 1))
                cutAt = InStr(1, t, "(")
                If cutAt = 0 Then cutAt = InStr(1, t, " ")
                If cutAt > 0 Then t = Left$(t, cutAt - 1)
                ProcedureNameFromCode = Trim$(t)
                Exit Function
            End If
        Next keyword
    Next i
End Function

' First comment line of the code without the comment mark, used as the description.
Public Function FirstCommentLine(ByVal code As String) As String
    Dim codeLines() As String
    Dim i As Long
    Dim t As String

    codeLines = Split(NormalizeLineBreaks(code), vbLf)
    For i = LBound(codeLines) To UBound(codeLines)
        t = Trim$(codeLines(i))
        If Left$(t, 1) = "'" Then
            FirstCommentLine = Trim$(Mid$(t, 2))
            Exit Function
        ElseIf Len(t) > 0 Then
            Exit Function
        End If
    Next i
End Function

' Copies every procedure of the lib* modules into the snippet table.
' Existing snippets with the same name are replaced when overwrite is True.
' Returns the number of snippets added or updated. Needs access to the VBA project.
Public Function ImportSnippetsFromModules(Optional ByVal overwrite As Boolean = True) As Long
    Dim comp As Object
    Dim cm As Object
    Dim lineNo As Long
    Dim nextLine As Long
    Dim procName As String
    Dim procKind As Long
    Dim code As String

    For Each comp In ThisWorkbook.VBProject.VBComponents
        If comp.Type = COMPONENT_STD_MODULE And StrComp(Left$(comp.Name, Len(MODULE_PREFIX)), MODULE_PREFIX, vbTextCompare) = 0 Then
            Set cm = comp.CodeModule
            lineNo = cm.CountOfDeclarationLines + 1
            Do While lineNo <= cm.CountOfLines
                procName = cm.ProcOfLine(lineNo, procKind)
                If Len(procName) = 0 Then
                    nextLine = lineNo + 1
                Else
                    code = ProcedureCode(cm, procName, procKind)
                    If Not SnippetExists(procName) Then
                        AddSnippet procName, comp.Name, code
                        ImportSnippetsFromModules = ImportSnippetsFromModules + 1
                    ElseIf overwrite Then
                        UpdateSnippet procName, procName, code
                        ImportSnippetsFromModules = ImportSnippetsFromModules + 1
                    End If
                    nextLine = cm.ProcStartLine(procName, procKind) + cm.ProcCountLines(procName, procKind)
                End If
                If nextLine <= lineNo Then nextLine = lineNo + 1
                lineNo = nextLine
            Loop
        End If
    Next comp
End Function

' Code of one procedure, including the comment block directly above it.
Private Function ProcedureCode(ByVal cm As Object, ByVal procName As String, ByVal procKind As Long) As String
    Dim startLine As Long
    Dim bodyLine As Long
    Dim firstLine As Long

    startLine = cm.ProcStartLine(procName, procKind)
    bodyLine = cm.ProcBodyLine(procName, procKind)
    firstLine = bodyLine
    Do While firstLine > 1
        If Left$(Trim$(cm.Lines(firstLine - 1, 1)), 1) <> "'" Then Exit Do
        firstLine = firstLine - 1
    Loop
    ProcedureCode = TrimBlankLines(cm.Lines(firstLine, startLine + cm.ProcCountLines(procName, procKind) - firstLine))
End Function

Private Function TrimBlankLines(ByVal code As String) As String
    Dim codeLines() As String
    Dim firstIndex As Long
    Dim lastIndex As Long
    Dim i As Long
    Dim result As String

    codeLines = Split(NormalizeLineBreaks(code), vbLf)
    firstIndex = LBound(codeLines)
    lastIndex = UBound(codeLines)
    Do While firstIndex < lastIndex And Len(Trim$(codeLines(firstIndex))) = 0
        firstIndex = firstIndex + 1
    Loop
    Do While lastIndex > firstIndex And Len(Trim$(codeLines(lastIndex))) = 0
        lastIndex = lastIndex - 1
    Loop
    For i = firstIndex To lastIndex
        If i > firstIndex Then result = result & vbLf
        result = result & codeLines(i)
    Next i
    TrimBlankLines = result
End Function

' Writes every snippet to a "snippets" folder next to the workbook, one file per category,
' so the snippets can be versioned in Git. Runs only when the folder already exists.
Public Sub ExportSnippetsIfFolderExists()
    Dim fsObj As Object
    Dim folderPath As String
    Dim data As Variant
    Dim categoryFiles As Object
    Dim oldFiles As Collection
    Dim oldFile As Variant
    Dim i As Long
    Dim category As Variant
    Dim fileNo As Integer
    Dim f As Object

    If Len(ThisWorkbook.Path) = 0 Then Exit Sub
    folderPath = ThisWorkbook.Path & Application.PathSeparator & "snippets"
    Set fsObj = CreateObject("Scripting.FileSystemObject")
    If Not fsObj.FolderExists(folderPath) Then Exit Sub

    Set oldFiles = New Collection
    For Each f In fsObj.GetFolder(folderPath).Files
        If LCase$(fsObj.GetExtensionName(f.Path)) = "bas" Then oldFiles.Add f.Path
    Next f
    For Each oldFile In oldFiles
        fsObj.DeleteFile oldFile, True
    Next oldFile

    data = SnippetData()
    If IsEmpty(data) Then Exit Sub

    Set categoryFiles = CreateObject("Scripting.Dictionary")
    categoryFiles.CompareMode = vbTextCompare
    For i = 1 To UBound(data, 1)
        category = CStr(data(i, COL_CATEGORY))
        If Len(category) = 0 Then category = "Uncategorized"
        If Not categoryFiles.Exists(category) Then categoryFiles.Add category, ""
        categoryFiles(category) = categoryFiles(category) & Replace(CStr(data(i, COL_CODE)), vbLf, vbCrLf) & vbCrLf & vbCrLf
    Next i

    For Each category In categoryFiles.Keys
        fileNo = FreeFile
        Open folderPath & Application.PathSeparator & category & ".bas" For Output As #fileNo
        Print #fileNo, "' Snippets: " & category; vbCrLf
        Print #fileNo, categoryFiles(category);
        Close #fileNo
    Next category
End Sub

' Saves the workbook without prompts (used after every change in the form).
Public Sub SaveLibrary()
    Dim alerts As Boolean
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    ThisWorkbook.Save
    Application.DisplayAlerts = alerts
End Sub

' Puts Unicode text on the Windows clipboard. Returns False when the clipboard is busy.
Public Function CopyTextToClipboard(ByVal clipText As String) As Boolean
    Const CF_UNICODETEXT As Long = 13
    Const GMEM_MOVEABLE As Long = &H2

    Dim hMem As LongPtr
    Dim pMem As LongPtr
    Dim byteCount As LongPtr

    byteCount = (Len(clipText) + 1) * 2
    hMem = GlobalAlloc(GMEM_MOVEABLE, byteCount)
    If hMem = 0 Then Exit Function

    pMem = GlobalLock(hMem)
    If pMem = 0 Then
        GlobalFree hMem
        Exit Function
    End If
    CopyMemory pMem, StrPtr(clipText), byteCount
    GlobalUnlock hMem

    If OpenClipboard(0) = 0 Then
        GlobalFree hMem
        Exit Function
    End If
    EmptyClipboard
    If SetClipboardData(CF_UNICODETEXT, hMem) = 0 Then
        CloseClipboard
        GlobalFree hMem
        Exit Function
    End If
    CloseClipboard
    CopyTextToClipboard = True
End Function
