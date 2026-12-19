Attribute VB_Name = "TestSnippets"
Option Explicit

' Self-checks for the lib modules. Run RunAllTests; results go to a message box
' and failures are listed in the Immediate window (Ctrl+G).

Private mPassed As Long
Private mFailed As Long
Private mSkipped As Long
Private mFailures As String

Public Sub RunAllTests()
    Dim ws As Worksheet

    mPassed = 0
    mFailed = 0
    mSkipped = 0
    mFailures = vbNullString

    Application.ScreenUpdating = False
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))

    On Error GoTo Crash
    TestRanges ws
    TestArrays ws
    TestText
    TestFiles
    TestCollections ws
    TestApp
    TestExternal
    TestStore

Finish:
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    ThisWorkbook.Worksheets("Home").Activate
    Application.ScreenUpdating = True

    If Len(mFailures) > 0 Then Debug.Print "FAILED:" & vbCrLf & mFailures
    MsgBox "Passed: " & mPassed & vbCrLf & "Failed: " & mFailed & vbCrLf & "Skipped: " & mSkipped & _
           IIf(mFailed > 0, vbCrLf & vbCrLf & mFailures, ""), _
           IIf(mFailed = 0, vbInformation, vbExclamation), "Test results"
    Exit Sub

Crash:
    mFailed = mFailed + 1
    mFailures = mFailures & "Unexpected error " & Err.Number & ": " & Err.Description & vbCrLf
    Resume Finish
End Sub

Private Sub Check(ByVal condition As Boolean, ByVal testName As String)
    If condition Then
        mPassed = mPassed + 1
    Else
        mFailed = mFailed + 1
        mFailures = mFailures & testName & vbCrLf
    End If
End Sub

Private Sub Skip(ByVal testName As String, ByVal reason As String)
    mSkipped = mSkipped + 1
    Debug.Print "SKIPPED: " & testName & " (" & reason & ")"
End Sub

Private Sub TestRanges(ByVal ws As Worksheet)
    Dim lo As ListObject

    Check LastRow(ws) = 0, "LastRow on empty sheet"
    Check LastColumn(ws) = 0, "LastColumn on empty sheet"

    ws.Range("A1").Value = "only A1"
    Check LastRow(ws) = 1, "LastRow with only A1"
    ws.Range("A1").ClearContents

    ws.Range("B5").Value = "x"
    Check LastRow(ws) = 5, "LastRow sheet"
    Check LastRow(ws, "B") = 5, "LastRow column B"
    Check LastRow(ws, 1) = 0, "LastRow empty column A"
    Check LastColumn(ws) = 2, "LastColumn sheet"
    Check LastColumn(ws, 5) = 2, "LastColumn row 5"
    ws.Cells.Clear

    ws.Range("D1:E3").Value = ws.Evaluate("{""Name"",""Qty"";""a"",1;""b"",2}")
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("D1:E3"), , xlYes)
    Check TableDataRowCount(lo) = 2, "TableDataRowCount"
    Check TableRowCountWithHeader(lo) = 3, "TableRowCountWithHeader"
    ClearTableData lo
    Check TableDataRowCount(lo) = 0, "ClearTableData"
    lo.Delete
    ws.Cells.Clear

    ws.Range("A1:B4").Value = ws.Evaluate("{""Key"",""Val"";""c"",3;""a"",1;""b"",2}")
    SortRangeByColumn ws.Range("A1:B4"), 1
    Check ws.Range("A2").Value = "a" And ws.Range("B4").Value = 3, "SortRangeByColumn"

    ReplaceInRange ws.Range("A2:A4"), "a", "z", True
    Check ws.Range("A2").Value = "z", "ReplaceInRange whole cell"

    CopyValues ws.Range("A1:B4"), ws.Range("D1")
    Check ws.Range("E4").Value = 3, "CopyValues"

    ws.Rows(3).Hidden = True
    ws.Columns("B").Hidden = True
    UnhideAll ws
    Check Not ws.Rows(3).Hidden And Not ws.Columns("B").Hidden, "UnhideAll"

    FilterColumn ws.Range("A1:B4"), 1, "b"
    Check ws.Rows(2).Hidden, "FilterColumn hides other rows"
    ClearAllFilters ws
    Check Not ws.Rows(2).Hidden, "ClearAllFilters"
    ws.AutoFilterMode = False

    DeleteRows ws, 2
    Check ws.Range("A2").Value = "b", "DeleteRows"
    DeleteColumns ws, "A"
    Check ws.Range("A1").Value = "Val", "DeleteColumns"
    ws.Cells.Clear
End Sub

Private Sub TestArrays(ByVal ws As Worksheet)
    Dim data As Variant
    Dim columnData As Variant
    Dim flipped As Variant
    Dim emptyArr() As Variant

    ws.Range("A1:C2").Value = ws.Evaluate("{1,2,3;4,5,6}")
    data = ws.Range("A1:C2").Value

    Check Is2DArray(data), "Is2DArray with range values"
    Check Not Is2DArray(Array(1, 2)), "Is2DArray with 1D array"
    Check Not Is2DArray(emptyArr), "Is2DArray with empty array"
    Check Not Is2DArray(5), "Is2DArray with a number"

    columnData = GetArrayColumn(data, 3)
    Check UBound(columnData, 1) = 2 And columnData(2, 1) = 6, "GetArrayColumn"

    flipped = TransposeArray(data)
    Check UBound(flipped, 1) = 3 And UBound(flipped, 2) = 2 And flipped(3, 2) = 6, "TransposeArray"

    WriteArray ws.Range("E1"), data
    Check ws.Range("G2").Value = 6, "WriteArray"

    WriteFirstColumns ws.Range("E5"), data, 2
    Check ws.Range("F6").Value = 5 And IsEmpty(ws.Range("G6").Value), "WriteFirstColumns"
    ws.Cells.Clear
End Sub

Private Sub TestText()
    Check CleanText("  a" & vbLf & "b  ") = "ab", "CleanText removes line breaks"
    Check CleanText("a" & ChrW(160) & "b") = "a b", "CleanText non-breaking space"
    Check CleanText("a   b", True) = "a b", "CleanText collapse spaces"
    Check CleanText(CVErr(xlErrNA)) = "", "CleanText error value"
    Check IsBlank(" " & ChrW(160) & vbTab), "IsBlank whitespace"
    Check Not IsBlank("x"), "IsBlank text"
    Check WordCount("one  two" & vbLf & "three") = 3, "WordCount"
    Check WordCount("") = 0, "WordCount empty"
    Check SafeFileName("a/b:c*?.txt") = "a_b_c_.txt", "SafeFileName"
    Check SafeFileName("report. ") = "report", "SafeFileName trailing dot"
    Check NormalizeLanguageTag("EN_us") = "en-US", "NormalizeLanguageTag en-US"
    Check NormalizeLanguageTag("zh_hans_cn") = "zh-Hans-CN", "NormalizeLanguageTag zh-Hans-CN"
    Check NormalizeLanguageTag("es-419") = "es-419", "NormalizeLanguageTag es-419"
    Check NormalizeLanguageTag("TR") = "tr", "NormalizeLanguageTag tr"
End Sub

Private Sub TestFiles()
    Dim fsObj As Object
    Dim root As String

    Check GetFileName("C:\Data\report.xlsx") = "report.xlsx", "GetFileName"
    Check GetBaseName("C:\Data\report.xlsx") = "report", "GetBaseName"
    Check GetParentFolder("C:\Data\report.xlsx") = "C:\Data", "GetParentFolder"
    Check GetExtension("C:\Data\report.xlsx") = "xlsx", "GetExtension"

    Set fsObj = CreateObject("Scripting.FileSystemObject")
    root = Environ$("TEMP") & "\snippet_library_test"
    If fsObj.FolderExists(root) Then fsObj.DeleteFolder root, True
    fsObj.CreateFolder root
    fsObj.CreateFolder root & "\sub"
    fsObj.CreateTextFile(root & "\a.csv").Close
    fsObj.CreateTextFile(root & "\b.txt").Close
    fsObj.CreateTextFile(root & "\~$lock.csv").Close
    fsObj.CreateTextFile(root & "\sub\c.CSV").Close

    Check FolderExists(root), "FolderExists"
    Check FileExists(root & "\a.csv"), "FileExists"
    Check FindFiles(root, "*.csv").Count = 2, "FindFiles with subfolders"
    Check FindFiles(root, "*.csv", False).Count = 1, "FindFiles without subfolders"
    Check FindFiles(root & "\missing").Count = 0, "FindFiles missing folder"

    fsObj.DeleteFolder root, True

    Check IsWorkbookOpen(ThisWorkbook.Name), "IsWorkbookOpen"
    Check Not CloseWorkbookByName("no_such_file.xlsx"), "CloseWorkbookByName not open"
End Sub

Private Sub TestCollections(ByVal ws As Worksheet)
    Dim counts As Object

    ws.Range("A1:A5").Value = Application.Transpose(Array("Apple", "apple", "Pear", "", "Pear"))
    Set counts = CountValues(ws.Range("A1:A5"))
    Check counts.Count = 2, "CountValues distinct keys"
    Check counts("APPLE") = 2, "CountValues case-insensitive"
    Check CountValues(ws.Range("A1:A5"), True).Count = 3, "CountValues case-sensitive"
    Check UBound(UniqueValues(ws.Range("A1:A5"))) = 1, "UniqueValues"
    ws.Cells.Clear
End Sub

Private Sub TestApp()
    Dim eventsBefore As Boolean
    eventsBefore = Application.EnableEvents

    PerformanceModeOn
    Check Not Application.EnableEvents And Application.Calculation = xlCalculationManual, "PerformanceModeOn"
    PerformanceModeOff
    Check Application.EnableEvents = eventsBefore And Application.Calculation = xlCalculationAutomatic, "PerformanceModeOff restores"
    Application.ScreenUpdating = False

    StartTimer
    Check ElapsedTime() = "00:00:00", "ElapsedTime format"
End Sub

Private Sub TestExternal()
    Dim wb As Workbook
    Dim filePath As String
    Dim sheetName As String
    Dim cellValue As Variant
    Dim counts As Variant

    filePath = Environ$("TEMP") & "\snippet_library_ado_test.xlsx"
    Application.DisplayAlerts = False
    Set wb = Workbooks.Add
    sheetName = wb.Worksheets(1).Name
    wb.Worksheets(1).Range("A1:B3").Value = wb.Worksheets(1).Evaluate("{""Item"",""Qty"";""x"",5;""y"",7}")
    wb.SaveAs filePath, xlOpenXMLWorkbook
    wb.Close False
    Application.DisplayAlerts = True

    On Error Resume Next
    cellValue = ReadClosedCell(filePath, sheetName, "B3")
    If Err.Number <> 0 Then
        Skip "ReadClosedCell", Err.Description
        Err.Clear
    Else
        Check cellValue = 7, "ReadClosedCell"
        cellValue = ReadClosedSheet(filePath, sheetName)
        Check UBound(cellValue, 1) = 1 And UBound(cellValue, 2) = 1 And cellValue(0, 1) = "y", "ReadClosedSheet"
    End If

    counts = CountWordsWithWord(Array("one two", "three"))
    If Err.Number <> 0 Then
        Skip "CountWordsWithWord", Err.Description
        Err.Clear
    Else
        Check counts(0) = 2 And counts(1) = 1, "CountWordsWithWord"
    End If
    On Error GoTo 0

    Kill filePath
End Sub

Private Sub TestStore()
    Dim category As String
    Dim code As String
    Dim sample As String
    Dim countBefore As Long
    Dim found As Boolean

    Check ProcedureNameFromCode("' Adds one" & vbCrLf & "Public Function AddOne(ByVal n As Long) As Long" & vbCrLf & "End Function") = "AddOne", _
          "ProcedureNameFromCode Function"
    Check ProcedureNameFromCode("Private Static Sub Demo()") = "Demo", "ProcedureNameFromCode Private Static Sub"
    Check ProcedureNameFromCode("Property Get Total() As Long") = "Total", "ProcedureNameFromCode Property Get"
    Check ProcedureNameFromCode("Dim n As Long") = "", "ProcedureNameFromCode without a procedure"
    Check FirstCommentLine("' Adds one" & vbLf & "Sub A()") = "Adds one", "FirstCommentLine"
    Check FirstCommentLine("Sub A()" & vbLf & "' inside") = "", "FirstCommentLine without a header comment"
    Check NormalizeLineBreaks("a" & vbCrLf & "b" & vbCr & "c") = "a" & vbLf & "b" & vbLf & "c", "NormalizeLineBreaks"

    If SnippetExists("zzTestSnippet") Then DeleteSnippet "zzTestSnippet"
    If SnippetExists("zzTestSnippet2") Then DeleteSnippet "zzTestSnippet2"
    countBefore = SnippetCount()
    sample = "' Test snippet" & vbCrLf & "Public Sub zzTestSnippet()" & vbCrLf & "    Debug.Print ""=1+1""" & vbCrLf & "End Sub"

    AddSnippet "zzTestSnippet", "Tests", sample
    Check SnippetCount() = countBefore + 1, "AddSnippet"
    found = GetSnippet("ZZTESTSNIPPET", category, code)
    Check found, "GetSnippet is case-insensitive"
    Check category = "Tests" And code = NormalizeLineBreaks(sample), "GetSnippet keeps the code exactly"

    UpdateSnippet "zzTestSnippet", "zzTestSnippet2", Replace(sample, "zzTestSnippet", "zzTestSnippet2")
    Check SnippetExists("zzTestSnippet2") And Not SnippetExists("zzTestSnippet"), "UpdateSnippet renames"

    Check DeleteSnippet("zzTestSnippet2"), "DeleteSnippet"
    Check SnippetCount() = countBefore, "DeleteSnippet removes the row"
    Check Not DeleteSnippet("zzTestSnippet2"), "DeleteSnippet missing snippet"
End Sub
