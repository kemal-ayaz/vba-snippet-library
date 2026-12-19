Attribute VB_Name = "libExternal"
Option Explicit

' Reading closed workbooks with ADO and counting words with Word. Both are late bound.
' ADO needs the Microsoft ACE OLEDB 12.0 provider (installed with Office or the Access
' Database Engine) with the same bitness as Excel.

' Opens an ADO connection to a workbook file.
Private Function OpenWorkbookConnection(ByVal filePath As String, ByVal hasHeader As Boolean) As Object
    Dim conn As Object
    Dim headerMode As String

    If hasHeader Then headerMode = "YES" Else headerMode = "NO"
    Set conn = CreateObject("ADODB.Connection")
    conn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & filePath & _
              ";Extended Properties=""Excel 12.0 Xml;HDR=" & headerMode & ";IMEX=1"";"
    Set OpenWorkbookConnection = conn
End Function

' Reads one cell from a closed workbook. Example: ReadClosedCell("C:\Data\a.xlsx", "Sheet1", "B3")
Public Function ReadClosedCell(ByVal filePath As String, ByVal sheetName As String, ByVal cellAddress As String) As Variant
    Dim conn As Object
    Dim rs As Object
    Dim errNumber As Long
    Dim errText As String

    On Error GoTo Fail
    Set conn = OpenWorkbookConnection(filePath, False)
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open "SELECT * FROM [" & sheetName & "$" & cellAddress & ":" & cellAddress & "]", conn

    If Not rs.EOF Then ReadClosedCell = rs.Fields(0).Value

    rs.Close
    conn.Close
    Exit Function

Fail:
    errNumber = Err.Number
    errText = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State <> 0 Then rs.Close
    If Not conn Is Nothing Then If conn.State <> 0 Then conn.Close
    On Error GoTo 0
    Err.Raise errNumber, "ReadClosedCell", errText
End Function

' Reads a whole sheet from a closed workbook. Returns a 0-based array shaped (field, record),
' or Empty when the sheet has no data rows. Use TransposeArray to write it to a sheet.
' whereClause example: "WHERE [Status] IS NOT NULL"
Public Function ReadClosedSheet(ByVal filePath As String, ByVal sheetName As String, _
                                Optional ByVal hasHeader As Boolean = True, _
                                Optional ByVal whereClause As String = "") As Variant
    Dim conn As Object
    Dim rs As Object
    Dim errNumber As Long
    Dim errText As String

    On Error GoTo Fail
    Set conn = OpenWorkbookConnection(filePath, hasHeader)
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open Trim$("SELECT * FROM [" & sheetName & "$] " & whereClause), conn

    If Not rs.EOF Then ReadClosedSheet = rs.GetRows

    rs.Close
    conn.Close
    Exit Function

Fail:
    errNumber = Err.Number
    errText = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then If rs.State <> 0 Then rs.Close
    If Not conn Is Nothing Then If conn.State <> 0 Then conn.Close
    On Error GoTo 0
    Err.Raise errNumber, "ReadClosedSheet", errText
End Function

' Counts words the way Microsoft Word does, for a 1D array of texts.
' Returns a 1D array of Long with the same bounds. Starts and closes one hidden Word instance.
Public Function CountWordsWithWord(ByRef texts As Variant) As Variant
    Const wdStatisticWords As Long = 0
    Const wdDoNotSaveChanges As Long = 0

    Dim wordApp As Object
    Dim doc As Object
    Dim counts() As Long
    Dim i As Long
    Dim errNumber As Long
    Dim errText As String

    ReDim counts(LBound(texts) To UBound(texts))

    On Error GoTo CleanUp
    Set wordApp = CreateObject("Word.Application")
    wordApp.Visible = False
    Set doc = wordApp.Documents.Add

    For i = LBound(texts) To UBound(texts)
        doc.Content.Text = CStr(texts(i))
        counts(i) = doc.Content.ComputeStatistics(wdStatisticWords)
    Next i

CleanUp:
    errNumber = Err.Number
    errText = Err.Description
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close SaveChanges:=wdDoNotSaveChanges
    If Not wordApp Is Nothing Then wordApp.Quit
    On Error GoTo 0
    If errNumber <> 0 Then Err.Raise errNumber, "CountWordsWithWord", errText
    CountWordsWithWord = counts
End Function
