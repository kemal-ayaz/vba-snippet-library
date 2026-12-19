Attribute VB_Name = "libFiles"
Option Explicit

' File, folder and workbook helpers. FileSystemObject is late bound, so no reference is needed.

' Shared FileSystemObject used by the file helpers.
Private Function Fso() As Object
    Static cached As Object
    If cached Is Nothing Then Set cached = CreateObject("Scripting.FileSystemObject")
    Set Fso = cached
End Function

' Shows a file picker and returns the selected paths. Returns an empty collection on Cancel.
' Example: Set files = PickFiles(): If files.Count = 0 Then Exit Sub
Public Function PickFiles(Optional ByVal dialogTitle As String = "Select the files", _
                          Optional ByVal filterName As String = "Excel files", _
                          Optional ByVal filterPattern As String = "*.xlsx;*.xlsm;*.xls", _
                          Optional ByVal multiSelect As Boolean = True) As Collection
    Dim result As Collection
    Dim item As Variant

    Set result = New Collection
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = dialogTitle
        .AllowMultiSelect = multiSelect
        .Filters.Clear
        .Filters.Add filterName, filterPattern
        If .Show = -1 Then
            For Each item In .SelectedItems
                result.Add CStr(item)
            Next item
        End If
        .Filters.Clear
    End With
    Set PickFiles = result
End Function

' Shows a folder picker and returns the selected folder. Returns "" on Cancel.
Public Function PickFolder(Optional ByVal dialogTitle As String = "Select the folder") As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = dialogTitle
        .AllowMultiSelect = False
        If .Show = -1 Then PickFolder = .SelectedItems(1)
    End With
End Function

' "C:\Data\report.xlsx" -> "C:\Data"
Public Function GetParentFolder(ByVal filePath As String) As String
    GetParentFolder = Fso().GetParentFolderName(filePath)
End Function

' "C:\Data\report.xlsx" -> "report.xlsx"
Public Function GetFileName(ByVal filePath As String) As String
    GetFileName = Fso().GetFileName(filePath)
End Function

' "C:\Data\report.xlsx" -> "report"
Public Function GetBaseName(ByVal filePath As String) As String
    GetBaseName = Fso().GetBaseName(filePath)
End Function

' "C:\Data\report.xlsx" -> "xlsx"
Public Function GetExtension(ByVal filePath As String) As String
    GetExtension = Fso().GetExtensionName(filePath)
End Function

' Returns True when the file exists.
Public Function FileExists(ByVal filePath As String) As Boolean
    FileExists = Fso().FileExists(filePath)
End Function

' Returns True when the folder exists.
Public Function FolderExists(ByVal folderPath As String) As Boolean
    FolderExists = Fso().FolderExists(folderPath)
End Function

' Returns the full paths of files that match a pattern, optionally searching subfolders.
' Example: Set files = FindFiles("C:\Data", "*.csv"). Office lock files (~$...) are skipped.
Public Function FindFiles(ByVal folderPath As String, Optional ByVal pattern As String = "*", _
                          Optional ByVal includeSubfolders As Boolean = True) As Collection
    Dim result As Collection
    Set result = New Collection
    If Fso().FolderExists(folderPath) Then
        CollectFiles Fso().GetFolder(folderPath), LCase$(pattern), includeSubfolders, result
    End If
    Set FindFiles = result
End Function

' Recursive helper for FindFiles.
Private Sub CollectFiles(ByVal folder As Object, ByVal pattern As String, _
                         ByVal includeSubfolders As Boolean, ByVal result As Collection)
    Dim f As Object
    Dim subFolder As Object

    For Each f In folder.Files
        If Left$(f.Name, 2) <> "~$" Then
            If LCase$(f.Name) Like pattern Then result.Add f.Path
        End If
    Next f

    If includeSubfolders Then
        For Each subFolder In folder.SubFolders
            CollectFiles subFolder, pattern, True, result
        Next subFolder
    End If
End Sub

' Creates a new workbook with the given number of sheets and restores the Excel setting afterwards.
Public Function NewWorkbook(Optional ByVal sheetCount As Long = 1) As Workbook
    Dim previousCount As Long
    previousCount = Application.SheetsInNewWorkbook

    On Error GoTo CleanUp
    Application.SheetsInNewWorkbook = sheetCount
    Set NewWorkbook = Workbooks.Add

CleanUp:
    Application.SheetsInNewWorkbook = previousCount
    If Err.Number <> 0 Then Err.Raise Err.Number, "NewWorkbook", Err.Description
End Function

' Creates a new workbook from a template file (.xltx, .xltm or any workbook).
Public Function NewWorkbookFromTemplate(ByVal templatePath As String) As Workbook
    Set NewWorkbookFromTemplate = Workbooks.Add(Template:=templatePath)
End Function

' Returns True when a workbook with this file name is open.
Public Function IsWorkbookOpen(ByVal fileName As String) As Boolean
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.Name, fileName, vbTextCompare) = 0 Then
            IsWorkbookOpen = True
            Exit Function
        End If
    Next wb
End Function

' Closes an open workbook by file name. Returns True when it was found and closed.
Public Function CloseWorkbookByName(ByVal fileName As String, Optional ByVal saveBeforeClose As Boolean = False) As Boolean
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.Name, fileName, vbTextCompare) = 0 Then
            wb.Close SaveChanges:=saveBeforeClose
            CloseWorkbookByName = True
            Exit Function
        End If
    Next wb
End Function
