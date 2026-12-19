Attribute VB_Name = "DevTools"
Option Explicit

' Exports all VBA components to text files so the code can be versioned in Git.

Private Const COMPONENT_STD_MODULE As Long = 1
Private Const COMPONENT_CLASS_MODULE As Long = 2
Private Const COMPONENT_FORM As Long = 3
Private Const COMPONENT_DOCUMENT As Long = 100

' Exports every module, class, form and document module to a folder.
' Default folder: "src" next to the workbook. Returns the number of exported files.
Public Function ExportModules(Optional ByVal targetFolder As String = "") As Long
    Dim fsObj As Object
    Dim comp As Object
    Dim extension As String
    Dim filePath As String
    Dim oldFiles As Collection
    Dim oldFile As Variant
    Dim f As Object

    If Len(targetFolder) = 0 Then
        If Len(ThisWorkbook.Path) = 0 Then
            MsgBox "Save the workbook first.", vbExclamation, "Export modules"
            Exit Function
        End If
        targetFolder = ThisWorkbook.Path & Application.PathSeparator & "src"
    End If

    Set fsObj = CreateObject("Scripting.FileSystemObject")
    If Not fsObj.FolderExists(targetFolder) Then fsObj.CreateFolder targetFolder

    ' Remove earlier exports first, so deleted or renamed components do not stay behind.
    Set oldFiles = New Collection
    For Each f In fsObj.GetFolder(targetFolder).Files
        Select Case LCase$(fsObj.GetExtensionName(f.Path))
            Case "bas", "cls", "frm", "frx": oldFiles.Add f.Path
        End Select
    Next f
    For Each oldFile In oldFiles
        fsObj.DeleteFile oldFile, True
    Next oldFile

    For Each comp In ThisWorkbook.VBProject.VBComponents
        Select Case comp.Type
            Case COMPONENT_STD_MODULE: extension = ".bas"
            Case COMPONENT_CLASS_MODULE, COMPONENT_DOCUMENT: extension = ".cls"
            Case COMPONENT_FORM: extension = ".frm"
            Case Else: extension = vbNullString
        End Select

        If Len(extension) > 0 Then
            filePath = targetFolder & Application.PathSeparator & comp.Name & extension
            comp.Export filePath
            ExportModules = ExportModules + 1
        End If
    Next comp
End Function

' Runs ExportModules only when a "src" folder already exists next to the workbook.
' Called before every save, so the exported code always matches the workbook.
Public Sub ExportModulesIfSourceFolderExists()
    Dim folderPath As String
    If Len(ThisWorkbook.Path) = 0 Then Exit Sub
    folderPath = ThisWorkbook.Path & Application.PathSeparator & "src"
    If CreateObject("Scripting.FileSystemObject").FolderExists(folderPath) Then ExportModules folderPath
End Sub

' Exports the modules to the default "src" folder and reports the result.
Public Sub ExportModulesNow()
    Dim exportedCount As Long
    exportedCount = ExportModules()
    If exportedCount > 0 Then
        MsgBox exportedCount & " files exported to the src folder.", vbInformation, "Export modules"
    End If
End Sub
