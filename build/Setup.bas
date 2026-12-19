Attribute VB_Name = "Setup"
Option Explicit

' Builds the Snippet Library workbook.
' Steps:
'   1. Save a new workbook as .xlsm in the repository folder (next to "build" and "src").
'   2. In the VBA editor import every .bas file from src and this file.
'   3. Run BuildSnippetLibrary. It creates the sheets, the snippet table, the form and the
'      workbook events, and loads the procedures of the lib modules into the table.
'   4. Remove this Setup module and save.
' Requires "Trust access to the VBA project object model".

Private Const FORM_NAME As String = "frmSnippetLibrary"
Private Const COMPONENT_FORM As Long = 3

Public Sub BuildSnippetLibrary()
    Dim homeSheet As Worksheet
    Dim storeSheet As Worksheet
    Dim lo As ListObject
    Dim codePath As String
    Dim importedCount As Long

    If Len(ThisWorkbook.Path) = 0 Then
        MsgBox "Save the workbook in the repository folder first.", vbExclamation, "Setup"
        Exit Sub
    End If
    codePath = ThisWorkbook.Path & Application.PathSeparator & "build" & Application.PathSeparator & "frmSnippetLibrary_code.txt"
    If Not CreateObject("Scripting.FileSystemObject").FileExists(codePath) Then
        MsgBox "Not found: " & codePath, vbExclamation, "Setup"
        Exit Sub
    End If

    Application.EnableEvents = False
    Application.DisplayAlerts = False

    ' Sheets: one visible Home sheet and the hidden Snippets sheet.
    ThisWorkbook.Worksheets(1).Visible = xlSheetVisible
    Do While ThisWorkbook.Worksheets.Count > 1
        ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count).Visible = xlSheetVisible
        ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count).Delete
    Loop
    Set homeSheet = ThisWorkbook.Worksheets(1)
    ClearSheet homeSheet
    homeSheet.Name = "Home"

    On Error Resume Next
    ThisWorkbook.Names("rngSnippets").Delete
    On Error GoTo 0

    Set storeSheet = ThisWorkbook.Worksheets.Add(After:=homeSheet)
    storeSheet.Name = "Snippets"
    storeSheet.Range("A1:E1").Value = Array("Name", "Category", "Description", "Code", "Updated")
    Set lo = storeSheet.ListObjects.Add(xlSrcRange, storeSheet.Range("A1:E2"), , xlYes)
    lo.Name = "tblSnippets"
    lo.TableStyle = "TableStyleLight9"
    lo.DataBodyRange.Delete
    storeSheet.Columns("A").ColumnWidth = 28
    storeSheet.Columns("B").ColumnWidth = 16
    storeSheet.Columns("C").ColumnWidth = 60
    storeSheet.Columns("D").ColumnWidth = 80
    storeSheet.Columns("E").ColumnWidth = 18
    storeSheet.Columns("E").NumberFormat = "yyyy-mm-dd hh:mm"

    BuildHomeSheet homeSheet

    ' Sheet and workbook code.
    ReplaceCode SheetComponent(homeSheet).CodeModule, "Option Explicit"
    SheetComponent(homeSheet).Name = "shtHome"
    ReplaceCode SheetComponent(storeSheet).CodeModule, "Option Explicit"
    SheetComponent(storeSheet).Name = "shtSnippets"
    ReplaceCode ThisWorkbook.VBProject.VBComponents(ThisWorkbook.CodeName).CodeModule, WorkbookCode()

    BuildForm codePath

    importedCount = ImportSnippetsFromModules(True)
    storeSheet.Visible = xlSheetHidden
    homeSheet.Activate
    homeSheet.Range("A1").Select

    Application.DisplayAlerts = True
    Application.EnableEvents = True

    MsgBox "Snippet Library is ready with " & importedCount & " snippets." & vbCrLf & _
           "Remove the Setup module and save the workbook.", vbInformation, "Setup"
End Sub

Private Sub ClearSheet(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Cells.Validation.Delete
    Do While ws.Shapes.Count > 0
        ws.Shapes(1).Delete
    Loop
    Do While ws.ListObjects.Count > 0
        ws.ListObjects(1).Delete
    Loop
    ws.Cells.ColumnWidth = 8.43
    ws.Cells.RowHeight = 15
End Sub

Private Sub BuildHomeSheet(ByVal ws As Worksheet)
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Columns("A").ColumnWidth = 3
    ws.Columns("B").ColumnWidth = 100
    With ws.Range("B2")
        .Value = "VBA Snippet Library"
        .Font.Size = 20
        .Font.Bold = True
    End With
    ws.Rows(2).RowHeight = 32
    ws.Range("B4").Value = "The library opens automatically when this workbook is opened."
    ws.Range("B5").Value = "To open it again: Ctrl+Shift+L, or run the macro ShowSnippetLibrary."
    ws.Range("B7").Value = "Search: type part of a name or description to filter the list."
    ws.Range("B8").Value = "Copy: copies the code in the box to the clipboard."
    ws.Range("B9").Value = "Update: saves the code in the box over the selected snippet."
    ws.Range("B10").Value = "Delete: removes the selected snippet."
    ws.Range("B11").Value = "Save as new: adds the code in the box as a new snippet. The name comes from the Sub or Function line."
    ws.Range("B12").Value = "The first comment line of a snippet is its description."
    ws.Range("B14").Value = "Snippets are stored on the hidden sheet ""Snippets"". Every change is saved immediately."
    ws.Range("B4:B14").Font.Color = RGB(64, 64, 64)
End Sub

' Creates the user form with its controls and loads its code from build\frmSnippetLibrary_code.txt.
Private Sub BuildForm(ByVal codePath As String)
    Dim comp As Object
    Dim formDesigner As Object
    Dim ctl As Object

    ' An existing form is emptied and reused: a removed component keeps its name until the
    ' macro ends, so it cannot be removed and added again in one run.
    On Error Resume Next
    Set comp = ThisWorkbook.VBProject.VBComponents(FORM_NAME)
    On Error GoTo 0
    If comp Is Nothing Then
        Set comp = ThisWorkbook.VBProject.VBComponents.Add(COMPONENT_FORM)
        comp.Name = FORM_NAME
    Else
        Do While comp.Designer.Controls.Count > 0
            comp.Designer.Controls.Remove comp.Designer.Controls(0).Name
        Loop
        If comp.CodeModule.CountOfLines > 0 Then comp.CodeModule.DeleteLines 1, comp.CodeModule.CountOfLines
    End If
    comp.Properties("Caption").Value = "VBA Snippet Library"
    comp.Properties("Width").Value = 690
    comp.Properties("Height").Value = 500
    Set formDesigner = comp.Designer

    AddLabel formDesigner, "lblSearch", "Search", 12, 6, 420
    Set ctl = formDesigner.Controls.Add("Forms.TextBox.1", "txtSearch")
    SetBounds ctl, 12, 20, 420, 20

    AddLabel formDesigner, "lblCode", "Code (the first comment line is the description)", 12, 48, 420
    Set ctl = formDesigner.Controls.Add("Forms.TextBox.1", "txtCode")
    SetBounds ctl, 12, 62, 420, 340
    ctl.MultiLine = True
    ctl.WordWrap = False
    ctl.ScrollBars = 3
    ctl.EnterKeyBehavior = True
    ctl.TabKeyBehavior = True
    ctl.Font.Name = "Consolas"
    ctl.Font.Size = 10

    AddLabel formDesigner, "lblList", "Snippets", 444, 6, 222
    Set ctl = formDesigner.Controls.Add("Forms.ListBox.1", "lstSnippets")
    SetBounds ctl, 444, 20, 222, 382
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "135 pt;70 pt"

    AddButton formDesigner, "btnCopy", "Copy", 12, 412, 96
    AddButton formDesigner, "btnUpdate", "Update", 116, 412, 96
    AddButton formDesigner, "btnDelete", "Delete", 444, 412, 104
    AddButton formDesigner, "btnSave", "Save as new", 556, 412, 110

    Set ctl = formDesigner.Controls.Add("Forms.Label.1", "lblStatus")
    SetBounds ctl, 12, 446, 654, 16
    ctl.ForeColor = RGB(89, 89, 89)

    comp.CodeModule.AddFromFile codePath
End Sub

Private Sub AddLabel(ByVal formDesigner As Object, ByVal ctlName As String, ByVal labelText As String, _
                     ByVal x As Single, ByVal y As Single, ByVal w As Single)
    Dim ctl As Object
    Set ctl = formDesigner.Controls.Add("Forms.Label.1", ctlName)
    SetBounds ctl, x, y, w, 14
    ctl.Caption = labelText
End Sub

Private Sub AddButton(ByVal formDesigner As Object, ByVal ctlName As String, ByVal buttonText As String, _
                      ByVal x As Single, ByVal y As Single, ByVal w As Single)
    Dim ctl As Object
    Set ctl = formDesigner.Controls.Add("Forms.CommandButton.1", ctlName)
    SetBounds ctl, x, y, w, 26
    ctl.Caption = buttonText
End Sub

Private Sub SetBounds(ByVal ctl As Object, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    ctl.Left = x
    ctl.Top = y
    ctl.Width = w
    ctl.Height = h
End Sub

Private Function SheetComponent(ByVal ws As Worksheet) As Object
    Dim comp As Object
    If Len(ws.CodeName) > 0 Then
        Set SheetComponent = ThisWorkbook.VBProject.VBComponents(ws.CodeName)
        Exit Function
    End If
    For Each comp In ThisWorkbook.VBProject.VBComponents
        If comp.Type = 100 Then
            If comp.Properties("Name").Value = ws.Name Then
                Set SheetComponent = comp
                Exit Function
            End If
        End If
    Next comp
End Function

Private Sub ReplaceCode(ByVal cm As Object, ByVal code As String)
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
    cm.AddFromString code
End Sub

Private Function WorkbookCode() As String
    WorkbookCode = Join(Array( _
        "Option Explicit", _
        "", _
        "Private Sub Workbook_Open()", _
        "    Application.OnKey ""^+l"", ""ShowSnippetLibrary""", _
        "    ShowSnippetLibrary", _
        "End Sub", _
        "", _
        "Private Sub Workbook_BeforeClose(Cancel As Boolean)", _
        "    Application.OnKey ""^+l""", _
        "End Sub", _
        "", _
        "' Keeps the exported snippets and modules up to date on every save.", _
        "Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)", _
        "    On Error Resume Next", _
        "    ExportSnippetsIfFolderExists", _
        "    ExportModulesIfSourceFolderExists", _
        "End Sub"), vbCrLf)
End Function
