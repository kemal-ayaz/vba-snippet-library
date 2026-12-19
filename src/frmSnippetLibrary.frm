VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSnippetLibrary 
   Caption         =   "VBA Snippet Library"
   ClientHeight    =   9420.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13560
   OleObjectBlob   =   "frmSnippetLibrary.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSnippetLibrary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Snippet Library form: search, view, copy, update, delete and add snippets.
' The description of a snippet is the first comment line of its code.

Private mSelectedName As String
Private mLoading As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = "VBA Snippet Library"
    LoadList vbNullString
    SetStatus SnippetCount() & " snippets. Type to filter the list, pick a snippet to see its code."
End Sub

Private Sub txtSearch_Change()
    LoadList txtSearch.Text
End Sub

' Fills the list with the snippets whose name or description contains filterText.
Private Sub LoadList(ByVal filterText As String)
    Dim data As Variant
    Dim i As Long

    mLoading = True
    lstSnippets.Clear
    data = SnippetData()
    If Not IsEmpty(data) Then
        For i = 1 To UBound(data, 1)
            If Len(filterText) = 0 _
               Or InStr(1, CStr(data(i, 1)), filterText, vbTextCompare) > 0 _
               Or InStr(1, CStr(data(i, 3)), filterText, vbTextCompare) > 0 Then
                lstSnippets.AddItem CStr(data(i, 1))
                lstSnippets.List(lstSnippets.ListCount - 1, 1) = CStr(data(i, 2))
            End If
        Next i
    End If

    For i = 0 To lstSnippets.ListCount - 1
        If StrComp(lstSnippets.List(i, 0), mSelectedName, vbTextCompare) = 0 Then
            lstSnippets.ListIndex = i
            Exit For
        End If
    Next i
    mLoading = False
End Sub

Private Sub lstSnippets_Click()
    Dim category As String
    Dim code As String

    If mLoading Or lstSnippets.ListIndex < 0 Then Exit Sub
    mSelectedName = lstSnippets.List(lstSnippets.ListIndex, 0)
    If GetSnippet(mSelectedName, category, code) Then
        txtCode.Text = Replace(code, vbLf, vbCrLf)
        txtCode.SelStart = 0
        SetStatus mSelectedName & "  |  " & category & "  |  " & FirstCommentLine(code)
    End If
End Sub

Private Sub btnCopy_Click()
    If Len(Trim$(txtCode.Text)) = 0 Then
        SetStatus "There is no code to copy."
    ElseIf CopyTextToClipboard(Replace(NormalizeLineBreaks(txtCode.Text), vbLf, vbCrLf)) Then
        SetStatus "Copied to the clipboard."
    Else
        SetStatus "The clipboard is busy. Try again."
    End If
End Sub

' Saves the code in the box over the selected snippet. A new procedure name renames it.
Private Sub btnUpdate_Click()
    Dim newName As String

    If Len(mSelectedName) = 0 Then
        SetStatus "Pick the snippet to update in the list first."
        Exit Sub
    End If
    If Len(Trim$(txtCode.Text)) = 0 Then
        SetStatus "The code box is empty. Use Delete to remove a snippet."
        Exit Sub
    End If

    newName = ProcedureNameFromCode(txtCode.Text)
    If Len(newName) = 0 Then newName = mSelectedName

    On Error GoTo Failed
    UpdateSnippet mSelectedName, newName, txtCode.Text
    mSelectedName = newName
    SaveLibrary
    LoadList txtSearch.Text
    SetStatus newName & " updated and saved."
    Exit Sub

Failed:
    MsgBox Err.Description, vbExclamation, "Update"
End Sub

' Deletes the selected snippet after a confirmation.
Private Sub btnDelete_Click()
    If Len(mSelectedName) = 0 Then
        SetStatus "Pick the snippet to delete in the list first."
        Exit Sub
    End If
    If MsgBox("Delete " & mSelectedName & "?", vbQuestion + vbYesNo + vbDefaultButton2, "Delete") <> vbYes Then Exit Sub

    DeleteSnippet mSelectedName
    SaveLibrary
    SetStatus mSelectedName & " deleted."
    mSelectedName = vbNullString
    txtCode.Text = vbNullString
    LoadList txtSearch.Text
End Sub

' Adds the code in the box as a new snippet in the Custom category. The name comes from
' the Sub/Function line; for code without a procedure the name is asked.
Private Sub btnSave_Click()
    Dim newName As String
    Dim category As String

    If Len(Trim$(txtCode.Text)) = 0 Then
        SetStatus "Write or paste the code first."
        Exit Sub
    End If

    newName = ProcedureNameFromCode(txtCode.Text)
    If Len(newName) = 0 Then
        newName = Trim$(InputBox("This code has no Sub or Function line. Name for the snippet:", "Save as new"))
        If Len(newName) = 0 Then Exit Sub
    End If

    If SnippetExists(newName) Then
        MsgBox newName & " already exists. Change the procedure name, or use Update to replace it.", _
               vbExclamation, "Save as new"
        Exit Sub
    End If

    category = "Custom"

    On Error GoTo Failed
    AddSnippet newName, category, txtCode.Text
    mSelectedName = newName
    SaveLibrary
    ' Clear the filter so the new snippet is visible and selected in the list.
    If Len(txtSearch.Text) > 0 Then txtSearch.Text = vbNullString Else LoadList vbNullString
    SetStatus newName & " added to " & category & " and saved."
    Exit Sub

Failed:
    MsgBox Err.Description, vbExclamation, "Save as new"
End Sub

Private Sub SetStatus(ByVal message As String)
    lblStatus.Caption = message
End Sub

