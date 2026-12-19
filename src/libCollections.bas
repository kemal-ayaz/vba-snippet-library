Attribute VB_Name = "libCollections"
Option Explicit

' Scripting.Dictionary helpers (late bound, no reference needed).

' Creates a dictionary. caseSensitive = False treats "Apple" and "apple" as the same key.
' The compare mode must be set before the first key is added.
Public Function NewDictionary(Optional ByVal caseSensitive As Boolean = False) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    If caseSensitive Then
        dict.CompareMode = vbBinaryCompare
    Else
        dict.CompareMode = vbTextCompare
    End If
    Set NewDictionary = dict
End Function

' Counts how often each value appears in a range. Blank cells and errors are skipped.
' Returns a dictionary: key = value, item = count.
Public Function CountValues(ByVal rng As Range, Optional ByVal caseSensitive As Boolean = False) As Object
    Dim dict As Object
    Dim cell As Range
    Dim dictKey As String

    Set dict = NewDictionary(caseSensitive)
    For Each cell In rng.Cells
        If Not IsError(cell.Value) Then
            dictKey = Trim$(CStr(cell.Value))
            If Len(dictKey) > 0 Then dict(dictKey) = dict(dictKey) + 1
        End If
    Next cell
    Set CountValues = dict
End Function

' Returns the distinct values of a range as a 0-based array.
Public Function UniqueValues(ByVal rng As Range, Optional ByVal caseSensitive As Boolean = False) As Variant
    UniqueValues = CountValues(rng, caseSensitive).Keys
End Function

' Prints every key and item of a dictionary to the Immediate window.
Public Sub PrintDictionary(ByVal dict As Object)
    Dim dictKey As Variant
    For Each dictKey In dict.Keys
        Debug.Print dictKey, dict(dictKey)
    Next dictKey
End Sub
