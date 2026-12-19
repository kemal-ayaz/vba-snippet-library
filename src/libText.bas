Attribute VB_Name = "libText"
Option Explicit

' Text cleaning and checks.

' Removes non-printing characters (codes 0-31), turns non-breaking spaces into normal
' spaces and trims the ends. collapseSpaces = True also turns repeated spaces into one.
' Error, Null and Empty values return an empty string.
Public Function CleanText(ByVal inputValue As Variant, Optional ByVal collapseSpaces As Boolean = False) As String
    Dim s As String
    Dim i As Long

    If IsError(inputValue) Or IsNull(inputValue) Or IsEmpty(inputValue) Then Exit Function

    s = CStr(inputValue)
    s = Replace(s, ChrW(160), " ")
    For i = 0 To 31
        s = Replace(s, Chr(i), vbNullString)
    Next i

    If collapseSpaces Then
        Do While InStr(1, s, "  ") > 0
            s = Replace(s, "  ", " ")
        Loop
    End If

    CleanText = Trim$(s)
End Function

' Returns True when a value is empty after cleaning (spaces and non-printing characters only).
' Error values are treated as blank.
Public Function IsBlank(ByVal inputValue As Variant) As Boolean
    IsBlank = (Len(CleanText(inputValue)) = 0)
End Function

' Counts words separated by spaces, tabs or line breaks.
Public Function WordCount(ByVal inputValue As Variant) As Long
    Dim s As String

    If IsError(inputValue) Or IsNull(inputValue) Or IsEmpty(inputValue) Then Exit Function

    s = CStr(inputValue)
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    s = CleanText(s, True)

    If Len(s) > 0 Then WordCount = UBound(Split(s, " ")) + 1
End Function

' Replaces characters that are not allowed in file or sheet names: \ / : * ? " < > | [ ] @
' Repeated replacement characters are merged and trailing dots and spaces are removed.
Public Function SafeFileName(ByVal fileName As String, Optional ByVal replaceWith As String = "_") As String
    Dim badChars As Variant
    Dim ch As Variant
    Dim s As String

    badChars = Array("\", "/", ":", "*", "?", Chr(34), "<", ">", "|", "[", "]", "@")
    s = CleanText(fileName)

    For Each ch In badChars
        s = Replace(s, ch, replaceWith)
    Next ch

    If Len(replaceWith) > 0 Then
        Do While InStr(1, s, replaceWith & replaceWith) > 0
            s = Replace(s, replaceWith & replaceWith, replaceWith)
        Loop
    End If

    Do While Len(s) > 0 And (Right$(s, 1) = "." Or Right$(s, 1) = " ")
        s = Left$(s, Len(s) - 1)
    Loop

    SafeFileName = s
End Function

' Normalizes a language tag: "EN_us" -> "en-US", "zh_hans_cn" -> "zh-Hans-CN", "es-419" stays.
Public Function NormalizeLanguageTag(ByVal tag As String) As String
    Dim parts() As String
    Dim i As Long

    tag = Replace(Trim$(tag), "_", "-")
    If Len(tag) = 0 Then Exit Function

    parts = Split(tag, "-")
    parts(0) = LCase$(parts(0))
    For i = 1 To UBound(parts)
        Select Case Len(parts(i))
            Case 4
                parts(i) = UCase$(Left$(parts(i), 1)) & LCase$(Mid$(parts(i), 2))
            Case 2, 3
                parts(i) = UCase$(parts(i))
            Case Else
                parts(i) = LCase$(parts(i))
        End Select
    Next i

    NormalizeLanguageTag = Join(parts, "-")
End Function
