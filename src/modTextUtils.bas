Attribute VB_Name = "modTextUtils"
'==============================================================================
' modTextUtils - string and path helpers with no knowledge of Excel or Word
'
' Everything here is pure: same input, same output, no side effects. That makes
' this the one module the unit tests can exercise without opening an Office
' application, and it keeps the Office-aware modules free of fiddly string code.
'==============================================================================
Option Explicit

' Word ends a paragraph with a carriage return (Chr 13) alone. Text arriving from
' an Excel cell is separated by Chr 10 (Alt+Enter) or by a Windows CRLF pair.
' Writing a CRLF or a bare Chr 10 into a Word range does NOT reliably create a
' paragraph, so every multi-line value is normalised to Chr 13 before it is
' handed to Word.
Public Const WORD_PARAGRAPH As String = vbCr

'------------------------------------------------------------------------------
' Split a multi-line cell value into an array of trimmed, non-empty lines.
' Returns a zero-length String array when there is nothing to show, so callers
' can always test LBound/UBound instead of juggling Empty.
'------------------------------------------------------------------------------
Public Function SplitLines(ByVal value As Variant) As String()
    Dim raw As String
    raw = CStr(value & "")
    raw = Replace(raw, vbCrLf, vbLf)
    raw = Replace(raw, vbCr, vbLf)
    ' A literal "\n" typed into a cell is a common authoring habit; honour it.
    raw = Replace(raw, "\n", vbLf)

    ' Split("") returns a ZERO-LENGTH array, not an array holding one empty
    ' string. UBound is then -1, "ReDim keep(0 To -1)" raises error 9, and
    ' because the caller is a worksheet macro the failure arrives as a modal
    ' dialog rather than as a return value. An empty cell is the most ordinary
    ' input this function has, so it is handled first and explicitly.
    If Len(raw) = 0 Then
        SplitLines = EmptyStringArray()
        Exit Function
    End If

    Dim parts() As String
    parts = Split(raw, vbLf)
    If UBound(parts) < LBound(parts) Then
        SplitLines = EmptyStringArray()
        Exit Function
    End If

    Dim keep() As String
    ReDim keep(0 To UBound(parts))

    Dim i As Long, n As Long, one As String
    For i = LBound(parts) To UBound(parts)
        one = Trim$(parts(i))
        ' Strip a bullet character the author may have typed by hand - Word
        ' supplies the bullet glyph itself from the list style.
        Do While Len(one) > 1 And InStr("-*" & ChrW$(8226) & ChrW$(183), Left$(one, 1)) > 0
            one = Trim$(Mid$(one, 2))
        Loop
        If Len(one) > 0 Then
            keep(n) = one
            n = n + 1
        End If
    Next i

    If n = 0 Then
        SplitLines = EmptyStringArray()
    Else
        ReDim Preserve keep(0 To n - 1)
        SplitLines = keep
    End If
End Function

'------------------------------------------------------------------------------
' A genuinely empty String array: LBound 0, UBound -1, so LineCount returns 0 and
' For loops simply do not run.
'
' Split("") is the idiomatic way to obtain one. "ReDim a(0 To -1)" looks like it
' should work and is a runtime error, and an array that is merely never ReDim'd
' makes UBound raise instead of answering - which turns every caller into a
' place that needs an error handler.
'------------------------------------------------------------------------------
Public Function EmptyStringArray() As String()
    EmptyStringArray = Split(vbNullString)
End Function

Public Function LineCount(ByRef lines() As String) As Long
    On Error Resume Next
    LineCount = UBound(lines) - LBound(lines) + 1
    If Err.Number <> 0 Then LineCount = 0
    On Error GoTo 0
    If LineCount < 0 Then LineCount = 0
End Function

'------------------------------------------------------------------------------
' Join lines into the single string Word turns into one paragraph per line.
'------------------------------------------------------------------------------
Public Function JoinParagraphs(ByRef lines() As String) As String
    If LineCount(lines) = 0 Then Exit Function
    JoinParagraphs = Join(lines, WORD_PARAGRAPH)
End Function

'------------------------------------------------------------------------------
' Collapse anything Word would treat as a paragraph break into a single space.
' Used for fields that must stay on one line (a job title, a location).
'------------------------------------------------------------------------------
Public Function FlattenToSingleLine(ByVal value As Variant) As String
    Dim s As String
    s = CStr(value & "")
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    FlattenToSingleLine = Trim$(s)
End Function

'------------------------------------------------------------------------------
' Two-digit category number: 1 -> "01". Format$ is locale-dependent for numbers
' in general, but the "00" picture is not, so this is safe on any machine.
'------------------------------------------------------------------------------
Public Function TwoDigit(ByVal n As Long) As String
    If n < 0 Then n = 0
    If n < 10 Then
        TwoDigit = "0" & CStr(n)
    Else
        TwoDigit = CStr(n)
    End If
End Function

Public Function JoinPath(ByVal folder As String, ByVal leaf As String) As String
    Dim f As String, l As String
    f = folder
    l = leaf
    Do While Len(f) > 0 And Right$(f, 1) = "\"
        f = Left$(f, Len(f) - 1)
    Loop
    Do While Len(l) > 0 And Left$(l, 1) = "\"
        l = Mid$(l, 2)
    Loop
    If Len(f) = 0 Then
        JoinPath = l
    ElseIf Len(l) = 0 Then
        JoinPath = f
    Else
        JoinPath = f & "\" & l
    End If
End Function

'------------------------------------------------------------------------------
' Make a string safe to use as a Windows file name. Also caps the length: the
' whole path has to stay inside MAX_PATH, and job titles can be long.
'------------------------------------------------------------------------------
Public Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant, i As Long, out As String
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbCr, vbLf, vbTab)
    out = Trim$(s)
    For i = LBound(bad) To UBound(bad)
        out = Replace(out, bad(i), "-")
    Next i
    Do While InStr(out, "--") > 0
        out = Replace(out, "--", "-")
    Loop
    out = Trim$(out)
    Do While Len(out) > 0 And (Right$(out, 1) = "." Or Right$(out, 1) = "-")
        out = Left$(out, Len(out) - 1)
    Loop
    If Len(out) > 120 Then out = Left$(out, 120)
    If Len(out) = 0 Then out = "Job_Description"
    SafeFileName = out
End Function

'------------------------------------------------------------------------------
' Expand {title} {level} {department} {family} in the configured file name
' pattern. Unknown placeholders are left alone so a typo is visible in the
' produced file name rather than silently swallowed.
'------------------------------------------------------------------------------
Public Function ExpandFileName(ByVal pattern As String, ByVal jd As Object) As String
    Dim s As String
    s = pattern
    s = Replace(s, "{title}", jd.Title, , , vbTextCompare)
    s = Replace(s, "{level}", jd.JobLevel, , , vbTextCompare)
    s = Replace(s, "{department}", jd.Department, , , vbTextCompare)
    s = Replace(s, "{family}", jd.JobFamily, , , vbTextCompare)
    ExpandFileName = SafeFileName(s)
End Function

Public Function ToBoolean(ByVal value As Variant, ByVal fallback As Boolean) As Boolean
    Dim s As String
    s = LCase$(Trim$(CStr(value & "")))
    Select Case s
        Case "true", "yes", "y", "1", "on":   ToBoolean = True
        Case "false", "no", "n", "0", "off":  ToBoolean = False
        Case Else:                            ToBoolean = fallback
    End Select
End Function

' Timestamp for log lines and for the "last generated" audit column. Fixed
' picture so log files sort lexically.
Public Function TimeStampNow() As String
    TimeStampNow = Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Function
