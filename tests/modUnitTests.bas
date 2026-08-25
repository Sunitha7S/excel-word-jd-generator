Attribute VB_Name = "modUnitTests"
'==============================================================================
' modUnitTests - the tests that need neither Word nor a template.
'
' They cover the pure layer: text normalisation, file naming, path resolution,
' the level lookup and the grid arithmetic. That layer is where the fiddly
' off-by-one mistakes live, and it is the only part of the system that can be
' tested in milliseconds instead of seconds.
'
' Everything that requires a rendered document - pagination, blank pages,
' headings staying with their bullets - is tested by tests\Run-Tests.ps1
' against real output. The two suites are deliberately separate: mixing them
' would mean waiting thirty seconds to find out that a string was trimmed
' wrongly.
'
' Run from the "Start Here" sheet button, or from the Immediate window:
'     ?RunUnitTestsHeadless()
'==============================================================================
Option Explicit

Private mPassed As Long
Private mFailed As Long
Private mLog    As String

'==============================================================================
Public Sub RunUnitTests()
    MsgBox RunUnitTestsHeadless(), vbInformation, "VBA unit tests"
End Sub

Public Function RunUnitTestsHeadless() As String
    mPassed = 0
    mFailed = 0
    mLog = ""

    Dim names As Variant, i As Long
    names = Array("Test_SplitLines", "Test_JoinParagraphs", "Test_FlattenToSingleLine", _
                  "Test_TwoDigit", "Test_SafeFileName", "Test_JoinPath", "Test_ToBoolean", _
                  "Test_CeilingDiv", "Test_LevelConfig", "Test_ConfigPaths", _
                  "Test_CategoryBlock", "Test_DisclaimerFallback")

    For i = LBound(names) To UBound(names)
        RunOneTest CStr(names(i))
    Next i

    Dim head As String
    head = mPassed & " passed, " & mFailed & " failed" & vbCrLf & String$(50, "-") & vbCrLf
    RunUnitTestsHeadless = head & mLog
End Function

'------------------------------------------------------------------------------
' Call one test by NAME, through Application.Run, inside an error handler.
'
' VBA has no exceptions, so an unhandled error inside a test does not fail that
' test - it stops the whole run and, when Excel is hidden, puts up a modal
' dialog nobody can see. The automation then hangs indefinitely and reports
' nothing at all.
'
' Dispatching by name is what makes the handler possible: the trap lives OUTSIDE
' the test, so an error anywhere in it is attributed to that test and the suite
' carries on to the next one.
'------------------------------------------------------------------------------
Private Sub RunOneTest(ByVal testName As String)
    On Error GoTo Raised
    Application.Run testName
    Exit Sub
Raised:
    Fail testName, "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

'==============================================================================
' ASSERTIONS
'==============================================================================
Private Sub AssertEqual(ByVal testName As String, ByVal actual As Variant, ByVal expected As Variant)
    If CStr(actual) = CStr(expected) Then
        Pass testName
    Else
        Fail testName, "expected [" & CStr(expected) & "] but got [" & CStr(actual) & "]"
    End If
End Sub

Private Sub AssertTrue(ByVal testName As String, ByVal condition As Boolean)
    If condition Then Pass testName Else Fail testName, "expected True"
End Sub

Private Sub Pass(ByVal testName As String)
    mPassed = mPassed + 1
    mLog = mLog & "PASS  " & testName & vbCrLf
End Sub

Private Sub Fail(ByVal testName As String, ByVal detail As String)
    mFailed = mFailed + 1
    mLog = mLog & "FAIL  " & testName & " - " & detail & vbCrLf
End Sub

'==============================================================================
' TEXT
'==============================================================================
Public Sub Test_SplitLines()
    On Error GoTo Raised
    Dim lines() As String

    lines = modTextUtils.SplitLines("alpha" & vbLf & "beta" & vbLf & "gamma")
    AssertEqual "SplitLines: three lines", modTextUtils.LineCount(lines), 3
    AssertEqual "SplitLines: first line", lines(0), "alpha"

    ' Windows line endings, blank lines and stray spacing must all normalise.
    lines = modTextUtils.SplitLines("alpha" & vbCrLf & vbCrLf & "  beta  " & vbCr & "")
    AssertEqual "SplitLines: blanks dropped", modTextUtils.LineCount(lines), 2
    AssertEqual "SplitLines: trimmed", lines(1), "beta"

    ' Bullet characters typed by the author are removed - the list style draws
    ' the bullet, and two bullets on one line is the classic symptom.
    lines = modTextUtils.SplitLines("- alpha" & vbLf & ChrW$(8226) & " beta" & vbLf & "* gamma")
    AssertEqual "SplitLines: hand-typed dash removed", lines(0), "alpha"
    AssertEqual "SplitLines: hand-typed bullet removed", lines(1), "beta"
    AssertEqual "SplitLines: hand-typed star removed", lines(2), "gamma"

    lines = modTextUtils.SplitLines("")
    AssertEqual "SplitLines: empty input gives no lines", modTextUtils.LineCount(lines), 0

    lines = modTextUtils.SplitLines(Empty)
    AssertEqual "SplitLines: Empty variant gives no lines", modTextUtils.LineCount(lines), 0
    Exit Sub
Raised:
    Fail "Test_SplitLines", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

Public Sub Test_JoinParagraphs()
    On Error GoTo Raised
    Dim lines() As String
    lines = modTextUtils.SplitLines("one" & vbLf & "two")
    ' Word ends a paragraph with a bare CR; a CRLF would insert a line break
    ' inside one paragraph and the bullet would not repeat.
    AssertEqual "JoinParagraphs: CR separated", modTextUtils.JoinParagraphs(lines), "one" & vbCr & "two"

    Dim none() As String
    none = modTextUtils.EmptyStringArray()
    AssertEqual "JoinParagraphs: empty stays empty", modTextUtils.JoinParagraphs(none), ""
    Exit Sub
Raised:
    Fail "Test_JoinParagraphs", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

Public Sub Test_FlattenToSingleLine()
    On Error GoTo Raised
    AssertEqual "Flatten: newlines become spaces", _
        modTextUtils.FlattenToSingleLine("Head of" & vbCrLf & "Engineering"), "Head of Engineering"
    AssertEqual "Flatten: runs of spaces collapse", _
        modTextUtils.FlattenToSingleLine("  a    b  "), "a b"
    Exit Sub
Raised:
    Fail "Test_FlattenToSingleLine", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

Public Sub Test_TwoDigit()
    On Error GoTo Raised
    AssertEqual "TwoDigit: 1", modTextUtils.TwoDigit(1), "01"
    AssertEqual "TwoDigit: 9", modTextUtils.TwoDigit(9), "09"
    AssertEqual "TwoDigit: 10", modTextUtils.TwoDigit(10), "10"
    AssertEqual "TwoDigit: 13", modTextUtils.TwoDigit(13), "13"
    Exit Sub
Raised:
    Fail "Test_TwoDigit", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

Public Sub Test_SafeFileName()
    On Error GoTo Raised
    AssertEqual "SafeFileName: illegal characters replaced", _
        modTextUtils.SafeFileName("Head of R&D / Ops: EU?"), "Head of R&D - Ops- EU"
    AssertEqual "SafeFileName: empty falls back", modTextUtils.SafeFileName("   "), "Job_Description"
    AssertTrue "SafeFileName: length capped", Len(modTextUtils.SafeFileName(String$(400, "x"))) <= 120
    Exit Sub
Raised:
    Fail "Test_SafeFileName", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

Public Sub Test_JoinPath()
    On Error GoTo Raised
    AssertEqual "JoinPath: simple", modTextUtils.JoinPath("C:\a", "b\c.docx"), "C:\a\b\c.docx"
    AssertEqual "JoinPath: trailing separator on folder", _
        modTextUtils.JoinPath("C:\a\", "b"), "C:\a\b"
    AssertEqual "JoinPath: leading separator on leaf", _
        modTextUtils.JoinPath("C:\a", "\b"), "C:\a\b"
    Exit Sub
Raised:
    Fail "Test_JoinPath", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

Public Sub Test_ToBoolean()
    On Error GoTo Raised
    AssertTrue "ToBoolean: TRUE", modTextUtils.ToBoolean("TRUE", False)
    AssertTrue "ToBoolean: yes", modTextUtils.ToBoolean("yes", False)
    AssertTrue "ToBoolean: 1", modTextUtils.ToBoolean("1", False)
    AssertTrue "ToBoolean: false is false", Not modTextUtils.ToBoolean("false", True)
    AssertTrue "ToBoolean: nonsense falls back", modTextUtils.ToBoolean("maybe", True)
    Exit Sub
Raised:
    Fail "Test_ToBoolean", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

'==============================================================================
' GRID ARITHMETIC
'
' ceiling(categories / slots-per-row) is the whole of the grid sizing rule, and
' every off-by-one in the layout would start here.
'==============================================================================
Public Sub Test_CeilingDiv()
    On Error GoTo Raised
    AssertEqual "CeilingDiv: 4 in 2s", modCategoryEngine.CeilingDiv(4, 2), 2
    AssertEqual "CeilingDiv: 5 in 2s", modCategoryEngine.CeilingDiv(5, 2), 3
    AssertEqual "CeilingDiv: 6 in 2s", modCategoryEngine.CeilingDiv(6, 2), 3
    AssertEqual "CeilingDiv: 7 in 2s", modCategoryEngine.CeilingDiv(7, 2), 4
    AssertEqual "CeilingDiv: 7 in 3s", modCategoryEngine.CeilingDiv(7, 3), 3
    AssertEqual "CeilingDiv: zero categories", modCategoryEngine.CeilingDiv(0, 2), 0
    AssertEqual "CeilingDiv: zero divisor is not a crash", modCategoryEngine.CeilingDiv(5, 0), 0
    Exit Sub
Raised:
    Fail "Test_CeilingDiv", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

'==============================================================================
' CONFIGURATION
'==============================================================================
Public Sub Test_LevelConfig()
    On Error GoTo Raised
    modLevelConfig.Reset
    AssertTrue "LevelConfig: loads", modLevelConfig.LoadLevels()
    AssertTrue "LevelConfig: has levels", modLevelConfig.LevelCount > 0
    AssertTrue "LevelConfig: L1 known", modLevelConfig.IsKnownLevel("L1")
    AssertTrue "LevelConfig: lookup is case-insensitive", modLevelConfig.CategoriesFor("l1") > 0
    AssertTrue "LevelConfig: unknown level returns zero", modLevelConfig.CategoriesFor("ZZ99") = 0
    AssertTrue "LevelConfig: blank level returns zero", modLevelConfig.CategoriesFor("") = 0
    Exit Sub
Raised:
    Fail "Test_LevelConfig", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

Public Sub Test_ConfigPaths()
    On Error GoTo Raised
    ' A relative setting must resolve against the workbook, never against the
    ' process's current directory - which in an automated run is somewhere else
    ' entirely.
    Dim resolved As String
    resolved = modConfig.ResolvePath("templates\Demo_JD_Template.docx")
    AssertTrue "ResolvePath: relative becomes absolute", Mid$(resolved, 2, 1) = ":"
    AssertTrue "ResolvePath: anchored on the workbook", _
        InStr(1, resolved, ThisWorkbook.Path, vbTextCompare) = 1

    AssertEqual "ResolvePath: absolute is left alone", _
        modConfig.ResolvePath("C:\somewhere\x.docx"), "C:\somewhere\x.docx"
    AssertEqual "ResolvePath: UNC is left alone", _
        modConfig.ResolvePath("\\server\share\x.docx"), "\\server\share\x.docx"
    Exit Sub
Raised:
    Fail "Test_ConfigPaths", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

'==============================================================================
' RECORD SHAPING
'==============================================================================
Public Sub Test_CategoryBlock()
    On Error GoTo Raised
    Dim cat As clsCategory
    Set cat = New clsCategory
    cat.Name = "Transport Scheduling"
    cat.RawBullets = "Book carriers." & vbLf & "Confirm windows."

    AssertEqual "Category: bullets counted", cat.BulletCount, 2

    ' The number comes from the POSITION, never from the data.
    Dim block As String
    block = cat.ToParagraphBlock(3)
    AssertEqual "Category: numbered heading", Split(block, vbCr)(0), "03  Transport Scheduling"
    AssertEqual "Category: paragraph count", UBound(Split(block, vbCr)) + 1, 3

    Dim bare As clsCategory
    Set bare = New clsCategory
    bare.Name = "Empty"
    AssertEqual "Category: heading only when there are no bullets", _
        bare.ToParagraphBlock(1), "01  Empty"
    Exit Sub
Raised:
    Fail "Test_CategoryBlock", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub

Public Sub Test_DisclaimerFallback()
    On Error GoTo Raised
    Dim jd As clsJobDescription
    Set jd = New clsJobDescription
    jd.Title = "Logistics Coordinator"

    AssertTrue "Disclaimer: default is generated when the cell is blank", _
        InStr(modWordGenerator.EffectiveDisclaimer(jd), "Logistics Coordinator") > 0

    jd.Disclaimer = "Bespoke wording."
    AssertEqual "Disclaimer: author's wording wins", _
        modWordGenerator.EffectiveDisclaimer(jd), "Bespoke wording."
    Exit Sub
Raised:
    Fail "Test_DisclaimerFallback", "raised error " & Err.Number & " (" & Err.Description & ")"
End Sub
