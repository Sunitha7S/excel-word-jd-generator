Attribute VB_Name = "modConfig"
'==============================================================================
' modConfig - every environment-dependent value the generator needs
'
' WHY THIS MODULE EXISTS
'   Nothing else in the project is allowed to know a file path, a folder name or
'   a policy switch. They ask modConfig. That is what makes the tool portable:
'   clone the repository anywhere, on any machine, and it still runs, because
'   the only absolute path in the system is the one Excel already knows -
'   ThisWorkbook.Path.
'
' WHERE THE VALUES COME FROM
'   The "Settings" worksheet, two columns: Key | Value. Missing keys fall back to
'   the defaults below, so a workbook without a Settings sheet still works.
'
' PATHS
'   Any relative path in Settings is resolved against the workbook's own folder.
'   "templates\Demo_JD_Template.docx" therefore means "the template that ships
'   next to this workbook", never "C:\somebody's machine\...".
'==============================================================================
Option Explicit

Public Const SHEET_JOBS      As String = "Job Descriptions"
Public Const SHEET_LEVELS    As String = "Level Config"
Public Const SHEET_SETTINGS  As String = "Settings"

' Bookmarks the template is expected to carry. Named here once so a typo shows
' up in one place instead of thirteen.
Public Const BM_TITLE        As String = "bmTitle"
Public Const BM_DEPARTMENT   As String = "bmDepartment"
Public Const BM_FAMILY       As String = "bmJobFamily"
Public Const BM_LEVEL        As String = "bmJobLevel"
Public Const BM_REPORTS_TO   As String = "bmReportsTo"
Public Const BM_LOCATION     As String = "bmLocation"
Public Const BM_PURPOSE      As String = "bmRolePurpose"
Public Const BM_SUMMARY      As String = "bmRoleSummary"
Public Const BM_GRID         As String = "bmCategoryGrid"
Public Const BM_DISCLAIMER   As String = "bmDisclaimer"
Public Const BM_QUALS        As String = "bmQualifications"
Public Const BM_EXPERIENCE   As String = "bmExperience"
Public Const BM_SKILLS       As String = "bmSkillsKnowledge"
Public Const BM_COMPETENCIES As String = "bmKeyCompetencies"
Public Const BM_CONSENT      As String = "bmEmployeeConsent"

' Paragraph styles the template defines. The generator only ever ASSIGNS these
' names - it never sets a font, a size or an indent. All visual design therefore
' lives in the .docx where a designer can change it without touching code.
Public Const STYLE_CATEGORY_HEADING As String = "JD Category Heading"
Public Const STYLE_BULLET           As String = "JD Bullet"
Public Const STYLE_BODY             As String = "JD Body"

' The style for a category slot the data does not reach - the trailing slot an
' odd category count always leaves. It carries none of the panel decoration, so
' the unused half of the last row is clean white space rather than an empty
' bordered box with a brand-coloured bar across the top of it.
Public Const STYLE_SLOT_BLANK       As String = "JD Slot Blank"

' Document variables written into the generated .docx. They travel with the file,
' so the pagination engine and the test harness can both read the facts the
' category engine discovered without being handed them as arguments.
Public Const DOCVAR_BASE_ROWS  As String = "JD_BaseGridRows"
Public Const DOCVAR_CATEGORIES As String = "JD_CategoryCount"
Public Const DOCVAR_LEVEL      As String = "JD_JobLevel"

' --- defaults, used when the Settings sheet is silent -------------------------
Private Const DEF_TEMPLATE_PATH   As String = "templates\Demo_JD_Template.docx"
Private Const DEF_OUTPUT_FOLDER   As String = "output"
Private Const DEF_LOG_FOLDER      As String = "output\logs"
Private Const DEF_FILENAME_FORMAT As String = "{level}_{title}_JD"
Private Const DEF_MIN_LEAD_PARAS  As Long = 3
Private Const DEF_OVERFLOW_BREAK  As Boolean = True

Private mSettings As Object          ' Scripting.Dictionary, lazily built
Private mLoaded   As Boolean

'------------------------------------------------------------------------------
' Read the Settings sheet exactly once per session. Re-reading it per job would
' be a worksheet round trip for every single field lookup.
'------------------------------------------------------------------------------
Private Sub EnsureLoaded()
    If mLoaded Then Exit Sub

    Set mSettings = CreateObject("Scripting.Dictionary")
    mSettings.CompareMode = 1                       ' vbTextCompare - keys are case-insensitive

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_SETTINGS)
    On Error GoTo 0

    If Not ws Is Nothing Then
        Dim lastRow As Long, block As Variant, i As Long
        lastRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row     ' xlUp
        If lastRow >= 2 Then
            ' One array read instead of 2 * n cell reads. See docs/performance.md.
            block = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, 2)).Value2
            For i = LBound(block, 1) To UBound(block, 1)
                Dim k As String
                k = Trim$(CStr(block(i, 1) & ""))
                If Len(k) > 0 Then mSettings(k) = CStr(block(i, 2) & "")
            Next i
        End If
    End If

    mLoaded = True
End Sub

' Forces the next lookup to re-read the sheet. Used by the test harness after it
' rewrites Settings, and by anyone editing settings with the workbook open.
Public Sub ResetSettingsCache()
    mLoaded = False
    Set mSettings = Nothing
End Sub

Private Function SettingOrDefault(ByVal key As String, ByVal fallback As String) As String
    EnsureLoaded
    If mSettings.Exists(key) Then
        If Len(Trim$(mSettings(key))) > 0 Then
            SettingOrDefault = Trim$(mSettings(key))
            Exit Function
        End If
    End If
    SettingOrDefault = fallback
End Function

'------------------------------------------------------------------------------
' Turn a possibly relative path into an absolute one, anchored on the workbook.
' Recognised as already absolute: "C:\...", "\\server\share\...".
'------------------------------------------------------------------------------
Public Function ResolvePath(ByVal p As String) As String
    Dim s As String
    s = Trim$(p)
    If Len(s) = 0 Then
        ResolvePath = ThisWorkbook.Path
        Exit Function
    End If

    Dim isAbsolute As Boolean
    isAbsolute = (Mid$(s, 2, 1) = ":") Or (Left$(s, 2) = "\\")

    If Not isAbsolute Then
        s = modTextUtils.JoinPath(ThisWorkbook.Path, s)
    End If

    ' Collapse any ".." the setting contained. The demo workbook sits in data\
    ' and the template in templates\, so "..\templates\Demo_JD_Template.docx" is
    ' the natural way to write it. Windows would open that path unchanged, but
    ' every log line and every error message would carry the ".." with it, and a
    ' path a person cannot read is a path they cannot check.
    '
    ' GetAbsolutePathName also resolves a relative path against the CURRENT
    ' directory - which in an automated run is wherever the host happens to be -
    ' so it is only ever handed the already-absolute string above.
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso Is Nothing Then s = fso.GetAbsolutePathName(s)
    On Error GoTo 0

    ' Trailing separators make Dir() on folders behave inconsistently.
    Do While Len(s) > 3 And Right$(s, 1) = "\"
        s = Left$(s, Len(s) - 1)
    Loop
    ResolvePath = s
End Function

Public Function TemplatePath() As String
    TemplatePath = ResolvePath(SettingOrDefault("TemplatePath", DEF_TEMPLATE_PATH))
End Function

Public Function OutputFolder() As String
    OutputFolder = ResolvePath(SettingOrDefault("OutputFolder", DEF_OUTPUT_FOLDER))
End Function

Public Function LogFolder() As String
    LogFolder = ResolvePath(SettingOrDefault("LogFolder", DEF_LOG_FOLDER))
End Function

' Pattern for the output file name. {title} {level} {department} {family} are
' substituted; the result is then stripped of characters Windows rejects.
Public Function FileNameFormat() As String
    FileNameFormat = SettingOrDefault("FileNameFormat", DEF_FILENAME_FORMAT)
End Function

'------------------------------------------------------------------------------
' PAGINATION POLICY
'
' MinLeadParagraphs - how many of a category's own paragraphs (its heading plus
'   the bullets under it) must share a page before the heading counts as
'   "sitting with its content". This describes the DESIGN, not a job level, so
'   one value governs every level and every category.
'
' OverflowStartsNewPage - whether categories beyond the template's own grid rows
'   begin on a fresh page. TRUE reproduces the layout convention that the first
'   page carries the shipped grid and nothing else, leaving deliberate headroom
'   at its foot. FALSE lets responsibilities flow continuously.
'------------------------------------------------------------------------------
Public Function MinLeadParagraphs() As Long
    Dim v As String
    v = SettingOrDefault("MinLeadParagraphs", CStr(DEF_MIN_LEAD_PARAS))
    If IsNumeric(v) Then
        MinLeadParagraphs = CLng(v)
    Else
        MinLeadParagraphs = DEF_MIN_LEAD_PARAS
    End If
    If MinLeadParagraphs < 2 Then MinLeadParagraphs = 2
End Function

Public Function OverflowStartsNewPage() As Boolean
    OverflowStartsNewPage = modTextUtils.ToBoolean( _
        SettingOrDefault("OverflowStartsNewPage", CStr(DEF_OVERFLOW_BREAK)), DEF_OVERFLOW_BREAK)
End Function

' Whether the Word window is shown while a single JD is generated from the UI.
' The batch and test paths always run Word hidden, whatever this says.
Public Function ShowWordWhileGenerating() As Boolean
    ShowWordWhileGenerating = modTextUtils.ToBoolean(SettingOrDefault("ShowWord", "True"), True)
End Function
