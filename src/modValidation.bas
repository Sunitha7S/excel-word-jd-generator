Attribute VB_Name = "modValidation"
'==============================================================================
' modValidation - is this record fit to be rendered, and is the environment fit
' to render it?
'
' PRINCIPLE: fail before Word is opened.
'   Opening Word, saving a copy of the template and discovering halfway through
'   that category 5 is blank leaves a half-built document on disk and a Word
'   instance to clean up. Every condition that can be checked from the record
'   alone is therefore checked here, first, and the whole record's problems are
'   reported together - not one per attempt, which would make an author with
'   three empty cells run the tool three times.
'
' The distinction used throughout:
'   PROBLEM - the document would be wrong; do not generate.
'   NOTE    - the document is fine, but the author should know something.
'==============================================================================
Option Explicit

' A category with no bullets renders as a heading over empty space. That is a
' legitimate intermediate state while a JD is being drafted, so it is a note -
' but an author who ships it will see it in the log.
Private Const MIN_BULLETS_EXPECTED As Long = 1

'------------------------------------------------------------------------------
' Environment: the things that must be true before any document can be built.
'------------------------------------------------------------------------------
Public Function ValidateEnvironment(ByVal result As clsGenerationResult) As Boolean
    Dim ok As Boolean
    ok = True

    Dim tpl As String
    tpl = modConfig.TemplatePath
    If Not modDiagnostics.FileExists(tpl) Then
        result.AddProblem "The Word template was not found at: " & tpl & _
                          "  (set 'TemplatePath' on the Settings sheet, or run build\Build-Template.ps1)"
        ok = False
    End If

    Dim outFolder As String
    outFolder = modConfig.OutputFolder
    If Not modDiagnostics.EnsureFolder(outFolder) Then
        result.AddProblem "The output folder could not be created: " & outFolder & _
                          "  (set 'OutputFolder' on the Settings sheet)"
        ok = False
    End If

    If Not modLevelConfig.LoadLevels() Then
        result.AddProblem "The '" & modConfig.SHEET_LEVELS & "' sheet is missing, empty, or has no " & _
                          "'Job Level' / 'Categories' columns. Without it there is no way to know how " & _
                          "many responsibility categories a level requires."
        ok = False
    End If

    ValidateEnvironment = ok
End Function

'------------------------------------------------------------------------------
' Record: everything that can be known without opening Word.
'------------------------------------------------------------------------------
Public Function ValidateRecord(ByVal jd As clsJobDescription, ByVal result As clsGenerationResult) As Boolean
    Dim ok As Boolean
    ok = True

    If Len(jd.Title) = 0 Then
        result.AddProblem "Row " & jd.SourceRow & ": 'Job Title' is empty."
        ok = False
    End If

    If Len(jd.JobLevel) = 0 Then
        result.AddProblem "Row " & jd.SourceRow & ": 'Job Level' is empty."
        ok = False
    ElseIf Not modLevelConfig.IsKnownLevel(jd.JobLevel) Then
        result.AddProblem "Row " & jd.SourceRow & ": job level '" & jd.JobLevel & _
                          "' is not on the " & modConfig.SHEET_LEVELS & " sheet. Known levels: " & _
                          modLevelConfig.KnownLevelsList()
        ok = False
    End If

    If jd.RequiredCategories <= 0 Then
        result.AddProblem "Row " & jd.SourceRow & ": no category count is configured for level '" & _
                          jd.JobLevel & "'."
        ok = False
    ElseIf jd.CategoryCount <> jd.RequiredCategories Then
        ' Defensive: the reader builds exactly RequiredCategories entries, so this
        ' can only fire if the two ever drift apart.
        result.AddProblem "Row " & jd.SourceRow & ": level '" & jd.JobLevel & "' requires " & _
                          jd.RequiredCategories & " categories but " & jd.CategoryCount & " were read."
        ok = False
    End If

    Dim i As Long, cat As clsCategory
    For i = 1 To jd.CategoryCount
        Set cat = jd.Category(i)
        If Len(cat.Name) = 0 Then
            result.AddProblem "Row " & jd.SourceRow & ": 'Category " & i & " Name' is empty, but level '" & _
                              jd.JobLevel & "' requires " & jd.RequiredCategories & " categories."
            ok = False
        ElseIf cat.BulletCount < MIN_BULLETS_EXPECTED Then
            result.AddNote "Category " & modTextUtils.TwoDigit(i) & " '" & cat.Name & _
                           "' has no responsibilities listed; it will render as a heading only."
        End If
    Next i

    ' The narrative and profile blocks are not fatal when empty - a draft JD is
    ' still a useful document - but silence about them is how an empty section
    ' reaches a candidate.
    If Len(jd.RolePurpose) = 0 Then result.AddNote "'Role Purpose' is empty."
    If Len(jd.RoleSummary) = 0 Then result.AddNote "'Role Summary' is empty."
    If modTextUtils.LineCount(jd.Qualifications) = 0 Then result.AddNote "'Qualifications' is empty."
    If modTextUtils.LineCount(jd.Experience) = 0 Then result.AddNote "'Experience' is empty."
    If modTextUtils.LineCount(jd.SkillsAndKnowledge) = 0 Then result.AddNote "'Skills & Knowledge' is empty."
    If modTextUtils.LineCount(jd.KeyCompetencies) = 0 Then result.AddNote "'Key Competencies' is empty."

    ValidateRecord = ok
End Function

'------------------------------------------------------------------------------
' The template must actually carry the bookmarks and styles the generator writes
' into. Checked once per run against the opened document, so a template that has
' been edited and had a bookmark deleted reports THAT, instead of producing a
' document with a field mysteriously missing.
'
' Missing bookmarks are fatal. Missing styles are not: Word will fall back to
' the paragraph's existing formatting, which is ugly but readable, and refusing
' to generate would be a worse trade for the person waiting on the document.
'------------------------------------------------------------------------------
Public Function ValidateTemplate(ByVal doc As Object, ByVal result As clsGenerationResult) As Boolean
    Dim required As Variant, i As Long, missing As String
    required = Array(modConfig.BM_TITLE, modConfig.BM_DEPARTMENT, modConfig.BM_FAMILY, _
                     modConfig.BM_LEVEL, modConfig.BM_REPORTS_TO, modConfig.BM_LOCATION, _
                     modConfig.BM_PURPOSE, modConfig.BM_SUMMARY, modConfig.BM_GRID, _
                     modConfig.BM_DISCLAIMER, modConfig.BM_QUALS, modConfig.BM_EXPERIENCE, _
                     modConfig.BM_SKILLS, modConfig.BM_COMPETENCIES)

    For i = LBound(required) To UBound(required)
        If Not doc.Bookmarks.Exists(CStr(required(i))) Then
            If Len(missing) > 0 Then missing = missing & ", "
            missing = missing & CStr(required(i))
        End If
    Next i

    If Len(missing) > 0 Then
        result.AddProblem "The template is missing these bookmarks: " & missing & _
                          "  (rebuild it with build\Build-Template.ps1)"
        ValidateTemplate = False
        Exit Function
    End If

    Dim styles As Variant
    styles = Array(modConfig.STYLE_CATEGORY_HEADING, modConfig.STYLE_BULLET, modConfig.STYLE_BODY)
    For i = LBound(styles) To UBound(styles)
        If Not StyleExists(doc, CStr(styles(i))) Then
            result.AddNote "The template has no '" & CStr(styles(i)) & "' style; " & _
                           "generated paragraphs will keep whatever formatting they inherit."
        End If
    Next i

    ValidateTemplate = True
End Function

'------------------------------------------------------------------------------
' Word raises rather than returning Nothing for an unknown style name, so the
' test has to be written as a trapped access. This is the one place in the
' project where Resume Next is the correct construct.
'------------------------------------------------------------------------------
Public Function StyleExists(ByVal doc As Object, ByVal styleName As String) As Boolean
    Dim s As Object
    On Error Resume Next
    Set s = doc.styles(styleName)
    StyleExists = (Err.Number = 0) And Not (s Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function
