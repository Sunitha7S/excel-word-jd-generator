Attribute VB_Name = "modWordGenerator"
'==============================================================================
' modWordGenerator - the orchestration layer, and the only owner of the Word
' Application object.
'
' THE SHAPE OF ONE GENERATION
'   open template (read-only)
'     -> Save As the output file          (breaks the link to the template)
'       -> write the bookmarked fields
'         -> build the responsibility grid
'           -> apply pagination
'             -> save and close
'
' WHY SAVE AS FIRST, BEFORE ANY EDIT
'   Opening the template read-only and immediately saving a copy means the
'   template file itself can never be modified by a bug in the code below, and
'   the document is on disk from the first moment - so a crash halfway through
'   leaves a diagnosable artefact rather than nothing at all.
'
' WHY THE SESSION IS MANAGED HERE
'   GetObject(, "Word.Application") attaches to an ALREADY RUNNING Word. If the
'   generator then calls Quit on it, it closes the user's own documents. This
'   module therefore records whether it CREATED Word, and only ever quits an
'   instance it owns. That is not a hypothetical: it is the single most
'   destructive mistake available in Office automation.
'==============================================================================
Option Explicit

' --- Word enumeration values (late binding, so they are spelled out) ----------
Private Const WD_FORMAT_DOCX      As Long = 16     ' wdFormatDocumentDefault
Private Const WD_DO_NOT_SAVE      As Long = 0      ' wdDoNotSaveChanges
Private Const WD_ALERTS_NONE      As Long = 0      ' wdAlertsNone
Private Const WD_ALERTS_ALL       As Long = -1     ' wdAlertsAll

Private mWord     As Object
Private mOwnsWord As Boolean

'==============================================================================
' SESSION
'==============================================================================
Public Function OpenSession(ByVal makeVisible As Boolean, ByVal result As clsGenerationResult) As Boolean
    On Error GoTo Failed

    If Not mWord Is Nothing Then
        OpenSession = True
        Exit Function
    End If

    ' Attach to a running Word if there is one; that instance is NOT ours.
    On Error Resume Next
    Set mWord = GetObject(, "Word.Application")
    On Error GoTo Failed

    If mWord Is Nothing Then
        Set mWord = CreateObject("Word.Application")
        mOwnsWord = True
    Else
        mOwnsWord = False
    End If

    mWord.Visible = makeVisible
    ' No repainting while the document is being assembled, and no modal dialogs
    ' in a batch that nobody is watching. Both are restored in CloseSession.
    mWord.ScreenUpdating = False
    mWord.DisplayAlerts = WD_ALERTS_NONE

    OpenSession = True
    Exit Function

Failed:
    result.AddProblem modDiagnostics.DescribeError("Starting Word", Err.Number, Err.Description)
    Set mWord = Nothing
    OpenSession = False
End Function

Public Sub CloseSession()
    On Error Resume Next
    If mWord Is Nothing Then Exit Sub

    mWord.ScreenUpdating = True
    mWord.DisplayAlerts = WD_ALERTS_ALL

    If mOwnsWord Then
        ' We started this instance and no human is looking at it.
        mWord.Quit WD_DO_NOT_SAVE
    End If

    Set mWord = Nothing
    mOwnsWord = False
    On Error GoTo 0
End Sub

Public Function IsSessionOpen() As Boolean
    IsSessionOpen = Not (mWord Is Nothing)
End Function

'==============================================================================
' ONE DOCUMENT
'==============================================================================
Public Function Generate(ByVal jd As clsJobDescription, ByVal result As clsGenerationResult) As Boolean
    Dim doc As Object
    Dim tStart As Double, tPhase As Double

    On Error GoTo Failed

    result.JobName = jd.DisplayName
    result.SourceRow = jd.SourceRow
    result.CategoryCount = jd.CategoryCount

    If mWord Is Nothing Then
        result.AddProblem "Internal: Generate was called without an open Word session."
        Exit Function
    End If

    tStart = modDiagnostics.TickMs

    ' --- open the template, read-only so it cannot be damaged ----------------
    tPhase = modDiagnostics.TickMs
    Set doc = mWord.Documents.Open(FileName:=modConfig.TemplatePath, _
                                   ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    result.RecordTiming "open_ms", modDiagnostics.ElapsedMs(tPhase)

    If Not modValidation.ValidateTemplate(doc, result) Then
        doc.Close WD_DO_NOT_SAVE
        Exit Function
    End If

    ' --- Save As, before any edit --------------------------------------------
    tPhase = modDiagnostics.TickMs
    Dim outPath As String
    outPath = OutputPathFor(jd)
    doc.SaveAs2 FileName:=outPath, FileFormat:=WD_FORMAT_DOCX
    result.OutputPath = outPath
    result.RecordTiming "saveas_ms", modDiagnostics.ElapsedMs(tPhase)

    ' --- fill -----------------------------------------------------------------
    tPhase = modDiagnostics.TickMs
    modBookmarkMapper.InitBulletPrototype doc
    WriteFields doc, jd
    result.RecordTiming "fields_ms", modDiagnostics.ElapsedMs(tPhase)

    tPhase = modDiagnostics.TickMs
    Dim baseRows As Long
    baseRows = modCategoryEngine.BuildGrid(doc, jd, result)
    result.RecordTiming "grid_ms", modDiagnostics.ElapsedMs(tPhase)

    If result.HasProblems Then
        doc.Close WD_DO_NOT_SAVE
        Exit Function
    End If

    ' --- paginate -------------------------------------------------------------
    tPhase = modDiagnostics.TickMs
    modPaginationEngine.Apply doc, baseRows, result
    result.RecordTiming "paginate_ms", modDiagnostics.ElapsedMs(tPhase)

    If modBookmarkMapper.BulletPrototypeWasNeeded Then
        result.AddNote "The '" & modConfig.STYLE_BULLET & "' style is no longer linked to a list " & _
                       "template in the template file; bullets were applied directly. Rebuild the " & _
                       "template with build\Build-Template.ps1."
    End If

    ' --- save and close -------------------------------------------------------
    tPhase = modDiagnostics.TickMs
    doc.Save
    doc.Close WD_DO_NOT_SAVE          ' already saved; nothing outstanding
    Set doc = Nothing
    result.RecordTiming "save_ms", modDiagnostics.ElapsedMs(tPhase)

    result.RecordTiming "total_ms", modDiagnostics.ElapsedMs(tStart)
    result.Succeeded = True
    Generate = True
    Exit Function

Failed:
    result.AddProblem modDiagnostics.DescribeError("Generating '" & jd.DisplayName & "'", _
                                                   Err.Number, Err.Description)
    ' Leave nothing half-open. A document left open by a failed run holds a file
    ' lock that makes the NEXT run fail too, with a misleading message.
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close WD_DO_NOT_SAVE
    On Error GoTo 0
    Generate = False
End Function

'------------------------------------------------------------------------------
' Every bookmarked field, in one place, so "what does the template receive?" is
' answerable by reading twelve lines.
'------------------------------------------------------------------------------
Private Sub WriteFields(ByVal doc As Object, ByVal jd As clsJobDescription)
    modBookmarkMapper.WriteText doc, modConfig.BM_TITLE, jd.Title
    modBookmarkMapper.WriteText doc, modConfig.BM_DEPARTMENT, jd.Department
    modBookmarkMapper.WriteText doc, modConfig.BM_FAMILY, jd.JobFamily
    modBookmarkMapper.WriteText doc, modConfig.BM_LEVEL, jd.JobLevel
    modBookmarkMapper.WriteText doc, modConfig.BM_REPORTS_TO, jd.ReportsTo
    modBookmarkMapper.WriteText doc, modConfig.BM_LOCATION, jd.Location

    modBookmarkMapper.WriteText doc, modConfig.BM_PURPOSE, jd.RolePurpose
    modBookmarkMapper.WriteText doc, modConfig.BM_SUMMARY, jd.RoleSummary
    modBookmarkMapper.WriteText doc, modConfig.BM_DISCLAIMER, EffectiveDisclaimer(jd)

    Dim quals() As String, exp() As String, skills() As String, comps() As String
    quals = jd.Qualifications
    exp = jd.Experience
    skills = jd.SkillsAndKnowledge
    comps = jd.KeyCompetencies

    modBookmarkMapper.WriteBulletList doc, modConfig.BM_QUALS, quals
    modBookmarkMapper.WriteBulletList doc, modConfig.BM_EXPERIENCE, exp
    modBookmarkMapper.WriteBulletList doc, modConfig.BM_SKILLS, skills
    modBookmarkMapper.WriteBulletList doc, modConfig.BM_COMPETENCIES, comps
End Sub

'------------------------------------------------------------------------------
' The disclaimer is the one field with a sensible generic default: it says the
' same thing on every job description, and leaving it blank is almost always an
' oversight rather than an intention. The role title is folded in so the
' sentence still reads naturally.
'------------------------------------------------------------------------------
Public Function EffectiveDisclaimer(ByVal jd As clsJobDescription) As String
    If Len(Trim$(jd.Disclaimer)) > 0 Then
        EffectiveDisclaimer = jd.Disclaimer
        Exit Function
    End If

    Dim roleName As String
    roleName = jd.Title
    If Len(roleName) = 0 Then roleName = "role holder"

    EffectiveDisclaimer = "The responsibilities set out above describe the main requirements of the " & _
        "role and are not an exhaustive list. The " & roleName & " may be asked to carry out other " & _
        "reasonable duties appropriate to the level of the role and to operational needs."
End Function

'------------------------------------------------------------------------------
' Where the finished document goes. Collisions are resolved by appending a
' counter rather than by overwriting: two roles with the same title at the same
' level is a plausible thing for a large organisation to have, and losing the
' first document to the second is not an acceptable way to find out.
'------------------------------------------------------------------------------
Public Function OutputPathFor(ByVal jd As clsJobDescription) As String
    Dim baseName As String, folder As String, candidate As String
    baseName = modTextUtils.ExpandFileName(modConfig.FileNameFormat, jd)
    folder = modConfig.OutputFolder

    candidate = modTextUtils.JoinPath(folder, baseName & ".docx")

    Dim n As Long
    Do While modDiagnostics.FileExists(candidate) And IsLocked(candidate)
        n = n + 1
        If n > 99 Then Exit Do
        candidate = modTextUtils.JoinPath(folder, baseName & "_" & CStr(n) & ".docx")
    Loop

    OutputPathFor = candidate
End Function

'------------------------------------------------------------------------------
' An existing output file is simply overwritten - regenerating a JD after fixing
' a typo is the normal case. A file that is OPEN, though, cannot be overwritten,
' and Word's error for that is opaque; detecting it here lets the caller be given
' a different name instead of a failed run.
'------------------------------------------------------------------------------
Private Function IsLocked(ByVal path As String) As Boolean
    On Error GoTo Locked
    Dim fnum As Integer
    fnum = FreeFile
    Open path For Binary Access Read Write Lock Read Write As #fnum
    Close #fnum
    IsLocked = False
    Exit Function
Locked:
    IsLocked = True
End Function
