Attribute VB_Name = "modMain"
'==============================================================================
' modMain - the entry points.
'
' There are exactly two ways in, and they share one implementation:
'
'   GenerateSelectedJD / GenerateAllJDs   the buttons on the worksheet. They
'                                         talk to a person: message boxes,
'                                         Word left visible.
'
'   GenerateRange                         the headless API. It returns a string
'                                         and shows nothing. This is what the
'                                         PowerShell test harness calls, and it
'                                         is why the whole system can be
'                                         regression-tested without anybody
'                                         clicking OK on a dialog.
'
' The rule that keeps them honest: NOTHING below RunBatch is allowed to display
' anything. Every message travels back on the clsGenerationResult. A MsgBox
' buried in a helper is what turns an automated suite into a hung process.
'==============================================================================
Option Explicit

Private Const APP_TITLE As String = "Job Description Generator"

'==============================================================================
' INTERACTIVE - generate the job description for the row the cursor is in
'==============================================================================
Public Sub GenerateSelectedJD()
    Dim ws As Worksheet
    Set ws = ActiveSheet

    If ws.Name <> modConfig.SHEET_JOBS Then
        MsgBox "Select a job on the '" & modConfig.SHEET_JOBS & "' sheet first, " & _
               "then press Generate.", vbExclamation, APP_TITLE
        Exit Sub
    End If

    Dim r As Long
    r = ActiveCell.row
    If r < 2 Then
        MsgBox "Row 1 holds the column headings. Click inside a job's row and try again.", _
               vbExclamation, APP_TITLE
        Exit Sub
    End If

    Dim report As String
    report = RunBatch(r, r, True)
    MsgBox report, vbInformation, APP_TITLE
End Sub

'==============================================================================
' INTERACTIVE - generate every job on the sheet
'==============================================================================
Public Sub GenerateAllJDs()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(modConfig.SHEET_JOBS)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "There is no '" & modConfig.SHEET_JOBS & "' sheet in this workbook.", _
               vbCritical, APP_TITLE
        Exit Sub
    End If

    Dim lastRow As Long
    lastRow = modExcelReader.LastDataRow(ws)
    If lastRow < 2 Then
        MsgBox "There are no jobs on the '" & modConfig.SHEET_JOBS & "' sheet yet.", _
               vbExclamation, APP_TITLE
        Exit Sub
    End If

    If MsgBox("Generate " & (lastRow - 1) & " job descriptions into" & vbCrLf & _
              modConfig.OutputFolder & " ?", vbQuestion + vbOKCancel, APP_TITLE) <> vbOK Then Exit Sub

    Dim report As String
    report = RunBatch(2, lastRow, True)
    MsgBox report, vbInformation, APP_TITLE
End Sub

'==============================================================================
' HEADLESS - the API the test harness and any external caller uses.
'
' Called from PowerShell as:
'     $excel.Run("Demo_JD_Database.xlsm!GenerateRange", 2, 17)
'
' Returns a multi-line report. Never displays anything, never leaves Word
' running, and never raises: a failure is a line in the returned string, because
' an unhandled error in an automated run surfaces as a hang, not a message.
'==============================================================================
Public Function GenerateRange(ByVal firstRow As Long, ByVal lastRow As Long) As String
    GenerateRange = RunBatch(firstRow, lastRow, False)
End Function

'==============================================================================
' THE ONE IMPLEMENTATION
'==============================================================================
Private Function RunBatch(ByVal firstRow As Long, ByVal lastRow As Long, _
                          ByVal interactive As Boolean) As String

    Dim lines As String, okCount As Long, failCount As Long
    Dim batchStart As Double
    batchStart = modDiagnostics.TickMs

    modConfig.ResetSettingsCache
    modLevelConfig.Reset
    modDiagnostics.BeginLog "batch_" & firstRow & "-" & lastRow

    ' --- environment, checked once for the whole batch ------------------------
    Dim envResult As New clsGenerationResult
    If Not modValidation.ValidateEnvironment(envResult) Then
        lines = "Cannot generate:" & vbCrLf & JoinCollection(envResult.Problems, vbCrLf)
        modDiagnostics.LogLine lines
        modDiagnostics.EndLog
        RunBatch = lines
        Exit Function
    End If

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(modConfig.SHEET_JOBS)
    On Error GoTo 0
    If ws Is Nothing Then
        RunBatch = "There is no '" & modConfig.SHEET_JOBS & "' sheet in this workbook."
        modDiagnostics.EndLog
        Exit Function
    End If

    ' Row 1 is headings, read once for the whole batch.
    Dim headers As Object
    Set headers = modExcelReader.BuildHeaderMap(ws)

    Dim sheetLastRow As Long
    sheetLastRow = modExcelReader.LastDataRow(ws)
    If lastRow > sheetLastRow Then lastRow = sheetLastRow
    If firstRow < 2 Then firstRow = 2
    If firstRow > lastRow Then
        RunBatch = "No data rows in the requested range."
        modDiagnostics.EndLog
        Exit Function
    End If

    ' --- Excel goes quiet for the duration ------------------------------------
    Dim prevCalc As Long, prevScreen As Boolean, prevEvents As Boolean
    prevCalc = Application.Calculation
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = -4135                    ' xlCalculationManual

    ' --- ONE Word session for the whole batch ---------------------------------
    ' Starting Word costs far more than generating a document. Thirteen
    ' documents therefore share one instance; see docs/performance.md.
    Dim sessionResult As New clsGenerationResult
    If Not modWordGenerator.OpenSession(interactive And modConfig.ShowWordWhileGenerating, sessionResult) Then
        RestoreExcel prevCalc, prevScreen, prevEvents
        lines = JoinCollection(sessionResult.Problems, vbCrLf)
        modDiagnostics.LogLine lines
        modDiagnostics.EndLog
        RunBatch = lines
        Exit Function
    End If

    Dim r As Long
    For r = firstRow To lastRow
        Dim result As clsGenerationResult
        Set result = GenerateOneRow(ws, r, headers)

        If result Is Nothing Then
            ' Blank row: skipped in silence. A gap in the sheet is a formatting
            ' habit, not an error.
        Else
            If result.Succeeded Then
                okCount = okCount + 1
                modExcelReader.StampGenerated ws, r, headers, result.OutputPath
                modDiagnostics.AppendPerfRow result
            Else
                failCount = failCount + 1
            End If

            lines = lines & result.Summary() & vbCrLf
            modDiagnostics.LogLine result.Summary()
            LogNotes result
        End If
    Next r

    modWordGenerator.CloseSession
    RestoreExcel prevCalc, prevScreen, prevEvents

    Dim elapsed As Double
    elapsed = modDiagnostics.ElapsedMs(batchStart)

    Dim header As String
    header = okCount & " generated, " & failCount & " failed, in " & _
             Format$(elapsed / 1000#, "0.0") & " s" & vbCrLf & _
             "Output folder: " & modConfig.OutputFolder & vbCrLf & String$(60, "-") & vbCrLf

    modDiagnostics.LogLine header
    modDiagnostics.EndLog

    RunBatch = header & lines
End Function

'------------------------------------------------------------------------------
' One row -> one document. Returns Nothing for a row that is genuinely empty.
'------------------------------------------------------------------------------
Private Function GenerateOneRow(ByVal ws As Worksheet, ByVal rowIndex As Long, _
                                ByVal headers As Object) As clsGenerationResult

    Dim levelCol As Long, titleCol As Long
    levelCol = modExcelReader.ColumnOf(headers, "Job Level")
    titleCol = modExcelReader.ColumnOf(headers, "Job Title")

    Dim levelText As String, titleText As String
    If levelCol > 0 Then levelText = Trim$(CStr(ws.Cells(rowIndex, levelCol).Value2 & ""))
    If titleCol > 0 Then titleText = Trim$(CStr(ws.Cells(rowIndex, titleCol).Value2 & ""))
    If Len(levelText) = 0 And Len(titleText) = 0 Then Exit Function     ' empty row

    Dim result As New clsGenerationResult
    result.SourceRow = rowIndex
    result.JobName = "row " & rowIndex

    Dim required As Long
    required = modLevelConfig.CategoriesFor(levelText)
    If required <= 0 Then
        ' Read anyway, so validation can name the row and the level in one go.
        required = 0
    End If

    Dim jd As clsJobDescription
    Set jd = modExcelReader.ReadJob(ws, rowIndex, headers, required)
    result.JobName = jd.DisplayName

    If Not modValidation.ValidateRecord(jd, result) Then
        Set GenerateOneRow = result
        Exit Function
    End If

    modWordGenerator.Generate jd, result
    Set GenerateOneRow = result
End Function

Private Sub RestoreExcel(ByVal calc As Long, ByVal screen As Boolean, ByVal events As Boolean)
    On Error Resume Next
    Application.Calculation = calc
    Application.ScreenUpdating = screen
    Application.EnableEvents = events
    On Error GoTo 0
End Sub

Private Sub LogNotes(ByVal result As clsGenerationResult)
    Dim n As Variant
    For Each n In result.Notes
        modDiagnostics.LogLine "      . " & CStr(n)
    Next n
End Sub

Private Function JoinCollection(ByVal col As Collection, ByVal sep As String) As String
    Dim s As String, item As Variant
    For Each item In col
        If Len(s) > 0 Then s = s & sep
        s = s & CStr(item)
    Next item
    JoinCollection = s
End Function
