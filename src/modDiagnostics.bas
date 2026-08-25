Attribute VB_Name = "modDiagnostics"
'==============================================================================
' modDiagnostics - logging, timing and one honest place to turn an error into a
' sentence a person can act on.
'
' VBA has no exceptions and no stack trace. The convention used throughout this
' project is therefore:
'
'   * a routine that can fail takes a clsGenerationResult and records the
'     problem on it, rather than raising;
'   * On Error GoTo is used only at the boundaries - the entry points and the
'     Word calls that are genuinely allowed to fail - and the handler always
'     restores the application state it changed before it reports;
'   * On Error Resume Next appears only around a single statement whose failure
'     is expected and harmless, and is always closed with On Error GoTo 0.
'
' Anything that swallows an error silently is a bug, not a style choice.
'==============================================================================
Option Explicit

Private Const SECONDS_PER_DAY As Double = 86400#

Private mLogPath As String
Private mBuffer  As Collection       ' lines held in memory, flushed once per run

'------------------------------------------------------------------------------
' A millisecond clock built on VBA's own Timer, deliberately in preference to a
' kernel32 Declare: GetTickCount64 returns a LongLong, which does not exist in
' 32-bit VBA, and a project that fails to COMPILE on half the Office
' installations in the world is not portable. Timer costs us two things, both
' acceptable and both stated in docs/performance.md:
'   * roughly 15 ms of resolution, which is why phases are reported to the
'     nearest 10 ms and never to the nearest millisecond;
'   * a reset at midnight, handled below.
'------------------------------------------------------------------------------
Public Function TickMs() As Double
    TickMs = CDbl(Timer) * 1000#
End Function

Public Function ElapsedMs(ByVal startTick As Double) As Double
    Dim d As Double
    d = TickMs() - startTick
    If d < 0 Then d = d + SECONDS_PER_DAY * 1000#      ' the clock passed midnight
    ElapsedMs = d
End Function

'------------------------------------------------------------------------------
' Start a log for one run (one JD or one batch). Lines are buffered and written
' once at the end: appending to a file per line would add a file-system round
' trip to every step being measured, which would corrupt the measurement.
'------------------------------------------------------------------------------
Public Sub BeginLog(ByVal runName As String)
    Set mBuffer = New Collection
    mLogPath = ""

    Dim folder As String
    folder = modConfig.LogFolder
    If EnsureFolder(folder) Then
        mLogPath = modTextUtils.JoinPath(folder, _
            Format$(Now, "yyyymmdd-hhnnss") & "_" & modTextUtils.SafeFileName(runName) & ".log")
    End If

    LogLine "=== " & runName & " === " & modTextUtils.TimeStampNow()
End Sub

Public Sub LogLine(ByVal msg As String)
    If mBuffer Is Nothing Then Set mBuffer = New Collection
    mBuffer.Add modTextUtils.TimeStampNow() & "  " & msg
    ' Also to the Immediate window, so a developer stepping through sees it live.
    Debug.Print msg
End Sub

Public Sub EndLog()
    If mBuffer Is Nothing Then Exit Sub
    If Len(mLogPath) = 0 Or mBuffer.Count = 0 Then
        Set mBuffer = Nothing
        Exit Sub
    End If

    ' Not "line": Line is a VBA keyword (Line Input #, Line method) and using it
    ' as a variable name is the kind of thing that compiles on one machine and
    ' not on another.
    On Error Resume Next
    Dim fnum As Integer, entry As Variant
    fnum = FreeFile
    Open mLogPath For Output As #fnum
    For Each entry In mBuffer
        Print #fnum, CStr(entry)
    Next entry
    Close #fnum
    On Error GoTo 0

    Set mBuffer = Nothing
End Sub

Public Function LogPath() As String
    LogPath = mLogPath
End Function

'------------------------------------------------------------------------------
' Create a folder, including any missing parents. Returns False rather than
' raising, so a caller can degrade gracefully (no log) instead of aborting a
' document that is otherwise fine.
'------------------------------------------------------------------------------
Public Function EnsureFolder(ByVal path As String) As Boolean
    On Error GoTo Failed
    If Len(Trim$(path)) = 0 Then Exit Function

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(path) Then
        EnsureFolder = True
        Exit Function
    End If

    Dim parent As String
    parent = fso.GetParentFolderName(path)
    If Len(parent) > 0 Then
        If Not fso.FolderExists(parent) Then
            If Not EnsureFolder(parent) Then Exit Function
        End If
    End If

    fso.CreateFolder path
    EnsureFolder = fso.FolderExists(path)
    Exit Function
Failed:
    EnsureFolder = False
End Function

Public Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir$(path)) > 0)
    On Error GoTo 0
End Function

'------------------------------------------------------------------------------
' Append one row to the performance CSV. The header is written only when the
' file is being created, so repeated runs accumulate into one comparable table.
'------------------------------------------------------------------------------
Public Sub AppendPerfRow(ByVal result As clsGenerationResult)
    On Error Resume Next
    Dim folder As String, path As String
    folder = modConfig.LogFolder
    If Not EnsureFolder(folder) Then Exit Sub
    path = modTextUtils.JoinPath(folder, "perf_log.csv")

    Dim writeHeader As Boolean
    writeHeader = Not FileExists(path)

    Dim fnum As Integer
    fnum = FreeFile
    Open path For Append As #fnum
    If writeHeader Then
        Print #fnum, "timestamp,job,level,categories,bullets_total,pages," & result.TimingCsvHeader()
    End If
    Print #fnum, modTextUtils.TimeStampNow() & "," & _
                 Chr$(34) & result.JobName & Chr$(34) & "," & _
                 Chr$(34) & CStr(result.SourceRow) & Chr$(34) & "," & _
                 CStr(result.CategoryCount) & ",," & _
                 CStr(result.PageCount) & "," & result.TimingCsvLine()
    Close #fnum
    On Error GoTo 0
End Sub

' Turn a VBA error into a sentence that names the operation as well as the cause.
' Err.Description alone ("The requested member of the collection does not exist")
' is useless without knowing what was being attempted.
Public Function DescribeError(ByVal operation As String, ByVal errNumber As Long, _
                              ByVal errDescription As String) As String
    DescribeError = operation & " failed: " & errDescription & " (error " & CStr(errNumber) & ")"
End Function
