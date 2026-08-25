VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGenerationResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsGenerationResult - what came back from one attempt to build a document.
'
' The generator returns this instead of showing a message box. Whether the
' outcome is shown to a person, appended to a log file or asserted on by the
' test harness is then the caller's decision, and the same code path serves all
' three. That is the whole reason the batch runner can be headless.
'==============================================================================
Option Explicit

Public Succeeded    As Boolean
Public OutputPath   As String
Public JobName      As String
Public SourceRow    As Long
Public PageCount    As Long
Public CategoryCount As Long

Private mProblems As Collection      ' fatal - the document was not produced
Private mNotes    As Collection      ' informational - what the engine decided
Private mTimings  As Object          ' Scripting.Dictionary: phase -> milliseconds

Private Sub Class_Initialize()
    Set mProblems = New Collection
    Set mNotes = New Collection
    Set mTimings = CreateObject("Scripting.Dictionary")
    mTimings.CompareMode = 1
End Sub

Public Sub AddProblem(ByVal msg As String)
    mProblems.Add msg
    Succeeded = False
End Sub

Public Sub AddNote(ByVal msg As String)
    mNotes.Add msg
End Sub

Public Property Get Problems() As Collection
    Set Problems = mProblems
End Property

Public Property Get Notes() As Collection
    Set Notes = mNotes
End Property

Public Property Get HasProblems() As Boolean
    HasProblems = (mProblems.Count > 0)
End Property

'------------------------------------------------------------------------------
' Phase timings. Recorded in milliseconds because VBA's Timer has roughly 15 ms
' resolution on Windows - fine for phases that take hundreds of milliseconds,
' and honestly reported as such in docs/performance.md.
'------------------------------------------------------------------------------
Public Sub RecordTiming(ByVal phase As String, ByVal milliseconds As Double)
    mTimings(phase) = milliseconds
End Sub

Public Property Get Timings() As Object
    Set Timings = mTimings
End Property

Public Function TimingCsvLine() As String
    Dim keys As Variant, i As Long, parts As String
    keys = mTimings.keys
    For i = LBound(keys) To UBound(keys)
        If Len(parts) > 0 Then parts = parts & ","
        parts = parts & Format$(mTimings(keys(i)), "0")
    Next i
    TimingCsvLine = parts
End Function

Public Function TimingCsvHeader() As String
    Dim keys As Variant, i As Long, parts As String
    keys = mTimings.keys
    For i = LBound(keys) To UBound(keys)
        If Len(parts) > 0 Then parts = parts & ","
        parts = parts & keys(i)
    Next i
    TimingCsvHeader = parts
End Function

Public Function Summary() As String
    Dim s As String
    If Succeeded Then
        s = "OK   " & JobName & "  ->  " & OutputPath & _
            "  (" & CStr(CategoryCount) & " categories, " & CStr(PageCount) & " pages)"
    Else
        s = "FAIL " & JobName
        Dim p As Variant
        For Each p In mProblems
            s = s & vbCrLf & "     - " & CStr(p)
        Next p
    End If
    Summary = s
End Function
