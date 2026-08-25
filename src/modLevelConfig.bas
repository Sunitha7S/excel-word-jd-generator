Attribute VB_Name = "modLevelConfig"
'==============================================================================
' modLevelConfig - "how many responsibility categories does this job level get?"
'
' This is the single piece of business policy in the system, and it lives in a
' worksheet rather than in code. An HR administrator can add a level, or change
' L7 from six categories to seven, without a developer and without a release.
'
' The lookup is a dictionary built once per run. The obvious alternative -
' Columns.Find on every record - is a worksheet search per job, and a batch of
' thirteen jobs would perform thirteen of them to answer thirteen questions
' about the same small table.
'==============================================================================
Option Explicit

Private Const H_LEVEL      As String = "Job Level"
Private Const H_CATEGORIES As String = "Categories"

Private mLevels  As Object            ' Scripting.Dictionary: level -> count
Private mLoaded  As Boolean

'------------------------------------------------------------------------------
' LoadLevels: read (or re-read) the Level Config sheet. Called once at the start of a run.
' Returns False when the sheet is missing or unusable, so the caller can report
' a configuration problem instead of generating thirteen empty documents.
'------------------------------------------------------------------------------
Public Function LoadLevels(Optional ByVal force As Boolean = False) As Boolean
    If mLoaded And Not force Then
        LoadLevels = (mLevels.Count > 0)
        Exit Function
    End If

    Set mLevels = CreateObject("Scripting.Dictionary")
    mLevels.CompareMode = 1                    ' vbTextCompare
    mLoaded = True

    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(modConfig.SHEET_LEVELS)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function

    Dim headers As Object
    Set headers = modExcelReader.BuildHeaderMap(ws)
    If Not headers.Exists(H_LEVEL) Or Not headers.Exists(H_CATEGORIES) Then Exit Function

    Dim lastRow As Long
    lastRow = modExcelReader.LastDataRow(ws)
    If lastRow < 2 Then Exit Function

    Dim lastCol As Long
    lastCol = modExcelReader.LastHeaderColumn(ws)

    ' One array read for the whole table.
    Dim block As Variant
    block = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, lastCol)).Value2

    Dim colLevel As Long, colCats As Long
    colLevel = CLng(headers(H_LEVEL))
    colCats = CLng(headers(H_CATEGORIES))

    Dim r As Long, lvl As String, n As Variant
    For r = LBound(block, 1) To UBound(block, 1)
        lvl = Trim$(CStr(block(r, colLevel) & ""))
        n = block(r, colCats)
        If Len(lvl) > 0 Then
            If IsNumeric(n) Then
                If CLng(n) > 0 Then mLevels(lvl) = CLng(n)
            End If
        End If
    Next r

    LoadLevels = (mLevels.Count > 0)
End Function

'------------------------------------------------------------------------------
' Categories required by a level. Zero means "this level is not configured" -
' deliberately distinct from a configured level that happens to need none, which
' LoadLevels refuses to store in the first place.
'------------------------------------------------------------------------------
Public Function CategoriesFor(ByVal jobLevel As String) As Long
    If Not mLoaded Then LoadLevels
    Dim key As String
    key = Trim$(jobLevel)
    If Len(key) = 0 Then Exit Function
    If mLevels.Exists(key) Then CategoriesFor = CLng(mLevels(key))
End Function

Public Function IsKnownLevel(ByVal jobLevel As String) As Boolean
    IsKnownLevel = (CategoriesFor(jobLevel) > 0)
End Function

Public Function LevelCount() As Long
    If Not mLoaded Then LoadLevels
    LevelCount = mLevels.Count
End Function

' Every configured level, in sheet order. Used by messages that have to tell the
' author what the valid values actually are.
Public Function KnownLevelsList() As String
    If Not mLoaded Then LoadLevels
    Dim keys As Variant, i As Long, s As String
    If mLevels.Count = 0 Then Exit Function
    keys = mLevels.keys
    For i = LBound(keys) To UBound(keys)
        If Len(s) > 0 Then s = s & ", "
        s = s & CStr(keys(i))
    Next i
    KnownLevelsList = s
End Function

Public Sub Reset()
    mLoaded = False
    Set mLevels = Nothing
End Sub
