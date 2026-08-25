Attribute VB_Name = "modExcelReader"
'==============================================================================
' modExcelReader - the ONLY module that knows what a worksheet is.
'
' HEADER-DRIVEN, NOT POSITION-DRIVEN
'   Fields are located by the text in row 1, not by column number. Insert a
'   column, reorder two of them, or add "Category 8 Name" and "Category 8
'   Responsibilities" for a new job level, and this module finds them without a
'   single edit. The version of this tool that hardcoded "COL_TITLE = 2" broke
'   the first time somebody inserted a column in front of it - which is exactly
'   the kind of change an HR administrator makes without telling anyone.
'
' ONE ARRAY READ PER ROW
'   Every ".Cells(r, c).Value" is a COM round trip out of the VBA host and into
'   Excel. A job description has around thirty fields, so reading them one at a
'   time costs thirty round trips per record. Reading the whole row into a
'   Variant array costs one. See docs/performance.md for the measurement.
'==============================================================================
Option Explicit

Private Const XL_UP As Long = -4162

' Header names. Matching is case-insensitive and ignores surrounding spaces, so
' "Job Title" and "job title " are the same column.
Private Const H_TITLE       As String = "Job Title"
Private Const H_DEPARTMENT  As String = "Department"
Private Const H_FAMILY      As String = "Job Family"
Private Const H_LEVEL       As String = "Job Level"
Private Const H_REPORTS_TO  As String = "Reports To"
Private Const H_LOCATION    As String = "Location"
Private Const H_PURPOSE     As String = "Role Purpose"
Private Const H_SUMMARY     As String = "Role Summary"
Private Const H_DISCLAIMER  As String = "Disclaimer"
Private Const H_QUALS       As String = "Qualifications"
Private Const H_EXPERIENCE  As String = "Experience"
Private Const H_SKILLS      As String = "Skills & Knowledge"
Private Const H_COMPETENCE  As String = "Key Competencies"
Public Const H_LAST_GEN     As String = "Last Generated"

' Category columns follow a naming convention rather than a fixed position:
'   "Category <n> Name"  and  "Category <n> Responsibilities"
Private Const CAT_NAME_PREFIX As String = "Category "
Private Const CAT_NAME_SUFFIX As String = " Name"
Private Const CAT_BULL_SUFFIX As String = " Responsibilities"

'------------------------------------------------------------------------------
' Map header text -> column index. Built once and handed to every ReadJob call
' in a batch, so a 13-row run reads row 1 exactly once.
'------------------------------------------------------------------------------
Public Function BuildHeaderMap(ByVal ws As Worksheet) As Object
    Dim map As Object
    Set map = CreateObject("Scripting.Dictionary")
    map.CompareMode = 1                      ' vbTextCompare

    Dim lastCol As Long
    lastCol = LastHeaderColumn(ws)
    If lastCol = 0 Then
        Set BuildHeaderMap = map
        Exit Function
    End If

    Dim headers As Variant
    headers = ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).Value2

    Dim c As Long, key As String
    For c = 1 To lastCol
        key = Trim$(CStr(headers(1, c) & ""))
        ' First occurrence wins: a duplicated header is a data-entry mistake, and
        ' silently preferring the later one would be the surprising choice.
        If Len(key) > 0 Then
            If Not map.Exists(key) Then map(key) = c
        End If
    Next c

    Set BuildHeaderMap = map
End Function

Public Function LastHeaderColumn(ByVal ws As Worksheet) As Long
    On Error Resume Next
    LastHeaderColumn = ws.Cells(1, ws.Columns.Count).End(-4159).Column   ' xlToLeft
    On Error GoTo 0
    If LastHeaderColumn = 1 Then
        If Len(Trim$(CStr(ws.Cells(1, 1).Value2 & ""))) = 0 Then LastHeaderColumn = 0
    End If
End Function

Public Function LastDataRow(ByVal ws As Worksheet) As Long
    LastDataRow = ws.Cells(ws.Rows.Count, 1).End(XL_UP).Row
    If LastDataRow < 2 Then LastDataRow = 1          ' header only: no data
End Function

Public Function HasColumn(ByVal headers As Object, ByVal name As String) As Boolean
    HasColumn = headers.Exists(name)
End Function

Public Function ColumnOf(ByVal headers As Object, ByVal name As String) As Long
    If headers.Exists(name) Then ColumnOf = CLng(headers(name))
End Function

'------------------------------------------------------------------------------
' How many category column PAIRS the sheet provides. Discovered by probing the
' header map, so the ceiling is whatever the spreadsheet author has laid out -
' not a number compiled into this file.
'------------------------------------------------------------------------------
Public Function AvailableCategorySlots(ByVal headers As Object) As Long
    Dim n As Long
    Do
        If Not headers.Exists(CategoryNameHeader(n + 1)) Then Exit Do
        n = n + 1
        If n > 99 Then Exit Do                        ' a spreadsheet, not a novel
    Loop
    AvailableCategorySlots = n
End Function

Private Function CategoryNameHeader(ByVal n As Long) As String
    CategoryNameHeader = CAT_NAME_PREFIX & CStr(n) & CAT_NAME_SUFFIX
End Function

Private Function CategoryBulletHeader(ByVal n As Long) As String
    CategoryBulletHeader = CAT_NAME_PREFIX & CStr(n) & CAT_BULL_SUFFIX
End Function

'------------------------------------------------------------------------------
' Read one data row into a clsJobDescription.
'
' requiredCategories comes from the Level Config sheet and decides how many
' category pairs are pulled in. Columns beyond it are ignored even when they
' contain text: the level configuration, not the data entry, defines the shape
' of the document. Categories that are required but blank are read as empty and
' reported by modValidation, rather than being quietly dropped here - a missing
' category is a data problem the author must see.
'------------------------------------------------------------------------------
Public Function ReadJob(ByVal ws As Worksheet, ByVal rowIndex As Long, _
                        ByVal headers As Object, ByVal requiredCategories As Long) As clsJobDescription

    Dim jd As New clsJobDescription
    jd.SourceRow = rowIndex
    jd.RequiredCategories = requiredCategories

    Dim lastCol As Long
    lastCol = LastHeaderColumn(ws)
    If lastCol = 0 Then
        Set ReadJob = jd
        Exit Function
    End If

    ' THE one worksheet round trip for this record.
    Dim row As Variant
    row = ws.Range(ws.Cells(rowIndex, 1), ws.Cells(rowIndex, lastCol)).Value2

    jd.Title = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_TITLE))
    jd.Department = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_DEPARTMENT))
    jd.JobFamily = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_FAMILY))
    jd.JobLevel = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_LEVEL))
    jd.ReportsTo = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_REPORTS_TO))
    jd.Location = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_LOCATION))

    ' Narrative fields keep their internal line breaks only as spaces: the
    ' template gives each of them a single body paragraph.
    jd.RolePurpose = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_PURPOSE))
    jd.RoleSummary = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_SUMMARY))
    jd.Disclaimer = modTextUtils.FlattenToSingleLine(Cell(row, headers, H_DISCLAIMER))

    jd.RawQualifications = Cell(row, headers, H_QUALS)
    jd.RawExperience = Cell(row, headers, H_EXPERIENCE)
    jd.RawSkills = Cell(row, headers, H_SKILLS)
    jd.RawCompetencies = Cell(row, headers, H_COMPETENCE)

    Dim i As Long, cat As clsCategory
    For i = 1 To requiredCategories
        Set cat = New clsCategory
        cat.Name = Cell(row, headers, CategoryNameHeader(i))
        cat.RawBullets = Cell(row, headers, CategoryBulletHeader(i))
        jd.AddCategory cat
    Next i

    Set ReadJob = jd
End Function

'------------------------------------------------------------------------------
' One cell out of the row array, by header name. Returns "" for a header the
' sheet does not have, so an optional column is genuinely optional.
'------------------------------------------------------------------------------
Private Function Cell(ByRef row As Variant, ByVal headers As Object, ByVal header As String) As Variant
    If Not headers.Exists(header) Then
        Cell = ""
        Exit Function
    End If

    Dim c As Long
    c = CLng(headers(header))
    On Error GoTo OutOfRange
    Cell = row(1, c)
    If IsError(Cell) Then Cell = ""          ' the cell holds #N/A or similar
    If IsNull(Cell) Then Cell = ""
    Exit Function

OutOfRange:
    ' The header exists but the row is shorter than the header block. Treat it
    ' as blank rather than failing the whole record.
    Cell = ""
End Function

'------------------------------------------------------------------------------
' Write the audit stamp back next to the row. Optional: a sheet without a
' "Last Generated" column simply does not get one.
'------------------------------------------------------------------------------
Public Sub StampGenerated(ByVal ws As Worksheet, ByVal rowIndex As Long, _
                          ByVal headers As Object, ByVal outputPath As String)
    If Not headers.Exists(H_LAST_GEN) Then Exit Sub
    On Error Resume Next
    ws.Cells(rowIndex, CLng(headers(H_LAST_GEN))).Value = _
        modTextUtils.TimeStampNow() & "  ->  " & outputPath
    On Error GoTo 0
End Sub
