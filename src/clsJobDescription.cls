VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsJobDescription"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsJobDescription - one row of the spreadsheet, as an object.
'
' WHY A CLASS AND NOT A DOZEN LOOSE VARIABLES
'   The first version of this kind of tool usually passes parallel arrays around
'   - catNames(), catBullets(), plus eight strings - and every function grows a
'   longer signature than the one before it. One object means:
'     * modExcelReader is the ONLY module that knows what a worksheet is;
'     * modValidation can check a record without a workbook being open;
'     * the test harness can build a record in memory and render it.
'   The Word side of the system never touches Excel, which is what allows the
'   generator to be tested and reasoned about one layer at a time.
'==============================================================================
Option Explicit

' --- identity block (the table at the top of page one) ------------------------
Public Title       As String
Public Department  As String
Public JobFamily   As String
Public JobLevel    As String
Public ReportsTo   As String
Public Location    As String

' --- narrative ----------------------------------------------------------------
Public RolePurpose As String
Public RoleSummary As String
Public Disclaimer  As String

' --- profile section ----------------------------------------------------------
Private mQualifications() As String
Private mExperience()     As String
Private mSkills()         As String
Private mCompetencies()   As String

' --- responsibilities ---------------------------------------------------------
Private mCategories As Collection

' --- provenance: where this record came from, for messages and the audit column
Public SourceRow      As Long
Public RequiredCategories As Long      ' from the Level Config sheet

Private Sub Class_Initialize()
    Set mCategories = New Collection
    mQualifications = modTextUtils.EmptyStringArray()
    mExperience = modTextUtils.EmptyStringArray()
    mSkills = modTextUtils.EmptyStringArray()
    mCompetencies = modTextUtils.EmptyStringArray()
End Sub

'--- profile accessors. Assigning a raw cell value splits it; reading gives the
'    cleaned array, so no caller can forget the normalisation step.
Public Property Let RawQualifications(ByVal v As Variant)
    mQualifications = modTextUtils.SplitLines(v)
End Property
Public Property Get Qualifications() As String()
    Qualifications = mQualifications
End Property

Public Property Let RawExperience(ByVal v As Variant)
    mExperience = modTextUtils.SplitLines(v)
End Property
Public Property Get Experience() As String()
    Experience = mExperience
End Property

Public Property Let RawSkills(ByVal v As Variant)
    mSkills = modTextUtils.SplitLines(v)
End Property
Public Property Get SkillsAndKnowledge() As String()
    SkillsAndKnowledge = mSkills
End Property

Public Property Let RawCompetencies(ByVal v As Variant)
    mCompetencies = modTextUtils.SplitLines(v)
End Property
Public Property Get KeyCompetencies() As String()
    KeyCompetencies = mCompetencies
End Property

'--- responsibilities ----------------------------------------------------------
Public Sub AddCategory(ByVal cat As clsCategory)
    mCategories.Add cat
End Sub

Public Property Get Categories() As Collection
    Set Categories = mCategories
End Property

Public Property Get CategoryCount() As Long
    CategoryCount = mCategories.Count
End Property

Public Property Get Category(ByVal index As Long) As clsCategory
    Set Category = mCategories(index)
End Property

' Total bullets across every category - used by the log line and by the tests to
' tell a "short" record from a "long" one without reading the document.
Public Property Get TotalBullets() As Long
    Dim c As clsCategory, n As Long
    For Each c In mCategories
        n = n + c.BulletCount
    Next c
    TotalBullets = n
End Property

' A short human-readable identity for log lines and message boxes.
Public Property Get DisplayName() As String
    DisplayName = Trim$(JobLevel & " " & Title)
    If Len(Trim$(DisplayName)) = 0 Then DisplayName = "row " & CStr(SourceRow)
End Property
