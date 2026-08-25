VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCategory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsCategory - one responsibility category: a heading and its bullet list.
'
' The generator never sees the two-digit "01" prefix in the data. The number is
' the category's POSITION in the document, so it is applied at render time by
' the category engine. Renumbering after an insertion is then automatic, and the
' spreadsheet stays free of numbering the author would have to maintain by hand.
'==============================================================================
Option Explicit

Private mName As String
Private mBullets() As String

Private Sub Class_Initialize()
    mBullets = modTextUtils.EmptyStringArray()
End Sub

Public Property Get Name() As String
    Name = mName
End Property

Public Property Let Name(ByVal value As String)
    mName = modTextUtils.FlattenToSingleLine(value)
End Property

' Assigned from a raw cell value; splitting and cleaning happen here so no caller
' has to remember to do it.
Public Property Let RawBullets(ByVal value As Variant)
    mBullets = modTextUtils.SplitLines(value)
End Property

Public Property Get Bullets() As String()
    Bullets = mBullets
End Property

Public Property Get BulletCount() As Long
    BulletCount = modTextUtils.LineCount(mBullets)
End Property

' Named IsBlank rather than IsEmpty: IsEmpty is a VBA built-in, and shadowing it
' inside a class is legal but makes every call site ambiguous to read.
Public Property Get IsBlank() As Boolean
    IsBlank = (Len(mName) = 0) And (BulletCount = 0)
End Property

' Heading plus bullets as one string, ready to be written into a table cell in a
' single assignment. One COM write instead of one per bullet.
Public Function ToParagraphBlock(ByVal position As Long) As String
    Dim head As String
    head = modTextUtils.TwoDigit(position) & "  " & mName
    If BulletCount = 0 Then
        ToParagraphBlock = head
    Else
        ToParagraphBlock = head & modTextUtils.WORD_PARAGRAPH & modTextUtils.JoinParagraphs(mBullets)
    End If
End Function
