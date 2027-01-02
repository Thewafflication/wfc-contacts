VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContactEntry"
Option Explicit

' What a book knows of a card without reading it: enough for the list, the
' search and the synchronization. One line of journal.txt.

Public Item As WfcDavItem
Public Kind As String
Public Uid As String
Public Name As String
Public SortKey As String
Public Organization As String
Public Mail As String           ' the first mail address
Public Phone As String          ' the first number
Public SearchText As String     ' all that is searched, in small plain letters
Public Members As String        ' of a group: their UIDs, with a space around each
Public HasPhoto As Boolean
Public HasConflict As Boolean
Public Problem As String        ' why the server did not take it
Public BookId As String

' Its file in the Contacts folder: see ContactFolder.
Public FileName As String
Public FileStamp As String
Public CardStamp As String      ' of the program's copy when the file was written
Public FileOwnName As Boolean   ' the program chose the name
Public Due As Boolean           ' the file is not as the card
Public Seen As Long
Public Absent As Double         ' since when it is missing

Private Sub Class_Initialize()
    Set Item = New WfcDavItem
End Sub

' Takes the facts from a card.
Public Sub Describe(ByVal card As ContactCard)
    Dim name_ As Variant, field As ContactField, text As String, one As Variant, bytes() As Byte, size As Long
    If card Is Nothing Then
        Name = "(This contact cannot be read)"
        SortKey = "~"
        SearchText = ""
        Exit Sub
    End If
    Kind = card.Kind
    Uid = card.Uid
    Name = card.DisplayName
    Organization = card.Organization
    If Name = "" Then Name = "(No name)"
    SortKey = ""
    If Kind = "individual" Then
        If Not card.Component.First("N") Is Nothing Then SortKey = card.Component.First("N").Parameter("SORT-AS")
        If SortKey = "" Then SortKey = card.Component.TextOf("SORT-STRING")
        If SortKey = "" And card.NamePart(0) <> "" Then SortKey = card.NamePart(0) & " " & card.NamePart(1)
    End If
    If SortKey = "" Then SortKey = Name
    SortKey = FoldText(SortKey)
    text = Name & " " & card.NameFromParts() & " " & Organization & " " & card.Department & " " & card.Text("TITLE") & " " & _
        card.TextList("NICKNAME") & " " & card.TextList("CATEGORIES") & " " & card.Text("NOTE")
    Mail = ""
    Phone = ""
    For Each name_ In Array("EMAIL", "TEL", "ADR", "URL", "IMPP")
        For Each field In card.Fields(name_)
            If name_ = "EMAIL" And Mail = "" Then Mail = field.Text
            If name_ = "TEL" And Phone = "" Then Phone = field.Text
            text = text & " " & Replace(field.Text, vbTab, " ")
            If name_ = "TEL" Then text = text & " " & DigitsOf(field.Text)
        Next
    Next
    SearchText = FoldText(Replace(Replace(text, vbCrLf, " "), vbTab, " "))
    HasPhoto = Not card.Component.First("PHOTO") Is Nothing
    Members = ""
    If Kind = "group" Then
        Members = " "
        For Each one In card.Members()
            Members = Members & one & " "
        Next
    End If
End Sub

Public Function DigitsOf(ByVal text As String) As String
    Dim i As Long
    For i = 1 To Len(text)
        If Mid$(text, i, 1) Like "#" Then DigitsOf = DigitsOf & Mid$(text, i, 1)
    Next
End Function

' Whether each word of a search is there. `query` is folded already.
Public Function Matches(ByVal query As String) As Boolean
    Dim word As Variant
    For Each word In Split(query, " ")
        If word <> "" Then If InStr(1, SearchText, word, vbBinaryCompare) = 0 Then Exit Function
    Next
    Matches = True
End Function

Public Function ToLine() As String
    Dim flags As String
    flags = "-"
    If Item.Changed Then flags = flags & "C"
    If Item.Deleted Then flags = flags & "D"
    If HasPhoto Then flags = flags & "P"
    If HasConflict Then flags = flags & "X"
    ToLine = Join(Array(Item.Id, Item.Path, Item.ETag, flags, Kind, Hide(Uid), Hide(Name), Hide(SortKey), _
        Hide(Organization), Hide(Mail), Hide(Phone), Hide(SearchText), Hide(Members), Hide(Problem), "."), vbTab) & vbLf
End Function

' False for a line that is not whole.
Public Function FromLine(ByVal text As String) As Boolean
    Dim parts() As String
    parts = Split(text, vbTab)
    If UBound(parts) <> 14 Then Exit Function
    If parts(14) <> "." Then Exit Function
    Item.Id = parts(0)
    Item.Path = parts(1)
    Item.ETag = parts(2)
    Item.Changed = InStr(parts(3), "C") > 0
    Item.Deleted = InStr(parts(3), "D") > 0
    HasPhoto = InStr(parts(3), "P") > 0
    HasConflict = InStr(parts(3), "X") > 0
    Kind = parts(4)
    Uid = Show(parts(5))
    Name = Show(parts(6))
    SortKey = Show(parts(7))
    Organization = Show(parts(8))
    Mail = Show(parts(9))
    Phone = Show(parts(10))
    SearchText = Show(parts(11))
    Members = Show(parts(12))
    Problem = Show(parts(13))
    FromLine = True
End Function

Private Function Hide(ByVal text As String) As String
    Hide = Replace(Replace(Replace(Replace(text, "\", "\\"), vbTab, "\t"), vbCr, ""), vbLf, "\n")
End Function

Private Function Show(ByVal text As String) As String
    Show = text
    If InStr(text, "\") = 0 Then Exit Function
    text = Replace(text, "\\", vbNullChar)
    text = Replace(Replace(text, "\t", vbTab), "\n", vbLf)
    Show = Replace(text, vbNullChar, "\")
End Function
