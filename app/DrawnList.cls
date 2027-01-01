VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DrawnList"
Option Explicit

' A list drawn into a PictureBox, with a scroll bar beside it. It draws only
' the rows that one sees, so thousands cost nothing. The form hands the events
' on: Click, Key and Scroll.

Private box As PictureBox
Private bar As VScrollBar
Private rowHeight As Single
Private twoLines As Boolean         ' a round mark and a second line in each row
Private texts() As String
Private belows() As String
Private levels() As Long            ' -1 is a heading
Private total As Long
Private selectedRow As Long
Private setting As Boolean

Public LastHead As String

Public Sub Attach(ByVal target As PictureBox, ByVal scroller As VScrollBar, ByVal height As Single, ByVal two As Boolean)
    Set box = target
    Set bar = scroller
    rowHeight = height
    twoLines = two
    Clear
End Sub

Public Sub Clear()
    total = 0
    selectedRow = -1
    LastHead = ""
    ReDim texts(0 To 63)
    ReDim belows(0 To 63)
    ReDim levels(0 To 63)
End Sub

Public Sub Add(ByVal text As String, ByVal below As String, ByVal level As Long)
    If total > UBound(texts) Then
        ReDim Preserve texts(0 To total * 2)
        ReDim Preserve belows(0 To total * 2)
        ReDim Preserve levels(0 To total * 2)
    End If
    texts(total) = text
    belows(total) = below
    levels(total) = level
    total = total + 1
End Sub

Public Sub AddHead(ByVal text As String)
    Add text, "", -1
    LastHead = text
End Sub

Public Property Get Count() As Long
    Count = total
End Property

Public Property Get Selected() As Long
    Selected = selectedRow
End Property

Public Property Let Selected(ByVal value As Long)
    If value >= total Then value = total - 1
    selectedRow = value
    ShowRow value
End Property

Private Property Get FullRows() As Long
    FullRows = Int(box.ScaleHeight / rowHeight)
    If FullRows < 1 Then FullRows = 1
End Property

Private Sub ShowRow(ByVal row As Long)
    Dim top_ As Long
    SetBar
    If row < 0 Then Exit Sub
    top_ = bar.Value
    If row < top_ Then top_ = row
    If row >= top_ + FullRows Then top_ = row - FullRows + 1
    setting = True
    If top_ <= bar.Max Then bar.Value = top_
    setting = False
End Sub

Private Sub SetBar()
    Dim most As Long
    most = total - FullRows
    If most < 0 Then most = 0
    If most > 32767 Then most = 32767
    setting = True
    If bar.Value > most Then bar.Value = most
    bar.Max = most
    bar.LargeChange = FullRows
    bar.Visible = most > 0
    setting = False
End Sub

Public Sub Scroll()
    If Not setting Then Paint
End Sub

' True when another row is selected now.
Public Function Click(ByVal y As Single) As Boolean
    Dim row As Long
    row = bar.Value + Int(y / rowHeight)
    If row < 0 Or row >= total Then Exit Function
    If levels(row) = -1 Then Exit Function
    Click = row <> selectedRow
    selectedRow = row
    Paint
End Function

Public Function Key(ByVal code As Integer) As Boolean
    Dim row As Long, way As Long
    row = selectedRow
    way = 1
    Select Case code
        Case vbKeyUp: row = row - 1: way = -1
        Case vbKeyDown: row = row + 1
        Case vbKeyPageUp: row = row - FullRows: way = -1
        Case vbKeyPageDown: row = row + FullRows
        Case vbKeyHome: row = 0
        Case vbKeyEnd: row = total - 1: way = -1
        Case Else: Exit Function
    End Select
    If row < 0 Then row = 0
    If row >= total Then row = total - 1
    Do While row >= 0 And row < total
        If levels(row) <> -1 Then Exit Do
        row = row + way
    Loop
    If row < 0 Or row >= total Or row = selectedRow Then Exit Function
    Selected = row
    Paint
    Key = True
End Function

Public Sub Paint()
    Dim row As Long, y As Single, left_ As Single, width As Single, small As Single
    SetBar
    box.Cls
    width = box.ScaleWidth - IIf(bar.Visible And bar.Left < box.Left + box.Width, bar.Width, 0)
    small = box.FontSize
    For row = bar.Value To total - 1
        If y >= box.ScaleHeight Then Exit For
        If row = selectedRow Then box.Line (0, y)-(width, y + rowHeight - 15), RGB(205, 228, 250), BF
        If levels(row) = -1 Then
            box.ForeColor = RGB(110, 110, 110)
            box.FontBold = True
            Write_ texts(row), 120, y + (rowHeight - box.TextHeight("X")) / 2, width - 200
            box.FontBold = False
        ElseIf twoLines Then
            Mark texts(row), 390, y + rowHeight / 2
            box.ForeColor = RGB(20, 20, 20)
            If belows(row) = "" Then
                Write_ texts(row), 780, y + (rowHeight - box.TextHeight("X")) / 2, width - 860
            Else
                Write_ texts(row), 780, y + 90, width - 860
                box.ForeColor = RGB(110, 110, 110)
                Write_ belows(row), 780, y + 330, width - 860
            End If
        Else
            left_ = 180 + levels(row) * 200
            box.ForeColor = RGB(20, 20, 20)
            Write_ texts(row), left_, y + (rowHeight - box.TextHeight("X")) / 2, width - left_ - 60
        End If
        y = y + rowHeight
    Next
End Sub

' A round spot with the first letters.
Private Sub Mark(ByVal text As String, ByVal x As Single, ByVal y As Single)
    Dim letters As String, i As Long, sum As Long, words() As String
    words = Split(Trim$(text) & " ", " ")
    letters = UCase$(Left$(words(0), 1))
    For i = UBound(words) To 1 Step -1
        If words(i) <> "" Then letters = letters & UCase$(Left$(words(i), 1)): Exit For
    Next
    ' (Half of a letter outside of the first 65536 would show as a box.)
    If Len(letters) > 0 Then If (AscW(letters) And &HF800&) = &HD800& Then letters = ""
    For i = 1 To Len(text)
        sum = (sum * 7 + (AscW(Mid$(text, i, 1)) And &HFFFF&)) Mod 1000
    Next
    box.FillStyle = vbFSSolid
    box.FillColor = Choose(sum Mod 6 + 1, RGB(74, 120, 190), RGB(190, 90, 70), RGB(70, 145, 100), RGB(140, 95, 170), RGB(180, 125, 40), RGB(60, 140, 155))
    box.Circle (x, y), 225, box.FillColor
    box.FillStyle = vbFSTransparent
    box.ForeColor = vbWhite
    box.CurrentX = x - box.TextWidth(letters) / 2
    box.CurrentY = y - box.TextHeight("X") / 2
    box.Print letters;
End Sub

Private Sub Write_(ByVal text As String, ByVal x As Single, ByVal y As Single, ByVal width As Single)
    If Len(text) > 200 Then text = Left$(text, 200)
    If box.TextWidth(text) > width Then
        Do While Len(text) > 1 And box.TextWidth(text & "...") > width
            text = Left$(text, Len(text) - 1)
        Loop
        text = text & "..."
    End If
    box.CurrentX = x
    box.CurrentY = y
    box.Print text;
End Sub
