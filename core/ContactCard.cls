VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContactCard"
Option Explicit

' A contact: reads and changes the lines of a vCard 3.0 or 4.0. A line changes
' only when what it says changes.

Private data As WfcDavComponent

Public Property Get Component() As WfcDavComponent
    Set Component = data
End Property

Public Property Set Component(ByVal value As WfcDavComponent)
    Set data = value
End Property

Public Sub CreateNew(ByVal version As String)
    Set data = New WfcDavComponent
    data.ComponentName = "VCARD"
    data.Add "VERSION", version
    data.Add "PRODID", "-//WFC Contacts//EN"
    data.Add "UID", IIf(version = "4.0", "urn:uuid:", "") & NewUuid()
End Sub

Public Property Get Version() As String
    Version = Trim$(data.TextOf("VERSION"))
End Property

Private Property Get IsNew() As Boolean
    IsNew = Version = "4.0"
End Property

' Without `urn:uuid:`, to compare with.
Public Property Get Uid() As String
    Uid = PlainUid(data.TextOf("UID"))
End Property

Public Property Let Uid(ByVal value As String)
    data.SetText "UID", IIf(IsNew And value Like "????????-????-????-????-????????????", "urn:uuid:", "") & value
End Property

' ----- Names

Public Property Get DisplayName() As String
    DisplayName = Trim$(Replace(data.TextOf("FN"), vbCrLf, " "))
    If DisplayName = "" Then DisplayName = NameFromParts()
    If DisplayName = "" Then DisplayName = Organization
    If DisplayName = "" And Fields("EMAIL").Count > 0 Then DisplayName = Fields("EMAIL")(1).Text
End Property

Public Property Let DisplayName(ByVal value As String)
    If value <> DisplayName Or data.First("FN") Is Nothing Then data.SetText "FN", value
End Property

Public Function NameFromParts() As String
    Dim i As Variant
    For Each i In Array(3, 1, 2, 0, 4)
        NameFromParts = Trim$(NameFromParts & " " & NamePart(i))
    Next
End Function

' 0 family name, 1 given name, 2 further names, 3 title before, 4 after.
Public Property Get NamePart(ByVal index As Long) As String
    NamePart = PartOfLine(data.First("N"), index)
End Property

Public Property Let NamePart(ByVal index As Long, ByVal value As String)
    SetPartOfLine "N", index, value, 5
End Property

Private Function PartOfLine(ByVal one As WfcDavLine, ByVal index As Long) As String
    Dim parts() As String, pieces() As String, i As Long
    If one Is Nothing Then Exit Function
    parts = SplitValue(one.Value, ";")
    If index > UBound(parts) Then Exit Function
    pieces = SplitValue(parts(index), ",")
    For i = 0 To UBound(pieces)
        pieces(i) = Trim$(UnescapeText(pieces(i)))
    Next
    PartOfLine = Join(pieces, ", ")
End Function

Private Sub SetPartOfLine(ByVal name As String, ByVal index As Long, ByVal value As String, ByVal count As Long)
    Dim one As WfcDavLine, parts() As String, i As Long, before As Long
    Set one = data.First(name)
    If PartOfLine(one, index) = value Then Exit Sub
    If one Is Nothing Then Set one = data.Add(name, "")
    parts = SplitValue(one.Value, ";")
    before = UBound(parts)
    ' (RFC 9554 repeats these parts behind them. What is changed here would
    ' contradict them, so they go.)
    ReDim Preserve parts(0 To count - 1)
    For i = before + 1 To count - 1
        parts(i) = ""
    Next
    parts(index) = EscapeText(value)
    one.Value = Join(parts, ";")
End Sub

' "individual", "group", "org", "location" or what else the card says.
Public Property Get Kind() As String
    Kind = LCase$(Trim$(data.TextOf("KIND")))
    If Kind = "" Then Kind = LCase$(Trim$(data.TextOf("X-ADDRESSBOOKSERVER-KIND")))
    If Kind = "" And UCase$(data.TextOf("X-ABSHOWAS")) = "COMPANY" Then Kind = "org"
    If Kind = "" Then Kind = "individual"
End Property

Public Property Let Kind(ByVal value As String)
    If value = Kind Then Exit Property
    data.RemoveAll "KIND"
    data.RemoveAll "X-ADDRESSBOOKSERVER-KIND"
    data.RemoveAll "X-ABSHOWAS"
    If value = "individual" Then Exit Property
    If IsNew Then
        data.SetText "KIND", value
    ElseIf value = "org" Then
        data.SetText "X-ABSHOWAS", "COMPANY"
    Else
        data.SetText "X-ADDRESSBOOKSERVER-KIND", value
    End If
End Property

Public Property Get Organization() As String
    Organization = PartOfLine(data.First("ORG"), 0)
End Property

Public Property Let Organization(ByVal value As String)
    SetOrganization 0, value
End Property

Public Property Get Department() As String
    Department = PartOfLine(data.First("ORG"), 1)
End Property

Public Property Let Department(ByVal value As String)
    SetOrganization 1, value
End Property

Private Sub SetOrganization(ByVal index As Long, ByVal value As String)
    Dim one As WfcDavLine, count As Long
    Set one = data.First("ORG")
    count = 1
    If Not one Is Nothing Then count = UBound(SplitValue(one.Value, ";")) + 1
    If index + 1 > count Then count = index + 1
    SetPartOfLine "ORG", index, value, count
    Set one = data.First("ORG")
    If Not one Is Nothing Then If Replace(one.Value, ";", "") = "" Then data.Remove one
End Sub

' The plain text of TITLE, ROLE, NOTE and others that are one text.
Public Property Get Text(ByVal name As String) As String
    Text = data.TextOf(name)
End Property

Public Property Let Text(ByVal name As String, ByVal value As String)
    If Text(name) <> value Then data.SetText name, value
End Property

' NICKNAME and CATEGORIES: several texts with commas between.
Public Property Get TextList(ByVal name As String) As String
    Dim one As WfcDavLine, part As String
    For Each one In data.All(name)
        part = PartOfList(one)
        If part <> "" Then TextList = TextList & IIf(TextList = "", "", ", ") & part
    Next
End Property

Private Function PartOfList(ByVal one As WfcDavLine) As String
    Dim pieces() As String, i As Long
    pieces = SplitValue(one.Value, ",")
    For i = 0 To UBound(pieces)
        pieces(i) = Trim$(UnescapeText(pieces(i)))
    Next
    PartOfList = Join(pieces, ", ")
End Function

Public Property Let TextList(ByVal name As String, ByVal value As String)
    Dim one As Variant, out As String, line_ As WfcDavLine
    If TextList(name) = value Then Exit Property
    For Each one In Split(value, ",")
        If Trim$(one) <> "" Then out = out & IIf(out = "", "", ",") & EscapeText(Trim$(one))
    Next
    data.RemoveAll name
    If out <> "" Then Set line_ = data.Add(name, out)
End Property

' ----- Dates: 1985-04-12, --04-12 without a year; else as it stands there

Public Property Get DateOf(ByVal name As String) As String
    DateOf = ReadableDate(data.TextOf(name))
End Property

Public Property Let DateOf(ByVal name As String, ByVal value As String)
    Dim plain As String, one As WfcDavLine
    value = Trim$(value)
    If value = DateOf(name) Then Exit Property
    If value = "" Then data.RemoveAll name: Exit Property
    Set one = data.First(name)
    If one Is Nothing Then Set one = data.Add(name, "")
    one.RemoveParameter "VALUE"
    plain = value
    If IsNew And (value Like "####-##-##" Or value Like "--##-##") Then
        plain = Replace(value, "-", "")
        If Left$(value, 2) = "--" Then plain = "--" & plain
    ElseIf IsNew And Not value Like "####" Then
        one.SetParameter "VALUE", "text"
    End If
    one.Value = EscapeText(plain)
End Property

' ----- Lists of fields: TEL, EMAIL, ADR, URL, IMPP

Public Function Fields(ByVal name As String) As Collection
    Dim all As New Collection, one As WfcDavLine, field As ContactField
    Set Fields = all
    For Each one In data.All(name)
        Set field = New ContactField
        Set field.Line = one
        field.Label = LabelOf(one)
        field.Text = TextOfLine(one)
        all.Add field
    Next
End Function

Private Function TextOfLine(ByVal one As WfcDavLine) As String
    Dim i As Long
    If one.LineName = "ADR" Then
        For i = 0 To 6
            TextOfLine = TextOfLine & IIf(i > 0, vbTab, "") & Replace(PartOfLine(one, i), vbTab, " ")
        Next
    Else
        TextOfLine = one.Text
        If one.LineName = "TEL" And LCase$(Left$(TextOfLine, 4)) = "tel:" Then TextOfLine = PercentDecode(Mid$(TextOfLine, 5))
    End If
End Function

Private Function LabelOf(ByVal one As WfcDavLine) As String
    Dim other As WfcDavLine, place As String
    For Each other In data.Companions(one)
        If other.LineName = "X-ABLABEL" Then
            LabelOf = other.Text
            ' (Apple writes its own words as _$!<HomePage>!$_.)
            If LabelOf Like "_$!<*>!$_" Then LabelOf = LCase$(Mid$(LabelOf, 5, Len(LabelOf) - 8))
            Exit Function
        End If
    Next
    If one.HasValue("TYPE", "home") Then place = "home"
    If one.HasValue("TYPE", "work") Then place = "work"
    If one.LineName = "TEL" Then
        If one.HasValue("TYPE", "fax") Then
            LabelOf = Trim$(place & " fax")
        ElseIf one.HasValue("TYPE", "cell") Then
            LabelOf = Trim$(IIf(place = "work", "work", "") & " mobile")
        ElseIf one.HasValue("TYPE", "pager") Then
            LabelOf = "pager"
        Else
            LabelOf = place
        End If
    Else
        LabelOf = place
    End If
End Function

' Makes the lines of a name say what the fields say. Lines that no field comes
' from any more are taken away.
Public Sub SetFields(ByVal name As String, ByVal all As Collection)
    Dim one As WfcDavLine, field As ContactField, used As Boolean, other As WfcDavLine
    For Each one In data.All(name)
        used = False
        For Each field In all
            If field.Line Is one Then If Trim$(Replace(field.Text, vbTab, "")) <> "" Then used = True
        Next
        If Not used Then
            For Each other In data.Companions(one)
                If Left$(other.LineName, 4) = "X-AB" Then data.Remove other
            Next
            data.Remove one
        End If
    Next
    For Each field In all
        If Trim$(Replace(field.Text, vbTab, "")) <> "" Then
            If field.Line Is Nothing Then Set field.Line = data.Add(name, "")
            If TextOfLine(field.Line) <> field.Text Or field.Line.Value = "" Then SetTextOfLine field
            If LabelOf(field.Line) <> field.Label Then SetLabel field.Line, field.Label
        End If
    Next
End Sub

Private Sub SetTextOfLine(ByVal field As ContactField)
    Dim i As Long, out As String, before() As String
    If field.Line.LineName = "ADR" Then
        before = SplitValue(field.Line.Value, ";")
        For i = 0 To 6
            If i > 0 Then out = out & ";"
            If i <= UBound(before) And PartOfLine(field.Line, i) = field.Part(i) Then
                out = out & before(i)
            Else
                out = out & EscapeText(field.Part(i))
            End If
        Next
        field.Line.RemoveParameter "LABEL"      ' (the old address as one text)
        field.Line.Value = out
    ElseIf field.Line.LineName = "URL" Or field.Line.LineName = "IMPP" Then
        field.Line.Value = field.Text           ' (an address of the web has no escapes)
    Else
        field.Line.RemoveParameter "VALUE"
        field.Line.Text = field.Text
    End If
End Sub

Private Sub SetLabel(ByVal one As WfcDavLine, ByVal label_ As String)
    Dim other As WfcDavLine, kept As String, word As Variant, i As Long, known As Boolean, wanted As String
    For Each other In data.Companions(one)
        If other.LineName = "X-ABLABEL" Then data.Remove other
    Next
    label_ = Trim$(label_)
    wanted = LCase$(label_)
    known = True
    Select Case wanted
        Case "", "home", "work", "pager": wanted = wanted
        Case "mobile": wanted = "cell"
        Case "work mobile": wanted = "work,cell"
        Case "fax": wanted = "fax"
        Case "home fax": wanted = "home,fax"
        Case "work fax": wanted = "work,fax"
        Case Else: known = False
    End Select
    If one.LineName <> "TEL" And wanted <> "" And wanted <> "home" And wanted <> "work" Then known = False
    For Each word In one.ParameterValues("TYPE")
        Select Case LCase$(word)
            Case "home", "work", "cell", "fax", "pager", "text", "other"
            Case Else: kept = kept & IIf(kept = "", "", ",") & word
        End Select
    Next
    If Not known Then wanted = ""
    If wanted <> "" Then kept = wanted & IIf(kept = "", "", "," & kept)
    If kept = "" Then one.RemoveParameter "TYPE" Else one.SetParameterRaw "TYPE", kept
    If Not known Then
        If one.Group = "" Then
            i = 1
            Do While GroupUsed("item" & i)
                i = i + 1
            Loop
            one.Group = "item" & i
        End If
        Set other = data.Add(one.Group & ".X-ABLabel", EscapeText(label_))
    End If
End Sub

Private Function GroupUsed(ByVal name As String) As Boolean
    Dim one As WfcDavLine
    For Each one In data.Lines
        If SameName(one.Group, name) Then GroupUsed = True: Exit Function
    Next
End Function

' ----- Photo

' False when there is none in the card itself; a photo that is only an address
' in the web is not fetched.
Public Function Photo(bytes() As Byte, size As Long, kind_ As String) As Boolean
    Dim one As WfcDavLine, at As Long
    Set one = data.First("PHOTO")
    If one Is Nothing Then Exit Function
    If LCase$(Left$(one.Value, 5)) = "data:" Then
        at = InStr(one.Value, ",")
        If at = 0 Then Exit Function
        If InStr(LCase$(Left$(one.Value, at)), ";base64") = 0 Then Exit Function
        If Not Base64Bytes(Mid$(one.Value, at + 1), bytes, size) Then Exit Function
    ElseIf one.HasParameter("ENCODING") Then
        If Not Base64Bytes(one.Value, bytes, size) Then Exit Function
    Else
        Exit Function
    End If
    If size < 8 Then Exit Function
    ' The bytes know what they are, the card is often wrong.
    If bytes(0) = &HFF And bytes(1) = &HD8 Then
        kind_ = "jpeg"
    ElseIf bytes(0) = &H89 And bytes(1) = &H50 Then
        kind_ = "png"
    ElseIf bytes(0) = &H47 And bytes(1) = &H49 Then
        kind_ = "gif"
    ElseIf bytes(0) = &H42 And bytes(1) = &H4D Then
        kind_ = "bmp"
    Else
        kind_ = ""
    End If
    Photo = True
End Function

Public Sub SetPhoto(bytes() As Byte, ByVal size As Long, ByVal kind_ As String)
    data.RemoveAll "PHOTO"
    If size = 0 Then Exit Sub
    If IsNew Then
        data.Add "PHOTO", "data:image/" & kind_ & ";base64," & Base64Text(bytes, size)
    Else
        data.Add "PHOTO;ENCODING=b;TYPE=" & UCase$(kind_), Base64Text(bytes, size)
    End If
End Sub

' ----- Groups

' The UIDs of the members.
Public Function Members() As Collection
    Dim one As WfcDavLine, all As New Collection
    For Each one In data.All(MemberName())
        all.Add PlainUid(one.Text)
    Next
    Set Members = all
End Function

Private Function MemberName() As String
    MemberName = IIf(IsNew, "MEMBER", "X-ADDRESSBOOKSERVER-MEMBER")
End Function

Public Sub AddMember(ByVal uid_ As String)
    Dim one As WfcDavLine
    For Each one In data.All(MemberName())
        If PlainUid(one.Text) = uid_ Then Exit Sub
    Next
    data.Add MemberName(), "urn:uuid:" & uid_
End Sub

Public Sub RemoveMember(ByVal uid_ As String)
    Dim one As WfcDavLine
    For Each one In data.All(MemberName())
        If PlainUid(one.Text) = uid_ Then data.Remove one
    Next
End Sub

' ----- Before it is saved

' Gives the card what the standard wants of it, and the time of the change.
' (An imported card keeps the time it came with.)
Public Sub Finish(ByVal keepTime As Boolean)
    Dim stamp As String
    If data.TextOf("FN") = "" Then data.SetText "FN", IIf(DisplayName = "", "?", DisplayName)
    If Not IsNew And data.First("N") Is Nothing Then data.Add "N", IIf(Kind = "individual", EscapeText(DisplayName), "") & ";;;;"
    If data.TextOf("UID") = "" Then Uid = NewUuid()
    If keepTime And data.TextOf("REV") <> "" Then Exit Sub
    stamp = UtcStamp()
    If Not IsNew Then stamp = Left$(stamp, 4) & "-" & Mid$(stamp, 5, 2) & "-" & Mid$(stamp, 7, 5) & ":" & Mid$(stamp, 12, 2) & ":" & Mid$(stamp, 14)
    data.SetText "REV", stamp
End Sub

Public Function Format() As String
    Format = data.Format()
End Function
