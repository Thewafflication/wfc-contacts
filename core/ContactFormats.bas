Attribute VB_Name = "ContactFormats"
Option Explicit

Public ProgressText As String   ' what goes on, for a program with windows

' Turns vCards of one version into another, reads files of cards, and writes
' them. docs/standards.md tells what becomes of each property.

Public Function PlainUid(ByVal text As String) As String
    PlainUid = Trim$(text)
    If LCase$(Left$(PlainUid, 9)) = "urn:uuid:" Then PlainUid = Mid$(PlainUid, 10)
End Function

' 19850412 and its like as 1985-04-12; what is no date stays as it is.
Public Function ReadableDate(ByVal text As String) As String
    Dim plain As String, rest As String, at As Long
    plain = Trim$(text)
    ReadableDate = plain
    at = InStr(plain, "T")
    If at > 5 And Left$(plain, 1) Like "[0-9-]" Then rest = Mid$(plain, at): plain = Left$(plain, at - 1)
    If plain Like "########" Then
        plain = Left$(plain, 4) & "-" & Mid$(plain, 5, 2) & "-" & Right$(plain, 2)
    ElseIf plain Like "--####" Then
        plain = Left$(plain, 4) & "-" & Right$(plain, 2)
    End If
    ' (A birthday at midnight is a day.)
    If rest Like "T00:00:00*" Or rest Like "T000000*" Then rest = ""
    ReadableDate = plain & rest
End Function

' The cards of a file in 3.0 or 4.0, as they are; 2.1 becomes 4.0.
Public Function ReadCards(bytes() As Byte, ByVal size As Long, problems As Collection) As Collection
    Dim found As Collection, one As WfcDavComponent, cards As New Collection, card As ContactCard, version As String
    Set ReadCards = cards
    Set problems = New Collection
    If size = 0 Then Exit Function
    Set found = ParseComponents(bytes, size, problems)
    For Each one In found
        If one.ComponentName <> "VCARD" Then
            problems.Add "A " & one.ComponentName & " is no contact and was left out."
        Else
            version = Trim$(one.TextOf("VERSION"))
            If version <> "3.0" And version <> "4.0" Then
                If version <> "2.1" Then problems.Add "A contact has the unknown version """ & version & """ and was read as 2.1."
                FromLegacy one, problems
            End If
            Set card = New ContactCard
            Set card.Component = one
            cards.Add card
        End If
    Next
End Function

Public Function ReadCardText(ByVal text As String) As ContactCard
    Dim bytes() As Byte, problems As Collection, all As Collection
    If text = "" Then Exit Function
    bytes = Utf8Bytes(text)
    Set all = ReadCards(bytes, UBound(bytes) + 1, problems)
    If all.Count > 0 Then Set ReadCardText = all(1)
End Function

' ----- vCard 2.1 to 4.0

Private Sub FromLegacy(ByVal card As WfcDavComponent, problems As Collection)
    Dim one As WfcDavLine, i As Long, bytes() As Byte, size As Long, types As String, word As String
    Dim coding As String, charset As String, text As String, parts() As String, k As Long, head As String
    card.RemoveAll "VERSION"
    For Each one In card.Lines
        types = ""
        coding = ""
        charset = UCase$(one.Parameter("CHARSET"))
        For i = 0 To one.ParameterCount - 1
            word = one.ParameterRaw(i)
            Select Case one.ParameterName(i)
                Case "TYPE": types = types & IIf(types = "", "", ",") & LCase$(word)
                Case "ENCODING": coding = UCase$(word)
                Case ""
                    Select Case UCase$(word)
                        Case "QUOTED-PRINTABLE", "BASE64", "8BIT", "7BIT", "B": coding = UCase$(word)
                        Case "INLINE", "URL", "CID", "CONTENT-ID"
                        Case Else: types = types & IIf(types = "", "", ",") & LCase$(word)
                    End Select
            End Select
        Next
        text = one.Value
        If coding = "BASE64" Or coding = "B" Then
            head = Split(types & ",", ",")(0)
            If head = "" Then head = "jpeg"
            one.Value = "data:" & IIf(one.LineName = "SOUND", "audio/", IIf(one.LineName = "KEY", "application/", "image/")) & _
                head & ";base64," & Replace(Replace(text, " ", ""), vbTab, "")
            types = ""
        Else
            If coding = "QUOTED-PRINTABLE" Then
                bytes = QuotedPrintableBytes(text, size)
                If charset = "UTF-8" Or charset = "" And IsUtf8(bytes, size) Then
                    text = Utf8Text(bytes, 0, size)
                Else
                    text = WesternText(bytes, 0, size)
                    If charset <> "" And InStr(" ISO-8859-1 ISO-8859-15 WINDOWS-1252 US-ASCII ", " " & charset & " ") = 0 Then _
                        problems.Add "The letters of " & charset & " are not known; " & one.LineName & " may be wrong."
                End If
            End If
            If one.LineName = "N" Or one.LineName = "ADR" Or one.LineName = "ORG" Then
                parts = SplitValue(text, ";")
                For k = 0 To UBound(parts)
                    parts(k) = EscapeText(Replace(parts(k), "\;", ";"))
                Next
                one.Value = Join(parts, ";")
            ElseIf one.LineName = "URL" Then
                one.Value = text
            Else
                one.Text = Replace(text, "\;", ";")
            End If
        End If
        one.RemoveParameter ""
        one.RemoveParameter "ENCODING"
        one.RemoveParameter "CHARSET"
        If types = "" Then one.RemoveParameter "TYPE" Else one.SetParameterRaw "TYPE", types
    Next
    Set one = New WfcDavLine
    one.Load "VERSION", "3.0"
    If card.Lines.Count > 0 Then card.Lines.Add one, , 1 Else card.Lines.Add one
    ConvertCard card, "4.0"
End Sub

' ----- 3.0 and 4.0

' Changes a card to another version. What the other version has no word for
' stays as it is: it may have properties that are not in the standard.
Public Sub ConvertCard(ByVal card As WfcDavComponent, ByVal version As String)
    Dim one As WfcDavLine, lines As New Collection, wrapped As ContactCard
    If Trim$(card.TextOf("VERSION")) = version Then Exit Sub
    For Each one In card.Lines
        lines.Add one
    Next
    card.RemoveAll "VERSION"
    For Each one In lines
        If one.LineName <> "VERSION" Then If version = "4.0" Then ToNew card, one Else ToOld card, one
    Next
    Set one = New WfcDavLine
    one.Load "VERSION", version
    If card.Lines.Count > 0 Then card.Lines.Add one, , 1 Else card.Lines.Add one
    Set wrapped = New ContactCard
    Set wrapped.Component = card
    If card.First("FN") Is Nothing Then card.SetText "FN", IIf(wrapped.DisplayName = "", "?", wrapped.DisplayName)
    If version = "3.0" And card.First("N") Is Nothing Then card.Add "N", ";;;;"
End Sub

Private Sub ToNew(ByVal card As WfcDavComponent, ByVal one As WfcDavLine)
    Dim kept As String, word As Variant, kind As String, text As String
    ' PREF was a type and is a parameter now.
    If one.HasParameter("TYPE") And one.LineName <> "PHOTO" And one.LineName <> "LOGO" And one.LineName <> "SOUND" And one.LineName <> "KEY" Then
        For Each word In one.ParameterValues("TYPE")
            Select Case LCase$(word)
                Case "pref": one.SetParameter "PREF", "1"
                Case "internet", "postal", "parcel", "intl", "dom", "x400"      ' (gone since 4.0)
                Case Else: kept = kept & IIf(kept = "", "", ",") & LCase$(word)
            End Select
        Next
        If kept = "" Then one.RemoveParameter "TYPE" Else one.SetParameterRaw "TYPE", kept
    End If
    Select Case one.LineName
        Case "PHOTO", "LOGO", "SOUND", "KEY"
            If one.HasParameter("ENCODING") Then
                kind = LCase$(one.Parameter("TYPE"))
                If InStr(kind, "/") = 0 Then
                    If kind = "" Then kind = IIf(one.LineName = "SOUND", "basic", IIf(one.LineName = "KEY", "pgp-keys", "jpeg"))
                    kind = IIf(one.LineName = "SOUND", "audio/", IIf(one.LineName = "KEY", "application/", "image/")) & kind
                End If
                one.RemoveParameter "ENCODING"
                one.RemoveParameter "TYPE"
                one.RemoveParameter "VALUE"
                one.Value = "data:" & kind & ";base64," & Replace(one.Value, " ", "")
            End If
        Case "BDAY", "ANNIVERSARY", "REV"
            text = one.Value
            If text Like "####-##-##*" Then text = Left$(text, 4) & Mid$(text, 6, 2) & Mid$(text, 9)
            If text Like "--##-##" Then text = Left$(text, 4) & Right$(text, 2)
            If InStr(text, "T") > 0 Then
                text = Left$(text, InStr(text, "T")) & Replace(Mid$(text, InStr(text, "T") + 1), ":", "")
                If InStr(text, ".") > 0 Then text = Left$(text, InStr(text, ".") - 1) & IIf(Right$(text, 1) = "Z", "Z", "")
            End If
            one.Value = text
            If LCase$(one.Parameter("VALUE")) <> "text" Then one.RemoveParameter "VALUE"
        Case "X-ANNIVERSARY"
            If card.First("ANNIVERSARY") Is Nothing Then one.LineName = "ANNIVERSARY": ToNew card, one
        Case "GEO"
            If InStr(one.Value, ";") > 0 Then one.Value = "geo:" & Replace(one.Value, ";", ",")
        Case "X-ADDRESSBOOKSERVER-KIND": one.LineName = "KIND"
        Case "X-ADDRESSBOOKSERVER-MEMBER": one.LineName = "MEMBER"
        Case "X-ABSHOWAS"
            If UCase$(one.Value) = "COMPANY" And card.First("KIND") Is Nothing Then one.LineName = "KIND": one.Value = "org"
        Case "UID"
            If one.Value Like "????????-????-????-????-????????????" Then one.Value = "urn:uuid:" & one.Value
        Case "SORT-STRING"
            If Not card.First("N") Is Nothing Then card.First("N").SetParameter "SORT-AS", one.Text: card.Remove one
        Case "LABEL", "NAME", "PROFILE", "MAILER", "CLASS"
            ' (gone since 4.0; the program keeps them as properties of their own)
            If one.LineName = "PROFILE" Then card.Remove one Else one.LineName = "X-" & one.LineName
    End Select
End Sub

Private Sub ToOld(ByVal card As WfcDavComponent, ByVal one As WfcDavLine)
    Dim at As Long, kind As String, text As String, parts() As String
    If one.HasParameter("PREF") Then
        If one.Parameter("PREF") = "1" Then
            text = ""
            For at = 1 To one.ParameterValues("TYPE").Count
                text = text & one.ParameterValues("TYPE")(at) & ","
            Next
            one.SetParameterRaw "TYPE", text & "pref"
        End If
        one.RemoveParameter "PREF"
    End If
    Select Case one.LineName
        Case "PHOTO", "LOGO", "SOUND", "KEY"
            at = InStr(one.Value, ",")
            If LCase$(Left$(one.Value, 5)) = "data:" And InStr(LCase$(Left$(one.Value, at + 1)), ";base64,") > 0 Then
                kind = Mid$(one.Value, 6, InStr(one.Value, ";") - 6)
                one.Value = Mid$(one.Value, at + 1)
                one.RemoveParameter "MEDIATYPE"
                one.RemoveParameter "VALUE"
                one.SetParameter "ENCODING", "b"
                one.SetParameter "TYPE", UCase$(Mid$(kind, InStr(kind, "/") + 1))
            ElseIf Not one.HasParameter("ENCODING") Then
                one.SetParameter "VALUE", "uri"
            End If
        Case "BDAY", "ANNIVERSARY", "REV"
            If LCase$(one.Parameter("VALUE")) <> "text" Then
                text = one.Value
                If text Like "########T######*" Then
                    text = Left$(text, 4) & "-" & Mid$(text, 5, 2) & "-" & Mid$(text, 7, 5) & ":" & Mid$(text, 12, 2) & ":" & Mid$(text, 14)
                Else
                    text = ReadableDate(text)
                End If
                one.Value = text
            End If
            If one.LineName = "ANNIVERSARY" Then one.LineName = "X-ANNIVERSARY"
        Case "GEO"
            If LCase$(Left$(one.Value, 4)) = "geo:" Then one.Value = Replace(Split(Mid$(one.Value, 5) & ";", ";")(0), ",", ";")
        Case "KIND"
            If LCase$(one.Value) = "org" Then
                one.LineName = "X-ABSHOWAS"
                one.Value = "COMPANY"
            Else
                one.LineName = "X-ADDRESSBOOKSERVER-KIND"
            End If
        Case "MEMBER": one.LineName = "X-ADDRESSBOOKSERVER-MEMBER"
        Case "UID": one.Value = PlainUid(one.Value)
        Case "TEL"
            If LCase$(Left$(one.Value, 4)) = "tel:" Then
                one.RemoveParameter "VALUE"
                one.Text = PercentDecode(Mid$(one.Value, 5))
            End If
        Case "ADR", "N"
            ' (The parts of RFC 9554 repeat what is in the first seven or five.)
            If UBound(SplitValue(one.Value, ";")) > IIf(one.LineName = "N", 4, 6) Then
                parts = SplitValue(one.Value, ";")
                ReDim Preserve parts(0 To IIf(one.LineName = "N", 4, 6))
                one.Value = Join(parts, ";")
            End If
            If one.HasParameter("SORT-AS") Then
                If card.First("SORT-STRING") Is Nothing Then card.SetText "SORT-STRING", one.Parameter("SORT-AS")
                one.RemoveParameter "SORT-AS"
            End If
        Case "X-LABEL", "X-NAME", "X-MAILER", "X-CLASS": one.LineName = Mid$(one.LineName, 3)
    End Select
End Sub

' ----- What a program shows while it works

Public Sub TellProgress(ByVal text As String)
    ProgressText = text
End Sub
