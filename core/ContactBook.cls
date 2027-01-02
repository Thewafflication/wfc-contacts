VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ContactBook"
Option Explicit
Implements WfcDavStore

' One address book: a folder with a file for each card. docs/design.md tells
' what is in it, and in which order things are written.

Public Id As String
Public Name As String
Public AccountId As String      ' "" for a book on this PC only
Public Address As String        ' on the server
Public Versions As String       ' that the server takes: " 3.0 4.0 "
Public ReadOnly As Boolean
Public LastSync As String       ' UTC
Public LastProblem As String

Private folder As String
Private tokenText As String
Private entries As Collection   ' by Id
Private uids As Collection      ' the Ids by UID
Private journalLines As Long
Private saveFailed As Boolean
Private shelf As ContactFolder  ' the files that everybody sees

Private Sub Class_Initialize()
    Set entries = New Collection
    Set uids = New Collection
    Set shelf = New ContactFolder
End Sub

' ----- The folder

Public Function Create(ByVal path As String, ByVal above As String) As Boolean
    folder = path
    shelf.Attach Me, folder, above
    Create = MakeFolder(PathJoin(folder, "cards")) And SaveFacts()
End Function

' `above` is the folder in which the one with the files is.
Public Function Load(ByVal path As String, ByVal above As String) As Boolean
    Dim line_ As Variant, at As Long, value As String, entry As ContactEntry, text As String, name_ As Variant
    Dim known As ContactEntry, lost As New Collection, card As ContactCard
    folder = path
    text = ReadFileText(PathJoin(folder, "book.txt"))
    If text = "" Then Exit Function
    For Each line_ In Split(Replace(text, vbCr, ""), vbLf)
        at = InStr(line_, "=")
        If at > 0 Then
            value = Mid$(line_, at + 1)
            Select Case Left$(line_, at - 1)
                Case "name": Name = value
                Case "account": AccountId = value
                Case "address": Address = value
                Case "versions": Versions = " " & value & " "
                Case "readonly": ReadOnly = value = "1"
                Case "token": tokenText = value
                Case "synced": LastSync = value
                Case "problem": LastProblem = value
            End Select
        End If
    Next
    ' The last line of each card counts.
    For Each line_ In Split(ReadFileText(PathJoin(folder, "journal.txt")), vbLf)
        If line_ <> "" Then
            journalLines = journalLines + 1
            If Left$(line_, 1) = "!" Then
                Forget Mid$(line_, 2)
            Else
                Set entry = New ContactEntry
                If entry.FromLine(line_) Then
                    Forget entry.Item.Id
                    Remember entry
                End If
            End If
        End If
    Next
    ' A program that was stopped may have left a line without its file, and
    ' somebody may have put a file into the folder.
    For Each name_ In FolderNames(PathJoin(folder, "cards"))
        If LCase$(Right$(name_, 4)) = ".vcf" Then
            value = Left$(name_, Len(name_) - 4)
            If EntryOf(value) Is Nothing Then
                Set card = ReadCardText(ReadFileText(CardPath(value)))
                If Not card Is Nothing Then
                    Set entry = New ContactEntry
                    entry.Item.Id = value
                    entry.Item.Changed = True
                    entry.Describe card
                    If FindUid(entry.Uid) Is Nothing Then Remember entry: Note entry
                End If
            End If
            lost.Add value, value
        End If
    Next
    Dim missing As New Collection
    For Each entry In entries
        If Not entry.Item.Deleted Then If Not HasKey(lost, entry.Item.Id) Then missing.Add entry
    Next
    For Each entry In missing
        If entry.Item.Path = "" Then
            Forget entry.Item.Id
        Else
            ' (Fetch it again, and all others that may have been on their way.)
            entry.Item.ETag = ""
            entry.Item.Changed = False
            tokenText = ""
        End If
    Next
    If journalLines > entries.Count * 2 + 200 Then Compact
    shelf.Attach Me, folder, above
    Load = True
End Function

Private Function HasKey(ByVal all As Collection, ByVal key As String) As Boolean
    Dim ignored As Variant
    On Error GoTo Missing
    ignored = all(key)
    HasKey = True
Missing:
End Function

Public Function SaveFacts() As Boolean
    SaveFacts = WriteFileText(PathJoin(folder, "book.txt"), "name=" & OneLine(Name) & vbLf & "account=" & AccountId & vbLf & _
        "address=" & Address & vbLf & "versions=" & Trim$(Versions) & vbLf & "readonly=" & IIf(ReadOnly, "1", "0") & vbLf & _
        "token=" & OneLine(tokenText) & vbLf & "synced=" & LastSync & vbLf & "problem=" & OneLine(LastProblem) & vbLf)
End Function

Private Function OneLine(ByVal text As String) As String
    OneLine = Replace(Replace(text, vbCr, " "), vbLf, " ")
End Function

Private Sub Compact()
    Dim entry As ContactEntry, out As New WfcDavBuffer, bytes() As Byte
    For Each entry In entries
        out.Add entry.ToLine()
    Next
    bytes = out.Bytes()
    If WriteFileBytes(PathJoin(folder, "journal.txt"), bytes, out.Size) Then journalLines = entries.Count
End Sub

Private Sub Note(ByVal entry As ContactEntry)
    If Not AppendFileText(PathJoin(folder, "journal.txt"), entry.ToLine()) Then saveFailed = True
    journalLines = journalLines + 1
End Sub

Private Sub Drop(ByVal entry As ContactEntry)
    If Not AppendFileText(PathJoin(folder, "journal.txt"), "!" & entry.Item.Id & vbLf) Then saveFailed = True
    journalLines = journalLines + 1
    Forget entry.Item.Id
End Sub

Public Property Get Files() As ContactFolder
    Set Files = shelf
End Property

Public Property Get CardsPath() As String
    CardsPath = PathJoin(folder, "cards")
End Property

' The program's copy of a card.
Public Property Get CardFile(ByVal entry As ContactEntry) As String
    CardFile = CardPath(entry.Item.Id)
End Property

' Writes a card: the copy first, then the file that everybody sees.
Private Sub WriteBoth(ByVal entry As ContactEntry, ByVal text As String)
    WriteCard CardPath(entry.Item.Id), text
    shelf.PutOut entry
End Sub

Private Function CardPath(ByVal id_ As String) As String
    CardPath = PathJoin(folder, "cards\" & id_ & ".vcf")
End Function

Private Function BasePath(ByVal id_ As String) As String
    BasePath = PathJoin(folder, "base\" & id_ & ".vcf")
End Function

Private Function ConflictPath(ByVal id_ As String) As String
    ConflictPath = PathJoin(folder, "conflicts\" & id_ & ".vcf")
End Function

Private Sub WriteCard(ByVal path As String, ByVal text As String)
    MakeFolder Left$(path, InStrRev(path, "\") - 1)
    If Not WriteFileText(path, text) Then saveFailed = True
End Sub

' Puts a file among the removed ones, where it can be found again.
Private Sub PutAside(ByVal path As String, ByVal id_ As String)
    Dim target As String
    If Not FileThere(path) Then Exit Sub
    target = PathJoin(folder, "removed")
    MakeFolder target
    MoveFile path, PathJoin(target, id_ & "-" & UtcStamp() & "-" & Left$(NewUuid(), 4) & ".vcf")
End Sub

' Keeps bytes that no card has any more among the removed ones.
Public Sub PutTextAside(ByVal name_ As String, bytes() As Byte, ByVal size As Long)
    Dim target As String
    target = PathJoin(folder, "removed")
    MakeFolder target
    If Not WriteFileBytes(PathJoin(target, name_ & "-" & UtcStamp() & "-" & Left$(NewUuid(), 4) & ".vcf"), bytes, size) Then saveFailed = True
End Sub

' True when something could not be written since the last call.
Public Function TakeSaveFailure() As Boolean
    TakeSaveFailure = saveFailed
    saveFailed = False
End Function

' ----- The list in memory

Private Sub Remember(ByVal entry As ContactEntry)
    entry.BookId = Id
    entries.Add entry, entry.Item.Id
    On Error Resume Next
    If entry.Uid <> "" Then uids.Add entry.Item.Id, "u" & entry.Uid
End Sub

Private Sub Forget(ByVal id_ As String)
    Dim entry As ContactEntry
    Set entry = EntryOf(id_)
    If entry Is Nothing Then Exit Sub
    ForgetUid entry
    entries.Remove id_
End Sub

Private Sub ForgetUid(ByVal entry As ContactEntry)
    On Error Resume Next
    If uids("u" & entry.Uid) = entry.Item.Id Then uids.Remove "u" & entry.Uid
End Sub

Private Sub DescribeAgain(ByVal entry As ContactEntry, ByVal card As ContactCard)
    ForgetUid entry
    entry.Describe card
    On Error Resume Next
    If entry.Uid <> "" Then uids.Add entry.Item.Id, "u" & entry.Uid
End Sub

Public Function EntryOf(ByVal id_ As String) As ContactEntry
    On Error Resume Next
    Set EntryOf = entries(id_)
End Function

Public Function FindUid(ByVal uid As String) As ContactEntry
    Dim id_ As String
    If uid = "" Then Exit Function
    On Error Resume Next
    id_ = uids("u" & uid)
    If id_ <> "" Then Set FindUid = EntryOf(id_)
End Function

' All contacts and groups but those that are deleted.
Public Function Visible() As Collection
    Dim entry As ContactEntry, all As New Collection
    For Each entry In entries
        If Not entry.Item.Deleted Then all.Add entry
    Next
    Set Visible = all
End Function

' The contact that a card without a UID was saved as before: all it says is
' the same.
Public Function Twin(ByVal card_ As ContactCard) As ContactEntry
    Dim entry As ContactEntry, before As ContactCard, name_ As String, mine As WfcDavComponent
    name_ = card_.DisplayName
    For Each entry In Visible()
        If entry.Name = name_ Then
            Set before = Card(entry)
            If Not before Is Nothing Then
                ConvertCard before.Component, card_.Version
                before.Component.RemoveAll "UID"
                before.Component.RemoveAll "REV"
                Set mine = card_.Component.Copy()
                mine.RemoveAll "REV"
                If before.Component.First("FN") Is Nothing Or mine.First("FN") Is Nothing Then mine.SetText "FN", name_
                If SameComponents(before.Component, mine) Then Set Twin = entry: Exit Function
            End If
        End If
    Next
End Function

' What the server does not know yet.
Public Property Get Waiting() As Long
    Dim entry As ContactEntry
    If AccountId = "" Then Exit Property
    For Each entry In entries
        If entry.Item.Changed Or entry.Item.Deleted Then Waiting = Waiting + 1
    Next
End Property

Public Property Get NewestVersion() As String
    NewestVersion = IIf(AccountId = "" Or InStr(Versions, " 4.0 ") > 0, "4.0", "3.0")
End Property

' ----- What the user does

Public Function Card(ByVal entry As ContactEntry) As ContactCard
    Set Card = ReadCardText(ReadFileText(CardPath(entry.Item.Id)))
End Function

Public Function CardText(ByVal entry As ContactEntry) As String
    CardText = ReadFileText(CardPath(entry.Item.Id))
End Function

' Saves a card that is new or was changed. `entry` is Nothing for a new one.
Public Function Save(ByVal card_ As ContactCard, ByVal entry As ContactEntry, Optional ByVal keepTime As Boolean) As ContactEntry
    If ReadOnly Then Exit Function
    card_.Finish keepTime
    If entry Is Nothing Then
        Set entry = New ContactEntry
        entry.Item.Id = NewUuid()
        entry.Item.Changed = True
        entry.Describe card_
        Remember entry
    Else
        ' (Somebody wrote the file meanwhile: the user compares both.)
        If shelf.LookAt(entry) Then KeepMine entry
        If Not entry.Item.Changed And entry.Item.Path <> "" Then WriteCard BasePath(entry.Item.Id), CardText(entry)
        entry.Item.Changed = True
        entry.Item.Revision = entry.Item.Revision + 1
        entry.Problem = ""
        DescribeAgain entry, card_
    End If
    Note entry
    WriteBoth entry, card_.Format()
    Set Save = entry
End Function

' A card that came from a file which somebody changed.
Public Sub TakeFile(ByVal entry As ContactEntry, ByVal card_ As ContactCard, ByVal text As String)
    If Not entry.Item.Changed And Not entry.Item.Deleted And entry.Item.Path <> "" Then WriteCard BasePath(entry.Item.Id), CardText(entry)
    entry.Item.Changed = True
    entry.Item.Deleted = False
    entry.Item.Revision = entry.Item.Revision + 1
    entry.Problem = ""
    DescribeAgain entry, card_
    Note entry
    WriteCard CardPath(entry.Item.Id), text
End Sub

' A card from a file that somebody put there.
Public Function AddFile(ByVal card_ As ContactCard, ByVal text As String) As ContactEntry
    Dim entry As New ContactEntry
    entry.Item.Id = NewUuid()
    entry.Item.Changed = True
    entry.Describe card_
    Remember entry
    Note entry
    WriteCard CardPath(entry.Item.Id), text
    Set AddFile = entry
End Function

' Another version of a card, for the user to compare.
Public Sub KeepText(ByVal entry As ContactEntry, ByVal text As String)
    PutAside ConflictPath(entry.Item.Id), entry.Item.Id & "-mine"
    WriteCard ConflictPath(entry.Item.Id), text
    entry.HasConflict = True
    Note entry
End Sub

' Deletes a card here; the server hears of it at the next synchronization.
Public Sub Delete(ByVal entry As ContactEntry)
    If ReadOnly Then Exit Sub
    shelf.TakeAway entry
    If entry.Item.Path = "" Then
        Drop entry
    Else
        entry.Item.Deleted = True
        entry.Item.Revision = entry.Item.Revision + 1
        Note entry
    End If
    PutAside CardPath(entry.Item.Id), entry.Item.Id
    RemoveFile BasePath(entry.Item.Id)
End Sub

' Our version of a card where the server's won, or Nothing.
Public Function ConflictCard(ByVal entry As ContactEntry) As ContactCard
    Set ConflictCard = ReadCardText(ReadFileText(ConflictPath(entry.Item.Id)))
End Function

' Ends a conflict: "mine", "theirs" or "both".
Public Function Resolve(ByVal entry As ContactEntry, ByVal choice As String) As Boolean
    Dim mine As ContactCard, saved As ContactEntry
    Set mine = ConflictCard(entry)
    If mine Is Nothing Then Exit Function
    If choice = "mine" Then
        ' (The server's version stays among the removed ones.)
        WriteCard PathJoin(folder, "removed\" & entry.Item.Id & "-server-" & UtcStamp() & ".vcf"), CardText(entry)
        ConvertCard mine.Component, Card(entry).Version
        entry.HasConflict = False
        Set saved = Save(mine, entry)
    ElseIf choice = "both" Then
        mine.Uid = NewUuid()
        Set saved = Save(mine, Nothing)
        entry.HasConflict = False
        Note entry
    Else
        entry.HasConflict = False
        Note entry
    End If
    If choice <> "theirs" And saved Is Nothing Then entry.HasConflict = True: Exit Function
    PutAside ConflictPath(entry.Item.Id), entry.Item.Id & "-mine"
    Resolve = True
End Function

' ----- WfcDavStore

Private Function WfcDavStore_Items() As Collection
    Dim entry As ContactEntry, all As New Collection
    For Each entry In entries
        all.Add entry.Item
    Next
    Set WfcDavStore_Items = all
End Function

Private Function WfcDavStore_DataOf(ByVal item As WfcDavItem) As String
    Dim card_ As ContactCard, text As String
    text = ReadFileText(CardPath(item.Id))
    Set card_ = ReadCardText(text)
    If card_ Is Nothing Then Exit Function
    If InStr(Versions, " " & card_.Version & " ") = 0 Then
        ConvertCard card_.Component, NewestVersion
        text = card_.Format()
    End If
    WfcDavStore_DataOf = text
End Function

Private Function WfcDavStore_NameOf(ByVal item As WfcDavItem) As String
    WfcDavStore_NameOf = item.Id & ".vcf"
End Function

Private Sub WfcDavStore_Added(ByVal path As String, ByVal etag As String, ByVal data As String)
    Dim entry As ContactEntry, card_ As ContactCard, before As ContactCard
    Set card_ = ReadCardText(data)
    If Not card_ Is Nothing Then Set entry = FindUid(card_.Uid)
    If Not entry Is Nothing Then If entry.Item.Path <> "" Then Set entry = Nothing
    If entry Is Nothing Then
        Set entry = New ContactEntry
        entry.Item.Id = NewUuid()
        entry.Item.Path = path
        entry.Describe card_
        Remember entry
    Else
        ' New on both sides, such as a file imported twice.
        entry.Item.Path = path
        Set before = Card(entry)
        If Not before Is Nothing Then
            ConvertCard before.Component, card_.Version
            If Not SameComponents(before.Component, card_.Component) Then KeepMine entry
        End If
    End If
    TakeTheirs entry, etag, data, card_
End Sub

Private Sub KeepMine(ByVal entry As ContactEntry)
    PutAside ConflictPath(entry.Item.Id), entry.Item.Id & "-mine"
    WriteCard ConflictPath(entry.Item.Id), CardText(entry)
    entry.HasConflict = True
End Sub

' The journal has no ETag until the file is there: see docs/design.md.
Private Sub TakeTheirs(ByVal entry As ContactEntry, ByVal etag As String, ByVal data As String, ByVal card_ As ContactCard)
    entry.Item.Changed = False
    entry.Item.Deleted = False
    entry.Item.ETag = ""
    entry.Problem = ""
    DescribeAgain entry, card_
    Note entry
    WriteCard CardPath(entry.Item.Id), data
    entry.Item.ETag = etag
    Note entry
    shelf.PutOut entry
    RemoveFile BasePath(entry.Item.Id)
End Sub

Private Sub WfcDavStore_Updated(ByVal item As WfcDavItem, ByVal etag As String, ByVal data As String)
    Dim entry As ContactEntry, theirs As ContactCard, mine As ContactCard, base As ContactCard
    Dim merged As WfcDavComponent, result As ContactCard
    Set entry = EntryOf(item.Id)
    shelf.LookAt entry
    Set theirs = ReadCardText(data)
    If item.Changed And Not item.Deleted And Not theirs Is Nothing Then
        Set mine = Card(entry)
        If Not mine Is Nothing Then
            ConvertCard mine.Component, theirs.Version
            If Not SameComponents(mine.Component, theirs.Component) Then
                Set base = ReadCardText(ReadFileText(BasePath(item.Id)))
                If Not base Is Nothing Then
                    ConvertCard base.Component, theirs.Version
                    If MergeComponents(base.Component, mine.Component, theirs.Component, Singles(), merged) Then
                        Set result = New ContactCard
                        Set result.Component = merged
                        If Not SameComponents(merged, theirs.Component) Then
                            WriteCard BasePath(item.Id), data
                            item.ETag = etag
                            item.Revision = item.Revision + 1
                            DescribeAgain entry, result
                            Note entry
                            WriteBoth entry, result.Format()
                            Exit Sub
                        End If
                    Else
                        KeepMine entry
                    End If
                Else
                    KeepMine entry
                End If
            End If
        End If
    End If
    TakeTheirs entry, etag, data, theirs
End Sub

' The properties that a contact has only once (RFC 6350: cardinality *1), and
' those of which the editor shows only one.
Private Function Singles() As String
    Singles = " N FN BDAY ANNIVERSARY GENDER KIND UID PHOTO ORG TITLE ROLE NOTE NICKNAME CATEGORIES X-ANNIVERSARY " & _
        "X-ABSHOWAS X-ADDRESSBOOKSERVER-KIND "
End Function

Private Sub WfcDavStore_Gone(ByVal item As WfcDavItem)
    Dim entry As ContactEntry
    Set entry = EntryOf(item.Id)
    shelf.LookAt entry
    If item.Changed Then
        item.Path = ""
        item.ETag = ""
        Note entry
        RemoveFile BasePath(item.Id)
    Else
        shelf.TakeAway entry
        Drop entry
        PutAside CardPath(item.Id), item.Id
        PutAside ConflictPath(item.Id), item.Id & "-mine"
    End If
End Sub

Private Sub WfcDavStore_Sent(ByVal item As WfcDavItem, ByVal path As String, ByVal etag As String, _
        ByVal data As String, ByVal revision As Long)
    Dim entry As ContactEntry
    Set entry = EntryOf(item.Id)
    item.Path = path
    item.ETag = etag
    entry.Problem = ""
    If item.Revision = revision Then
        If data <> CardText(entry) Then WriteBoth entry, data    ' (converted for the server)
        item.Changed = False
        Note entry
        RemoveFile BasePath(item.Id)
    Else
        WriteCard BasePath(item.Id), data
        Note entry
    End If
End Sub

Private Sub WfcDavStore_Removed(ByVal item As WfcDavItem)
    Drop EntryOf(item.Id)
    PutAside ConflictPath(item.Id), item.Id & "-mine"
End Sub

Private Sub WfcDavStore_Refused(ByVal item As WfcDavItem, ByVal reason As String)
    EntryOf(item.Id).Problem = reason
    Note EntryOf(item.Id)
End Sub

Private Property Get WfcDavStore_Token() As String
    WfcDavStore_Token = tokenText
End Property

Private Property Let WfcDavStore_Token(ByVal value As String)
    If value = tokenText Then Exit Property
    If saveFailed Then Exit Property    ' (something is not on the disk: ask for it again)
    tokenText = value
    SaveFacts
End Property

Private Sub WfcDavStore_Progress(ByVal text As String, ByVal done As Long, ByVal total As Long)
    TellProgress Name & ": " & text & IIf(total > 0, " " & (done + 1) & " of " & total, "") & "..."
End Sub
